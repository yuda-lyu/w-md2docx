import fs from 'fs'
import path from 'path'
import { execFileSync } from 'child_process'


//asZip: 將已開啟而大小為 n 之檔 h 寫成只含一個未壓縮圖檔之 zip(n 小於 4 GiB); 於子程序內執行, 只用全域與 fs
function asZip(h, n) {
    let name = Buffer.from('word/media/image1.png')
    let [local, central, end] = [Buffer.alloc(30), Buffer.alloc(46), Buffer.alloc(22)]
    let size = n - 98 - 2 * name.length //98為三種標頭之長度合計
    local.writeUInt32LE(0x04034B50, 0)
    local.writeUInt32LE(size, 18)
    local.writeUInt32LE(size, 22)
    local.writeUInt16LE(name.length, 26)
    central.writeUInt32LE(0x02014B50, 0)
    central.writeUInt32LE(size, 20)
    central.writeUInt32LE(size, 24)
    central.writeUInt16LE(name.length, 28)
    end.writeUInt32LE(0x06054B50, 0)
    end.writeUInt16LE(1, 8)
    end.writeUInt16LE(1, 10)
    end.writeUInt32LE(46 + name.length, 12)
    end.writeUInt32LE(30 + name.length + size, 16)
    fs.writeSync(h, Buffer.concat([local, name]), 0, undefined, 0)
    fs.writeSync(h, Buffer.concat([central, name, end]), 0, undefined, 30 + name.length + size)
}


//runWithFakeHtml2docx: 以子程序執行 script, 子程序內 'w-html2docx/src/WHtml2docx.mjs' 經模組解析掛鉤換成假函數,
//  假函數依序: 將收到之設定物件(第 3 參數)之複本推入 globalThis.fakeHtml2docxOpts, 將所收 html 檔之內容推入 globalThis.fakeHtml2docxHtml
//  將所收輸入位置推入 globalThis.fakeHtml2docxIn, 所收輸出位置推入 globalThis.fakeHtml2docxOut, 所收 html 內以磁碟機代號開頭之 img 來源於呼叫當下之內容推入 globalThis.fakeHtml2docxImgs([{ src, b64 }], 不存在者 b64 為 null)
//  將設定之 fpInTemp(模板檔)於呼叫當下之大小推入 globalThis.fakeHtml2docxTempSize(未給或不存在為 -1)
//  將該模板檔之內容(base64, 未給或不存在為 null)推入 globalThis.fakeHtml2docxTemps
//  (供 script 檢查傳予 w-html2docx 之設定與中介 html), 再依下列環境變數產出 docx(script 有設 globalThis.fakeHtml2docxMake 者, 於 REJECT 之後改以其回傳值為 docx 之內容, 引數為所收 html 之文字與模板之內容〔Buffer, 沒有為 null〕):
//    FAKE_HTML2DOCX_REJECT: 非空時以該字串 reject(模擬 w-html2docx 之失敗訊息), 不產出 docx
//    FAKE_HTML2DOCX_SIZE: 正整數時以該位元組數產出稀疏檔(ftruncate, 不實寫), 供測大小上限
//      另有 FAKE_HTML2DOCX_ZIP 時為同樣大小而可讀之 docx(只含一個內容全為 0 之圖檔; 尾端須寫入故會實際占用磁碟)
//    FAKE_HTML2DOCX_DOCX: 其餘情形將所指之 docx 複製至輸出位置, 使 md -> docx 不需 Word, 可測目錄之接線、略過與失敗清理
//  opt.fpDocx 對應 FAKE_HTML2DOCX_DOCX(可省略), opt.reject 對應 FAKE_HTML2DOCX_REJECT, opt.size 對應 FAKE_HTML2DOCX_SIZE, opt.isZip 為 true 對應 FAKE_HTML2DOCX_ZIP
//  opt.fakeToc 為 true 時, './addDocxToc.mjs' 亦換成假函數(更新目錄不使用 Word): 將所收設定之複本推入 globalThis.fakeTocOpts, 所收docx位置推入 globalThis.fakeTocFps, 回傳 { skip: 'fake', ms: 0 };
//    FAKE_TOC_REJECT 非空時改以該字串 reject. 未給 fakeToc 者不替換, 行為不變
//  opt.fpWordDocx 有給時, addDocxToc 所用之 'wsemi/src/execProcess.mjs' 亦換成假函數(不起 powershell.exe, 即不啟動 Word): 將該檔之內容寫到所收設定(第 3 引數)之 env.W_MD2DOCX_DST 所指位置, 當作 Word 更新後另存之 docx,
//    次數記於 globalThis.fakeWordCalls, env.W_MD2DOCX_SRC 所指之 docx(交給 Word 者)以 base64 推入 globalThis.fakeWordSrcs. 供測核對通過後覆寫原檔之步驟
//  opt.timeout 為子程序之時限毫秒(預設 170000), 逾時即結束該子程序並拋錯
//why: ESM 之 import 無法於同一程序內替換, 且以子程序執行使 cwd 與環境變數不影響 mocha 程序
//  script 以 '@@RESULT@@' + JSON 輸出結果; 回傳解析後之物件
function runWithFakeHtml2docx(script, opt = {}) {
    let fakeCode = [
        `import fs from 'node:fs'`,
        asZip.toString(),
        `export default async function(fpIn, fpOut, opt) {`,
        `    (globalThis.fakeHtml2docxOpts ||= []).push(structuredClone(opt))`,
        `    ;(globalThis.fakeHtml2docxHtml ||= []).push(fs.readFileSync(fpIn, 'utf8'))`,
        `    ;(globalThis.fakeHtml2docxIn ||= []).push(fpIn)`,
        `    ;(globalThis.fakeHtml2docxOut ||= []).push(fpOut)`,
        `    ;(globalThis.fakeHtml2docxImgs ||= []).push([...fs.readFileSync(fpIn, 'utf8').matchAll(/\\ssrc="([A-Za-z]:[^"]*)"/g)].map((m) => ({ src: m[1], b64: fs.existsSync(m[1]) ? fs.readFileSync(m[1]).toString('base64') : null })))`,
        `    ;(globalThis.fakeHtml2docxTempSize ||= []).push(opt && typeof opt.fpInTemp === 'string' && fs.existsSync(opt.fpInTemp) ? fs.statSync(opt.fpInTemp).size : -1)`,
        `    let temp = opt && typeof opt.fpInTemp === 'string' && fs.existsSync(opt.fpInTemp) ? fs.readFileSync(opt.fpInTemp) : null`,
        `    ;(globalThis.fakeHtml2docxTemps ||= []).push(temp && temp.toString('base64'))`,
        `    if (process.env.FAKE_HTML2DOCX_REJECT) { return Promise.reject(process.env.FAKE_HTML2DOCX_REJECT) }`,
        `    if (globalThis.fakeHtml2docxMake) { fs.writeFileSync(fpOut, globalThis.fakeHtml2docxMake(fs.readFileSync(fpIn, 'utf8'), temp)); return 'ok' }`,
        `    if (process.env.FAKE_HTML2DOCX_SIZE) { let h = fs.openSync(fpOut, 'w'); fs.ftruncateSync(h, Number(process.env.FAKE_HTML2DOCX_SIZE)); if (process.env.FAKE_HTML2DOCX_ZIP) { asZip(h, Number(process.env.FAKE_HTML2DOCX_SIZE)) } fs.closeSync(h); return 'ok' }`,
        `    fs.copyFileSync(process.env.FAKE_HTML2DOCX_DOCX, fpOut)`,
        `    return 'ok'`,
        `}`,
    ].join('\n')
    let fakeUrl = `data:text/javascript,${encodeURIComponent(fakeCode)}`
    let fakes = { 'w-html2docx/src/WHtml2docx.mjs': fakeUrl }
    if (opt.fakeToc === true) {
        let tocCode = [
            `export default async function(fpDocx, opt) {`,
            `    (globalThis.fakeTocOpts ||= []).push(structuredClone(opt))`,
            `    ;(globalThis.fakeTocFps ||= []).push(fpDocx)`,
            `    if (process.env.FAKE_TOC_REJECT) { return Promise.reject(process.env.FAKE_TOC_REJECT) }`,
            `    return { skip: 'fake', ms: 0 }`,
            `}`,
        ].join('\n')
        fakes['./addDocxToc.mjs'] = `data:text/javascript,${encodeURIComponent(tocCode)}`
    }
    if (opt.fpWordDocx) {
        let wordCode = [
            `import fs from 'node:fs'`,
            `export default async function(prog, args, opt) {`,
            `    globalThis.fakeWordCalls = (globalThis.fakeWordCalls || 0) + 1`,
            `    ;(globalThis.fakeWordSrcs ||= []).push(fs.readFileSync(opt.env.W_MD2DOCX_SRC).toString('base64'))`,
            `    ;(globalThis.fakeWordTimeouts ||= []).push(opt.timeout ?? null)`,
            `    fs.writeFileSync(opt.env.W_MD2DOCX_DST, fs.readFileSync(process.env.FAKE_WORD_DOCX))`,
            `    return 'toc=1 tof=1 pages=4\\r\\nok\\r\\n'`,
            `}`,
        ].join('\n')
        fakes['wsemi/src/execProcess.mjs'] = `data:text/javascript,${encodeURIComponent(wordCode)}`
    }
    let hooksCode = `let fakes = ${JSON.stringify(fakes)}; export async function resolve(s, c, n) { if (Object.hasOwn(fakes, s)) { return { url: fakes[s], shortCircuit: true } } return n(s, c) }`
    let registerCode = `import { register } from 'node:module'; register(${JSON.stringify(`data:text/javascript,${encodeURIComponent(hooksCode)}`)})`
    let env = { ...process.env, ...(opt.env || {}) }
    if (opt.fpDocx) {
        env.FAKE_HTML2DOCX_DOCX = path.resolve(opt.fpDocx)
    }
    if (opt.fpWordDocx) {
        env.FAKE_WORD_DOCX = path.resolve(opt.fpWordDocx)
    }
    if (opt.reject) {
        env.FAKE_HTML2DOCX_REJECT = opt.reject
    }
    if (opt.size) {
        env.FAKE_HTML2DOCX_SIZE = String(opt.size)
        env.FAKE_HTML2DOCX_ZIP = opt.isZip === true ? '1' : ''
    }
    //本工具之 register() 於新版 Node 發 DEP0205 警告, 時點可落在 script 攔截 console 之後而混入被測之日誌, 故只關閉該一代碼
    let out = execFileSync(process.execPath, ['--disable-warning=DEP0205', '--import', `data:text/javascript,${encodeURIComponent(registerCode)}`, '--input-type=module', '-e', script], {
        cwd: path.resolve(opt.cwd || '.'),
        env,
        encoding: 'utf8',
        windowsHide: true,
        timeout: opt.timeout || 170000,
        maxBuffer: 64 * 1024 * 1024,
    })
    let i = out.lastIndexOf('@@RESULT@@')
    if (i < 0) {
        throw new Error(`no result from the child process: ${out}`)
    }
    return JSON.parse(out.slice(i + '@@RESULT@@'.length))
}


export default runWithFakeHtml2docx
