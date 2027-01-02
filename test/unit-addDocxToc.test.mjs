import fs from 'fs'
import path from 'path'
import { pathToFileURL } from 'url'
import assert from 'assert'
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate'
import addDocxToc, { psScript, execPs, fromClixml } from '../src/addDocxToc.mjs'
import * as AT from '../src/addDocxToc.mjs' //新增之具名匯出(readTimeoutMs)以命名空間取得, 使改前之src仍可載入而只紅新案
import { prepDocxToc } from '../src/docxToc.mjs'
import { lockFields } from 'w-html2docx/src/docxFields.mjs'
import runWithFakeHtml2docx from './tools/fakeHtml2docx.mjs'
import { parts, buildDocx, getSectFinal, simulateWordToc, field } from './tools/docxFixture.mjs'
import { sha, nTmpToc, bodyWord, snapPs1 } from './tools/tocFixture.mjs'


let { run, para, body, cover } = parts


//調用 Word 之〈Word更新〉案在 unit-cvMdToDocx.test.mjs〈addDocxToc Word更新〉(規則帳本 R-TEST-1: Word 不可由 mocha --parallel 之不同檔同時調用), 本檔不啟動 Word
describe('addDocxToc', function() {

    //check, Word 只存在於 Windows
    if (process.platform !== 'win32') {
        it('非Windows時reject', async function() {
            await assert.rejects(addDocxToc('./x.docx'), (e) => e === 'addDocxToc requires Microsoft Word on Windows')
        })
        return
    }

    let fdTmp = path.resolve('./test/_tmp/unit-addDocxToc')

    before(function() {
        fs.mkdirSync(fdTmp, { recursive: true })
    })

    after(function() {
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    //note: 共用的探測腳本, 讀入帶入之環境變數並以 UTF-8 輸出
    let psProbe = [
        '[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)',
        '[Console]::Out.WriteLine(\'[\' + $env:W_MD2DOCX_SRC + \'][\' + $env:W_MD2DOCX_DST + \']\')',
    ].join('\n')

    it('psScript: 僅含ASCII, 路徑不在腳本內(由環境變數帶入), 編碼後之命令列遠低於32767字元上限', function() {
        assert.strict.equal([...psScript].every((c) => c.charCodeAt(0) < 0x80), true)
        assert.strict.equal(psScript.includes('$env:W_MD2DOCX_SRC'), true)
        assert.strict.equal(psScript.includes('$env:W_MD2DOCX_DST'), true)
        assert.strict.equal(/[A-Za-z]:\\/.test(psScript), false) //不含磁碟機路徑
        let enc = Buffer.from(psScript, 'utf16le').toString('base64')
        assert.strict.equal(enc.length < 16383, true, `encoded script ${enc.length} chars`) //CreateProcess 命令列上限 32767 字元, 留一半餘裕
    })

    it('套件不含獨立腳本檔: src無.vbs與.ps1, 原始碼不呼叫cscript與wscript, package.json不提.vbs', function() {
        let names = fs.readdirSync('./src')
        assert.strict.deepEqual(names.filter((v) => /\.(vbs|ps1)$/i.test(v)), [])
        for (let name of names.filter((v) => v.endsWith('.mjs'))) {
            //去除註解後檢查(註解可說明緣由而提及 .vbs)
            let code = fs.readFileSync(path.resolve('./src', name), 'utf8').replace(/\/\*[\s\S]*?\*\//g, '').replace(/^\s*\/\/.*$/gm, '')
            assert.strict.equal(/\b(cscript|wscript)\b|\.vbs\b/i.test(code), false, name)
        }
        assert.strict.equal(/\.vbs\b/i.test(fs.readFileSync('./package.json', 'utf8')), false)
    })

    it('fromClixml: 還原CLIXML(丟棄進度、錯誤取文字、換行與跳脫還原), 非CLIXML原樣', function() {
        assert.strict.equal(fromClixml('plain\r\ntext'), 'plain\r\ntext')
        assert.strict.equal(fromClixml(''), '')
        let prog = '<Objs Version="1.1.0.1" xmlns="http://schemas.microsoft.com/powershell/2004/04"><Obj S="progress" RefId="0"><TN RefId="0"><T>X</T></TN><MS><I64 N="SourceId">1</I64></MS></Obj></Objs>'
        assert.strict.equal(fromClixml(`#< CLIXML\r\nerror: a\r\n${prog}`), 'error: a\r\n')
        let err = '<Objs Version="1.1.0.1" xmlns="http://schemas.microsoft.com/powershell/2004/04"><S S="Error">x &lt;y&gt; &amp; 中文_x000D__x000A_</S><S S="Error">z_x000D__x000A_</S></Objs>'
        assert.strict.equal(fromClixml(`code[1]:\n#< CLIXML\r\n${err}`), 'code[1]:\nx <y> & 中文\r\nz\r\n')
    })

    //MD-D3(MD22): timeoutMs 以 rd.int(use 'timer', min 1)讀取: 1至2147483647之整數(數字字串亦可)照用, 非預期之輸入採預設1800000; opt.debug為true時警告指出鍵與應給之形式(不含值)
    it('readTimeoutMs: 1至2147483647之整數(數字字串亦可)照用, 非預期之輸入採預設1800000; debug時警告不含值', function() {
        let kp = [[1, 1], ['5', 5], [' 7 ', 7], [2147483647, 2147483647], [undefined, 1800000], [null, 1800000], [0, 1800000], [-1, 1800000], [1.5, 1800000], [2147483648, 1800000], ['0x10', 1800000], [Infinity, 1800000], ['x', 1800000]]
        for (let [v, e] of kp) {
            assert.strict.equal(AT.readTimeoutMs({ timeoutMs: v }), e, JSON.stringify(v))
        }
        assert.strict.equal(AT.readTimeoutMs('x'), 1800000) //opt非物件採預設
        let logs = []
        assert.strict.equal(AT.readTimeoutMs({ timeoutMs: -987654, debug: true, funLog: (m) => logs.push(m) }), 1800000)
        assert.strict.deepEqual(logs, ['[w-md2docx addDocxToc] invalid opt.timeoutMs: must be an integer of milliseconds from 1 to 2147483647, using default 1800000'])
    })

    it('execPs: 程式自SystemRoot所指之系統資料夾啟動; 沒有該變數者自C:\\Windows啟動', async function() {
        this.timeout(120000)
        let ori = process.env.SystemRoot
        let run = () => execPs(psProbe, { W_MD2DOCX_SRC: 'a', W_MD2DOCX_DST: 'b', SystemRoot: ori }, 60000).then((r) => r.trim(), (e) => `reject ${e}`)
        try {
            process.env.SystemRoot = path.resolve(fdTmp, 'no-such-root')
            assert.match(await run(), /^reject spawn\[ENOENT\]:/) //不改用他處之同名程式
            if (ori.toLowerCase() === 'c:\\windows') {
                delete process.env.SystemRoot
                assert.strict.equal(await run(), '[a][b]')
            }
        }
        finally {
            process.env.SystemRoot = ori
        }
    })

    it('execPs: 路徑經環境變數原樣帶入(含空白、中文、引號與&^%!;,=\'`$), 只給該次子程序而不改動process.env, 無.ps1落地', async function() {
        this.timeout(120000)
        let bq = String.fromCharCode(96)
        let pairs = [
            ['D:\\data\\a b\\plain.docx', 'D:\\data\\a b\\plain-out.docx'],
            ['D:\\開源 資料夾\\報告 測試.docx', 'D:\\開源 資料夾\\輸出 測試.docx'],
            ['D:\\x\\q"uote.docx', `D:\\x\\a&b^c%PATH%!d;e,f=g'h${bq}i$j.docx`],
        ]
        let s0 = snapPs1()
        process.env.W_MD2DOCX_DST = 'keep-me' //行程既有之同名者不變, 子程序內以該次所給者為準
        delete process.env.W_MD2DOCX_SRC
        let chkEnv = () => assert.strict.deepEqual([process.env.W_MD2DOCX_SRC, process.env.W_MD2DOCX_DST], [undefined, 'keep-me'])
        try {
            for (let [a, b] of pairs) {
                let pm = execPs(psProbe, { W_MD2DOCX_SRC: a, W_MD2DOCX_DST: b }, 60000)
                chkEnv() //執行期間
                let out = await pm
                assert.strict.equal(out.trim(), `[${a}][${b}]`)
                chkEnv()
            }
            //並行者各得其值(行程內另有一份本套件同時更新目錄時, 不處理到對方之檔)
            let outs = await Promise.all(pairs.map(([a, b]) => execPs(psProbe, { W_MD2DOCX_SRC: a, W_MD2DOCX_DST: b }, 60000)))
            assert.strict.deepEqual(outs.map((v) => v.trim()), pairs.map(([a, b]) => `[${a}][${b}]`))
            chkEnv()
        }
        finally {
            delete process.env.W_MD2DOCX_DST
        }
        assert.strict.equal(snapPs1(), s0)
    })

    it('execPs: 離開碼非0為`code[N]:`、未捕捉之例外取其文字(無CLIXML)、逾時為`timeout[Nms]:`且結束子程序', async function() {
        this.timeout(120000)
        let s0 = snapPs1()
        let rej = async (script, env, timeout) => {
            let err = null
            await execPs(script, env, timeout).catch((e) => {
                err = e
            })
            assert.strict.equal(typeof err, 'string')
            return err
        }
        let head = '[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)\n'
        assert.strict.equal((await rej(head + 'exit 3', {}, 60000)).startsWith('code[3]:'), true)
        let eThrow = await rej(head + '$ErrorActionPreference = \'Stop\'\nthrow \'中文例外\'', {}, 60000)
        assert.strict.equal(eThrow.startsWith('code[1]:'), true, eThrow)
        assert.strict.equal(eThrow.includes('中文例外'), true, eThrow)
        assert.strict.equal(/CLIXML|<Objs/.test(eThrow), false, eThrow)
        let t0 = Date.now()
        let eTimeout = await rej('Start-Sleep -Seconds 15', {}, 1500)
        assert.strict.equal(eTimeout.startsWith('timeout[1500ms]:'), true, eTimeout)
        assert.strict.equal(Date.now() - t0 < 15000, true) //不等腳本自行結束
        assert.strict.equal(snapPs1(), s0)
    })

    it('psScript: 缺環境變數為用法錯誤(離開碼2, 訊息指出變數名), 無Word亦同; Word無法啟動時字頭為`error: cannot start Microsoft Word: `(離開碼1, 原因可讀)', async function() {
        this.timeout(120000)
        let rej = async (script, env) => {
            let err = null
            await execPs(script, env, 60000).catch((e) => {
                err = e
            })
            assert.strict.equal(typeof err, 'string')
            return err
        }
        let usage = 'code[2]:\nerror: usage: set the environment variables W_MD2DOCX_SRC and W_MD2DOCX_DST (absolute paths of the source and the destination docx)'
        assert.strict.equal((await rej(psScript, {})).trim(), usage)
        assert.strict.equal((await rej(psScript, { W_MD2DOCX_SRC: 'D:\\x\\a.docx' })).trim(), usage)
        //以未註冊之 COM 類別模擬 Word 無法啟動(不需 Word)
        let eStart = await rej(psScript.replace('Word.Application', 'Md2docxNoSuchApp.Application'), { W_MD2DOCX_SRC: 'D:\\x\\a.docx', W_MD2DOCX_DST: 'D:\\x\\b.docx' })
        assert.strict.equal(eStart.startsWith('code[1]:\nerror: cannot start Microsoft Word: '), true, eStart)
        assert.strict.equal(eStart.includes(String.fromCharCode(0xFFFD)), false, eStart)
        assert.strict.equal(/CLIXML|<Objs/.test(eStart), false, eStart)
    })

    it('輸入檢查: fpDocx非有效字串、不存在、非docx', async function() {
        await assert.rejects(addDocxToc(''), (e) => e === 'fpDocx must be a non-empty string')
        await assert.rejects(addDocxToc(null), (e) => e === 'fpDocx must be a non-empty string')
        await assert.rejects(addDocxToc('./test/nope.docx'), (e) => e === 'fpDocx does not exist') //訊息不回顯路徑
        await assert.rejects(addDocxToc('./test/report.md'), (e) => /^Failed to prepare the TOC: /.test(e))
    })

    it('docx超過2 GiB(fs.readFileSync上限): 讀檔前以指出原因之訊息reject, 原檔不變且不啟動Word(不留暫存檔)', async function() {
        let fp = path.resolve(fdTmp, 'big.docx')
        let h = fs.openSync(fp, 'w')
        fs.ftruncateSync(h, 2 ** 31) //稀疏檔, 不實寫
        fs.closeSync(h)
        let n0 = nTmpToc()
        try {
            await assert.rejects(addDocxToc(fp), (e) => {
                assert.strict.equal(e, 'Failed to prepare the TOC: docx is too large to be read into memory in one piece (2147483648 bytes, over the limit of 2147483647 bytes = 2 GiB)')
                return true
            })
            assert.strict.equal(fs.statSync(fp).size, 2 ** 31)
            assert.strict.equal(nTmpToc(), n0)
        }
        finally {
            fs.unlinkSync(fp)
        }
    })

    it('文件無標題時不處理: 僅回傳skip與ms且原檔不變', async function() {
        let fp = path.resolve(fdTmp, 'nohead.docx')
        fs.writeFileSync(fp, buildDocx(cover() + body('沒有標題')))
        let h = sha(fp)
        let r = await addDocxToc(fp)
        assert.strict.deepEqual(Object.keys(r), ['skip', 'ms'])
        assert.strict.equal(r.skip, 'no heading (paragraph with an outline level) is found, the TOC is not added')
        assert.strict.equal(sha(fp), h)
    })

    it('前提不符時reject且原檔不變', async function() {
        let fp = path.resolve(fdTmp, 'twosect.docx')
        fs.writeFileSync(fp, buildDocx(para(run('封面'), `<w:jc w:val="center"/>${getSectFinal()}`) + bodyWord))
        let h = sha(fp)
        await assert.rejects(addDocxToc(fp), (e) => e === 'Failed to prepare the TOC: the document has 2 sections, renumbering pages requires a document of 1 section (set pageNumbers to false to keep the sections)')
        assert.strict.equal(sha(fp), h)
    })

    //fpDocx 須為一般檔案: 連結不讀不寫. 建立檔案之符號連結須另有權限, 故以替身令狀態查詢回報為連結
    it('fpDocx本身為連結時視為不存在, 不讀不寫', async function() {
        let fp = path.resolve(fdTmp, 'link.docx')
        fs.writeFileSync(fp, buildDocx(cover() + body('沒有標題'))) //沒有標題者即使未被擋下亦不使用 Word
        let h = sha(fp)
        assert.strict.equal((await addDocxToc(fp)).skip.startsWith('no heading '), true) //對照: 同一檔不是連結時會處理
        let lstatOri = fs.lstatSync
        let n = 0
        fs.lstatSync = (f, ...a) => {
            let s = lstatOri(f, ...a)
            if (path.resolve(String(f)) === fp) {
                n++
                s.isFile = () => false
                s.isSymbolicLink = () => true
            }
            return s
        }
        try {
            await assert.rejects(addDocxToc(fp), (e) => e === 'fpDocx does not exist')
        }
        finally {
            fs.lstatSync = lstatOri
        }
        assert.strict.equal(n > 0, true) //替身確有生效
        assert.strict.equal(sha(fp), h)
    })

})


//R-OUT-1: 核對通過後覆寫原檔, 先複製為同夾之暫存檔再改名取代(wsemi fsCopyFileSafe)
//  於子程序內以假函數代替 powershell.exe(不啟動 Word), 系統暫存夾改指測試夾
describe('addDocxToc 覆寫原檔(以替身代替Word)', function() {

    //check, 非Windows時addDocxToc一律reject
    if (process.platform !== 'win32') {
        return
    }

    let fdTmp = path.resolve('./test/_tmp/unit-addDocxToc-overwrite')
    let fpOri = path.resolve(fdTmp, 'ori.docx')
    let fpNew = path.resolve(fdTmp, 'new.docx')
    let shaOri = ''
    let shaNew = ''

    before(function() {
        fs.mkdirSync(fdTmp, { recursive: true })
        fs.writeFileSync(fpOri, buildDocx(cover() + bodyWord))
        let prep = prepDocxToc(new Uint8Array(fs.readFileSync(fpOri)), {})
        fs.writeFileSync(fpNew, simulateWordToc(prep.u8, prep.info)) //Word 更新後之 docx, 可通過核對
        shaOri = sha(fpOri)
        shaNew = sha(fpNew)
        assert.strict.notEqual(shaOri, shaNew)
    })

    after(function() {
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    //run: 於子程序內對 <fdTmp>/<name>/a.docx 執行 addDocxToc
    //  複製(fs.copyFileSync 與 fs.promises.copyFile)與改名(fs.renameSync)各記其引數; patch 為程式文字, 可設定 onCopy、onRename 取代實際之動作(ori 為原函數)
    //  Atomics.wait 換成只記毫秒數而不等待
    //  u8 為輸入之 docx, 未給用 fpOri; fpWord 為 Word 更新後之 docx, 未給用 fpNew
    //  opt 為 addDocxToc 之設定, 未給者不帶該引數
    //  回傳 { r, err, copy, rename, waits, srcs(各次交給 Word 之 docx, base64), timeouts(各次交給子程序之時限) } 與執行後之 names(原檔所在資料夾之內容)、tmps(系統暫存夾之內容)
    let run = (name, patch = '', u8 = fs.readFileSync(fpOri), fpWord = fpNew, opt = undefined) => {
        let fd = path.resolve(fdTmp, name)
        let fdSys = path.resolve(fdTmp, `${name}-sys`)
        fs.mkdirSync(fd)
        fs.mkdirSync(fdSys)
        let fp = path.resolve(fd, 'a.docx')
        fs.writeFileSync(fp, u8)
        let script = [
            `let { default: fs } = await import('node:fs')`,
            `let { default: addDocxToc } = await import(process.env.T_MOD)`,
            `let fp = process.env.T_FP`,
            `let copy = [], rename = [], waits = []`,
            `let finish = (o) => fs.writeSync(1, '@@RESULT@@' + JSON.stringify({ ...o, copy, rename, waits, nWord: globalThis.fakeWordCalls, srcs: globalThis.fakeWordSrcs, timeouts: globalThis.fakeWordTimeouts }))`,
            `let ori = { copy: fs.copyFileSync, rename: fs.renameSync }`,
            `let onCopy = (...a) => ori.copy.apply(fs, a)`,
            `let onRename = (...a) => ori.rename.apply(fs, a)`,
            patch,
            `fs.copyFileSync = (...a) => { copy.push(a.slice(0, 2)); return onCopy(...a) }`,
            `fs.promises.copyFile = async (...a) => { copy.push(a.slice(0, 2)); return onCopy(...a) }`,
            `fs.renameSync = (...a) => { rename.push(a.slice(0, 2)); return onRename(...a) }`,
            `Atomics.wait = (a, i, v, ms) => { waits.push(ms); return 'timed-out' }`,
            `let r = null, err = null`,
            `await addDocxToc(fp${opt === undefined ? '' : `, ${JSON.stringify(opt)}`}).then((v) => { r = v }, (e) => { err = e })`,
            `finish({ r, err })`,
        ].join('\n')
        let o = runWithFakeHtml2docx(script, {
            fpWordDocx: fpWord,
            env: { T_MOD: pathToFileURL(path.resolve('./src/addDocxToc.mjs')).href, T_FP: fp, TEMP: fdSys, TMP: fdSys },
        })
        assert.strict.equal(o.nWord, 1) //確已走到 Word 更新之後
        return { ...o, fd, fp, fdSys, names: fs.readdirSync(fd).sort(), tmps: fs.readdirSync(fdSys) }
    }

    //half: 複製只寫出一半內容
    let half = `let half = (a, b) => { let u = fs.readFileSync(a); fs.writeFileSync(b, u.subarray(0, u.length >> 1)); return u.length >> 1 }`

    it('成功: 複製為同夾之暫存檔再改名取代原檔, 內容為更新後者, 不留暫存檔', function() {
        let o = run('ok')
        assert.strict.equal(o.err, null)
        assert.strict.deepEqual([o.r.skip, o.r.lists, o.r.toc, o.r.tab, o.r.pages], ['', ['toc', 'tab'], 3, 2, 4])
        assert.strict.equal(sha(o.fp), shaNew)
        assert.strict.deepEqual([o.names, o.tmps, o.waits], [['a.docx'], [], []])
        assert.strict.equal(o.copy.length, 1)
        let [src, dst] = o.copy[0]
        assert.strict.deepEqual([path.dirname(src), path.basename(src).startsWith('wmd2docx_toc_out_')], [o.fdSys, true])
        assert.strict.deepEqual([path.dirname(dst), dst === o.fp], [o.fd, false]) //不直接寫入原檔
        assert.strict.deepEqual(o.rename, [[dst, o.fp]])
    })

    //規則帳本 R-FIELD-1: 不可更新之欄位(會帶出暫存檔或主機之資料者; 讀檔、連線、詢問者另於代碼前加記號)於交給 Word 時為鎖定, 寫回原檔者已解除
    it('不可更新之欄位: 交給Word之內容為鎖定, 寫回原檔者已解除而文字不變; 沒有此類欄位者交給Word之內容不另改動', function() {
        let part = 'word/footer9.xml'
        let ftr = (s) => `<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p>${s}</w:p></w:ftr>`
        let read = (u8) => strFromU8(unzipSync(u8)[part])
        for (let [i, [code, nLock, nMark]] of [['FILENAME \\p', 1, 0], ['INCLUDETEXT "a"', 1, 1], ['PAGE', 0, 0]].entries()) {
            let xml = ftr(field(code, 'x.docx'))
            let u8 = zipSync({ ...unzipSync(new Uint8Array(fs.readFileSync(fpOri))), [part]: strToU8(xml) })
            let prep = prepDocxToc(u8, {})
            let fpWord = path.resolve(fdTmp, `names${i}-word.docx`)
            fs.writeFileSync(fpWord, Buffer.from(simulateWordToc(lockFields(prep.u8).u8, prep.info)))
            if (nMark > 0) { //記號每次不同, 仿 Word 存檔者取沒有記號而有鎖定之內容
                let z = unzipSync(new Uint8Array(fs.readFileSync(fpWord)))
                fs.writeFileSync(fpWord, zipSync({ ...z, [part]: strToU8(xml.replace('w:fldCharType="begin"', 'w:fldLock="true" w:fldCharType="begin"')) }))
            }
            let o = run(`names${i}`, '', u8, fpWord)
            assert.strict.deepEqual([o.err, o.srcs.length], [null, 1], code)
            let src = new Uint8Array(Buffer.from(o.srcs[0], 'base64'))
            assert.strict.equal((read(src).match(/ w:fldLock="true"/g) || []).length, nLock, code)
            assert.strict.equal((read(src).match(/W[0-9A-Za-z]{12} /g) || []).length, nMark, code)
            assert.strict.equal(read(src).replace(' w:fldLock="true"', '').replace(/W[0-9A-Za-z]{12} /g, ''), xml, code)
            assert.strict.equal(read(new Uint8Array(fs.readFileSync(o.fp))), xml, code)
            assert.strict.equal(sha(o.fp) === sha(fpWord), nLock === 0, code) //沒有此類欄位者, 原檔即 Word 所存之內容
        }
    })

    //規則帳本 R-AUTHOR-1: Word存檔時寫入之執行者名稱不留在產物
    it('作者: 原檔自帶者保留, 沒有者為空字串; 最後修改者為空字串; 追蹤修訂中本次所記者之作者為空字串, 既有之修訂與其餘部件不變', function() {
        let core = (creator, last) => `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>題</dc:title><dc:creator>${creator}</dc:creator><cp:lastModifiedBy>${last}</cp:lastModifiedBy></cp:coreProperties>`
        let ins = (author, date) => `<w:ins w:id="1" w:author="${author}" w:date="${date}"><w:r><w:t>x</w:t></w:r></w:ins>`
        let ftr = (s) => `<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p>${s}</w:p></w:ftr>`
        let part = 'word/footer9.xml'
        let old = ins('HOST', '2020-01-01T00:00:00Z')
        let now = '2099-01-01T00:00:00Z'
        for (let [i, [creator, isTracked]] of [['某單位', false], ['', false], ['某單位', true]].entries()) {
            let z = unzipSync(new Uint8Array(fs.readFileSync(fpOri)))
            let sett = strFromU8(z['word/settings.xml']).replace(/<w:trackRevisions[^>]*>/g, '')
            let u8 = zipSync({ ...z, 'docProps/core.xml': strToU8(core(creator, '前一人')), [part]: strToU8(ftr(old)), 'word/settings.xml': strToU8(isTracked ? sett.replace(/(<w:settings\b[^>]*>)/, '$1<w:trackRevisions/>') : sett) })
            let prep = prepDocxToc(u8, {})
            let w = unzipSync(simulateWordToc(prep.u8, prep.info))
            let word = { ...w, 'docProps/core.xml': strToU8(core(creator || 'HOST', 'HOST')), [part]: strToU8(ftr(old + ins('HOST', now))) }
            let fpWord = path.resolve(fdTmp, `author${i}-word.docx`)
            fs.writeFileSync(fpWord, zipSync(word))
            let o = run(`author${i}`, '', u8, fpWord)
            assert.strict.equal(o.err, null)
            let r = unzipSync(new Uint8Array(fs.readFileSync(o.fp)))
            assert.strict.equal(strFromU8(r['docProps/core.xml']), core(creator, ''), creator)
            assert.strict.equal(strFromU8(r[part]), ftr(old + ins(isTracked ? '' : 'HOST', now)), `${isTracked}`)
            assert.strict.deepEqual(Object.keys(r), Object.keys(word))
            for (let k of Object.keys(word).filter((v) => v !== 'docProps/core.xml' && v !== part)) {
                assert.ok(Buffer.from(r[k]).equals(Buffer.from(word[k])), k)
            }
        }
    })

    it('timeoutMs為交給Word之時限, 未給為1800000', function() {
        assert.strict.deepEqual(run('timeout-given', '', undefined, undefined, { timeoutMs: 123456 }).timeouts, [123456])
        assert.strict.deepEqual(run('timeout-default').timeouts, [1800000])
    })

    it('Word回報成功而產出為空檔: reject, 原檔不變, 不留暫存檔', function() {
        let fpEmpty = path.resolve(fdTmp, 'empty.docx')
        fs.writeFileSync(fpEmpty, '')
        let o = run('empty', '', undefined, fpEmpty)
        assert.strict.equal(o.err, 'Word reported success but the updated docx was not generated')
        assert.strict.equal(sha(o.fp), shaOri)
        assert.strict.deepEqual([o.names, o.tmps, o.copy, o.rename], [['a.docx'], [], [], []])
    })

    it('寫到一半而行程中止: 原檔不變', function() {
        let o = run('killed', `${half}; onCopy = (a, b) => { finish({ nHalf: half(a, b) }); process.exit(0) }`)
        assert.strict.equal(sha(o.fp), shaOri)
        //前提: 確有寫出一半之內容, 留於同夾之暫存檔
        let rest = o.names.filter((v) => v !== 'a.docx')
        assert.strict.equal(rest.length, 1)
        assert.strict.equal(rest[0].startsWith('a.docx.') && rest[0].endsWith('.tmp'), true, rest[0])
        assert.strict.deepEqual([o.nHalf > 0, fs.statSync(path.resolve(o.fd, rest[0])).size], [true, o.nHalf])
    })

    it('寫到一半而失敗: 訊息只含錯誤碼而不含路徑, 原檔不變, 不留暫存檔, 不重試', function() {
        let o = run('nospace', `${half}; onCopy = (a, b) => { half(a, b); throw Object.assign(new Error('ENOSPC: no space left on device, copyfile ' + a + ' -> ' + b), { code: 'ENOSPC', path: a, dest: b }) }`)
        assert.strict.deepEqual([o.r, o.err], [null, 'can not write docx: operation failed (code ENOSPC)'])
        assert.strict.equal(sha(o.fp), shaOri)
        assert.strict.deepEqual([o.names, o.tmps, o.waits], [['a.docx'], [], []])
    })

    it('原檔暫時無法取代: 同步等待後重試至多9次(合計2250毫秒); 仍失敗則reject, 原檔不變, 不留暫存檔', function() {
        let busy = (n) => `onRename = (a, b) => { if (rename.length <= ${n}) { throw Object.assign(new Error('EBUSY: resource busy or locked, rename ' + a + ' -> ' + b), { code: 'EBUSY' }) } return ori.rename.call(fs, a, b) }`
        let waits = [50, 100, 150, 200, 250, 300, 350, 400, 450]
        let o1 = run('busy9', busy(9))
        assert.strict.deepEqual([o1.err, sha(o1.fp), o1.names, o1.waits], [null, shaNew, ['a.docx'], waits])
        let o2 = run('busy10', busy(10))
        assert.strict.deepEqual([o2.r, o2.err], [null, 'can not write docx: operation failed (code EBUSY)'])
        assert.strict.equal(sha(o2.fp), shaOri)
        assert.strict.deepEqual([o2.names, o2.tmps, o2.waits], [['a.docx'], [], waits])
    })

    it('處理期間原檔被換成連結: 不經連結寫入, 亦不取代連結', function() {
        //目錄連結不需另有權限即可建立; 於複製當下換掉原檔
        let fdReal = path.resolve(fdTmp, 'link-real')
        fs.mkdirSync(fdReal)
        fs.writeFileSync(path.resolve(fdReal, 'keep.txt'), 'keep')
        let o = run('link', `onCopy = (a, b) => { ori.rename.call(fs, fp, fp + '.moved'); fs.symlinkSync(${JSON.stringify(fdReal)}, fp, 'junction'); return ori.copy.call(fs, a, b) }`)
        try {
            assert.strict.deepEqual([o.r, o.err], [null, 'can not write docx: invalid fpTar: must be a file or not exist'])
            assert.strict.equal(fs.lstatSync(o.fp).isSymbolicLink(), true)
            assert.strict.deepEqual(fs.readdirSync(fdReal), ['keep.txt'])
            assert.strict.equal(sha(`${o.fp}.moved`), shaOri)
            assert.strict.deepEqual([o.names, o.tmps], [['a.docx', 'a.docx.moved'], []])
        }
        finally {
            fs.unlinkSync(o.fp) //先拆連結
        }
        assert.strict.equal(fs.readFileSync(path.resolve(fdReal, 'keep.txt'), 'utf8'), 'keep')
    })

})
