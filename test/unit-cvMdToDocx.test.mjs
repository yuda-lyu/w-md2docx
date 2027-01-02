import fs from 'fs'
import http from 'http'
import os from 'os'
import path from 'path'
import zlib from 'zlib'
import { pathToFileURL } from 'url'
import { execFileSync } from 'child_process'
import assert from 'assert'
import WMd2html from 'w-md2html/src/WMd2html.mjs'
import WHtml2docx from 'w-html2docx/src/WHtml2docx.mjs'
import cvMdToDocx from '../src/cvMdToDocx.mjs'
import cvMdTo from '../src/cvMdTo.mjs'
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate'
import addDocxToc, { psScript, execPs } from '../src/addDocxToc.mjs'
import { prepDocxToc } from '../src/docxToc.mjs'
import { runExclusive } from '../src/utils.mjs'
import hasWord from './tools/hasWord.mjs'
import { BIN_ENSURE_TIMEOUT_MS, ensureHtmlToDocxBin } from './tools/binEnsure.mjs'
import { wordPids, waitWordGone } from './tools/wordProcs.mjs'
import startWordWatch from './tools/wordWatch.mjs'
import runWithFakeHtml2docx from './tools/fakeHtml2docx.mjs'
import { parts, buildDocx, readPart, field, listFields, listParas } from './tools/docxFixture.mjs'
import { genTallPng, getImgHeights, getFigurePages } from './tools/imgFixture.mjs'
import { mkFixture, scanDocx, imgSrcs, nTmpHtmlOfThisProcess } from './tools/docxImg.mjs'
import { sha, nTmpToc, bodyWord, snapPs1 } from './tools/tocFixture.mjs'
import { deriveHfTemplate } from './tools/hfFixture.mjs'
import { findPdftotext, exportPdf, pdfPages, pageNumberOf, pdfRedOps } from './tools/wordPdf.mjs'


//fdTmpRoot: 本測試檔專用暫存夾, 各describe於其下自建子夾並於after刪除
let fdTmpRoot = path.resolve('./test/_tmp/unit-cvMdToDocx')


//readZipEntries: 讀取zip(docx)內各檔案, 回傳{name:Buffer}
//why: 以central directory解析, 不引入額外套件; docx為標準deflate/stored, 無zip64
function readZipEntries(buf) {
    let iE = buf.lastIndexOf(Buffer.from([0x50, 0x4b, 0x05, 0x06]))
    assert.strict.ok(iE >= 0, 'zip end of central directory not found')
    let nEntries = buf.readUInt16LE(iE + 10)
    let p = buf.readUInt32LE(iE + 16)
    let kp = {}
    for (let i = 0; i < nEntries; i++) {
        assert.strict.equal(buf.readUInt32LE(p), 0x02014b50, 'central directory header signature')
        let method = buf.readUInt16LE(p + 10)
        let compSize = buf.readUInt32LE(p + 20)
        let nameLen = buf.readUInt16LE(p + 28)
        let extraLen = buf.readUInt16LE(p + 30)
        let commentLen = buf.readUInt16LE(p + 32)
        let offLocal = buf.readUInt32LE(p + 42)
        let name = buf.toString('utf8', p + 46, p + 46 + nameLen)
        let lNameLen = buf.readUInt16LE(offLocal + 26)
        let lExtraLen = buf.readUInt16LE(offLocal + 28)
        let start = offLocal + 30 + lNameLen + lExtraLen
        let data = buf.subarray(start, start + compSize)
        kp[name] = (method === 8) ? zlib.inflateRawSync(data) : Buffer.from(data)
        p += 46 + nameLen + extraLen + commentLen
    }
    return kp
}


describe('cvMdToDocx 輸入檢查(不需Word)', function() {

    let fpOut = path.resolve(fdTmpRoot, 'input', 'x.docx') //輸入檢查皆於寫檔前拒絕, 不會產生檔案

    it('fpInMd非有效字串', async function() {
        await assert.rejects(cvMdToDocx('', fpOut), (e) => e === 'fpInMd must be a non-empty string')
        await assert.rejects(cvMdToDocx(null, fpOut), (e) => e === 'fpInMd must be a non-empty string')
    })

    it('fpInMd不存在(訊息不回顯路徑)', async function() {
        await assert.rejects(cvMdToDocx('./test/nope.md', fpOut), (e) => e === 'fpInMd does not exist')
    })

    it('fpOutDocx非有效字串', async function() {
        await assert.rejects(cvMdToDocx('./test/report.md', ''), (e) => e === 'fpOutDocx must be a non-empty string')
    })

    it('fpInTemp不存在(訊息不回顯路徑)', async function() {
        await assert.rejects(cvMdToDocx('./test/report.md', fpOut, { fpInTemp: './test/nope.docx' }), (e) => e === 'fpInTemp does not exist')
    })

    //以下各案之md引用不存在之圖: 通過opt檢查者於md轉html階段reject(不啟動Word), 據以區分「opt被拒」與「opt通過」
    let fdIn = path.resolve(fdTmpRoot, 'input-opt', 'in')
    let fpMdMiss = path.resolve(fdIn, 'a.md')
    let fpOutMiss = path.resolve(fdTmpRoot, 'input-opt', 'a.docx')
    let isReach = (e) => typeof e === 'string' && e.startsWith('Failed to convert md to html: ') && !e.includes('imgFdLimit')

    before(function() {
        fs.mkdirSync(fdIn, { recursive: true })
        fs.writeFileSync(fpMdMiss, '![x](../zz-nope-out.png)\n')
    })

    after(function() {
        fs.rmSync(path.resolve(fdTmpRoot, 'input-opt'), { recursive: true, force: true })
    })

    //md1080①: opt.imgFdLimit限定資源來源(true為md所在資料夾, 字串為該夾), 於讀圖與轉Word前reject; 未給、null、false不限定; optMd2html.imgFdLimit不得放寬
    it('opt.imgFdLimit: 引用夾外資源即於md轉html階段reject(不啟動Word); 給了而非true、false或有效之路徑字串即reject', async function() {
        let msg = 'Failed to convert md to html: 1 resource reference(s) are not allowed by opt.imgFdLimit'
        for (let v of [true, fdIn]) {
            await assert.rejects(cvMdToDocx(fpMdMiss, fpOutMiss, { imgFdLimit: v }), (e) => e === msg, String(v))
        }
        await assert.rejects(cvMdToDocx(fpMdMiss, fpOutMiss, { imgFdLimit: true, optMd2html: { imgFdLimit: fdTmpRoot } }), (e) => e === msg)
        //未給或null時opt不覆寫optMd2html之imgFdLimit(程式庫呼叫端自行給之限定照用; 預設值取false而非undefined)
        for (let v of [undefined, null]) {
            await assert.rejects(cvMdToDocx(fpMdMiss, fpOutMiss, { imgFdLimit: v, optMd2html: { imgFdLimit: fdIn } }), (e) => e === msg, String(v))
        }
        for (let v of [undefined, null, false, fdTmpRoot]) {
            await assert.rejects(cvMdToDocx(fpMdMiss, fpOutMiss, { imgFdLimit: v }), isReach, String(v))
        }
        for (let v of [5, '', '   ', {}, ['a'], `a${String.fromCharCode(0)}b`]) {
            await assert.rejects(cvMdToDocx(fpMdMiss, fpOutMiss, { imgFdLimit: v }), (e) => e === 'invalid opt.imgFdLimit: must be true, false or a non-blank path string without NUL', JSON.stringify(v))
        }
        assert.strict.equal(fs.existsSync(fpOutMiss), false)
    })

    //dspec V4、K3: opt須為一般物件; fpOutHtml為寫入目標, 給了而無效即拒(固定訊息)
    it('opt非一般物件、fpOutHtml給了而無效即reject; undefined、null、{}與空字串之fpOutHtml照常', async function() {
        for (let v of ['x', 5, [], Object.create({ fpOutHtml: path.resolve(fdTmpRoot, 'input-opt', 'proto.html') })]) {
            await assert.rejects(cvMdToDocx(fpMdMiss, fpOutMiss, v), (e) => e === 'invalid opt: must be a readable object', String(Array.isArray(v) ? 'array' : typeof v))
        }
        for (let v of [5, true, {}, '   ', `a${String.fromCharCode(0)}.html`]) {
            await assert.rejects(cvMdToDocx(fpMdMiss, fpOutMiss, { fpOutHtml: v }), (e) => e === 'invalid opt.fpOutHtml: must be a non-blank path string without NUL (or an empty string for the default)', JSON.stringify(v))
        }
        for (let v of [undefined, null, {}, { fpOutHtml: '' }, { fpOutHtml: null }]) {
            await assert.rejects(cvMdToDocx(fpMdMiss, fpOutMiss, v), isReach, JSON.stringify(v))
        }
    })

    //K3: 有效之fpOutHtml(非空白路徑字串)通過檢查, 轉檔於md轉html階段(缺圖)才reject, 而非被opt檢查拒絕
    it('有效之非空fpOutHtml通過opt檢查(於md轉html階段才reject)', async function() {
        let fpHtml = path.resolve(fdTmpRoot, 'input-opt', 'kept.html')
        await assert.rejects(cvMdToDocx(fpMdMiss, fpOutMiss, { fpOutHtml: fpHtml }), isReach)
        await assert.rejects(cvMdToDocx(fpMdMiss, fpOutMiss, { fpOutHtml: path.relative(process.cwd(), fpHtml) }), isReach)
    })

    //K3、V11: fpInTemp、optMd2html、optHtml2docx無效時採預設; opt.debug為true時警告指出鍵與應給之形式(不含值); 有效值不警告
    it('fpInTemp、optMd2html、optHtml2docx無效時採預設, debug時警告指出鍵與形式(不含值); 有效值不警告', async function() {
        let logs = []
        let funLog = (m) => logs.push(m)
        let mine = () => logs.filter((m) => m.startsWith('[w-md2docx cvMdToDocx]'))
        await assert.rejects(cvMdToDocx(fpMdMiss, fpOutMiss, { optMd2html: {}, optHtml2docx: {}, debug: true, funLog }), isReach)
        assert.strict.deepEqual(mine(), [])
        await assert.rejects(cvMdToDocx(fpMdMiss, fpOutMiss, { fpInTemp: 5, optMd2html: 'ZZECHO', optHtml2docx: 'ZZECHO', debug: true, funLog }), isReach)
        assert.strict.deepEqual(mine(), [
            '[w-md2docx cvMdToDocx] invalid opt.optMd2html: must be a plain object, using the default',
            '[w-md2docx cvMdToDocx] invalid opt.optHtml2docx: must be a plain object, using the default',
            '[w-md2docx cvMdToDocx] invalid opt.fpInTemp: must be a non-empty string, using the default',
        ])
        assert.strict.equal(logs.some((m) => m.includes('ZZECHO')), false)
    })

})


describe('cvMdToDocx 實轉(需Windows+Microsoft Word)', function() {

    //check
    if (!hasWord()) {
        console.log('[unit-cvMdToDocx] Microsoft Word not available on this machine, skip real conversion tests')
        return
    }

    let fdTmp = path.resolve(fdTmpRoot, 'real')
    let fpIn = './test/report.md'
    let fpOut = path.resolve(fdTmp, 'report.docx')
    let fpOutHtml = path.resolve(fdTmp, 'report.html')
    let fpInTemp = './src/templates/temp.docx'
    let rt = null
    let zip = null
    let xml = ''

    //轉檔器之取得集中於此(test/tools/binEnsure.mjs, 規則帳本 R-TEST-2): 帶跨程序鎖只取得一次, 時限對齊下載預算; 其後之轉檔(含他describe與子程序)之隱式取得皆命中快取
    before(async function() {
        this.timeout(BIN_ENSURE_TIMEOUT_MS)
        await ensureHtmlToDocxBin()
    })

    before(async function() {
        this.timeout(180000)
        fs.mkdirSync(fdTmp, { recursive: true })
        rt = await cvMdToDocx(fpIn, fpOut, {
            fpInTemp,
            fpOutHtml,
            optMd2html: { imgWidthMax: '500px' },
            optHtml2docx: { imgRatioWidthMax: 0.5 },
        })
        zip = readZipEntries(fs.readFileSync(fpOut))
        xml = zip['word/document.xml'].toString('utf8')
    })

    after(function() {
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    it('回傳物件: fpOutDocx/sizeDocx/sizeHtml/ms/fpOutHtml與實體檔一致', function() {
        assert.strict.equal(rt.fpOutDocx, fpOut)
        assert.strict.equal(rt.sizeDocx, fs.statSync(fpOut).size)
        assert.strict.equal(rt.sizeDocx > 0, true)
        assert.strict.equal(rt.fpOutHtml, fpOutHtml)
        assert.strict.equal(rt.sizeHtml, fs.statSync(fpOutHtml).size)
        assert.strict.equal(typeof rt.ms, 'number')
    })

    it('docx為zip且含主文件', function() {
        assert.strict.equal(fs.readFileSync(fpOut).subarray(0, 2).toString('latin1'), 'PK')
        assert.strict.equal(typeof zip['word/document.xml'], 'object')
        assert.strict.equal(typeof zip['[Content_Types].xml'], 'object')
    })

    it('主文件含來源md之標題與清單文字', function() {
        assert.strict.equal(xml.includes('計畫報告'), true) //h1
        assert.strict.equal(xml.includes('資料流程自動化'), true) //li
    })

    it('內文圖片已嵌入(word/media)', function() {
        let medias = Object.keys(zip).filter((v) => v.startsWith('word/media/'))
        assert.strict.equal(medias.length > 0, true)
    })

    it('模板settings之doNotAutoCompressPictures保留', function() {
        let settings = zip['word/settings.xml'].toString('utf8')
        assert.strict.equal(settings.includes('<w:doNotAutoCompressPictures'), true)
    })

    it('未指定fpOutHtml時不留中介檔, 回傳無fpOutHtml', async function() {
        this.timeout(180000)
        let fpOut2 = path.resolve(fdTmp, 'report2.docx')
        let r = await cvMdToDocx(fpIn, fpOut2, { fpInTemp })
        assert.strict.equal(r.fpOutHtml, undefined)
        assert.strict.equal(fs.existsSync(fpOut2), true)
        assert.strict.equal(fs.existsSync(fpOut2.replace(/\.docx$/, '.html')), false)
    })

    it('並發兩份轉檔皆成功(內部佇列序列化)', async function() {
        this.timeout(300000)
        let [ra, rb] = await Promise.all([
            cvMdToDocx(fpIn, path.resolve(fdTmp, 'a.docx'), { fpInTemp }),
            cvMdToDocx(fpIn, path.resolve(fdTmp, 'b.docx'), { fpInTemp }),
        ])
        assert.strict.equal(ra.sizeDocx > 0, true)
        assert.strict.equal(rb.sizeDocx > 0, true)
    })

    it('cvMdTo out非法值(如大小寫不符)退回docx', async function() {
        this.timeout(180000)
        let r = await cvMdTo({ md: '# t', out: 'HTML', fpInTemp, dirWork: fdTmp })
        assert.strict.equal(r.out, 'docx')
        assert.strict.equal(r.html, undefined)
        assert.strict.equal(r.docx.size > 0, true)
    })

    it('toc:true: 添加目錄並重編頁碼, 結果含toc且docx分為封面、目錄、正文3節', async function() {
        this.timeout(300000)
        let fpMd = path.resolve(fdTmp, 'toc.md')
        fs.writeFileSync(fpMd, [
            '<div pretitle style="font-size:14pt; text-align:center;">',
            '    目錄測試',
            '</div>',
            '',
            '# 第一章 緒論',
            '',
            '內容。',
            '',
            '## 1.1 背景',
            '',
            '表n 參數一覽',
            '',
            '| 項目 | 數值 |',
            '|---|---|',
            '| a | 1 |',
            '',
            '# 第二章 方法',
            '',
            '內容。',
            '',
        ].join('\n'), 'utf8')
        let fpOutToc = path.resolve(fdTmp, 'toc.docx')
        let r = await cvMdToDocx(fpMd, fpOutToc, { fpInTemp, toc: true })
        assert.strict.equal(r.toc.skip, '')
        assert.strict.equal(r.toc.cover, true)
        assert.strict.deepEqual(r.toc.lists, ['toc', 'tab'])
        assert.strict.equal(r.toc.toc, 3)
        assert.strict.equal(r.toc.tab, 1)
        assert.strict.equal(r.sizeDocx, fs.statSync(fpOutToc).size)
        let x = readZipEntries(fs.readFileSync(fpOutToc))['word/document.xml'].toString('utf8')
        assert.strict.equal((x.match(/<w:sectPr\b/g) || []).length, 3)
        //目錄欄位之\o自正文最高之標題階層起, 涵蓋md之兩層標題(#、##)
        //note: 階層以docx實際之大綱階層為準, Word匯入html時h1、h2為段落直設之大綱階層(Word 16實測為2、3, 非1、2), 故不寫死
        let pH1 = listParas(x).find((p) => p.text === '第一章 緒論')
        let l0 = Number(pH1.xml.match(/<w:outlineLvl w:val="(\d)"\/>/)[1]) + 1
        assert.strict.deepEqual(r.toc.levels, [l0, l0 + 1])
        assert.strict.equal(x.includes(`> TOC \\o "${l0}-${l0 + 1}" \\h \\z \\u </w:instrText>`), true)
    })

    //Gitea #96(使用端): toc 之 titleStyle 預設值(報告目錄標題)為中性名稱, 交付之 docx 不含他來源之樣式名
    //note: 預設名稱不可為「目錄標題」: 繁體中文版 Word 以之為內建樣式 TOC Heading 之本地化名稱, 自訂樣式同名時被更名為「目錄標題1」(2026-11-07 Word 16 實測)
    //      本案驗證樣式名稱, 以 temp.docx 與其衍生模板為對象(內建模板無報告樣式); 內建模板與其他頁首頁尾形狀之封面節見下方〈封面無頁首頁尾與頁碼〉
    let mkTocNameMd = () => {
        fs.copyFileSync('./test/cocktail.svg', path.resolve(fdTmp, 'cocktail.svg'))
        let fpMd = path.resolve(fdTmp, 'tocname.md')
        fs.writeFileSync(fpMd, [
            '<div pretitle style="font-size:14pt; text-align:center;">',
            '    目錄樣式名稱',
            '</div>',
            '',
            '# 第一章 圖表',
            '',
            '![p](cocktail.svg)',
            '',
            '圖n 雞尾酒',
            '',
            '表n 參數一覽',
            '',
            '| 項目 | 數值 |',
            '|---|---|',
            '| a | 1 |',
            '',
        ].join('\n'), 'utf8')
        return fpMd
    }
    //getTitleStyles: 取三目錄標題段落所用之段落樣式(由 id 查名稱與定義; Word 另存後 id 會改變, 故以名稱為準)
    let getTitleStyles = (fpDocx) => {
        let u8 = new Uint8Array(fs.readFileSync(fpDocx))
        let sty = readPart(u8, 'word/styles.xml')
        let ps = listParas(readPart(u8, 'word/document.xml'))
        let ts = ['目錄', '圖目錄', '表目錄'].map((t) => ps.find((p) => p.text === t))
        assert.strict.equal(ts.every((p) => p), true)
        let defs = ts.map((p) => sty.match(new RegExp(`<w:style\\b[^>]*w:styleId="${p.pStyle}"[^>]*>[\\s\\S]*?</w:style>`))[0])
        return { sty, names: defs.map((d) => d.match(/<w:name w:val="([^"]*)"\/>/)[1]), defs, ids: [...sty.matchAll(/<w:style\b[^>]*w:styleId="([^"]+)"/g)].map((m) => m[1]) }
    }

    it('toc:true且未給titleStyle(temp.docx): 三目錄標題套用模板自有之「報告目錄標題」樣式(置中、非粗體), 模板之樣式名稱經Word轉檔後皆原名保留, 樣式id無他來源之前綴', async function() {
        this.timeout(600000)
        let fpMd = mkTocNameMd()
        let fpOut = path.resolve(fdTmp, 'tocname-temp.docx')
        let r = await cvMdToDocx(fpMd, fpOut, { fpInTemp, toc: true })
        assert.strict.deepEqual(r.toc.lists, ['toc', 'fig', 'tab'])
        assert.strict.deepEqual(r.toc.warns, []) //未指定titleStyle時不提示
        let t = getTitleStyles(fpOut)
        assert.strict.deepEqual(t.names, ['報告目錄標題', '報告目錄標題', '報告目錄標題'])
        //模板自有之樣式: 置中、非粗體(未另建 WMdTocTitle)
        assert.strict.equal(t.defs[0].includes('<w:jc w:val="center"/>'), true)
        assert.strict.equal(/<w:b\/>/.test(t.defs[0]), false)
        assert.strict.equal(t.ids.includes('WMdTocTitle'), false)
        //模板之樣式名稱皆原名保留(與 Word 內建樣式之本地化名稱衝突者會被更名, 例「目錄標題」→「目錄標題1」)
        let namesOf = (sty) => new Set([...sty.matchAll(/<w:name w:val="([^"]*)"\/>/g)].map((m) => m[1]))
        let nOut = namesOf(t.sty)
        let nTpl = namesOf(readPart(new Uint8Array(fs.readFileSync(fpInTemp)), 'word/styles.xml'))
        assert.strict.deepEqual([...nTpl].filter((n) => !nOut.has(n)), [])
        //樣式 id 只有 Word 自動編號(數字,或 a 起首之小寫英數,如 a0、aff4、afffff0)、Web、本套件前綴(WMd)與模板之中性前綴(Rpt)
        assert.strict.deepEqual(t.ids.filter((id) => !/^(Rpt[\d-]+|WMd[A-Za-z0-9]+|Web|\d+|a[a-z0-9]*)$/.test(id)), [])
    })

    //Gitea #96〈驗證建議〉2(改寫): 模板只有舊名樣式(名稱不是 titleStyle 之值)而未給 titleStyle => 三目錄標題改用新建之置中粗體樣式(無舊名相容)
    it('toc:true且未給titleStyle(模板只有舊名樣式): 三目錄標題改用新建之置中粗體「報告目錄標題」(16pt); 指定舊名者沿用模板之樣式(置中、非粗體、14pt)', async function() {
        this.timeout(600000)
        let fpMd = mkTocNameMd()
        //由 temp.docx 衍生: 把「報告目錄標題」改名為「舊目錄標題」, 其餘不動
        let files = unzipSync(new Uint8Array(fs.readFileSync(fpInTemp)))
        let styTpl = strFromU8(files['word/styles.xml'])
        assert.strict.equal(styTpl.includes('<w:name w:val="報告目錄標題"/>'), true)
        files['word/styles.xml'] = strToU8(styTpl.replace('<w:name w:val="報告目錄標題"/>', '<w:name w:val="舊目錄標題"/>'))
        let fpDer = path.resolve(fdTmp, 'old-title-style.docx')
        fs.writeFileSync(fpDer, zipSync(files))
        let props = (d) => ({ jc: (d.match(/<w:jc w:val="(\w+)"\/>/) || [])[1], bold: /<w:b\/>/.test(d), sz: (d.match(/<w:sz w:val="(\d+)"\/>/) || [])[1] })

        let r1 = await cvMdToDocx(fpMd, path.resolve(fdTmp, 'tocname-der1.docx'), { fpInTemp: fpDer, toc: true })
        assert.strict.deepEqual(r1.toc.warns, [])
        let t1 = getTitleStyles(path.resolve(fdTmp, 'tocname-der1.docx'))
        assert.strict.deepEqual(t1.names, ['報告目錄標題', '報告目錄標題', '報告目錄標題'])
        assert.strict.deepEqual(props(t1.defs[0]), { jc: 'center', bold: true, sz: '32' })
        assert.strict.equal(t1.defs[0].includes('w:customStyle="1"'), true)

        let r2 = await cvMdToDocx(fpMd, path.resolve(fdTmp, 'tocname-der2.docx'), { fpInTemp: fpDer, toc: { titleStyle: '舊目錄標題' } })
        assert.strict.deepEqual(r2.toc.warns, [])
        let t2 = getTitleStyles(path.resolve(fdTmp, 'tocname-der2.docx'))
        assert.strict.deepEqual(t2.names, ['舊目錄標題', '舊目錄標題', '舊目錄標題'])
        assert.strict.deepEqual(props(t2.defs[0]), { jc: 'center', bold: false, sz: '28' })
    })

    it('keepCaption:true: 圖片段與表名設與下段同頁, 交付之docx(由fflate寫出)可由Word開啟另存', async function() {
        this.timeout(300000)
        fs.copyFileSync('./test/cocktail.svg', path.resolve(fdTmp, 'cocktail.svg'))
        let fpMd = path.resolve(fdTmp, 'keep.md')
        fs.writeFileSync(fpMd, [
            '# 第一章 圖表',
            '',
            '![p](cocktail.svg)',
            '',
            '圖n 雞尾酒',
            '',
            '表n 參數一覽',
            '',
            '| 項目 | 數值 |',
            '|---|---|',
            '| a | 1 |',
            '',
        ].join('\n'), 'utf8')
        let fpOutKeep = path.resolve(fdTmp, 'keep.docx')
        let r = await cvMdToDocx(fpMd, fpOutKeep, { fpInTemp, keepCaption: true })
        assert.strict.deepEqual([r.keepCaption.figs, r.keepCaption.tabs, r.keepCaption.changed], [1, 1, true])
        let ps = listParas(readPart(new Uint8Array(fs.readFileSync(fpOutKeep)), 'word/document.xml'))
        let iFig = ps.findIndex((p) => p.text.startsWith('圖1'))
        assert.strict.deepEqual([ps[iFig - 1].hasPic, ps[iFig - 1].keepNext, ps[iFig].keepLines], [true, true, true])
        let pTab = ps.find((p) => p.text.startsWith('表1'))
        assert.strict.deepEqual([pTab.keepNext, pTab.keepLines], [true, true])
        //Word 開啟另存: 以 addDocxToc 之 Word 更新腳本(PowerShell)開檔另存, 開檔失敗(檔案損毀)時離開碼為 1, execPs 會 reject
        let out = await execPs(psScript, { W_MD2DOCX_SRC: fpOutKeep, W_MD2DOCX_DST: path.resolve(fdTmp, 'keep-resaved.docx') }, 180000)
        assert.strict.equal(/(^|\n)ok\s*$/.test(out.trim()), true, out)
    })

    it('Word更新腳本(PowerShell): 成功印toc/tof/pages與ok並另存(路徑含空白、中文與特殊字元); 開檔、更新、另存各階段失敗之字頭與離開碼1同舊vbs; 成功與失敗後皆無本次啟動之WINWORD殘留', async function() {
        this.timeout(600000)
        let { heading, body, capTab, table, cover } = parts
        let fd = path.resolve(fdTmp, 'ps')
        fs.mkdirSync(fd, { recursive: true })
        let before = wordPids()

        //來源: 經 prepDocxToc 準備(含目錄欄位與表目錄欄位)之 docx, 即 addDocxToc 交予 Word 者
        let u8 = prepDocxToc(new Uint8Array(buildDocx(cover() + heading('第一章 緒論', 0, { pb: true }) + body('內容。') + capTab('表1 參數一覽') + table() + heading('第二章 方法', 0, { pb: true }) + body('內容。'))), {}).u8
        let src = path.resolve(fd, '來源 a&b%PATH%^!;,=.docx')
        let dst = path.resolve(fd, '輸出 a&b%PATH%^!;,=.docx')
        fs.writeFileSync(src, u8)
        let run = (s, d) => execPs(psScript, { W_MD2DOCX_SRC: s, W_MD2DOCX_DST: d }, 180000)
        let rej = async (s, d) => {
            let err = null
            await run(s, d).catch((e) => {
                err = e
            })
            assert.strict.equal(typeof err, 'string')
            return err
        }

        //成功: `toc=<n> tof=<n> pages=<n>` 後接 `ok`(離開碼0), 另存之檔存在
        let out = (await run(src, dst)).trim()
        let m = out.match(/^toc=(\d+) tof=(\d+) pages=(\d+)\r?\nok$/)
        assert.strict.notEqual(m, null, out)
        assert.strict.deepEqual([m[1], m[2]], ['1', '1'])
        assert.strict.equal(Number(m[3]) >= 1, true)
        assert.strict.equal(fs.statSync(dst).size > 0, true)

        //開檔失敗: 檔案不存在、檔案損毀 -> `error: open failed: `, 不另存
        let dstOpen = path.resolve(fd, 'open-failed.docx')
        let fpBad = path.resolve(fd, 'corrupt.docx')
        fs.writeFileSync(fpBad, 'not a docx at all')
        for (let s of [path.resolve(fd, 'nope.docx'), fpBad]) {
            let e = await rej(s, dstOpen)
            assert.strict.equal(e.startsWith('code[1]:\nerror: open failed: '), true, e)
        }
        assert.strict.equal(fs.existsSync(dstOpen), false)

        //更新失敗: 唯讀保護之文件(Word 擲「編輯鎖定狀態」) -> `error: update failed: `, 不另存
        let z = unzipSync(u8)
        z['word/settings.xml'] = strToU8(strFromU8(z['word/settings.xml']).replace(/(<w:settings\b[^>]*>)/, '$1<w:documentProtection w:edit="readOnly" w:enforcement="1"/>'))
        let fpProt = path.resolve(fd, 'protected.docx')
        fs.writeFileSync(fpProt, zipSync(z))
        let dstUpd = path.resolve(fd, 'update-failed.docx')
        let eUpd = await rej(fpProt, dstUpd)
        assert.strict.equal(eUpd.startsWith('code[1]:\nerror: update failed: '), true, eUpd)
        assert.strict.equal(fs.existsSync(dstUpd), false)

        //另存失敗: 目的資料夾不存在 -> 先印統計行, 再 `error: save failed: `
        let eSave = await rej(src, path.resolve(fd, 'no-such-dir', 'x.docx'))
        assert.strict.equal(/^code\[1\]:\ntoc=1 tof=1 pages=\d+\r?\nerror: save failed: /.test(eSave), true, eSave)

        //Word 於成功與各階段失敗後皆已結束(Quit 須以 [ref] 傳參, 否則被收尾之 catch 吞掉而 WINWORD 殘留)
        assert.strict.deepEqual(await waitWordGone(before), [])
    })

    it('整頁高之長圖: 預設預留4格使圖高為(38-4)×18-0.5點, 連續長圖各與其圖名同頁(未開同頁、keepCaption、toc皆然)', async function() {
        this.timeout(600000)
        let fd = path.resolve(fdTmp, 'tall')
        fs.mkdirSync(fd, { recursive: true })
        fs.writeFileSync(path.resolve(fd, 'tall.png'), genTallPng())
        //md: 前言、4個圖區塊(長圖+2行之圖名), 圖區塊間由撰文者寫入w-md2html之換行標記(空段落)
        let cap = (i) => `圖${i} 某機關公共服務整合與資訊展示網站之首頁設計稿，含導覽列、主視覺、最新消息、計畫沿革、各階段成果展示與頁尾聯絡資訊之完整版面配置示意`
        let lines = ['前言段落。', '']
        for (let i = 1; i <= 4; i++) {
            lines.push('![](tall.png)', '', cap(i), '')
            if (i < 4) {
                lines.push('<div data-for="br"></div>', '')
            }
        }
        lines.push('結尾段落。', '')
        let fpMd = path.resolve(fd, 'tall.md')
        let fpMdToc = path.resolve(fd, 'tallToc.md')
        fs.writeFileSync(fpMd, lines.join('\n'), 'utf8')
        fs.writeFileSync(fpMdToc, ['封面。', '', '# 第一章 長圖', '', ...lines].join('\n'), 'utf8')
        for (let [name, fp, opt] of [['plain', fpMd, {}], ['keep', fpMd, { keepCaption: true }], ['toc', fpMdToc, { toc: true }]]) {
            let fpOut = path.resolve(fd, `${name}.docx`)
            await cvMdToDocx(fp, fpOut, { fpInTemp, ...opt })
            //temp.docx: A4、上下邊界72點、行距18點之行格線, 版心高697.9點即每頁38格, 預留4格之圖高上限為(38-4)×18-0.5=611.5點
            let hs = getImgHeights(fpOut)
            assert.strict.equal(hs.length, 4, name)
            assert.strict.equal(hs.every((h) => Math.abs(h - 611.5) < 0.05), true, `${name}: ${hs}`)
            //Word排版後各圖片段與其後之圖名(首行、末行)同頁
            let pgs = await getFigurePages(fpOut)
            assert.strict.deepEqual(pgs.map((v) => v.img === v.capStart && v.img === v.capEnd), [true, true, true, true], `${name}: ${JSON.stringify(pgs)}`)
        }
    })

    it('cvMdTo out=both: html與docx內容皆回傳且msDocx存在', async function() {
        this.timeout(180000)
        let r = await cvMdTo({ md: '# 內容轉檔\n\n段落', name: '內容', out: 'both', fpInTemp, dirWork: fdTmp })
        assert.strict.equal(r.out, 'both')
        assert.strict.equal(r.html.fileName, '內容.html')
        assert.strict.equal(r.docx.fileName, '內容.docx')
        assert.strict.equal(r.docx.mime, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
        assert.strict.equal(r.docx.size, Buffer.from(r.docx.base64, 'base64').length)
        assert.strict.equal(typeof r.msDocx, 'number')
        let z = readZipEntries(Buffer.from(r.docx.base64, 'base64'))
        assert.strict.equal(z['word/document.xml'].toString('utf8').includes('內容轉檔'), true)
        assert.strict.equal(fs.readdirSync(fdTmp).filter((v) => v.startsWith('job_')).length, 0) //作業夾已清除
    })

})


//addDocxToc Word更新: 自 unit-addDocxToc.test.mjs 移入(斷言不變)
//why: 與本檔其他調用 Word 之測試依序執行(規則帳本 R-TEST-1)——mocha --parallel 之不同檔同時調用 Word 時, w-html2docx 之轉檔器連上另一行程已啟動之 Word 並於轉畢 Quit,
//     兩邊各自失敗(addDocxToc: update failed 且 _in.docx 暫存檔被鎖而殘留; 轉檔: AttributeError: Open.Range), 2026-11-10 實測重現
describe('addDocxToc Word更新(Windows; 有Word時實際調用Word)', function() {

    //check, Word 只存在於 Windows(非Windows之reject見 unit-addDocxToc.test.mjs)
    if (process.platform !== 'win32') {
        return
    }

    let fdTmp = path.resolve(fdTmpRoot, 'addDocxToc')

    before(function() {
        fs.mkdirSync(fdTmp, { recursive: true })
    })

    after(function() {
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    it('Word更新: 有Word時添加目錄並通過核對; 無Word時reject之原因以系統字碼頁正確解碼、原檔不變; 暫存檔皆清除', async function() {
        this.timeout(180000)
        let { cover } = parts
        let fp = path.resolve(fdTmp, 'word.docx')
        fs.writeFileSync(fp, buildDocx(cover() + bodyWord))
        let h = sha(fp)
        let n0 = nTmpToc()
        let s0 = snapPs1()
        let res = null
        let err = null
        //spy: 記錄寫入之檔與覆寫原檔所用之來源, 驗暫存檔之位置與命名(MD26; nTmpToc 以此前綴判定殘留, 前綴不符則上方之殘留檢查失效)
        let fpsWrite = []
        let fpsCopy = []
        let writeOri = fs.writeFileSync
        let copyOri = fs.copyFileSync
        fs.writeFileSync = (f, ...a) => {
            fpsWrite.push(String(f))
            return writeOri(f, ...a)
        }
        fs.copyFileSync = (f, ...a) => {
            fpsCopy.push(String(f))
            return copyOri(f, ...a)
        }
        try {
            await addDocxToc(fp)
                .then((r) => {
                    res = r
                })
                .catch((e) => {
                    err = e
                })
        }
        finally {
            fs.writeFileSync = writeOri
            fs.copyFileSync = copyOri
        }
        assert.strict.equal(nTmpToc(), n0)
        assert.strict.equal(snapPs1(), s0) //Word 以 PowerShell 腳本驅動, 腳本帶於命令列, 系統暫存夾與套件目錄不得新增 .ps1
        let isTmpToc = (f, prefix) => path.dirname(path.resolve(f)).toLowerCase() === path.resolve(os.tmpdir()).toLowerCase() && path.basename(f).startsWith(prefix) && f.endsWith('.docx')
        assert.strict.deepEqual(fpsWrite.map((f) => isTmpToc(f, 'wmd2docx_toc_in_')), [true], fpsWrite.join(' | '))
        if (hasWord()) {
            assert.strict.deepEqual(fpsCopy.map((f) => isTmpToc(f, 'wmd2docx_toc_out_')), [true], fpsCopy.join(' | '))
            assert.strict.equal(err, null, String(err))
            assert.strict.equal(res.skip, '')
            assert.strict.equal(res.cover, true)
            assert.strict.deepEqual(res.lists, ['toc', 'tab'])
            assert.strict.equal(res.toc, 3)
            assert.strict.equal(res.tab, 2)
            assert.strict.notEqual(sha(fp), h)
        }
        else {
            assert.strict.equal(res, null)
            assert.strict.equal(typeof err, 'string')
            assert.strict.equal(err.startsWith('Word failed to update the fields: '), true, err)
            assert.strict.equal(err.includes(String.fromCharCode(0xFFFD)), false, err) //Word 之原因為系統字碼頁, 以 utf-8 解碼會成亂碼(含 U+FFFD)
            assert.strict.equal(sha(fp), h)
        }
    })

    //封面(第1個標題之前)之表名不計入目錄, 沒有前置章節者亦然; 編號有前導零者, 更新後仍顯示原編號
    it('封面有表名而無前置章節: 表目錄只收正文之表名; 圖名表名之編號有前導零者(圖01)更新後維持原樣', async function() {
        if (!hasWord()) {
            this.skip()
        }
        this.timeout(180000)
        let { cover, capFig, capTab, table, heading, body } = parts
        let fp = path.resolve(fdTmp, 'cover-cap.docx')
        fs.writeFileSync(fp, buildDocx([
            cover(),
            capTab('表01 版本紀錄'),
            table('封面表格'),
            heading('第一章 緒論', 0, { pb: true }),
            body('內容。'),
            capFig('圖01 架構'),
            capTab('表02 參數一覽'),
            table(),
            heading('第二章 方法', 0, { pb: true }),
            capFig('圖02 流程'),
            capTab('表03 結果'),
            table(),
        ].join('')))
        let r = await addDocxToc(fp)
        assert.strict.deepEqual([r.toc, r.fig, r.tab, r.cover], [2, 2, 2, true])
        let ts = listParas(readPart(new Uint8Array(fs.readFileSync(fp)), 'word/document.xml')).map((p) => p.text)
        let at = (t) => ts.filter((v) => v.startsWith(t)).length
        assert.strict.deepEqual(['表01 版本紀錄', '圖01 架構', '圖02 流程', '表02 參數一覽', '表03 結果'].map(at), [1, 2, 2, 2, 2]) //正文與目錄各一, 封面之表名只有封面一處
    })

    //R-FIELD-1: Word 更新之對象為暫存檔, 檔名欄位一經更新即為暫存檔名, 故更新期間鎖定
    it('檔名欄位: 本文、頁首、頁尾之FILENAME(含帶路徑者與其他欄位之內者)保有模板之文字, 且不留鎖定; 本文之其餘欄位照常更新', async function() {
        if (!hasWord()) {
            this.skip()
        }
        this.timeout(180000)
        let { heading, body } = parts
        let names = ['FILENAME', 'FILENAME \\p', 'INFO FILENAME']
        let others = ['NUMPAGES', 'PAGE', 'DATE \\@ "yyyy"']
        let nested = (w) => `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF 1 = 1 "</w:instrText></w:r>${field('FILENAME', `${w}-inner`)}<w:r><w:instrText xml:space="preserve">" "x" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${w}-outer</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`
        let paras = (w) => [...names, ...others].map((c, i) => `<w:p>${field(c, `${w}-${i}`)}</w:p>`).join('') + nested(w)
        let fpTemplate = path.resolve(fdTmp, 'name-tpl.docx')
        deriveHfTemplate(path.resolve('./src/templates/temp.docx'), fpTemplate, { headers: { default: { xml: paras('hdr') } }, footers: { default: { xml: paras('ftr') } } })
        let fp = path.resolve(fdTmp, 'name.docx')
        fs.writeFileSync(fp, buildDocx(heading('第一章 緒論', 0, { pb: true }) + body('內容。') + paras('body'), { fpTemplate }))

        let r = await addDocxToc(fp)
        assert.strict.equal(r.toc, 1)
        let z = unzipSync(new Uint8Array(fs.readFileSync(fp)))
        let year = String(new Date().getFullYear())
        let found = []
        for (let k of Object.keys(z).filter((k) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(k))) {
            let s = strFromU8(z[k])
            assert.strict.equal(/wmd2docx_toc_/i.test(s), false, k) //任一處皆無暫存檔名
            assert.strict.equal(/w:fldLock=/.test(s), false, k) //日後於 Word 內仍可更新
            let fields = listFields(s)
            let at = (c) => fields.filter((f) => f.code === c).map((f) => f.text)
            for (let w of ['body', 'hdr', 'ftr'].filter((w) => at('FILENAME').includes(`${w}-0`))) {
                found.push(w)
                assert.strict.deepEqual(at('FILENAME'), [`${w}-0`, `${w}-inner`], k)
                assert.strict.deepEqual(at('FILENAME \\p'), [`${w}-1`], k)
                assert.strict.deepEqual(at('INFO FILENAME'), [`${w}-2`], k)
                if (w === 'body') { //頁首頁尾之頁碼類欄位由 Word 於顯示時計算, 檔內可留模板之文字
                    assert.strict.deepEqual([...at('NUMPAGES'), ...at('PAGE')].map((v) => /^\d+$/.test(v)), [true, true], k)
                    assert.strict.deepEqual(at('DATE \\@ "yyyy"'), [year], k)
                }
            }
        }
        assert.strict.deepEqual([...new Set(found)].sort(), ['body', 'ftr', 'hdr'])
    })

    //R-FIELD-1: 模板與md所帶之欄位, 於第一段轉檔與目錄更新兩階段皆只更新只用文件自身內容者; 讀檔、連線、詢問者不執行, 會帶出主機資料者保有原文字
    //  看門狗(startWordWatch)結束因對話框而停住之Word, 使失敗時不致等到時限
    it('模板與md所帶之讀檔、連線、詢問與主機資料之欄位(cvMdToDocx, toc:true): 時限內完成, 不連線、不顯示視窗, 保有原文字且不留鎖定與記號; 限定資源來源者移除讀檔等欄位而保留文字', async function() {
        if (!hasWord()) {
            this.skip()
        }
        this.timeout(BIN_ENSURE_TIMEOUT_MS + 180000)
        await ensureHtmlToDocxBin()
        let before = wordPids()
        let hits = []
        let sv = http.createServer((req, res) => {
            hits.push(req.url)
            res.end()
        })
        await new Promise((resolve) => sv.listen(0, '127.0.0.1', resolve))
        let watch = await startWordWatch()
        try {
            let url = `http://127.0.0.1:${sv.address().port}`
            let fpOther = path.resolve(fdTmp, 'other.docx')
            fs.writeFileSync(fpOther, buildDocx(parts.body('OTHERDOC')))
            let fp2 = fpOther.replace(/\\/g, '\\\\')
            let bans = [`INCLUDEPICTURE "${url}/a.png" \\d`, `INCLUDETEXT "${fp2}"`, `LINK Word.Document.12 "${fp2}" "" \\a \\t`, 'FILLIN "q"']
            let codes = [...bans, 'AUTHOR', 'USERNAME', 'TEMPLATE \\p', '= 1 + 2']
            let texts = [...codes.slice(0, -1).map((c, i) => `KEEP${i}`), '3']

            //模板: 本文與頁尾各有全部欄位, 並有更新標示與整份文件之開檔更新設定
            let fpTpl = path.resolve(fdTmp, 'fields-tpl.docx')
            let z = unzipSync(new Uint8Array(fs.readFileSync('./src/templates/temp.docx')))
            let paras = codes.map((c, i) => `<w:p>${field(c, `KEEP${i}`)}</w:p>`).join('').replaceAll('w:fldCharType="begin"', 'w:fldCharType="begin" w:dirty="true"')
            for (let [k, re, to] of [
                ['word/document.xml', /<w:body>/, `$&${paras}`],
                ['word/footer1.xml', /<\/w:ftr>/, `${paras}$&`],
                ['word/settings.xml', /<w:settings\b[^>]*>/, '$&<w:updateFields w:val="true"/>'],
                ['docProps/core.xml', /(?<=<dc:creator>)/, '範例單位'],
                ['docProps/core.xml', /(?<=<cp:lastModifiedBy>)/, '範例人員'],
            ]) {
                z[k] = strToU8(strFromU8(z[k]).replace(re, to.replace(/\$(?!&)/g, '$$$$')))
            }
            fs.writeFileSync(fpTpl, zipSync(z))

            //md: 同一批欄位以html之style宣告; 反斜線以字元參照寫入
            let html = (s) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/\\/g, '&#92;')
            let mdFields = codes.map((c, i) => `<p><span style="mso-element:field-begin"></span> ${html(c)} <span style="mso-element:field-separator"></span>KEEP${i}<span style="mso-element:field-end"></span></p>`).join('\n\n')
            let fpMdA = path.resolve(fdTmp, 'fields-a.md')
            let fpMdB = path.resolve(fdTmp, 'fields-b.md')
            fs.writeFileSync(fpMdA, '# 第一章\n\n內容。\n')
            fs.writeFileSync(fpMdB, `# 第一章\n\n${mdFields}\n\n內容。\n`)

            for (let [name, fpMd, opt] of [
                ['template', fpMdA, { fpInTemp: fpTpl }],
                ['md', fpMdB, { fpInTemp: './src/templates/temp.docx' }],
                ['both, imgFdLimit', fpMdB, { fpInTemp: fpTpl, imgFdLimit: true }],
            ]) {
                let fpOut = path.resolve(fdTmp, 'fields-out.docx')
                let t0 = Date.now()
                let r = await cvMdToDocx(fpMd, fpOut, { ...opt, toc: true, optHtml2docx: { timeout: 60000 } }).catch((err) => err)
                assert.strict.deepEqual([watch.take(), hits], [[], []], name) //沒有停住之視窗, 沒有連線
                assert.strict.equal(r?.toc?.toc, 1, `${name}: ${typeof r === 'string' ? r.slice(0, 300) : ''}`)
                assert.strict.equal(Date.now() - t0 < 60000, true, name)
                let z = unzipSync(new Uint8Array(fs.readFileSync(fpOut)))
                let nPart = 0
                for (let k of Object.keys(z).filter((k) => /^word\/(document|footer\d*)\.xml$/.test(k))) {
                    let s = strFromU8(z[k])
                    assert.strict.equal(/fldLock=|\bW[0-9A-Za-z]{12}\b|OTHERDOC/.test(s), false, `${name} ${k}`)
                    if (!s.includes('KEEP0')) {
                        continue
                    }
                    nPart++
                    let nTimes = name.startsWith('both') && k === 'word/document.xml' ? 2 : 1
                    let isLimit = Object.hasOwn(opt, 'imgFdLimit')
                    let fields = listFields(s).filter((f) => codes.includes(f.code))
                    let want = codes.map((c, i) => ({ code: c, text: texts[i] })).slice(isLimit ? bans.length : 0)
                    assert.strict.deepEqual(fields, Array(nTimes).fill(want).flat(), `${name} ${k}`)
                    assert.strict.deepEqual(texts.slice(0, -1).map((v) => s.split(`>${v}<`).length - 1), Array(texts.length - 1).fill(nTimes), `${name} ${k}`) //移除欄位者文字仍在
                }
                assert.strict.equal(nPart, name === 'md' ? 1 : 2, name)

                //R-AUTHOR-1: 目錄更新時Word第二次存檔, 作者仍為模板所載者, 最後修改者為空; 執行環境之使用者名稱不出現於文件資訊
                let core = strFromU8(z['docProps/core.xml'])
                assert.strict.deepEqual(['dc:creator', 'cp:lastModifiedBy'].map((k) => core.match(new RegExp(`<${k}>([^<]*)</${k}>`))?.[1]), [name === 'md' ? '' : '範例單位', ''], name)
            }
        }
        finally {
            watch.stop()
            sv.closeAllConnections()
            sv.close()
        }
        assert.strict.deepEqual(await waitWordGone(before), [])
    })

    //MD-D3(MD22) 接線: opt.timeoutMs 交給 Word 更新; 逾時由 execProcess 結束 powershell.exe, 1 毫秒時腳本尚未啟動 Word
    it('timeoutMs接線: 1毫秒即以逾時reject, 原檔不變、暫存檔清除、未啟動Word', async function() {
        this.timeout(60000)
        let { cover } = parts
        let fp = path.resolve(fdTmp, 'timeout.docx')
        fs.writeFileSync(fp, buildDocx(cover() + bodyWord))
        let h = sha(fp)
        let n0 = nTmpToc()
        let before = wordPids()
        let err = null
        await addDocxToc(fp, { timeoutMs: 1 })
            .catch((e) => {
                err = e
            })
        assert.strict.equal(typeof err, 'string')
        assert.strict.equal(err.startsWith('Word failed to update the fields: timeout[1ms]:'), true, err)
        assert.strict.equal(sha(fp), h)
        assert.strict.equal(nTmpToc(), n0)
        assert.strict.deepEqual(await waitWordGone(before, 3000), [])
    })

})


//封面節與頁碼: 不論模板之頁首頁尾形狀, 封面頁不顯示頁首頁尾與頁碼, 前置章節與目錄之頁碼為大寫羅馬數字自 I 起, 正文自 1 起(以 Word 匯出 pdf 後逐頁取字驗證)
//why: 內建模板轉出之 docx, Word 存檔時自行替封面節補頁首頁尾參照(空段落部件); 模板之「首頁不同」與樣式框線亦只在實際版面上現形
//     與上方各 describe 同檔依序執行(Word 為單一資源)
describe('cvMdToDocx toc: 封面無頁首頁尾與頁碼(需Windows+Microsoft Word)', function() {

    //check
    if (!hasWord()) {
        return
    }

    let fdTmp = path.resolve(fdTmpRoot, 'cover')
    let fpTpl = './src/templates/temp.docx'
    let fpTplWh = './node_modules/w-html2docx/src/tmp.docx' //w-html2docx 內建模板
    let fpMd = path.resolve(fdTmp, 'cover.md')
    let hasPdftotext = findPdftotext() !== ''
    let tocKeys = ['skip', 'cover', 'levels', 'front', 'lists', 'toc', 'fig', 'tab', 'pagesFirst', 'pages', 'warns', 'ms']

    //md: 封面、前置章節(摘要)、兩章(第一章超過 1 頁)與表名
    let paras = (tag, n) => Array.from({ length: n }, (v, i) => `${tag}之內文第 ${i + 1} 段, 說明事項。`).join('\n\n')
    let mdCover = [
        '<div pretitle style="font-size:20pt; text-align:center;">',
        '    封面測試報告',
        '</div>',
        '',
        '# 摘要',
        '',
        paras('摘要', 3),
        '',
        '# 第一章 緒論',
        '',
        paras('緒論', 30),
        '',
        '表n 參數一覽',
        '',
        '| 項目 | 數值 |',
        '|---|---|',
        '| a | 1 |',
        '',
        '# 第二章 方法',
        '',
        paras('方法', 3),
        '',
    ].join('\n')

    //derive: 由模板衍生頁首頁尾形狀不同之模板
    let derive = (name, fpSrc, spec) => deriveHfTemplate(fpSrc, path.resolve(fdTmp, `${name}-tpl.docx`), spec)

    //sectsOf: docx 之各分節設定
    let sectsOf = (u8) => readPart(u8, 'word/document.xml').match(/<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g)

    //partsOfSect: 分節所參照之頁首頁尾部件內容
    let partsOfSect = (u8, sect) => {
        let rels = readPart(u8, 'word/_rels/document.xml.rels')
        return [...sect.matchAll(/<w:(?:header|footer)Reference\b[^>]*r:id="([^"]+)"/g)].map((m) => {
            let t = rels.match(new RegExp(`<Relationship [^>]*Id="${m[1]}"[^>]*>`))[0].match(/Target="([^"]+)"/)[1]
            return readPart(u8, `word/${t}`)
        })
    }

    //checkDocx: 分節之頁首頁尾部件與頁碼設定; 目錄第 1 項之頁碼
    let checkDocx = (fpDocx, r) => {
        let u8 = new Uint8Array(fs.readFileSync(fpDocx))
        let sects = sectsOf(u8)
        assert.strict.equal(sects.length, 3)
        //封面節: 參照可有可無(Word 會自行補上), 所指部件無文字、欄位與圖形
        for (let x of partsOfSect(u8, sects[0])) {
            assert.strict.equal(/<w:(?:t|instrText|fldChar|fldSimple|drawing|pict|tbl)\b/.test(x), false, x.slice(-600))
        }
        assert.strict.equal(/<w:pgNumType\b[^>]*w:fmt="upperRoman"/.test(sects[1]) && /<w:pgNumType\b[^>]*w:start="1"/.test(sects[1]), true, sects[1])
        assert.strict.equal(/<w:(?:header|footer)Reference\b/.test(sects[2]), false, sects[2])
        assert.strict.equal(/<w:pgNumType\b[^>]*w:start="1"/.test(sects[2]), true, sects[2])
        assert.strict.equal(r.toc.cover, true)
        assert.strict.equal(r.toc.pagesFirst, '1')
    }

    //layoutOf: 匯出 pdf 後之各頁文字行
    let layoutOf = async (fpDocx) => {
        let fpPdf = fpDocx.replace(/\.docx$/, '.pdf')
        await exportPdf(fpDocx, fpPdf)
        return { fpPdf, pages: pdfPages(fpPdf) }
    }

    //checkNums: 封面頁(第1頁)無頁碼; 其後有頁碼之頁依序為 I、II…(前置章節與目錄), 再自 1 起(正文), 正文首頁(含第一章標題之頁)為 1
    let checkNums = (pages) => {
        let nums = pages.map(pageNumberOf)
        let msg = JSON.stringify(nums)
        assert.strict.equal(nums[0], '', msg)
        let rest = nums.slice(1).filter((v) => v !== '')
        let i1 = rest.indexOf('1')
        assert.strict.equal(i1 > 1, true, msg)
        assert.strict.deepEqual(rest.slice(0, i1), ['I', 'II', 'III', 'IV', 'V', 'VI'].slice(0, i1), msg)
        assert.strict.deepEqual(rest.slice(i1), rest.slice(i1).map((v, i) => String(i + 1)), msg)
        let iBody = pages.findIndex((p) => p.includes('第一章 緒論'))
        assert.strict.equal(nums[iBody], '1', msg)
    }

    before(async function() {
        this.timeout(BIN_ENSURE_TIMEOUT_MS)
        await ensureHtmlToDocxBin()
    })

    before(function() {
        fs.mkdirSync(fdTmp, { recursive: true })
        fs.writeFileSync(fpMd, mdCover, 'utf8')
    })

    after(function() {
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    it('未給fpInTemp(內建模板)且有封面: toc:true與keepCaption:true成功, toc之鍵同temp.docx, 封面頁無頁碼、前置章節與目錄為I起、正文自1起', async function() {
        this.timeout(400000)
        let fpOut = path.resolve(fdTmp, 'builtin.docx')
        let r = await cvMdToDocx(fpMd, fpOut, { toc: true, keepCaption: true })
        assert.strict.deepEqual(Object.keys(r.toc), tocKeys)
        assert.strict.deepEqual(r.toc.front, ['摘要'])
        checkDocx(fpOut, r)
        if (!hasPdftotext) {
            this.skip()
        }
        let { pages } = await layoutOf(fpOut)
        checkNums(pages)
    })

    it('未給fpInTemp且有封面: cvMdTo與單獨呼叫addDocxToc亦成功', async function() {
        this.timeout(400000)
        let r = await cvMdTo({ md: mdCover, out: 'docx', toc: true, dirWork: fdTmp })
        assert.strict.equal(r.toc.cover, true)
        assert.strict.equal(r.toc.pagesFirst, '1')
        let fpOut = path.resolve(fdTmp, 'alone.docx')
        await cvMdToDocx(fpMd, fpOut)
        let t = await addDocxToc(fpOut)
        assert.strict.equal(t.cover, true)
        checkDocx(fpOut, { toc: t })
    })

    it('內建模板之header樣式畫下框線: 封面頁不出現框線, 其後各頁保留', async function() {
        this.timeout(400000)
        let fpInTemp = path.resolve(fdTmp, 'line-tpl.docx')
        let z = unzipSync(new Uint8Array(fs.readFileSync(fpTplWh)))
        let sty = strFromU8(z['word/styles.xml'])
        let id = sty.match(/<w:style\b[^>]*w:styleId="([^"]+)"[^>]*>\s*<w:name w:val="header"\/>/)[1]
        let styNew = sty.replace(new RegExp(`(<w:style\\b[^>]*w:styleId="${id}"[^>]*>[\\s\\S]*?<w:pPr>)`), '$1<w:pBdr><w:bottom w:val="single" w:sz="12" w:space="1" w:color="FF0000"/></w:pBdr>')
        assert.strict.notEqual(styNew, sty)
        fs.writeFileSync(fpInTemp, zipSync({ ...z, 'word/styles.xml': strToU8(styNew) }))
        let fpOut = path.resolve(fdTmp, 'line.docx')
        let r = await cvMdToDocx(fpMd, fpOut, { fpInTemp, toc: true })
        checkDocx(fpOut, r)
        if (!hasPdftotext) {
            this.skip()
        }
        let { fpPdf, pages } = await layoutOf(fpOut)
        checkNums(pages)
        let red = pdfRedOps(fpPdf)
        assert.strict.equal(red.length, pages.length, JSON.stringify(red))
        assert.strict.equal(red[0], 0, JSON.stringify(red))
        assert.strict.equal(red.slice(1).every((n) => n > 0), true, JSON.stringify(red))
    })

    it('模板設首頁不同且首頁另有頁首頁尾: 封面頁不顯示任何頁首頁尾, 正文首頁顯示頁碼1與預設頁首', async function() {
        this.timeout(400000)
        let fpInTemp = derive('titlepg', fpTpl, { headers: { default: { text: '公司頁首' }, first: { text: '首頁專用頁首' } }, footers: { default: 'PAGE', first: { text: '首頁專用頁尾' } }, titlePg: true })
        let fpOut = path.resolve(fdTmp, 'titlepg.docx')
        let r = await cvMdToDocx(fpMd, fpOut, { fpInTemp, toc: true })
        checkDocx(fpOut, r)
        if (!hasPdftotext) {
            this.skip()
        }
        let { pages } = await layoutOf(fpOut)
        checkNums(pages)
        assert.strict.equal(pages[0].some((s) => s.includes('公司頁首') || s.includes('首頁專用')), false, JSON.stringify(pages[0]))
        let body = pages.find((p) => p.includes('第一章 緒論'))
        assert.strict.equal(body.includes('公司頁首'), true, JSON.stringify(body))
        assert.strict.equal(pages.some((p) => p.some((s) => s.includes('首頁專用'))), false)
    })

    it('模板設奇偶頁不同(且首頁不同): 封面頁不顯示頁首頁尾, 頁碼序列不因插入之空白頁而錯', async function() {
        this.timeout(400000)
        let fpInTemp = derive('evenodd', fpTpl, { headers: { default: { text: '奇數頁首' }, even: { text: '偶數頁首' }, first: { text: '首頁專用頁首' } }, footers: { default: 'PAGE', even: 'PAGE', first: { text: '首頁專用頁尾' } }, titlePg: true, evenAndOdd: true })
        let fpOut = path.resolve(fdTmp, 'evenodd.docx')
        let r = await cvMdToDocx(fpMd, fpOut, { fpInTemp, toc: true })
        checkDocx(fpOut, r)
        if (!hasPdftotext) {
            this.skip()
        }
        let { pages } = await layoutOf(fpOut)
        checkNums(pages)
        assert.strict.equal(pages[0].some((s) => s.includes('頁首') || s.includes('首頁專用')), false, JSON.stringify(pages[0]))
        assert.strict.equal(pages.some((p) => p.some((s) => s.includes('首頁專用'))), false)
    })

    it('模板完全沒有頁首頁尾: 成功, 各頁無頁碼, warns指出模板無頁尾', async function() {
        this.timeout(400000)
        let fpInTemp = derive('none', fpTpl, {})
        let fpOut = path.resolve(fdTmp, 'none.docx')
        let r = await cvMdToDocx(fpMd, fpOut, { fpInTemp, toc: true })
        assert.strict.equal(r.toc.warns.includes('the document has no footer, so the page numbers are not shown'), true)
        checkDocx(fpOut, r)
        if (!hasPdftotext) {
            this.skip()
        }
        let { pages } = await layoutOf(fpOut)
        assert.strict.deepEqual(pages.map(pageNumberOf), pages.map(() => ''))
    })

})


//圖片內嵌於docx: 中介html以本機絕對路徑引用圖, Word讀檔後由w-html2docx斷開連結內嵌(不依賴原圖)
//why: 與上方〈實轉〉同檔依序執行——Word為單一實例, 並行之 mocha 行程同時調用會互相拒絕(com_error -2147418111 接收者已拒絕這個呼叫), 故調用 Word 之測試不另開檔
describe('cvMdToDocx 圖片內嵌於docx(需Windows+Microsoft Word)', function() {

    //check
    if (!hasWord()) {
        console.log('[unit-cvMdToDocx] Microsoft Word not available on this machine, skip image embedding tests')
        return
    }

    let fd = path.resolve(fdTmpRoot, 'img')
    let fpInTemp = path.resolve('./src/templates/temp.docx')
    let fpMdP = path.resolve(fd, 'png.md') //4張png: md語法圖(角括號路徑)、原始<img>、相對路徑、無pHYs之小圖
    let fpMdS = path.resolve(fd, 'svg.md') //1張svg
    let scanP = null
    let scanS = null
    let scanPb64 = null
    let htmlP = ''

    //convBase64: 對照組, 即過去之路徑: md -> html(w-md2html 預設 base64 內嵌) -> docx, 同 cvMdToDocx 傳予 w-html2docx 之設定
    let convBase64 = async (fpMd, name) => {
        let fpHtml = path.resolve(fd, `${name}.html`)
        let fpDocx = path.resolve(fd, `${name}.docx`)
        await WMd2html(fpMd, fpHtml, {})
        await runExclusive(() => WHtml2docx(fpHtml, fpDocx, { fpInTemp, imgHeightReserveLines: 4 }))
        return fpDocx
    }

    //轉檔器之取得見〈實轉〉之說明(同一行程只取得一次, 此處為單獨執行本 describe 時之保險)
    before(async function() {
        this.timeout(BIN_ENSURE_TIMEOUT_MS)
        await ensureHtmlToDocxBin()
    })

    before(async function() {
        this.timeout(600000)
        fs.mkdirSync(fd, { recursive: true })
        mkFixture(fd)
        fs.writeFileSync(fpMdP, [
            '# 四張png',
            '',
            '![甲](<圖 資料夾/a.png>)',
            '',
            '<img src="圖 資料夾/b.png" alt="乙">',
            '',
            '![丙](c.png)',
            '',
            '![戊](n.png)',
            '',
        ].join('\n'), 'utf8')
        fs.writeFileSync(fpMdS, '# 一張svg\n\n![丁](cocktail.svg)\n', 'utf8')
        //optMd2html 給 imgConvertToBase64:true 亦不得使中介 html 內嵌 base64
        let rP = await cvMdToDocx(fpMdP, path.resolve(fd, 'png-path.docx'), { fpInTemp, fpOutHtml: path.resolve(fd, 'png-path.html'), optMd2html: { imgConvertToBase64: true } })
        let rS = await cvMdToDocx(fpMdS, path.resolve(fd, 'svg-path.docx'), { fpInTemp })
        scanP = scanDocx(rP.fpOutDocx)
        scanS = scanDocx(rS.fpOutDocx)
        htmlP = fs.readFileSync(path.resolve(fd, 'png-path.html'), 'utf8')
    })

    after(function() {
        fs.rmSync(fd, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    it('中介html無data:圖(圖以本機絕對路徑引用)', function() {
        assert.strict.equal(htmlP.includes('data:'), false)
        assert.strict.equal(imgSrcs(htmlP).length, 4)
    })

    it('docx之word/media圖數=md之圖數(4), 圖(w:drawing)皆為r:embed內嵌, 且依文件順序為來源圖之原檔內容', function() {
        assert.strict.equal(scanP.media.length, 4)
        assert.strict.equal(scanP.pics.length, 4)
        assert.strict.equal(scanP.pics.every((v) => v.embed !== ''), true)
        let srcs = [
            fs.readFileSync(path.resolve(fd, '圖 資料夾', 'a.png')),
            fs.readFileSync(path.resolve(fd, '圖 資料夾', 'b.png')),
            fs.readFileSync(path.resolve(fd, 'c.png')),
            fs.readFileSync(path.resolve(fd, 'n.png')),
        ]
        //md內順序: a(md語法)、b(原始<img>)、c(md語法)、n(md語法); docx內圖依文件順序
        for (let i = 0; i < 4; i++) {
            assert.strict.equal(scanP.pics[i].media !== null && Buffer.from(scanP.pics[i].media).equals(srcs[i]), true, `pic ${i}`)
        }
    })

    it('docx之圖片關聯無TargetMode="External", 圖無r:link(不依賴原圖, 可移至他處)', function() {
        assert.strict.equal(scanP.nExternalImg, 0)
        assert.strict.equal(scanP.nLinkAttr, 0)
        assert.strict.equal(scanS.nExternalImg, 0)
        assert.strict.equal(scanS.nLinkAttr, 0)
    })

    it('svg: 圖(w:drawing)=md之圖數(1)且為內嵌, media含svg與其點陣預覽', function() {
        assert.strict.equal(scanS.pics.length, 1)
        assert.strict.equal(scanS.pics[0].embed !== '', true)
        assert.strict.equal(scanS.media.filter((v) => /\.svg$/i.test(v)).length, 1)
        assert.strict.equal(scanS.media.filter((v) => /\.png$/i.test(v)).length >= 1, true)
    })

    //規則帳本 R-IMG-5
    it('以data:網址給之svg: 照常轉檔, 圖內嵌於docx且media含svg與其點陣預覽, 顯示尺寸同svg所載', async function() {
        this.timeout(300000)
        let svg = '<svg xmlns="http://www.w3.org/2000/svg" width="120" height="60"><rect width="120" height="60" fill="#0a7"/></svg>'
        let fpMdD = path.resolve(fd, 'svg-data.md')
        fs.writeFileSync(fpMdD, `# data:之svg\n\n<img src="data:image/svg+xml;base64,${Buffer.from(svg, 'utf8').toString('base64')}" alt="甲">\n`, 'utf8')
        let r = await cvMdToDocx(fpMdD, path.resolve(fd, 'svg-data.docx'), { fpInTemp })
        let s = scanDocx(r.fpOutDocx)
        assert.strict.equal(s.pics.length, 1)
        assert.strict.equal(s.pics[0].embed !== '', true)
        assert.strict.deepEqual([s.pics[0].cx, s.pics[0].cy], [1143000, 571500])
        assert.strict.equal(s.nExternalImg, 0)
        assert.strict.equal(s.media.filter((v) => /\.svg$/i.test(v)).length, 1)
        assert.strict.equal(s.media.filter((v) => /\.png$/i.test(v)).length, 1)
    })

    it('與過去之base64方案同輪雙產比對: 圖數與順序相同, 顯示尺寸差<=0.5點(帶96 dpi之小圖、大於版心之圖、svg)', async function() {
        this.timeout(600000)
        scanPb64 = scanDocx(await convBase64(fpMdP, 'png-b64'))
        let b64S = scanDocx(await convBase64(fpMdS, 'svg-b64'))
        //png 之第4張(n, 無pHYs之小圖)尺寸依 96 dpi 而不同, 見下一測試
        for (let [pth, b64, name, n] of [[scanP, scanPb64, 'png', 3], [scanS, b64S, 'svg', 1]]) {
            assert.strict.equal(pth.pics.length, b64.pics.length, name)
            for (let i = 0; i < n; i++) {
                assert.strict.equal(Math.abs(pth.pics[i].cx - b64.pics[i].cx) <= 0.5 * 12700, true, `${name} ${i} cx ${pth.pics[i].cx} vs ${b64.pics[i].cx}`)
                assert.strict.equal(Math.abs(pth.pics[i].cy - b64.pics[i].cy) <= 0.5 * 12700, true, `${name} ${i} cy ${pth.pics[i].cy} vs ${b64.pics[i].cy}`)
            }
            assert.strict.equal(b64.nExternalImg, 0, name)
        }
    })

    it('無pHYs且小於版心之png: 路徑方案依96 dpi顯示(每像素0.75點), 過去之base64方案為每像素1點(README之Breaking changes 2)', async function() {
        this.timeout(600000)
        if (scanPb64 === null) {
            scanPb64 = scanDocx(await convBase64(fpMdP, 'png-b64'))
        }
        //n.png 為 40×20 像素
        let pt = (emu) => emu / 12700
        assert.strict.equal(Math.abs(pt(scanP.pics[3].cx) - 30) <= 0.5 && Math.abs(pt(scanP.pics[3].cy) - 15) <= 0.5, true, `path ${pt(scanP.pics[3].cx)} x ${pt(scanP.pics[3].cy)}`)
        assert.strict.equal(Math.abs(pt(scanPb64.pics[3].cx) - 40) <= 0.5 && Math.abs(pt(scanPb64.pics[3].cy) - 20) <= 0.5, true, `base64 ${pt(scanPb64.pics[3].cx)} x ${pt(scanPb64.pics[3].cy)}`)
    })

    it('cvMdTo docx: 資產路徑為URL編碼(中文檔名、空白)或含&與%23時, 圖亦解析並內嵌於docx(服務端與用戶端之常見寫法)', async function() {
        this.timeout(300000)
        let b64 = genTallPng(300, 150, 77, 96).toString('base64')
        let r = await cvMdTo({
            md: '# t\n\n![x](pics/%E5%9C%96%20A.png)\n\n<img src="pics/圖 B.png">\n\n![y](pics/a&b.png)\n\n![z](pics/c%23d.png)\n',
            name: 'enc',
            out: 'docx',
            fpInTemp,
            dirWork: path.resolve(fd, 'work-enc'),
            assets: ['pics/%E5%9C%96%20A.png', 'pics/圖 B.png', 'pics/a&b.png', 'pics/c%23d.png'].map((p) => ({ path: p, base64: b64 })),
        })
        let fpEnc = path.resolve(fd, 'enc.docx')
        fs.writeFileSync(fpEnc, Buffer.from(r.docx.base64, 'base64'))
        let sc = scanDocx(fpEnc)
        assert.strict.equal(sc.pics.length, 4)
        assert.strict.equal(sc.pics.every((v) => v.embed !== ''), true)
        assert.strict.equal(sc.nExternalImg, 0)
    })

    it('圖片解析不到(網址不可達): reject並帶w-html2docx列出之來源; 不產出docx、不留中介html', async function() {
        this.timeout(300000)
        let fpMdBad = path.resolve(fd, 'bad.md')
        let fpDocx = path.resolve(fd, 'bad.docx')
        fs.writeFileSync(fpMdBad, '# t\n\n![甲](c.png)\n\n<img src="http://127.0.0.1:1/x.png">\n', 'utf8')
        let n0 = nTmpHtmlOfThisProcess()
        let err = null
        await cvMdToDocx(fpMdBad, fpDocx, { fpInTemp }).catch((e) => {
            err = e
        })
        assert.strict.equal(/^Failed to convert html to docx: code\[1\]:\r?\nunresolved linked picture: http:\/\/127\.0\.0\.1:1\/x\.png\r?\nerror: /.test(String(err)), true, String(err))
        assert.strict.equal(fs.existsSync(fpDocx), false)
        assert.strict.equal(nTmpHtmlOfThisProcess(), n0)
    })

    //R-IMG-5: 以檔案給之SVG由w-html2docx於內嵌前檢查內容, 不成為破圖
    it('以檔案給之損壞或不是SVG之.svg: reject並逐一列出來源, 有效者不列入; 不產出docx、不留中介html', async function() {
        this.timeout(300000)
        let fpMdBad = path.resolve(fd, 'badsvg.md')
        let fpDocx = path.resolve(fd, 'badsvg.docx')
        let svg = '<svg xmlns="http://www.w3.org/2000/svg" width="40" height="20"><rect width="40" height="20" fill="#3060c0"/></svg>'
        for (let [fn, v] of [['壞 a.svg', svg.slice(0, 60)], ['b.svg', '<html><body>x</body></html>'], ['good.svg', svg]]) {
            fs.writeFileSync(path.resolve(fd, fn), v, 'utf8')
        }
        fs.writeFileSync(fpMdBad, '# t\n\n![甲](<壞 a.svg>)\n\n![乙](b.svg)\n\n![丙](good.svg)\n', 'utf8')
        let n0 = nTmpHtmlOfThisProcess()
        let err = null
        await cvMdToDocx(fpMdBad, fpDocx, { fpInTemp }).catch((e) => {
            err = e
        })
        let srcs = String(err).match(/^unresolved linked picture: .*$/gm) ?? []
        assert.strict.deepEqual(srcs.map((v) => path.basename(decodeURIComponent(v.trim()).replaceAll('\\', '/'))), ['壞 a.svg', 'b.svg'], String(err))
        assert.strict.equal(fs.existsSync(fpDocx), false)
        assert.strict.equal(nTmpHtmlOfThisProcess(), n0)
    })

})


//轉檔器 htmlToDocx.exe 之取得由 w-html2docx 負責(經 ensureBins, 快取位置為其套件根之 bin-cache 或 W_BIN_CACHE, 不依 cwd), 上層不得以自身規則事前攔截
//預設模板則由 w-html2docx 以 cwd 查找(WHtml2docx.mjs 之 fdSrv)
describe('cvMdToDocx 轉檔器取得失敗與預設模板查找失敗之訊息(不需Word)', function() {

    //check, htmlToDocx.exe僅供Windows, 非Windows時w-html2docx於取得轉檔器前即拒絕
    if (process.platform !== 'win32') {
        return
    }

    let fpInTemp = path.resolve('./src/templates/temp.docx')
    let msgHint = 'w-html2docx resolves its default template from cwd, please run from the project root that contains node_modules/w-html2docx or give fpInTemp'
    let msgHintBin = 'the external executable htmlToDocx.exe of w-html2docx is not available, see the section "外部執行檔" of the README of w-html2docx for W_BIN_CACHE, W_BIN_MIRROR, W_BIN_OFFLINE and WHtml2docx.ensureBins()'

    //轉檔器之取得集中於此(test/tools/binEnsure.mjs, 規則帳本 R-TEST-2): 第2案之子程序真轉檔之隱式取得即命中快取, 不與他檔各自下載;
    //取得失敗(如無法連網下載)時不中斷第1、3案(其不需轉檔器), 第2案之子程序再取一次, 仍失敗則依其既有判定略過(見該案)
    before(async function() {
        this.timeout(BIN_ENSURE_TIMEOUT_MS)
        await ensureHtmlToDocxBin().catch((err) => {
            console.log(`[unit-cvMdToDocx] htmlToDocx.exe could not be obtained in before: ${err}`)
        })
    })

    after(function() {
        fs.rmSync(fdTmpRoot, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    it('轉檔器取不到(離線且快取空)時不於上層中斷, 由w-html2docx之[E_OFFLINE_MISSING]原訊息reject並附README指引, 不產出docx且中介html已清除', function() {
        this.timeout(180000)

        //fdCwd: 以子程序於此cwd啟動, 快取指向空夾並設離線, 使 w-html2docx 之 ensureBins 確定失敗(不需連網)
        let fdCwd = path.resolve(fdTmpRoot, 'binfail')
        let fdCache = path.resolve(fdCwd, 'cache')
        let fpMd = path.resolve(fdCwd, 'in.md')
        let fpDocx = path.resolve(fdCwd, 'out.docx')
        fs.rmSync(fdCwd, { recursive: true, force: true })
        fs.mkdirSync(fdCache, { recursive: true })
        fs.writeFileSync(fpMd, '# 轉檔器取不到\n\n段落', 'utf8')

        let script = [
            `import fs from 'fs'`,
            `import os from 'os'`,
            `let m = await import(process.env.T_MOD)`,
            `let err = null`,
            `await m.default(process.env.T_MD, process.env.T_DOCX, { fpInTemp: process.env.T_TEMP }).catch((e) => { err = e })`,
            `let nHtml = fs.readdirSync(os.tmpdir()).filter((v) => v.startsWith('wmd2docx_' + process.pid + '.')).length`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ err, nHtml }))`,
            `process.exit(0)`,
        ].join('\n')
        let env = {
            ...process.env,
            W_BIN_CACHE: fdCache,
            W_BIN_OFFLINE: '1',
            T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href,
            T_MD: fpMd,
            T_DOCX: fpDocx,
            T_TEMP: fpInTemp,
        }
        delete env.W_BIN_MIRROR
        let out = execFileSync(process.execPath, ['--input-type=module', '-e', script], { cwd: fdCwd, env, windowsHide: true, encoding: 'utf8' })
        let { err, nHtml } = JSON.parse(out.split('@@RESULT@@')[1])

        //由 w-html2docx 之 ensureBins 拒絕(帶錯誤碼), 非上層事前檢查; 原訊息保留並附指引
        assert.strict.equal(/^Failed to convert html to docx: \[E_OFFLINE_MISSING\] /.test(String(err)), true, String(err))
        assert.strict.equal(String(err).endsWith(` (${msgHintBin})`), true, String(err))
        assert.strict.equal(fs.existsSync(fpDocx), false)
        //清理路徑: 未指定fpOutHtml時中介html於失敗時亦刪除
        assert.strict.equal(nHtml, 0)
    })

    it('於不含node_modules/w-html2docx之cwd啟動且給fpInTemp時, 轉檔器之取得與cwd無關: 有Word則轉檔成功; 無Word則由轉檔器以離開碼1回報原因', function() {
        this.timeout(180000)

        //fdCwd: 以子程序於此cwd啟動(其下無 src/ 與 node_modules/), 轉檔器位置依 w-html2docx 套件根(快取), 與 cwd 無關
        let fdCwd = path.resolve(fdTmpRoot, 'nocwdbin')
        let fpMd = path.resolve(fdCwd, 'in.md')
        let fpDocx = path.resolve(fdCwd, 'out.docx')
        fs.rmSync(fdCwd, { recursive: true, force: true })
        fs.mkdirSync(fdCwd, { recursive: true })
        fs.writeFileSync(fpMd, '# 轉檔器與cwd無關\n\n段落', 'utf8')

        let script = [
            `let m = await import(process.env.T_MOD)`,
            `let err = null`,
            `let r = null`,
            `await m.default(process.env.T_MD, process.env.T_DOCX, { fpInTemp: process.env.T_TEMP }).then((v) => { r = v }).catch((e) => { err = e })`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ err, size: r ? r.sizeDocx : null }))`,
            `process.exit(0)`,
        ].join('\n')
        let out = execFileSync(process.execPath, ['--input-type=module', '-e', script], {
            cwd: fdCwd,
            env: { ...process.env, T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href, T_MD: fpMd, T_DOCX: fpDocx, T_TEMP: fpInTemp },
            windowsHide: true,
            encoding: 'utf8',
            timeout: 170000,
        })
        let { err, size } = JSON.parse(out.split('@@RESULT@@')[1])

        //轉檔器取得失敗(如無法連網下載)時僅能確認錯誤帶ensureBins之錯誤碼, 無法確認後續行為
        if (/^Failed to convert html to docx: \[E_[A-Z_]+\] /.test(String(err))) {
            console.log(`[unit-cvMdToDocx] htmlToDocx.exe could not be obtained, skip: ${err}`)
            this.skip()
        }

        //取得後續行轉檔: 有Word則產出docx; 無Word則 w-html2docx(≥1.0.29) 以離開碼1 reject 並帶轉檔器回報之原因
        //(其 srcPython/說明.txt 第9點: `error: com_error: (-2147221005, …)` 為Word未安裝), 本層加前綴後原樣傳出, 非轉檔器缺檔
        if (err === null) {
            assert.strict.equal(size, fs.statSync(fpDocx).size)
            assert.strict.equal(size > 0, true)
        }
        else {
            assert.strict.equal(hasWord(), false, `conversion failed although Word is available: ${err}`)
            assert.strict.equal(/^Failed to convert html to docx: code\[1\]:\r?\nerror: com_error: /.test(String(err)), true, String(err))
        }
    })

    it('於不含node_modules/w-html2docx之cwd啟動且未給fpInTemp時, 保留w-html2docx原訊息並附cwd提示', function() {
        this.timeout(180000)

        //fdCwd: 以子程序於此cwd啟動, w-html2docx於模組載入時以cwd查找預設模板, 查無即拒絕(WHtml2docx.mjs, 早於取得轉檔器)
        let fdCwd = path.resolve(fdTmpRoot, 'wrongcwd')
        let fpMd = path.resolve(fdCwd, 'in.md')
        let fpDocx = path.resolve(fdCwd, 'out.docx')
        fs.rmSync(fdCwd, { recursive: true, force: true })
        fs.mkdirSync(fdCwd, { recursive: true })
        fs.writeFileSync(fpMd, '# 錯誤工作目錄\n\n段落', 'utf8')

        let script = [
            `import(process.env.T_MOD).then(async (m) => {`,
            `    let err = null`,
            `    await m.default(process.env.T_MD, process.env.T_DOCX).catch((e) => { err = e })`,
            `    process.stdout.write('@@RESULT@@' + JSON.stringify({ err }))`,
            `})`,
        ].join('\n')
        let out = execFileSync(process.execPath, ['--input-type=module', '-e', script], {
            cwd: fdCwd,
            env: {
                ...process.env,
                T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href,
                T_MD: fpMd,
                T_DOCX: fpDocx,
            },
            windowsHide: true,
            encoding: 'utf8',
        })
        let { err } = JSON.parse(out.split('@@RESULT@@')[1])

        //原訊息保留, 並附cwd與執行位置提示
        let prefix = 'Failed to convert html to docx: can not find folder for tmp.docx (cwd='
        assert.strict.equal(String(err).startsWith(prefix), true, String(err))
        assert.strict.equal(String(err).toLowerCase().includes(`(cwd=${fdCwd.toLowerCase()}, `), true, String(err))
        assert.strict.equal(String(err).endsWith(`, ${msgHint})`), true, String(err))
    })

})


//轉檔後處理(圖名表名同頁、添加目錄)之接線、略過與失敗清理: 子程序內以假轉檔器取代 w-html2docx(將固定 docx 複製至輸出位置), 不需 Word
describe('cvMdToDocx 轉檔後處理(假轉檔器, 不需Word)', function() {

    //check, 轉檔與目錄添加僅支援 Windows
    if (process.platform !== 'win32') {
        return
    }

    let { heading, body, pic, capFig, capTab, capTabPlain, table, cover } = parts
    let fdTmp = path.resolve(fdTmpRoot, 'post')
    let fpMd = path.resolve(fdTmp, 'in.md')
    let fpNoHead = path.resolve(fdTmp, 'fixture-nohead.docx')
    let fpWord = path.resolve(fdTmp, 'fixture-word.docx')
    let fpFig = path.resolve(fdTmp, 'fixture-fig.docx') //含圖(僅結構標記, 不可交 Word)與表, 無標題
    let fpNotDocx = path.resolve(fdTmp, 'fixture-notdocx.docx')
    let script = [
        `import fs from 'fs'`,
        `let m = await import(process.env.T_MOD)`,
        `let r = null, err = null`,
        `process.env.SystemRoot = process.env.T_SYSROOT || process.env.SystemRoot`,
        `await m.default(process.env.T_MD, process.env.T_DOCX, JSON.parse(process.env.T_OPT)).then((v) => { r = v }).catch((e) => { err = e })`,
        `process.stdout.write('@@RESULT@@' + JSON.stringify({ r, err, exists: fs.existsSync(process.env.T_DOCX) }))`,
    ].join('\n')
    let conv = (fpFixture, name, opt, envMore = {}) => {
        let fpDocx = path.resolve(fdTmp, `${name}.docx`)
        let res = runWithFakeHtml2docx(script, {
            fpDocx: fpFixture,
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href,
                T_MD: fpMd,
                T_DOCX: fpDocx,
                T_OPT: JSON.stringify(opt),
                ...envMore,
            },
        })
        return { ...res, fpDocx }
    }

    before(function() {
        fs.mkdirSync(fdTmp, { recursive: true })
        fs.writeFileSync(fpMd, '# 標題\n\n內容', 'utf8')
        fs.writeFileSync(fpNoHead, buildDocx(cover() + body('沒有標題')))
        fs.writeFileSync(fpWord, buildDocx(cover() + heading('第一章 緒論', 0, { pb: true }) + body('內容。') + capTab('表1 參數一覽') + table() + heading('第二章 方法', 0, { pb: true }) + body('內容。')))
        fs.writeFileSync(fpFig, buildDocx(cover() + body('前文。') + pic() + capFig('圖1 系統架構') + capTabPlain('表1 參數一覽') + table()))
        fs.writeFileSync(fpNotDocx, 'not a docx')
    })

    after(function() {
        fs.rmSync(fdTmpRoot, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    it('toc未給、false或非true與物件之值時不添加目錄, 結果無toc', function() {
        this.timeout(180000)
        for (let [name, opt] of [['none', {}], ['false', { toc: false }], ['str', { toc: 'true' }]]) {
            let res = conv(fpWord, name, opt)
            assert.strict.equal(res.err, null, String(res.err))
            assert.strict.equal(res.r.toc, undefined, name)
            assert.strict.equal(fs.readFileSync(res.fpDocx).equals(fs.readFileSync(fpWord)), true, name) //未經改寫
        }
    })

    it('文件無標題時略過: 結果之toc僅含skip與ms, docx保留', function() {
        this.timeout(180000)
        let res = conv(fpNoHead, 'nohead', { toc: true })
        assert.strict.equal(res.err, null, String(res.err))
        assert.strict.deepEqual(Object.keys(res.r.toc), ['skip', 'ms'])
        assert.strict.equal(res.r.toc.skip, 'no heading (paragraph with an outline level) is found, the TOC is not added')
        assert.strict.equal(res.exists, true)
        assert.strict.equal(res.r.sizeDocx, fs.statSync(res.fpDocx).size)
    })

    it('添加目錄失敗(前提不符)時不產出docx而reject', function() {
        this.timeout(180000)
        let res = conv(fpWord, 'badstyle', { toc: { headStyles: ['報告目錄標題'] } })
        assert.strict.equal(res.r, null)
        assert.strict.equal(res.err, 'Failed to add the TOC: Failed to prepare the TOC: the template has a style named "報告目錄標題" that is not bold, please specify another name with headStyles')
        assert.strict.equal(res.exists, false)
    })

    it('無Word時: Word更新失敗之原因可讀, 不產出docx而reject', function() {
        this.timeout(180000)
        if (hasWord()) {
            console.log('[unit-cvMdToDocx] Microsoft Word is available, the no-Word failure path is covered by the real conversion tests')
            this.skip()
        }
        let res = conv(fpWord, 'noword', { toc: true })
        assert.strict.equal(res.r, null)
        assert.strict.equal(/^Failed to add the TOC: Word failed to update the fields: /.test(String(res.err)), true, String(res.err))
        assert.strict.equal(String(res.err).includes(String.fromCharCode(0xFFFD)), false, String(res.err)) //以 utf-8 解碼系統字碼頁之原因會含 U+FFFD
        assert.strict.equal(res.exists, false)
    })

    it('powershell.exe無法啟動(系統資料夾下沒有)時: Word更新失敗之原因為spawn[…], 不產出docx而reject, 不嘗試其他腳本檔', function() {
        this.timeout(180000)
        //以系統資料夾下之完整路徑啟動, 故以不存在之系統資料夾使其找不到; 子行程啟動後才改, 因node本身之啟動須用到系統資料夾
        let res = conv(fpWord, 'nops', { toc: true }, { T_SYSROOT: path.resolve(fdTmp, 'nosys') })
        assert.strict.equal(res.r, null)
        assert.strict.equal(/^Failed to add the TOC: Word failed to update the fields: spawn\[[A-Z]+\]:/.test(String(res.err)), true, String(res.err))
        assert.strict.equal(res.exists, false)
    })

    it('README之TOC節: 述明以PowerShell 5.1經COM驅動Word、腳本不落地, 不再提updateDocxToc.vbs與cscript', function() {
        let readme = fs.readFileSync('./README.md', 'utf8')
        for (let phrase of ['PowerShell 5.1', 'powershell.exe', 'EncodedCommand', 'Microsoft Word']) {
            assert.strict.equal(readme.includes(phrase), true, `README: ${phrase}`)
        }
        for (let phrase of ['updateDocxToc.vbs', 'cscript', 'ObfusScript']) {
            assert.strict.equal(readme.includes(phrase), false, `README should not mention: ${phrase}`)
        }
    })

    it('keepCaption: 圖名表名與其圖表同頁, 結果含統計, docx經改寫且不留暫存檔', function() {
        this.timeout(180000)
        let res = conv(fpFig, 'keep', { keepCaption: true })
        assert.strict.equal(res.err, null, String(res.err))
        let k = res.r.keepCaption
        assert.strict.equal(typeof k.ms, 'number')
        delete k.ms
        assert.strict.deepEqual(k, { figs: 1, tabs: 1, keepNext: 2, keepLines: 2, changed: true, warns: [] })
        assert.strict.equal(res.r.sizeDocx, fs.statSync(res.fpDocx).size)
        let ps = listParas(readPart(new Uint8Array(fs.readFileSync(res.fpDocx)), 'word/document.xml'))
        let i = ps.findIndex((p) => p.text === '圖1 系統架構')
        assert.strict.deepEqual([ps[i - 1].hasPic, ps[i - 1].keepNext, ps[i].keepLines], [true, true, true])
        assert.strict.deepEqual(fs.readdirSync(fdTmp).filter((v) => v.endsWith('.tmp')), [])
    })

    it('keepCaption未給、false或非true與物件之值時不處理, docx未經改寫且結果無keepCaption', function() {
        this.timeout(180000)
        for (let [name, opt] of [['knone', {}], ['kfalse', { keepCaption: false }], ['kstr', { keepCaption: 'true' }]]) {
            let res = conv(fpFig, name, opt)
            assert.strict.equal(res.err, null, String(res.err))
            assert.strict.equal(res.r.keepCaption, undefined, name)
            assert.strict.equal(fs.readFileSync(res.fpDocx).equals(fs.readFileSync(fpFig)), true, name)
        }
    })

    it('keepCaption而文件無圖名表名時不改寫檔案', function() {
        this.timeout(180000)
        let res = conv(fpNoHead, 'knocap', { keepCaption: true })
        assert.strict.equal(res.err, null, String(res.err))
        assert.strict.equal(res.r.keepCaption.changed, false)
        assert.strict.equal(fs.readFileSync(res.fpDocx).equals(fs.readFileSync(fpNoHead)), true)
    })

    it('keepCaption與toc並用而文件無標題: 目錄略過, 同頁照常套用', function() {
        this.timeout(180000)
        let res = conv(fpFig, 'kboth', { keepCaption: true, toc: true })
        assert.strict.equal(res.err, null, String(res.err))
        assert.strict.equal(res.r.toc.skip, 'no heading (paragraph with an outline level) is found, the TOC is not added')
        assert.strict.deepEqual([res.r.keepCaption.changed, res.r.keepCaption.keepNext], [true, 2])
    })

    it('keepCaption處理失敗(非docx)時不產出docx而reject', function() {
        this.timeout(180000)
        let res = conv(fpNotDocx, 'kbad', { keepCaption: true })
        assert.strict.equal(res.r, null)
        assert.strict.equal(/^Failed to keep the captions with their figures and tables: /.test(String(res.err)), true, String(res.err))
        assert.strict.equal(res.exists, false)
    })

    it('imgHeightReserveLines: 未給時以4傳予w-html2docx, 給數字、null或其他值原樣傳下(由w-html2docx判斷), 呼叫端之optHtml2docx不被改動', function() {
        this.timeout(180000)
        //cases: 依序為 opt 未給 optHtml2docx、空物件、僅含他鍵、6、0、null、-1、'x'、optHtml2docx 非物件、鍵存在而值為 undefined
        let scriptOpt = [
            `let m = await import(process.env.T_MOD)`,
            `let cases = [undefined, {}, { imgRatioWidthMax: 0.5 }, { imgHeightReserveLines: 6 }, { imgHeightReserveLines: 0 }, { imgHeightReserveLines: null }, { imgHeightReserveLines: -1 }, { imgHeightReserveLines: 'x' }, 'str', { imgHeightReserveLines: undefined }]`,
            `let snap = JSON.stringify(cases)`,
            `for (let o of cases) { await m.default(process.env.T_MD, process.env.T_DOCX, o === undefined ? {} : { optHtml2docx: o }) }`,
            `let opts = globalThis.fakeHtml2docxOpts`,
            `let kept = Object.hasOwn(cases[9], 'imgHeightReserveLines') && cases[9].imgHeightReserveLines === undefined`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ got: opts.map((v) => v.imgHeightReserveLines), other: opts[2].imgRatioWidthMax, unchanged: JSON.stringify(cases) === snap && kept }))`,
        ].join('\n')
        let res = runWithFakeHtml2docx(scriptOpt, {
            fpDocx: fpNoHead,
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href,
                T_MD: fpMd,
                T_DOCX: path.resolve(fdTmp, 'reserve.docx'),
            },
        })
        assert.strict.deepEqual(res.got, [4, 4, 4, 6, 0, null, -1, 'x', 4, 4])
        assert.strict.equal(res.other, 0.5) //其餘設定照傳
        assert.strict.equal(res.unchanged, true)
    })

    //中介html恆以本機路徑引用圖(imgConvertToBase64恆為false, 置於optMd2html展開之後, 呼叫端給true亦不採用), 不需Word即可由假轉檔器所收之html驗證
    it('optMd2html給imgConvertToBase64:true亦不得使中介html內嵌base64(傳予w-html2docx之html無data:圖)', function() {
        this.timeout(180000)
        let fpMdImg = path.resolve(fdTmp, 'img.md')
        fs.writeFileSync(path.resolve(fdTmp, 'p.png'), Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64'))
        fs.writeFileSync(fpMdImg, '# 圖\n\n![甲](p.png)\n', 'utf8')
        let scriptImg = [
            `let m = await import(process.env.T_MOD)`,
            `await m.default(process.env.T_MD, process.env.T_DOCX, { optMd2html: { imgConvertToBase64: true } })`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ html: globalThis.fakeHtml2docxHtml[0] }))`,
        ].join('\n')
        let res = runWithFakeHtml2docx(scriptImg, {
            fpDocx: fpNoHead,
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href,
                T_MD: fpMdImg,
                T_DOCX: path.resolve(fdTmp, 'img.docx'),
            },
        })
        assert.strict.equal(/<img\b/.test(res.html), true) //圖確實有引用
        assert.strict.equal(res.html.includes('data:'), false)
    })

    it('w-html2docx失敗訊息之提示: 以[E_xxx]開頭(轉檔器取不到)附README指引; can not find folder for tmp.docx附cwd與預設模板提示; 其餘(含圖片解析不到)原樣傳出', function() {
        this.timeout(180000)
        let hintBin = ' (the external executable htmlToDocx.exe of w-html2docx is not available, see the section "外部執行檔" of the README of w-html2docx for W_BIN_CACHE, W_BIN_MIRROR, W_BIN_OFFLINE and WHtml2docx.ensureBins())'
        let hintTemp = `, w-html2docx resolves its default template from cwd, please run from the project root that contains node_modules/w-html2docx or give fpInTemp)`
        let msgUnres = 'code[1]:\nunresolved linked picture: C:/x/a.png\nerror: LinkedPictureError: 1 linked picture(s) can not be embedded since Word can not resolve their source(see stderr)'
        let cases = [
            ['[E_OFFLINE_MISSING] fsEnsureBins[w-html2docx]: offline, 1 external executable file(s) are not in the cache or the mirror', (m) => `${m}${hintBin}`],
            ['[E_HASH_MISMATCH] fsEnsureBins[w-html2docx] file[htmlToDocx.exe] from github: sha256 mismatch', (m) => `${m}${hintBin}`],
            ['[E_NETWORK] fsEnsureBins[w-html2docx] file[htmlToDocx.exe] from github: fetch failed', (m) => `${m}${hintBin}`],
            ['can not find folder for tmp.docx', (m) => `${m} (cwd=${path.resolve()}${hintTemp}`],
            [msgUnres, (m) => m],
            ['code[1]:\nerror: com_error: (-2147221005, 無效的類別字串)', (m) => m],
            ['fpInTemp[x.docx] does not exist', (m) => m],
            ['x [E_OFFLINE_MISSING] y', (m) => m], //錯誤碼非位於開頭者不附
        ]
        for (let [msg, exp] of cases) {
            let res = runWithFakeHtml2docx(`let m = await import(process.env.T_MOD)\nlet err = null\nawait m.default(process.env.T_MD, process.env.T_DOCX, {}).catch((e) => { err = e })\nprocess.stdout.write('@@RESULT@@' + JSON.stringify({ err }))`, {
                reject: msg,
                env: {
                    T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href,
                    T_MD: fpMd,
                    T_DOCX: path.resolve(fdTmp, 'hint.docx'),
                },
            })
            assert.strict.equal(res.err, `Failed to convert html to docx: ${exp(msg)}`, msg)
        }
    })

    it('keepCaption: 轉出之docx超過2 GiB(fs.readFileSync上限)時, 讀檔前以指出原因之訊息reject且不產出docx, 行程不中止', function() {
        this.timeout(180000)
        let res = runWithFakeHtml2docx(script, {
            size: 2 ** 31, //稀疏檔, 不實寫
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href,
                T_MD: fpMd,
                T_DOCX: path.resolve(fdTmp, 'big-keep.docx'),
                T_OPT: JSON.stringify({ keepCaption: true }),
            },
        })
        assert.strict.equal(res.r, null)
        assert.strict.equal(res.err, 'Failed to keep the captions with their figures and tables: docx is too large to be read into memory in one piece (2147483648 bytes, over the limit of 2147483647 bytes = 2 GiB)')
        assert.strict.equal(res.exists, false)
    })

    it('toc: 轉出之docx超過2 GiB(fs.readFileSync上限)時, 讀檔前以指出原因之訊息reject且不產出docx, 行程不中止', function() {
        this.timeout(180000)
        let res = runWithFakeHtml2docx(script, {
            size: 2 ** 31, //稀疏檔, 不實寫
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href,
                T_MD: fpMd,
                T_DOCX: path.resolve(fdTmp, 'big-toc.docx'),
                T_OPT: JSON.stringify({ toc: true }),
            },
        })
        assert.strict.equal(res.r, null)
        assert.strict.equal(res.err, 'Failed to add the TOC: Failed to prepare the TOC: docx is too large to be read into memory in one piece (2147483648 bytes, over the limit of 2147483647 bytes = 2 GiB)')
        assert.strict.equal(res.exists, false)
    })

    //dspec V4、K9: 只讀opt之自有屬性(原型上之同名鍵不採用), 讀取拋錯之鍵視為未給
    it('opt之鍵只讀自有屬性; 讀取拋錯之鍵視為未給', function() {
        this.timeout(180000)
        let scriptOpt = [
            `import fs from 'fs'`,
            `let m = await import(process.env.T_MOD)`,
            `let out = []`,
            `let run = async (opt, k, v) => {`,
            `    globalThis.fakeHtml2docxOpts = []`,
            `    if (k) { Object.defineProperty(Object.prototype, k, { value: v, enumerable: false, configurable: true, writable: true }) }`, //不可列舉: 相依套件以for-in走訪物件
            `    let r = null, err = null`,
            `    try { r = await m.default(process.env.T_MD, process.env.T_DOCX, opt) } catch (e) { err = String(e) }`,
            `    finally { if (k) { delete Object.prototype[k] } }`,
            `    out.push({ err, hasKeep: r !== null && Object.hasOwn(r, 'keepCaption'), hasToc: r !== null && Object.hasOwn(r, 'toc'), hasHtml: r !== null && Object.hasOwn(r, 'fpOutHtml'), hasTemp: globalThis.fakeHtml2docxOpts.length === 1 && Object.hasOwn(globalThis.fakeHtml2docxOpts[0], 'fpInTemp') })`,
            `}`,
            `await run({}, 'fpInTemp', 'Z:/zz-nope.docx')`,
            `await run({}, 'keepCaption', true)`,
            `await run({}, 'toc', true)`,
            `await run({}, 'fpOutHtml', process.env.T_PROTO_HTML)`,
            `await run({ get optMd2html() { throw new Error('x') }, get optHtml2docx() { throw new Error('x') }, get fpInTemp() { throw new Error('x') }, get keepCaption() { throw new Error('x') }, get toc() { throw new Error('x') } })`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ out, wrote: fs.existsSync(process.env.T_PROTO_HTML) }))`,
        ].join('\n')
        let res = runWithFakeHtml2docx(scriptOpt, {
            fpDocx: fpFig,
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href,
                T_MD: fpMd,
                T_DOCX: path.resolve(fdTmp, 'own.docx'),
                T_PROTO_HTML: path.resolve(fdTmp, 'proto.html'),
            },
        })
        let ok = { err: null, hasKeep: false, hasToc: false, hasHtml: false, hasTemp: false }
        assert.strict.deepEqual(res.out, [ok, ok, ok, ok, ok])
        assert.strict.equal(res.wrote, false)
    })

})
