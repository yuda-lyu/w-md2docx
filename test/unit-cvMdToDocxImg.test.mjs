import fs from 'fs'
import path from 'path'
import { pathToFileURL } from 'url'
import assert from 'assert'
import cvMdToDocx from '../src/cvMdToDocx.mjs'
import runWithFakeHtml2docx from './tools/fakeHtml2docx.mjs'
import { mkFixture, imgSrcs, nTmpHtmlOfThisProcess } from './tools/docxImg.mjs'
import { genTallPng } from './tools/imgFixture.mjs'


//cvMdToDocx之圖片處理(不需Word): 中介html一律以本機絕對路徑引用圖(不內嵌base64), 缺圖於md轉html階段reject
//  (md2html 1.1.12 imgConvertToBase64:false 寫反斜線絕對路徑並於缺圖時reject; 圖內嵌於docx之實轉測試見 unit-cvMdToDocx.test.mjs
//  之〈圖片內嵌於docx〉, 因 Word 不可跨 mocha 平行行程同時調用, 凡調用 Word 之測試併於該檔依序執行)
let fdTmpRoot = path.resolve('./test/_tmp/unit-cvMdToDocxImg')


describe('cvMdToDocx 中介html以本機絕對路徑引用圖(假轉檔器, 不需Word)', function() {

    //check, 假轉檔器掛鉤僅支援Windows
    if (process.platform !== 'win32') {
        return
    }

    let fd = path.resolve(fdTmpRoot, 'fake')
    let fpMd = path.resolve(fd, 'in.md')
    let fpFixture = path.resolve(fd, 'fixture.docx')

    //run: 子程序內(假轉檔器取代w-html2docx)呼叫cvMdToDocx, 回傳 { r, err, seen(假轉檔器所收之中介html) }
    let run = (opt) => {
        let script = [
            `let m = await import(process.env.T_MOD)`,
            `let r = null, err = null`,
            `await m.default(process.env.T_MD, process.env.T_DOCX, JSON.parse(process.env.T_OPT)).then((v) => { r = v }).catch((e) => { err = e })`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ r, err, seen: globalThis.fakeHtml2docxHtml || [] }))`,
        ].join('\n')
        return runWithFakeHtml2docx(script, {
            fpDocx: fpFixture,
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href,
                T_MD: fpMd,
                T_DOCX: path.resolve(fd, 'out.docx'),
                T_OPT: JSON.stringify(opt),
            },
        })
    }

    before(function() {
        fs.mkdirSync(fd, { recursive: true })
        mkFixture(fd)
        fs.writeFileSync(fpFixture, 'fake docx')
        fs.writeFileSync(fpMd, [
            '# 圖片路徑',
            '',
            '![甲](<圖 資料夾/a.png>)',
            '',
            '<img src="圖 資料夾/b.png" alt="乙">',
            '',
            '![丙](c.png)',
            '',
            '![丁](cocktail.svg)',
            '',
            '<img src="https://example.com/x.png" alt="網址圖">',
            '',
        ].join('\n'), 'utf8')
    })

    after(function() {
        fs.rmSync(fdTmpRoot, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    //本機圖之預期絕對路徑(html內順序依w-md2html, 故以排序後集合比對)
    let expected = () => [
        path.resolve(fd, '圖 資料夾', 'a.png'),
        path.resolve(fd, '圖 資料夾', 'b.png'),
        path.resolve(fd, 'c.png'),
        path.resolve(fd, 'cocktail.svg'),
    ].sort()

    it('中介html不內嵌base64: 本機圖(md語法圖與原始<img>, 路徑含中文與空白)皆為存在之反斜線絕對路徑, 網址圖原樣', function() {
        this.timeout(180000)
        let res = run({})
        assert.strict.equal(res.err, null)
        assert.strict.equal(res.seen.length, 1)
        let html = res.seen[0]
        assert.strict.equal(html.includes('data:'), false)
        let srcs = imgSrcs(html)
        assert.strict.equal(srcs.length, 5)
        let locals = srcs.filter((v) => !v.startsWith('https://'))
        assert.strict.equal(locals.every((v) => /^[A-Za-z]:\\/.test(v) && fs.existsSync(v)), true, locals.join(' | '))
        assert.strict.deepEqual([...locals].sort(), expected())
        assert.strict.deepEqual(srcs.filter((v) => v.startsWith('https://')), ['https://example.com/x.png'])
    })

    it('optMd2html給imgConvertToBase64:true亦不得覆寫(中介html仍無base64), 其餘md2html設定照傳', function() {
        this.timeout(180000)
        let res = run({ optMd2html: { imgConvertToBase64: true, imgWidthMax: '123px' } })
        assert.strict.equal(res.err, null)
        let html = res.seen[0]
        assert.strict.equal(html.includes('data:'), false)
        assert.strict.deepEqual(imgSrcs(html).filter((v) => !v.startsWith('https://')).sort(), expected())
        assert.strict.equal(/max-width:\s*123px/.test(html), true)
    })

    it('fpOutHtml另存之中介html與交予轉檔器者相同(供Word之中介檔, 以本機絕對路徑引用圖, 不自足)', function() {
        this.timeout(180000)
        let fpOutHtml = path.resolve(fd, 'keep.html')
        let res = run({ fpOutHtml })
        assert.strict.equal(res.err, null)
        assert.strict.equal(res.r.fpOutHtml, fpOutHtml)
        let kept = fs.readFileSync(fpOutHtml, 'utf8')
        assert.strict.equal(kept, res.seen[0])
        assert.strict.equal(kept.includes('data:'), false)
        assert.strict.equal(res.r.sizeHtml, fs.statSync(fpOutHtml).size)
    })

    //規則帳本 R-IMG-5
    it('以data:網址給之SVG圖改為引用檔案後才交予轉檔器(各種編碼寫法), 相同者只寫一份, data:之PNG不變; 另存之html與sizeHtml不變; 轉檔成功與失敗後暫存檔皆刪除', function() {
        this.timeout(180000)
        let svg = (k) => `<svg xmlns="http://www.w3.org/2000/svg" width="12" height="6"><desc>甲&amp;${k}</desc></svg>`
        let b64 = (k) => Buffer.from(svg(k), 'utf8').toString('base64')
        let png = genTallPng(4, 4, 7).toString('base64')
        let uris = [
            `data:image/svg+xml;base64,${b64('1')}`,
            `data:image/svg+xml,${encodeURIComponent(svg('2'))}`,
            `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg('3'))}`,
            `data:image/svg+xml;utf8,${svg('4').replace(/"/g, '\'')}`,
            `data:image/svg+xml;charset=utf-8;base64,${b64('5')}`,
        ]
        let fpMdSvg = path.resolve(fd, 'data-svg.md')
        fs.writeFileSync(fpMdSvg, [
            '# t',
            '',
            ...uris.flatMap((v) => [`<img alt="a>b" src="${v.replace(/&/g, '&amp;')}">`, '']),
            `![再一次](${uris[0]})`,
            '',
            `<img src="data:image/png;base64,${png}">`,
            '',
            '![檔案](cocktail.svg)',
            '',
        ].join('\n'), 'utf8')
        let script = [
            `import os from 'os'`,
            `let { default: fs } = await import('node:fs')`,
            `let m = await import(process.env.T_MOD)`,
            `let left = () => fs.readdirSync(os.tmpdir()).filter((v) => v.startsWith('wmd2docx_' + process.pid + '.'))`,
            `let r = null, err = null`,
            `await m.default(process.env.T_MD, process.env.T_DOCX, { fpOutHtml: process.env.T_HTML }).then((v) => { r = v }, (e) => { err = e })`,
            `let left1 = left()`,
            `process.env.FAKE_HTML2DOCX_REJECT = 'zz'`,
            `let err2 = null`,
            `await m.default(process.env.T_MD, process.env.T_DOCX).catch((e) => { err2 = e })`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ r, err, err2, left1, left2: left(), html: globalThis.fakeHtml2docxHtml, imgs: globalThis.fakeHtml2docxImgs }))`,
        ].join('\n')
        let fpOutHtml = path.resolve(fd, 'data-svg.html')
        let res = runWithFakeHtml2docx(script, {
            fpDocx: fpFixture,
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href,
                T_MD: fpMdSvg,
                T_DOCX: path.resolve(fd, 'data-svg.docx'),
                T_HTML: fpOutHtml,
            },
        })
        assert.strict.equal(res.err, null)
        assert.strict.equal(res.err2, 'Failed to convert html to docx: zz')
        assert.strict.equal(res.html[0].includes('data:image/svg'), false)
        assert.strict.equal(res.html[0].includes(`src="data:image/png;base64,${png}"`), true)
        let text = (v) => Buffer.from(v.b64, 'base64').toString('utf8')
        let imgs = res.imgs[0]
        assert.strict.equal(imgs.length, 7)
        let tmps = imgs.filter((v) => path.basename(v.src).startsWith('wmd2docx_'))
        assert.strict.equal(tmps.every((v) => /\.svg$/.test(v.src)), true)
        assert.strict.equal(new Set(tmps.map((v) => v.src)).size, 5)
        assert.strict.deepEqual(tmps.map(text).sort(), [svg('1'), svg('1'), svg('2'), svg('3'), svg('4').replace(/"/g, '\''), svg('5')].sort())
        assert.strict.equal(imgs.filter((v) => v.src === path.resolve(fd, 'cocktail.svg')).length, 1)
        assert.strict.deepEqual(res.left1, [])
        assert.strict.deepEqual(res.left2, [])
        let kept = fs.readFileSync(fpOutHtml, 'utf8')
        assert.strict.equal(kept.split('data:image/svg+xml').length - 1, 6)
        assert.strict.equal(res.r.sizeHtml, fs.statSync(fpOutHtml).size)
    })

    it('以data:網址給之SVG圖: 只有一張者亦改為引用檔案, 其無法解析者亦reject; 沒有者另存之html即為交予轉檔器之檔', function() {
        this.timeout(180000)
        let svg = '<svg xmlns="http://www.w3.org/2000/svg" width="12" height="6"/>'
        fs.writeFileSync(path.resolve(fd, 'svg-1.md'), `<img src="data:image/svg+xml;base64,${Buffer.from(svg, 'utf8').toString('base64')}">\n`, 'utf8')
        fs.writeFileSync(path.resolve(fd, 'svg-0.md'), '# t\n', 'utf8')
        fs.writeFileSync(path.resolve(fd, 'svg-bad.md'), `<img src="data:image/svg+xml;base64,${Buffer.from('ZZECHO', 'utf8').toString('base64')}">\n`, 'utf8')
        let script = [
            `import path from 'path'`,
            `let m = await import(process.env.T_MOD)`,
            `let errs = []`,
            `for (let k of ['svg-1', 'svg-0', 'svg-bad']) {`,
            `    let at = (ext) => path.resolve(process.env.T_FD, k + ext)`,
            `    await m.default(at('.md'), at('.docx'), { fpOutHtml: at('.html') }).then(() => errs.push(null), (e) => errs.push(e))`,
            `}`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ errs, fpsIn: globalThis.fakeHtml2docxIn, html: globalThis.fakeHtml2docxHtml, imgs: globalThis.fakeHtml2docxImgs }))`,
        ].join('\n')
        let res = runWithFakeHtml2docx(script, {
            fpDocx: fpFixture,
            env: { T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href, T_FD: fd },
        })
        assert.strict.deepEqual(res.errs, [null, null, 'invalid md: 1 SVG picture(s) given as data URIs can not be parsed as SVG'])
        assert.strict.equal(res.html[0].includes('data:'), false)
        assert.strict.deepEqual(res.imgs.map((vs) => vs.map((v) => Buffer.from(v.b64, 'base64').toString('utf8'))), [[svg], []])
        assert.strict.match(path.basename(res.fpsIn[0]), /^wmd2docx_.+\.html$/)
        assert.strict.equal(res.fpsIn[1], path.resolve(fd, 'svg-0.html'))
    })

    it('以data:網址給之SVG圖無法解析者: 不調用轉檔器而reject, 訊息含個數而不含內容, 不產出docx也不留暫存檔', function() {
        this.timeout(180000)
        let ok = '<svg xmlns="http://www.w3.org/2000/svg"/>'
        let bads = ['<svg xmlns="http://www.w3.org/2000/svg"><g>', '', 'ZZECHO', '<svg/>']
        let uri = (v) => `data:image/svg+xml;base64,${Buffer.from(v, 'utf8').toString('base64')}`
        let fpMdBad = path.resolve(fd, 'data-svg-bad.md')
        fs.writeFileSync(fpMdBad, [ok, ...bads, bads[0]].map((v) => `<img src="${uri(v)}">\n`).join('\n'), 'utf8')
        let script = [
            `import os from 'os'`,
            `import fs from 'fs'`,
            `let m = await import(process.env.T_MOD)`,
            `let err = null`,
            `await m.default(process.env.T_MD, process.env.T_DOCX).catch((e) => { err = e })`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ err, n: (globalThis.fakeHtml2docxHtml || []).length, left: fs.readdirSync(os.tmpdir()).filter((v) => v.startsWith('wmd2docx_' + process.pid + '.')) }))`,
        ].join('\n')
        let fpDocx = path.resolve(fd, 'data-svg-bad.docx')
        let res = runWithFakeHtml2docx(script, {
            fpDocx: fpFixture,
            env: { T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href, T_MD: fpMdBad, T_DOCX: fpDocx },
        })
        assert.strict.deepEqual(res, { err: 'invalid md: 4 SVG picture(s) given as data URIs can not be parsed as SVG', n: 0, left: [] })
        assert.strict.equal(fs.existsSync(fpDocx), false)
    })

    it('缺圖(md語法圖與原始<img>併用): 於md轉html階段reject, 訊息列出全部缺圖之絕對路徑; 不產出docx、不留中介html、不寫出另存之html', async function() {
        let fpMdMiss = path.resolve(fd, 'miss.md')
        let fpDocx = path.resolve(fd, 'miss.docx')
        let fpOutHtml = path.resolve(fd, 'miss.html')
        fs.writeFileSync(fpMdMiss, '# t\n\n![甲](<圖 資料夾/a.png>)\n\n![乙](nope1.png)\n\n<img src="沒有 的圖/nope2.png">\n', 'utf8') //甲存在, 不列入
        let n0 = nTmpHtmlOfThisProcess()
        let err = null
        await cvMdToDocx(fpMdMiss, fpDocx, { fpOutHtml }).catch((e) => {
            err = e
        })
        let lines = String(err).split('\n')
        assert.strict.equal(lines[0], 'Failed to convert md to html: 2 image file(s) do not exist:')
        assert.strict.deepEqual(lines.slice(1).sort(), [path.resolve(fd, 'nope1.png'), path.resolve(fd, '沒有 的圖', 'nope2.png')].sort())
        assert.strict.equal(fs.existsSync(fpDocx), false)
        assert.strict.equal(fs.existsSync(fpOutHtml), false)
        assert.strict.equal(nTmpHtmlOfThisProcess(), n0)
    })

    it('缺圖: 單一缺圖之訊息', async function() {
        let fpMdMiss = path.resolve(fd, 'miss1.md')
        fs.writeFileSync(fpMdMiss, '# t\n\n![乙](nope1.png)\n', 'utf8')
        await assert.rejects(cvMdToDocx(fpMdMiss, path.resolve(fd, 'miss1.docx')), (e) => {
            assert.strict.equal(e, `Failed to convert md to html: 1 image file(s) do not exist:\n${path.resolve(fd, 'nope1.png')}`)
            return true
        })
    })

})
