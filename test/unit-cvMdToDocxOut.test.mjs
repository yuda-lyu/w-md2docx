import fs from 'fs'
import path from 'path'
import { pathToFileURL } from 'url'
import assert from 'assert'
import runWithFakeHtml2docx from './tools/fakeHtml2docx.mjs'
import { parts, buildDocx } from './tools/docxFixture.mjs'


//cvMdToDocx之輸出檔(不需Word): 各步驟於同資料夾之暫存檔進行, 全部成功才取代輸出檔; 輸出位置不得與來源md、模板檔、中介html為同一檔
//  以假轉檔器取代w-html2docx, 凡調用Word之測試只置於unit-cvMdToDocx.test.mjs(規則帳本 R-TEST-1)
let fdTmpRoot = path.resolve('./test/_tmp/unit-cvMdToDocxOut')


describe('cvMdToDocx 輸出檔(假轉檔器, 不需Word)', function() {

    //check, 假轉檔器掛鉤僅支援Windows
    if (process.platform !== 'win32') {
        return
    }

    let { body, pic, capFig, cover } = parts
    let fpFig = path.resolve(fdTmpRoot, 'fixture-fig.docx')
    let fpNotDocx = path.resolve(fdTmpRoot, 'fixture-notdocx.docx')
    let fpEmpty = path.resolve(fdTmpRoot, 'fixture-empty.docx')

    before(function() {
        fs.mkdirSync(fdTmpRoot, { recursive: true })
        fs.writeFileSync(fpFig, buildDocx(cover() + pic() + capFig('圖1 系統架構') + body('後文。')))
        fs.writeFileSync(fpNotDocx, 'not a docx')
        fs.writeFileSync(fpEmpty, '')
    })

    after(function() {
        fs.rmSync(fdTmpRoot, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    //run: 於子程序內依序執行多案(每案為程式文字, 內以conv(fpInMd, fpOutDocx, opt)呼叫, 以out.push回報), 夾具置於fd
    let run = (fd, code, opt = {}) => {
        fs.mkdirSync(fd, { recursive: true })
        fs.writeFileSync(path.resolve(fd, 'in.md'), '# 標題\n\n內容', 'utf8')
        let script = [
            `import path from 'path'`,
            `let { default: fs } = await import('node:fs')`,
            `let { default: cvMdToDocx } = await import(process.env.T_MOD)`,
            `let fd = process.env.T_FD, out = []`,
            `let at = (k) => path.resolve(fd, k)`,
            `let ori = { rename: fs.renameSync, lstat: fs.lstatSync, native: fs.realpathSync.native }`,
            `let waits = []`,
            `Atomics.wait = (a, i, v, ms) => { waits.push(ms); return 'timed-out' }`,
            `let conv = async (...a) => { globalThis.fakeHtml2docxOut = []; globalThis.fakeTocFps = []; globalThis.fakeHtml2docxOpts = []; let r = null, err = null; await cvMdToDocx(...a).then((v) => { r = v }, (e) => { err = e instanceof Error ? 'Error: ' + e.message : e }); return { r, err, fpsOut: globalThis.fakeHtml2docxOut, fpsToc: globalThis.fakeTocFps, opts: globalThis.fakeHtml2docxOpts } }`,
            `let text = (fp) => fs.existsSync(fp) ? fs.readFileSync(fp, 'utf8') : null`,
            code,
            `process.stdout.write('@@RESULT@@' + JSON.stringify(out))`,
        ].join('\n')
        return runWithFakeHtml2docx(script, {
            fpDocx: opt.fpDocx || fpFig,
            fakeToc: true,
            cwd: opt.cwd,
            env: { T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href, T_FD: fd, T_NOT: fpNotDocx, T_EMPTY: fpEmpty, T_FIG: fpFig },
        })
    }

    //規則帳本 R-OUT-1
    it('任一步失敗時輸出位置維持原狀(原有之檔不變, 原本沒有者仍沒有), 且不留暫存檔; 全部成功才取代', function() {
        this.timeout(180000)
        let fd = path.resolve(fdTmpRoot, 'steps')
        let code = [
            `fs.writeFileSync(at('miss.md'), '![x](nope.png)')`,
            `let steps = [`,
            `    ['md', 'miss.md', {}, {}],`,
            `    ['convert', 'in.md', {}, { FAKE_HTML2DOCX_REJECT: 'zz' }],`,
            `    ['empty', 'in.md', {}, { FAKE_HTML2DOCX_DOCX: process.env.T_EMPTY }],`,
            `    ['keep', 'in.md', { keepCaption: true }, { FAKE_HTML2DOCX_DOCX: process.env.T_NOT }],`,
            `    ['keep-big', 'in.md', { keepCaption: true }, { FAKE_HTML2DOCX_SIZE: String(2 ** 31) }],`, //稀疏檔, 不實寫
            `    ['toc', 'in.md', { toc: true }, { FAKE_TOC_REJECT: 'zz' }],`,
            `    ['keep-toc', 'in.md', { keepCaption: true, toc: true }, { FAKE_TOC_REJECT: 'zz' }],`,
            `    ['rename', 'in.md', {}, {}],`,
            `    ['ok', 'in.md', {}, {}],`,
            `    ['ok-all', 'in.md', { keepCaption: true, toc: true, fpOutHtml: at('mid.html') }, {}],`,
            `]`,
            `for (let old of [null, 'OLD']) {`,
            `    for (let [name, md, opt, env] of steps) {`,
            `        let fdOut = at((old === null ? 'none-' : 'old-') + name)`,
            `        let fpOut = path.resolve(fdOut, 'a.docx')`,
            `        if (old !== null) { fs.mkdirSync(fdOut); fs.writeFileSync(fpOut, old) }`,
            `        let kp = { ...process.env }`,
            `        Object.assign(process.env, env)`,
            `        let renames = []`,
            `        fs.renameSync = (a, b) => { if (path.resolve(String(b)) === fpOut) { renames.push(String(a)); if (name === 'rename') { throw Object.assign(new Error('EBUSY: ' + b), { code: 'EBUSY' }) } } return ori.rename.call(fs, a, b) }`,
            `        waits.length = 0`,
            `        let o = null`,
            `        try { o = await conv(at(md), fpOut, opt) }`,
            `        finally { fs.renameSync = ori.rename; for (let k of Object.keys(env)) { if (kp[k] === undefined) { delete process.env[k] } else { process.env[k] = kp[k] } } }`,
            `        out.push({ old, name, ...o, fpOut, fdOut, renames, waits: [...waits], now: text(fpOut), size: fs.existsSync(fpOut) ? fs.statSync(fpOut).size : -1, files: fs.existsSync(fdOut) ? fs.readdirSync(fdOut) : [] })`,
            `    }`,
            `}`,
        ].join('\n')
        let msgs = {
            'md': /^Failed to convert md to html: 1 image file\(s\) do not exist:/,
            'convert': /^Failed to convert html to docx: zz$/,
            'empty': /^docx was not generated: /,
            'keep': /^Failed to keep the captions with their figures and tables: /,
            'keep-big': /^Failed to keep the captions with their figures and tables: docx is too large to be read into memory in one piece \(/, //讀檔前即拒
            'toc': /^Failed to add the TOC: zz$/,
            'keep-toc': /^Failed to add the TOC: zz$/,
            'rename': /^Failed to convert html to docx: can not write fpOutDocx$/,
        }
        let rs = run(fd, code)
        assert.strict.equal(rs.length, 20)
        for (let o of rs) {
            let tag = `${o.old} ${o.name}`
            if (msgs[o.name]) {
                assert.strict.equal(o.r, null, tag)
                assert.strict.match(String(o.err), msgs[o.name], tag)
                assert.strict.equal(o.now, o.old, tag)
                assert.strict.deepEqual(o.files, o.old === null ? [] : ['a.docx'], tag)
                assert.strict.deepEqual(o.waits, o.name === 'rename' ? [50, 100, 150, 200, 250, 300, 350, 400, 450] : [], tag) //被占用者於其內重試9次
            }
            else {
                assert.strict.equal(o.err, null, tag)
                assert.strict.deepEqual(o.files, ['a.docx'], tag)
                assert.strict.deepEqual([o.r.fpOutDocx, o.r.sizeDocx], [o.fpOut, o.size], tag)
                assert.strict.equal(o.now.startsWith('PK'), true, tag)
                assert.strict.equal(o.renames.length, 1, tag)
            }
            if (o.fpsOut.length > 0) {
                //轉檔器與目錄處理所收之位置為同資料夾之暫存檔, 副檔名為docx(Word依副檔名開啟)
                let fpTmp = o.fpsOut[0]
                assert.strict.equal(path.dirname(fpTmp), o.fdOut, tag)
                assert.strict.match(path.basename(fpTmp), /^wmd-\w{9}\.docx$/, tag)
                assert.strict.deepEqual(o.fpsToc.every((v) => v === fpTmp) && o.renames.every((v) => v === fpTmp), true, tag)
            }
        }
        assert.strict.deepEqual(rs.filter((o) => o.fpsToc.length > 0).map((o) => o.name), ['toc', 'keep-toc', 'ok-all', 'toc', 'keep-toc', 'ok-all'])
    })

    it('輸出位置為指向檔案之連結時: 取代其所指之檔, 連結維持(暫存檔置於所指之檔旁)', function() {
        this.timeout(180000)
        let fd = path.resolve(fdTmpRoot, 'link')
        //以替身令狀態查詢回報為連結(建立檔案之符號連結須另有權限)
        let code = [
            `fs.mkdirSync(at('real'))`,
            `fs.writeFileSync(at('real/t.docx'), 'OLD')`,
            `let isLnk = (p) => path.resolve(String(p)) === at('lnk.docx')`,
            `fs.lstatSync = (p, ...a) => { let s = ori.lstat.call(fs, isLnk(p) ? at('real/t.docx') : p, ...a); if (isLnk(p)) { s.isFile = () => false; s.isSymbolicLink = () => true } return s }`,
            `fs.realpathSync.native = (p, ...a) => ori.native.call(fs, isLnk(p) ? at('real/t.docx') : p, ...a)`,
            `let statOri = fs.statSync`,
            `fs.statSync = (p, ...a) => statOri.call(fs, isLnk(p) ? at('real/t.docx') : p, ...a)`,
            `let o = await conv(at('in.md'), at('lnk.docx'), { keepCaption: true })`,
            `out.push({ ...o, fd, has: fs.readdirSync(fd), real: fs.readdirSync(at('real')), now: text(at('real/t.docx')).slice(0, 2) })`,
        ].join('\n')
        let [o] = run(fd, code)
        assert.strict.equal(o.err, null)
        assert.strict.equal(o.r.fpOutDocx, path.resolve(fd, 'lnk.docx'))
        assert.strict.deepEqual([o.has.includes('lnk.docx'), o.real, o.now], [false, ['t.docx'], 'PK']) //未於連結處寫出檔案
        assert.strict.equal(path.dirname(o.fpsOut[0]), path.resolve(fd, 'real'))
    })

    it('輸出位置與來源md、模板檔、中介html為同一檔, 或不能寫成檔案時: 於建資料夾與任何寫入之前reject, 各檔不變', function() {
        this.timeout(180000)
        let fd = path.resolve(fdTmpRoot, 'same')
        let fdCwd = path.resolve(fdTmpRoot, 'same-cwd') //另一工作目錄, 其內之src/tmp.docx為w-html2docx依cwd查得之內建模板位置
        fs.mkdirSync(path.resolve(fdCwd, 'src'), { recursive: true })
        fs.writeFileSync(path.resolve(fdCwd, 'src/tmp.docx'), 'DEFAULT TEMPLATE')
        let code = [
            `fs.mkdirSync(at('sub'))`,
            `fs.writeFileSync(at('t.docx'), 'TEMPLATE')`,
            `fs.writeFileSync(at('m.docx'), '# md而副檔名為docx')`,
            `fs.symlinkSync(fd, at('jn'), 'junction')`,
            `let names = ['in.md', 't.docx', 'm.docx', 'x.docx', 'x.html', 'new']`,
            `let snap = () => JSON.stringify([...names.map((k) => text(at(k))), text(path.resolve('src/tmp.docx'))])`,
            `let s0 = snap()`,
            `for (let [md, d, opt] of [`,
            `    ['in.md', 'in.md', {}], ['in.md', 'IN.MD', {}], ['in.md', 'sub/../in.md', {}], ['in.md', 'jn/in.md', {}], ['jn/in.md', 'in.md', {}], ['m.docx', 'm.docx', {}],`,
            `    ['in.md', 'x.docx', { fpOutHtml: at('in.md') }], ['in.md', 'x.docx', { fpOutHtml: at('jn/IN.md') }],`,
            `    ['in.md', 't.docx', { fpInTemp: at('t.docx') }], ['in.md', 'jn/T.docx', { fpInTemp: at('t.docx') }], ['in.md', 'x.docx', { fpInTemp: at('t.docx'), fpOutHtml: at('t.docx') }],`,
            `    ['in.md', 't.docx', { optHtml2docx: { fpInTemp: at('t.docx') } }],`,
            `    ['in.md', path.resolve('src/tmp.docx'), {}],`,
            `    ['in.md', 'x.html', { fpOutHtml: at('x.html') }], ['in.md', 'new/x.docx', { fpOutHtml: at('new/X.docx') }],`,
            `    ['in.md', 'sub', {}], ['in.md', 't.docx/a.docx', {}],`,
            `]) {`,
            `    let o = await conv(at(md), at(d), opt)`,
            `    out.push([o.err, o.fpsOut.length, snap() === s0])`,
            `}`,
            `let o = await conv(at('m.docx'), at('ok.docx'), { fpInTemp: at('t.docx'), fpOutHtml: at('ok.html') })`,
            `out.push([o.err, o.fpsOut.length, snap() === s0])`,
            `fs.rmdirSync(at('jn'))`,
        ].join('\n')
        let same = (a, b) => [`invalid ${a}: must not be the same file as ${b}`, 0, true]
        let notFile = ['invalid fpOutDocx: must be a file or not exist', 0, true]
        let rs = run(fd, code, { cwd: fdCwd })
        assert.strict.deepEqual(rs, [
            ...Array.from({ length: 6 }, () => same('fpOutDocx', 'fpInMd')),
            ...Array.from({ length: 2 }, () => same('opt.fpOutHtml', 'fpInMd')),
            ...Array.from({ length: 2 }, () => same('fpOutDocx', 'opt.fpInTemp')),
            same('opt.fpOutHtml', 'opt.fpInTemp'),
            same('fpOutDocx', 'opt.optHtml2docx.fpInTemp'),
            same('fpOutDocx', 'the default template of w-html2docx'),
            ...Array.from({ length: 2 }, () => same('fpOutDocx', 'opt.fpOutHtml')),
            notFile,
            rs[16], //上層為檔案者: 訊息依wsemi, 於下另驗
            [null, 1, true],
        ])
        assert.strict.match(rs[16][0], /^invalid fpOutDocx: /)
        assert.strict.deepEqual(rs[16].slice(1), [0, true])
    })

    it('內建模板之位置依工作目錄查得: 以連結給者與套件內者皆不得為輸出位置, 查無者不檢查', function() {
        this.timeout(180000)
        let code = [
            `if (process.env.T_LINK) { fs.lstatSync = (p, ...a) => { let s = ori.lstat.call(fs, p, ...a); if (path.basename(String(p)) === 'tmp.docx') { s.isFile = () => false; s.isSymbolicLink = () => true } return s } }`,
            `for (let k of ['src/tmp.docx', 'node_modules/w-html2docx/src/tmp.docx']) {`,
            `    if (!fs.existsSync(k)) { continue }`,
            `    fs.linkSync(k, 'x')`,
            `}`,
            `let o = await conv(at('in.md'), path.resolve('x'), {})`,
            `out.push([o.err, o.fpsOut.length, text('x').slice(0, 2)])`,
        ].join('\n')
        let msg = 'invalid fpOutDocx: must not be the same file as the default template of w-html2docx'
        for (let [name, fpTemp, isLink, r] of [
            ['link', 'src/tmp.docx', true, [msg, 0, 'DE']],
            ['pkg', 'node_modules/w-html2docx/src/tmp.docx', false, [msg, 0, 'DE']],
            ['none', '', false, [null, 1, 'PK']],
        ]) {
            let fdCwd = path.resolve(fdTmpRoot, `temp-cwd-${name}`)
            fs.mkdirSync(fdCwd, { recursive: true })
            if (fpTemp !== '') {
                fs.mkdirSync(path.dirname(path.resolve(fdCwd, fpTemp)), { recursive: true })
                fs.writeFileSync(path.resolve(fdCwd, fpTemp), 'DEFAULT TEMPLATE')
            }
            assert.strict.deepEqual(run(path.resolve(fdTmpRoot, `temp-${name}`), (isLink ? `process.env.T_LINK = '1'\n` : '') + code, { cwd: fdCwd }), [r], name)
        }
    })

    it('等候使用Word逾queueTimeoutMs而未開始者: reject且不調用轉檔器, 輸出位置維持原狀, 不留暫存檔', function() {
        this.timeout(180000)
        //佔住佇列直到轉檔結束; 另設10秒之上限, 時限未生效時轉檔照常完成而不停住
        let code = [
            `let { runExclusive } = await import(new URL('./utils.mjs', process.env.T_MOD).href)`,
            `let release = null`,
            `let hold = runExclusive(() => new Promise((resolve) => { release = resolve; setTimeout(resolve, 10000) }))`,
            `fs.mkdirSync(at('o'))`,
            `fs.writeFileSync(at('o/a.docx'), 'OLD')`,
            `let o = await conv(at('in.md'), at('o/a.docx'), { queueTimeoutMs: 50 })`,
            `release()`,
            `await hold`,
            `out.push([o.err, o.fpsOut.length, text(at('o/a.docx')).slice(0, 3), fs.readdirSync(at('o'))])`,
        ].join('\n')
        assert.strict.deepEqual(run(path.resolve(fdTmpRoot, 'queue'), code), [['Failed to convert html to docx: the conversion did not start in time', 0, 'OLD', ['a.docx']]])
    })

    it('keepCaption給設定物件者採用其設定', function() {
        this.timeout(180000)
        let code = [
            `for (let v of [true, { labels: { fig: 'Fig' } }]) {`,
            `    let o = await conv(at('in.md'), at('a.docx'), { keepCaption: v })`,
            `    out.push([o.err, o.r.keepCaption.figs])`,
            `}`,
        ].join('\n')
        assert.strict.deepEqual(run(path.resolve(fdTmpRoot, 'keep-opt'), code), [[null, 1], [null, 0]])
    })

    it('optMd2html、optHtml2docx給了而非一般物件者採預設, debug時警告指出鍵與形式(不含值)', function() {
        this.timeout(180000)
        let code = [
            `let logs = []`,
            `let o = await conv(at('in.md'), at('a.docx'), { optMd2html: 'ZZECHO', optHtml2docx: 'ZZECHO', debug: true, funLog: (m) => logs.push(m) })`,
            `out.push([o.err, o.opts, logs.filter((m) => m.startsWith('[w-md2docx cvMdToDocx]'))])`,
        ].join('\n')
        assert.strict.deepEqual(run(path.resolve(fdTmpRoot, 'opt-kind'), code), [[null, [{ imgHeightReserveLines: 4 }], [
            '[w-md2docx cvMdToDocx] invalid opt.optMd2html: must be a plain object, using the default',
            '[w-md2docx cvMdToDocx] invalid opt.optHtml2docx: must be a plain object, using the default',
        ]]])
    })

    //設定物件於呼叫當下取快照
    it('optMd2html、optHtml2docx、toc內讀取拋錯之鍵視為未給, 其餘照常採用', function() {
        this.timeout(180000)
        let code = [
            `let bad = (o) => Object.defineProperty(o, 'zz', { enumerable: true, get: () => { throw new Error('ZZECHO') } })`,
            `let o = await conv(at('in.md'), at('a.docx'), { optMd2html: bad({ linkBlank: true }), optHtml2docx: bad({ imgRatioWidthMax: 0.5 }), toc: bad({ maxLevels: 2 }) })`,
            `out.push([o.err, o.opts, globalThis.fakeTocOpts])`,
        ].join('\n')
        let [[err, opts, tocs]] = run(path.resolve(fdTmpRoot, 'getter'), code)
        assert.strict.deepEqual([err, opts, tocs], [null, [{ imgRatioWidthMax: 0.5, imgHeightReserveLines: 4 }], [{ maxLevels: 2 }]])
    })

    it('來源md、模板檔為指向檔案之連結時照常讀取', function() {
        this.timeout(180000)
        let code = [
            `fs.writeFileSync(at('t.docx'), 'TEMPLATE')`,
            `let n = 0`,
            `fs.lstatSync = (p, ...a) => { let s = ori.lstat.call(fs, p, ...a); if (['in.md', 't.docx'].includes(path.basename(String(p)))) { n++; s.isFile = () => false; s.isSymbolicLink = () => true } return s }`,
            `let o = await conv(at('in.md'), at('a.docx'), { fpInTemp: at('t.docx') })`,
            `out.push([o.err, o.opts.map((v) => v.fpInTemp), at('t.docx')])`,
        ].join('\n')
        let [[err, temps, fp]] = run(path.resolve(fdTmpRoot, 'link-in'), code)
        assert.strict.deepEqual([err, temps], [null, [fp]])
    })

})
