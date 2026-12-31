import fs from 'fs'
import path from 'path'
import { pathToFileURL } from 'url'
import assert from 'assert'
import { cvMdTo as cvMdToClient } from '../src/rmApiClient.mjs'
import runWithFakeHtml2docx from './tools/fakeHtml2docx.mjs'
import { parts, buildDocx } from './tools/docxFixture.mjs'


//規則帳本 R-SEC-2〈設定物件之型別與快照〉: optMd2html、optHtml2docx、toc、keepCaption只收一般物件(後二者另收true), 於呼叫當下取快照(含巢狀), 其後之改動不影響該次
//  cvMdToDocx、cvMdTo、rmApiClient.cvMdTo三者一致
describe('設定物件之型別與快照', function() {

    let fdTmp = path.resolve('./test/_tmp/unit-optSnapshot')
    let fpFixture = path.resolve(fdTmp, 'fixture.docx') //含「圖1」與「Fig1」各一, 由所採之labels決定圖名數
    let keys = ['optMd2html', 'optHtml2docx', 'toc', 'keepCaption']

    before(function() {
        fs.mkdirSync(fdTmp, { recursive: true })
        let { cover, pic, capFig, body } = parts
        fs.writeFileSync(fpFixture, buildDocx(cover() + pic() + capFig('圖1 系統架構') + pic() + capFig('圖2 流程') + pic() + capFig('Fig1 System') + body('後文。')))
        fs.writeFileSync(path.resolve(fdTmp, 'in.md'), '# 標題\n\n| a |\n|---|\n| 1 |\n')
    })

    after(function() {
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    //run: 於子程序(假轉檔器, 不起Word)依序執行code, 內以call(fun, opt, change)呼叫: 不等其完成即執行change(opt), 回傳所採用者
    //  所採用者: 中介html之表格框線是否為所給之色(optMd2html.tableBorderColor)、轉檔器所收之imgRatioWidthMax、目錄所收之設定、圖名數、警告
    let run = (code) => {
        let script = [
            `import path from 'path'`,
            `let { default: cvMdToDocx } = await import(process.env.T_SRC + 'cvMdToDocx.mjs')`,
            `let { default: cvMdTo } = await import(process.env.T_SRC + 'cvMdTo.mjs')`,
            `let fd = process.env.T_FD, out = []`,
            `let funs = {`,
            `    cvMdToDocx: (opt) => cvMdToDocx(path.resolve(fd, 'in.md'), path.resolve(fd, 'o.docx'), opt),`,
            `    cvMdTo: (opt) => cvMdTo(Object.assign(opt, { md: '# 標題\\n\\n| a |\\n|---|\\n| 1 |\\n', out: 'docx', dirWork: path.resolve(fd, 'work') })),`,
            `}`,
            `class Klass { constructor(o) { Object.assign(this, o) } }`,
            `let call = async (fun, opt, change = () => {}) => {`,
            `    globalThis.fakeHtml2docxOpts = []; globalThis.fakeHtml2docxHtml = []; globalThis.fakeTocOpts = []`,
            `    let logs = []`,
            `    let pm = funs[fun](Object.assign(opt, { debug: true, funLog: (m) => logs.push(m) }))`,
            `    change(opt)`,
            `    let r = await pm`,
            `    return { color: globalThis.fakeHtml2docxHtml[0].includes('#a1b2c3'), ratio: globalThis.fakeHtml2docxOpts[0].imgRatioWidthMax ?? null, toc: globalThis.fakeTocOpts, figs: r.keepCaption ? r.keepCaption.figs : null, logs }`,
            `}`,
            `for (let fun of Object.keys(funs)) {`,
            code,
            `}`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify(out))`,
        ].join('\n')
        return runWithFakeHtml2docx(script, {
            fpDocx: fpFixture,
            fakeToc: true,
            env: { T_SRC: pathToFileURL(path.resolve('./src')).href + '/', T_FD: fdTmp },
        })
    }
    let vals = `{ optMd2html: { tableBorderColor: '#a1b2c3' }, optHtml2docx: { imgRatioWidthMax: 0.5 }, toc: { maxLevels: 2, labels: { fig: 'F', tab: 'T' } }, keepCaption: { labels: { fig: 'Fig', tab: 'Tab' } } }`

    it('cvMdToDocx、cvMdTo: 呼叫後立即改動四設定(含巢狀之labels)不影響該次', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let r = run(`
            out.push(await call(fun, ${vals}))
            out.push(await call(fun, ${vals}, (o) => {
                o.optMd2html.tableBorderColor = '#000'
                o.optHtml2docx.imgRatioWidthMax = 0.9
                o.toc.maxLevels = 5
                o.toc.labels.fig = 'ZZ'
                o.keepCaption.labels.fig = '圖'
                o.keepCaption.labels.tab = '表'
            }))
            out.push(await call(fun, ${vals}, (o) => {
                for (let k of ['optMd2html', 'optHtml2docx', 'toc', 'keepCaption']) {
                    o[k] = undefined
                }
            }))
        `)
        let exp = { color: true, ratio: 0.5, toc: [{ maxLevels: 2, labels: { fig: 'F', tab: 'T' } }], figs: 1, logs: [] }
        assert.strict.deepEqual(r, Array.from({ length: 6 }, () => exp))
    })

    it('cvMdToDocx、cvMdTo: 類別實例與自訂原型之物件、陣列、字串視為無效而用預設並警告; 一般物件、沒有原型之物件與true照常採用', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let r = run(`
            let vals = ${vals}
            let to = (f) => Object.fromEntries(Object.entries(vals).map(([k, v]) => [k, f(v)]))
            for (let f of [(v) => new Klass(v), (v) => Object.assign(Object.create({ a: 1 }), v), (v) => [v], () => 'ZZECHO', () => new Map()]) {
                out.push(await call(fun, to(f)))
            }
            for (let f of [(v) => Object.assign(Object.create(null), v), (v) => ({ ...v })]) {
                out.push(await call(fun, to(f)))
            }
            out.push(await call(fun, { toc: true, keepCaption: true }))
            out.push(await call(fun, { toc: false, keepCaption: false }))
        `)
        let n = r.length / 2
        for (let [i, fun] of ['cvMdToDocx', 'cvMdTo'].entries()) {
            let warns = (sw) => ['optMd2html', 'optHtml2docx', 'keepCaption', 'toc'].map((k) => `[w-md2docx ${fun}] invalid opt.${k}: must be ${['toc', 'keepCaption'].includes(k) ? 'true, false or ' : ''}a plain object${sw}, using the default`).sort()
            let rs = r.slice(i * n, (i + 1) * n).map((v) => ({ ...v, logs: v.logs.filter((m) => m.startsWith(`[w-md2docx ${fun}]`)).sort() }))
            let bad = { color: false, ratio: null, toc: [], figs: null }
            assert.strict.deepEqual(rs[0], { ...bad, logs: warns('') }, fun) //同一鍵之警告每行程只出一次
            assert.strict.deepEqual(rs.slice(1, 5).map((v) => ({ ...v, logs: [] })), Array.from({ length: 4 }, () => ({ ...bad, logs: [] })), fun)
            let ok = { color: true, ratio: 0.5, toc: [{ maxLevels: 2, labels: { fig: 'F', tab: 'T' } }], figs: 1, logs: [] }
            assert.strict.deepEqual(rs.slice(5, 7), [ok, ok], fun)
            assert.strict.deepEqual(rs[7], { ...bad, toc: [{}], figs: 2, logs: [] }, fun)
            assert.strict.deepEqual(rs[8], { ...bad, logs: [] }, fun)
        }
    })

    //用戶端: 攔下fetch, 看送出之內容
    let send = async (opt, change = () => {}) => {
        let ori = globalThis.fetch
        let bodies = []
        let logs = []
        globalThis.fetch = (u, o) => {
            bodies.push(JSON.parse(o.body))
            return Promise.resolve(new Response(JSON.stringify({ success: true, ms: 1, nAssets: 0, template: 'default', docx: { base64: 'QUI=' }, toc: { skip: 'x' }, keepCaption: { figs: 0 } }), { status: 200 }))
        }
        try {
            let o = { host: '127.0.0.1', port: 8291, fpInMd: path.resolve(fdTmp, 'in.md'), fpOutDocx: path.resolve(fdTmp, 'c.docx'), retries: 0, debug: true, funLog: (m) => logs.push(m), ...opt }
            let pm = cvMdToClient(o)
            change(o)
            await pm
            return { body: Object.fromEntries(keys.filter((k) => k in bodies[0]).map((k) => [k, bodies[0][k]])), logs }
        }
        finally {
            globalThis.fetch = ori
        }
    }
    let valsClient = () => ({ optMd2html: { tableBorderColor: '#a1b2c3' }, optHtml2docx: { imgRatioWidthMax: 0.5 }, toc: { maxLevels: 2, labels: { fig: 'F', tab: 'T' } }, keepCaption: { labels: { fig: 'Fig', tab: 'Tab' } } })

    it('rmApiClient.cvMdTo: 呼叫後立即改動四設定(含巢狀之labels)不影響送出之內容', async function() {
        let r = await send(valsClient(), (o) => {
            o.optMd2html.tableBorderColor = '#000'
            o.optHtml2docx.imgRatioWidthMax = 0.9
            o.toc.maxLevels = 5
            o.toc.labels.fig = 'ZZ'
            o.keepCaption.labels.fig = 'ZZ'
        })
        assert.strict.deepEqual(r, { body: valsClient(), logs: [] })
    })

    it('rmApiClient.cvMdTo: 類別實例與自訂原型之物件不送出並警告; 一般物件、沒有原型之物件與true照常送出', async function() {
        class Klass {
            constructor(o) {
                Object.assign(this, o)
            }
        }
        let to = (f) => Object.fromEntries(Object.entries(valsClient()).map(([k, v]) => [k, f(v)]))
        let r = await send(to((v) => new Klass(v)))
        assert.strict.deepEqual(r.body, {})
        assert.strict.deepEqual(r.logs.sort(), [
            '[w-md2docx rmApiClient cvMdTo] invalid opt.keepCaption: must be true, false or a plain object, using the default',
            '[w-md2docx rmApiClient cvMdTo] invalid opt.optHtml2docx: must be a plain object, using the default',
            '[w-md2docx rmApiClient cvMdTo] invalid opt.optMd2html: must be a plain object, using the default',
            '[w-md2docx rmApiClient cvMdTo] invalid opt.toc: must be true, false or a plain object, using the default',
        ])
        assert.strict.deepEqual((await send(to((v) => Object.assign(Object.create({ a: 1 }), v)))).body, {})
        assert.strict.deepEqual((await send(to((v) => Object.assign(Object.create(null), v)))).body, valsClient())
        assert.strict.deepEqual((await send({ toc: true, keepCaption: true })).body, { toc: true, keepCaption: true })
        assert.strict.deepEqual((await send({ toc: false, keepCaption: false })).body, {})
    })

})
