import fs from 'fs'
import path from 'path'
import { pathToFileURL } from 'url'
import assert from 'assert/strict'
import { prepDocxToc } from '../src/docxToc.mjs'
import { cvMdTo as cvMdToClient } from '../src/rmApiClient.mjs'
import rmApiServer from '../src/rmApiServer.mjs'
import runWithFakeHtml2docx from './tools/fakeHtml2docx.mjs'
import { parts, buildDocx, simulateWordToc } from './tools/docxFixture.mjs'
import { bodyWord } from './tools/tocFixture.mjs'
import { genTallPng } from './tools/imgFixture.mjs'


//規則帳本 R-CWD-1: 以相對路徑給之輸入於呼叫當時依工作目錄定案, 呼叫後(尚未完成時)改變工作目錄者不影響該次
//  各案皆呼叫後立即換至另一夾, 該夾沒有同名之檔; 結果須同以絕對路徑給者
describe('以相對路徑給之輸入(呼叫後立即改變工作目錄)', function() {

    let fdTmp = path.resolve('./test/_tmp/unit-relPath')
    let fdHome = path.resolve(fdTmp, 'home')
    let fdOther = path.resolve(fdTmp, 'other')

    before(function() {
        fs.mkdirSync(path.resolve(fdHome, 'pics'), { recursive: true })
        fs.mkdirSync(path.resolve(fdHome, 'tpls'))
        fs.mkdirSync(fdOther)
        fs.writeFileSync(path.resolve(fdHome, 'pics/a.png'), genTallPng(20))
        fs.writeFileSync(path.resolve(fdHome, 'in.md'), '# 標題\n\n![p](pics/a.png)\n')
        fs.copyFileSync('./src/templates/temp.docx', path.resolve(fdHome, 'tpl.docx'))
        fs.copyFileSync('./src/templates/temp.docx', path.resolve(fdHome, 'tpls/a.docx'))
        fs.writeFileSync(path.resolve(fdHome, 'conv.docx'), buildDocx(parts.cover() + parts.body('內容。')))
        fs.writeFileSync(path.resolve(fdHome, 'toc.docx'), buildDocx(parts.cover() + bodyWord))
        let prep = prepDocxToc(new Uint8Array(fs.readFileSync(path.resolve(fdHome, 'toc.docx'))), {})
        fs.writeFileSync(path.resolve(fdHome, 'word.docx'), simulateWordToc(prep.u8, prep.info))
    })

    after(function() {
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    //away: 執行fun後立即換至另一夾, 完成後換回, 回傳其結果; 另一夾不得留下任何檔案
    let away = async (fun) => {
        let cwd = process.cwd()
        process.chdir(fdHome)
        try {
            let pm = fun()
            process.chdir(fdOther)
            return await pm
        }
        finally {
            process.chdir(cwd)
            assert.deepEqual(fs.readdirSync(fdOther), [])
        }
    }

    //runChild: 於子程序(假轉檔器, 工作目錄為home)依序執行各呼叫, 各呼叫後立即換至另一夾; code為程式文字, 以go(函數)呼叫
    let runChild = (code, opt = {}) => {
        let script = [
            `import fs from 'fs'`,
            `let load = async (fn) => (await import(process.env.T_SRC + fn)).default`,
            `let fdHome = process.cwd(), out = []`,
            `let go = async (fun) => {`,
            `    globalThis.fakeHtml2docxOpts = []`,
            `    let pm = fun()`,
            `    process.chdir(process.env.T_OTHER)`,
            `    let r = await pm.then((v) => v, (e) => ({ err: String(e) }))`,
            `    process.chdir(fdHome)`,
            `    out.push({ r, fpInTemp: globalThis.fakeHtml2docxOpts.map((v) => v.fpInTemp ?? null) })`,
            `}`,
            code,
            `process.stdout.write('@@RESULT@@' + JSON.stringify(out))`,
        ].join('\n')
        let r = runWithFakeHtml2docx(script, {
            fpDocx: path.resolve(fdHome, 'conv.docx'),
            cwd: fdHome,
            env: { T_SRC: pathToFileURL(path.resolve('./src')).href + '/', T_OTHER: fdOther },
            ...opt,
        })
        assert.deepEqual(fs.readdirSync(fdOther), [])
        return r
    }

    it('cvMdToDocx: fpInMd、fpOutDocx、opt之fpOutHtml、fpInTemp、imgFdLimit, 與optMd2html.imgFdLimit、optHtml2docx.fpInTemp', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let fpTpl = path.resolve(fdHome, 'tpl.docx')
        let rs = runChild(`
            let cv = await load('cvMdToDocx.mjs')
            await go(() => cv('in.md', 'o1.docx', { fpOutHtml: 'o1.html', fpInTemp: 'tpl.docx', imgFdLimit: 'pics' }))
            await go(() => cv('in.md', 'o2.docx', { optMd2html: { imgFdLimit: 'pics' }, optHtml2docx: { fpInTemp: 'tpl.docx' } }))
            await go(() => cv('in.md', 'o3.docx', { imgFdLimit: 'tpls' }))
            await go(() => cv('in.md', 'o4.docx', { optMd2html: { imgFdLimit: 'tpls' } }))
            let read = fs.readFileSync, n = 0
            fs.readFileSync = (f, ...a) => { //第一次讀md時檔案忙碌, 其後之重試於換夾之後
                if (/in\\.md$/.test(String(f)) && ++n === 1) {
                    throw Object.assign(new Error('busy'), { code: 'EBUSY' })
                }
                return read(f, ...a)
            }
            await go(() => cv('in.md', 'o5.docx', { optMd2html: { imgFdLimit: 'pics' } }))
            out.at(-1).n = n
        `)
        let r5 = rs.pop()
        assert.deepEqual([r5.r.err, r5.r.fpOutDocx, r5.n], [undefined, path.resolve(fdHome, 'o5.docx'), 2])
        assert.deepEqual(rs.slice(0, 2).map((v) => [v.r.err, v.r.fpOutDocx, v.r.fpOutHtml, v.fpInTemp]), [
            [undefined, path.resolve(fdHome, 'o1.docx'), path.resolve(fdHome, 'o1.html'), [fpTpl]],
            [undefined, path.resolve(fdHome, 'o2.docx'), undefined, [fpTpl]],
        ])
        assert.deepEqual(rs.slice(2).map((v) => /^Failed to convert md to html: 1 resource reference/.test(v.r.err)), [true, true]) //對照: 限定資料夾確有生效
        assert.deepEqual(['o1.docx', 'o1.html', 'o2.docx', 'o3.docx', 'o4.docx'].map((v) => fs.existsSync(path.resolve(fdHome, v))), [true, true, true, false, false])
    })

    it('cvMdTo: opt之dirWork、fpInTemp、imgFdLimit, 與optMd2html.imgFdLimit、optHtml2docx.fpInTemp', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let fpTpl = path.resolve(fdHome, 'tpl.docx')
        let rs = runChild(`
            let cv = await load('cvMdTo.mjs')
            let inp = () => ({ md: '# t\\n\\n![p](pics/a.png)', out: 'both', dirWork: 'work', assets: [{ path: 'pics/a.png', base64: fs.readFileSync('pics/a.png').toString('base64') }] })
            await go(() => cv({ ...inp(), fpInTemp: 'tpl.docx', imgFdLimit: 'work' }))
            await go(() => cv({ ...inp(), optMd2html: { imgFdLimit: 'work' }, optHtml2docx: { fpInTemp: 'tpl.docx' } }))
            await go(() => cv({ ...inp(), imgFdLimit: 'pics' }))
            await go(() => cv({ ...inp(), optMd2html: { imgFdLimit: 'pics' } }))
        `)
        assert.deepEqual(rs.slice(0, 2).map((v) => [v.r.err, typeof v.r.html?.base64, typeof v.r.docx?.base64, v.fpInTemp]), Array(2).fill([undefined, 'string', 'string', [fpTpl]]))
        assert.deepEqual(rs.slice(2).map((v) => /^Failed to convert md to html: 1 resource reference/.test(v.r.err)), [true, true])
        assert.deepEqual(fs.readdirSync(path.resolve(fdHome, 'work')), []) //作業夾建於呼叫當時之dirWork下, 用畢刪除
    })

    it('addDocxToc: fpDocx', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let ori = fs.readFileSync(path.resolve(fdHome, 'toc.docx'))
        let [{ r }] = runChild(`
            let add = await load('addDocxToc.mjs')
            await go(() => add('toc.docx'))
        `, { fpWordDocx: path.resolve(fdHome, 'word.docx') })
        assert.deepEqual([r.err, r.toc], [undefined, 3])
        assert.equal(fs.readFileSync(path.resolve(fdHome, 'toc.docx')).equals(ori), false) //已寫回原檔
    })

    it('rmApiServer: dirWork、dirTemplates; 用戶端cvMdTo: fpInMd、fpInTemp、fpOutHtml', async function() {
        this.timeout(60000)
        let srv = await away(() => rmApiServer({ port: 0, host: '127.0.0.1', dirWork: 'srv', dirTemplates: 'tpls', templateDef: 'a.docx', funLog: () => {} }))
        try {
            let st = await srv.getState()
            assert.deepEqual([st.dirWork, st.dirTemplates, st.templates, st.templateDefault], [path.resolve(fdHome, 'srv'), path.resolve(fdHome, 'tpls'), ['a.docx'], path.resolve(fdHome, 'tpls/a.docx')])
            let r = await away(() => cvMdToClient({ host: '127.0.0.1', port: srv.server.info.port, fpInMd: 'in.md', fpInTemp: 'tpl.docx', fpOutHtml: 'c.html', retries: 0 }))
            assert.deepEqual([r.nAssets, r.template, r.html.fp], [1, 'request', path.resolve(fdHome, 'c.html')])
            assert.equal(fs.readFileSync(path.resolve(fdHome, 'c.html'), 'utf8').includes('data:image/png;base64,'), true)
        }
        finally {
            await srv.stop()
        }
    })

})
