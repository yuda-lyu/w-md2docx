import fs from 'fs'
import path from 'path'
import { pathToFileURL } from 'url'
import assert from 'assert'
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate'
import rmApiServer from '../src/rmApiServer.mjs'
import runWithFakeHtml2docx from './tools/fakeHtml2docx.mjs'
import runServerWithFake from './tools/serverFake.mjs'
import { parts, buildDocx, addRels, field } from './tools/docxFixture.mjs'


//規則帳本 R-SEC-8: 請求夾帶之模板含超連結以外之外部關聯、匯入之文件(altChunk)、讀檔或連線或詢問或不認得之欄位者, 不寫檔、不啟動Word即回400; 由本機以檔案給者與服務端自己之模板不檢查
describe('rmApiServer 請求夾帶之模板', function() {

    let fdTmp = path.resolve('./test/_tmp/api-rmApiServerTemplate')
    let dirWork = path.resolve(fdTmp, 'work')
    let fpTpl = path.resolve('./src/templates/temp.docx')
    let fpFixture = path.resolve(fdTmp, 'fixture.docx') //假轉檔器所產出者
    let dirTemplates = path.resolve(fdTmp, 'templates')
    let msgOf = (key) => `invalid ${key}: must not contain external relationships other than hyperlinks`
    let msgChunk = 'invalid templateBase64: must not contain imported documents (altChunk)'
    let msgField = (key = 'templateBase64') => `invalid ${key}: must not contain fields that read files, connect or ask, or that are not recognized`
    let msgFixed = 'Failed to convert: an error occurred on the conversion service, please see the service log for details'

    let ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    let rel = (type, attrs) => `<Relationship Id="rX1" Type="${ns}/${type}" Target="http://127.0.0.1:9/x" ${attrs}/>`
    //tplOf: 以內建模板加關聯, 回傳其base64
    let tplOf = (part, xml) => Buffer.from(addRels(new Uint8Array(fs.readFileSync(fpTpl)), part, xml)).toString('base64')
    //fieldTpl: 以內建模板之部件加欄位(置於指定之結束標籤前), upd為true時另加整份文件之開檔更新設定, 回傳其base64
    let fieldTpl = (xml, { part = 'word/document.xml', upd = false } = {}) => {
        let z = unzipSync(new Uint8Array(fs.readFileSync(fpTpl)))
        let edit = (k, fun) => {
            z[k] = strToU8(fun(strFromU8(z[k])))
        }
        let at = { 'word/document.xml': '<w:body>', 'word/footer1.xml': '</w:ftr>' }[part]
        edit(part, (s) => s.replace(at, () => (at[1] === '/' ? `<w:p>${xml}</w:p>${at}` : `${at}<w:p>${xml}</w:p>`)))
        if (upd) {
            edit('word/settings.xml', (s) => s.replace(/(<w:settings\b[^>]*>)/, '$1<w:updateFields w:val="true"/>'))
        }
        return Buffer.from(zipSync(z)).toString('base64')
    }
    let dirty = (s) => s.replace('w:fldCharType="begin"', 'w:fldCharType="begin" w:dirty="true"')
    let b64Ok = ''
    let b64Bad = ''
    let b64Link = ''
    let b64Broken = Buffer.from('this is not a docx').toString('base64')

    //note: 本檔不啟動 Word, 故於本行程所起之服務只產 html; 產 docx 者(含預期被拒者)一律於子程序以假轉檔器執行
    let srv = null
    let post = async (body) => {
        let res = await fetch(`http://127.0.0.1:${srv.server.info.port}/api/convert`, { method: 'POST', headers: { 'content-type': 'application/json', 'connection': 'close' }, body: JSON.stringify({ md: '# t', out: 'html', ...body }) })
        return { status: res.status, body: await res.json() }
    }

    before(async function() {
        fs.mkdirSync(path.resolve(dirTemplates, 'fd.docx'), { recursive: true })
        fs.writeFileSync(fpFixture, buildDocx(parts.cover() + parts.body('內容。')))
        b64Ok = fs.readFileSync(fpTpl).toString('base64')
        b64Bad = tplOf('word/document.xml', rel('image', 'TargetMode="External"'))
        b64Link = tplOf('word/document.xml', rel('hyperlink', 'TargetMode="External"'))
        fs.writeFileSync(path.resolve(dirTemplates, 'ext.docx'), Buffer.from(b64Bad, 'base64'))
        srv = await rmApiServer({ port: 0, host: '127.0.0.1', dirWork, dirTemplates, templateDef: 'ext.docx', funLog: () => {} })
        fs.rmSync(dirWork, { recursive: true, force: true }) //其後有寫入工作夾者即會重建之
    })

    after(async function() {
        if (srv) {
            await srv.stop()
        }
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    it('含連結圖、附加範本、連結物件、子文件、框架等外部關聯者回400與固定訊息(不含所指位址), 不建立工作夾', async function() {
        let cases = [
            ['word/document.xml', 'image'],
            ['word/settings.xml', 'attachedTemplate'],
            ['word/document.xml', 'oleObject'],
            ['word/document.xml', 'subDocument'],
            ['word/webSettings.xml', 'frame'],
            ['word/header1.xml', 'image'],
            ['word/footer1.xml', 'image'],
        ]
        for (let [part, type] of cases) {
            let r = await post({ templateBase64: tplOf(part, rel(type, 'TargetMode="External"')) })
            assert.strict.deepEqual(r, { status: 400, body: { success: false, error: msgOf('templateBase64') } }, `${part} ${type}`)
        }
        assert.strict.equal(fs.existsSync(dirWork), false)
    })

    it('含匯入之文件(altChunk)者回400與固定訊息, 過渡與嚴格兩種關聯型別, 不論有無TargetMode, 不建立工作夾', async function() {
        for (let type of [`${ns}/aFChunk`, 'http://purl.oclc.org/ooxml/officeDocument/relationships/aFChunk']) {
            for (let attrs of ['', 'TargetMode="Internal"']) {
                let r = await post({ templateBase64: tplOf('word/document.xml', `<Relationship Id="rX1" Type="${type}" Target="chunk.html" ${attrs}/>`) })
                assert.strict.deepEqual(r, { status: 400, body: { success: false, error: msgChunk } }, `${type} ${attrs}`)
            }
        }
        assert.strict.equal(fs.existsSync(dirWork), false)
    })

    it('含讀檔、連線、詢問或不認得之欄位者回400與固定訊息(不含欄位內容), 不論有無更新標示、位於本文或頁尾、簡單欄位或位於其他欄位之內, 不建立工作夾', async function() {
        for (let code of ['INCLUDEPICTURE "x"', 'INCLUDETEXT "x"', 'LINK a "x"', 'DDEAUTO a x', 'DATABASE \\d "x"', 'RD "x"', 'ASK b "x"', 'FILLIN "x"', 'NOSUCHFIELD x']) {
            let r = await post({ templateBase64: fieldTpl(field(code, 'r')) })
            assert.strict.deepEqual(r, { status: 400, body: { success: false, error: msgField() } }, code)
        }
        let bad = field('INCLUDETEXT "x"', 'r')
        let nested = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF 1 = 1 "</w:instrText></w:r>${bad}<w:r><w:instrText>" "n" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`
        let foreign = bad.replace('<w:instrText', '<x:instrText xmlns:x="urn:x">PAGE </x:instrText><w:instrText') //另有其他命名空間之元素
        for (let b64 of [fieldTpl(foreign), fieldTpl(dirty(bad)), fieldTpl(bad, { upd: true }), fieldTpl(bad, { part: 'word/footer1.xml' }), fieldTpl('<w:fldSimple w:instr=" fillin &quot;x&quot; "><w:r><w:t>r</w:t></w:r></w:fldSimple>'), fieldTpl(nested)]) {
            assert.strict.deepEqual((await post({ templateBase64: b64 })).body, { success: false, error: msgField() })
        }
        assert.strict.deepEqual((await post({ template: { base64: fieldTpl(bad) } })).body, { success: false, error: msgField('template.base64') })
        assert.strict.equal(fs.existsSync(dirWork), false)
    })

    it('以template.base64夾帶者亦檢查, 訊息指出該名稱', async function() {
        assert.strict.deepEqual(await post({ template: { base64: b64Bad } }), { status: 400, body: { success: false, error: msgOf('template.base64') } })
        assert.strict.deepEqual(await post({ templateBase64: '', template: { base64: `data:application/octet-stream;base64,${b64Bad}` } }), { status: 400, body: { success: false, error: msgOf('template.base64') } })
        assert.strict.equal(fs.existsSync(dirWork), false)
    })

    it('TargetMode之大小寫與前後空白不影響判定', async function() {
        for (let v of ['TargetMode="external"', 'TargetMode="  EXTERNAL "', `TargetMode='External'`, 'TargetMode="&#69;xternal"']) {
            let r = await post({ templateBase64: tplOf('word/document.xml', rel('image', v)) })
            assert.strict.deepEqual([r.status, r.body.error], [400, msgOf('templateBase64')], v)
        }
    })

    it('外部關聯只有超連結者、沒有外部關聯者、未帶模板者照常轉檔', async function() {
        for (let [body, from] of [[{ templateBase64: b64Link }, 'request'], [{ templateBase64: b64Ok }, 'request'], [{ template: { base64: b64Link } }, 'request'], [{}, 'default']]) {
            let r = await post(body)
            assert.strict.deepEqual([r.status, r.body.success, r.body.template], [200, true, from])
        }
        assert.strict.deepEqual(fs.readdirSync(dirWork), []) //暫存模板與作業夾已刪除
    })

    it('只含其他欄位者照常轉檔: 可更新者、檔名與作者等更新時保有原文字者, 有更新標示或整份文件之開檔更新設定者亦同', async function() {
        for (let b64 of [fieldTpl(field('PAGE', '1') + dirty(field('DATE', 'd')), { upd: true }), fieldTpl(field('FILENAME \\p', 'f') + dirty(field('AUTHOR', 'a')) + field('MERGEFIELD x', 'm'))]) {
            let r = await post({ templateBase64: b64 })
            assert.strict.deepEqual([r.status, r.body.template], [200, 'request'])
        }
    })

    it('服務端自己之模板不檢查: 含外部關聯或讀檔之欄位者可由templateName指定, 亦可為預設', async function() {
        let r = await post({ templateName: 'ext.docx' })
        assert.strict.deepEqual([r.status, r.body.template], [200, 'server'])
        let fp = path.resolve(dirTemplates, 'fld.docx')
        fs.writeFileSync(fp, Buffer.from(fieldTpl(field('INCLUDETEXT "x"', 'r')), 'base64'))
        try {
            assert.strict.deepEqual((await post({ templateName: 'fld.docx' })).status, 200)
        }
        finally {
            fs.unlinkSync(fp)
        }
        assert.strict.equal((await post({})).body.template, 'default')
    })

    it('模板夾內以.docx結尾之資料夾不列為可用模板: 列出與可指定者為同一集合', async function() {
        assert.strict.deepEqual((await srv.getState()).templates, ['ext.docx'])
        assert.strict.deepEqual(await post({ templateName: 'fd.docx' }), { status: 400, body: { success: false, error: 'invalid templateName: must be one of the available templates (ext.docx)' } })
        for (let templateName of (await srv.getState()).templates) {
            assert.strict.equal((await post({ templateName })).status, 200)
        }
    })

    it('模板夾內指向檔案之連結列為可用模板, 指向資料夾者不列', async function() {
        let fp = path.resolve(dirTemplates, 'jn.docx')
        fs.symlinkSync(path.resolve(dirTemplates, 'fd.docx'), fp, 'junction')
        let ori = { l: fs.lstatSync, s: fs.statSync }
        try {
            assert.strict.deepEqual((await srv.getState()).templates, ['ext.docx'])

            //以替身使ext.docx成為指向檔案之連結(建立檔案連結需權限)
            fs.lstatSync = (p, ...a) => {
                let st = ori.l.call(fs, p, ...a)
                if (path.basename(String(p)) === 'ext.docx') {
                    st.isFile = () => false
                    st.isSymbolicLink = () => true
                }
                return st
            }
            assert.strict.deepEqual((await srv.getState()).templates, ['ext.docx'])
        }
        finally {
            fs.lstatSync = ori.l
            fs.unlinkSync(fp)
        }
    })

    it('base64可帶data URI前綴, 型別後可有參數, 不分大小寫; 沒有型別或不是base64者回400', async function() {
        for (let key of ['templateBase64', 'template.base64']) {
            let to = (v) => (key === 'templateBase64' ? { templateBase64: v } : { template: { base64: v } })
            for (let h of ['data:application/zip;base64,', 'data:application/zip;charset=utf-8;base64,', 'data:application/zip;a=b;c="d";base64,', 'DATA:application/zip;BASE64,']) {
                let r = await post(to(`${h}${b64Ok}`))
                assert.strict.deepEqual([r.status, r.body.template], [200, 'request'], `${key} ${h}`)
            }
            for (let v of [`data:;base64,${b64Ok}`, `data:application/zip,${b64Ok}`, `data:application/zip;base64 ,${b64Ok}`, `x${'data:application/zip;base64,'}${b64Ok}`, 'data:application/zip;base64,', `data:application/zip;base64,data:application/zip;base64,${b64Ok}`]) {
                assert.strict.deepEqual(await post(to(v)), { status: 400, body: { success: false, error: `invalid ${key}: must be a base64 string` } }, `${key} ${v.slice(0, 50)}`)
            }
        }
    })

    it('暫存模板不覆寫既有檔: 寫入時同名檔已被他人建立者回500, 該檔內容不變', async function() {
        let ori = fs.writeFileSync
        let fps = []
        fs.writeFileSync = (p, ...a) => {
            if (path.basename(String(p)).startsWith('tmpl_')) {
                fps.push(p)
                ori.call(fs, p, 'other')
            }
            return ori.call(fs, p, ...a)
        }
        try {
            let r = await post({ templateBase64: b64Ok })
            assert.strict.deepEqual([r.status, r.body.error], [500, msgFixed])
            assert.strict.equal(fps.length, 1)
            assert.strict.equal(fs.readFileSync(fps[0], 'utf8'), 'other')
        }
        finally {
            fs.writeFileSync = ori
            fps.forEach((fp) => fs.rmSync(fp, { force: true }))
        }
        assert.strict.equal((await post({ templateBase64: b64Ok })).status, 200)
    })

    it('不是可讀之docx者: 只產html時不使用模板而照常轉檔', async function() {
        assert.strict.equal((await post({ templateBase64: b64Broken })).status, 200)
    })

    it('產docx而模板含外部關聯者回400、不是可讀之docx者回500與固定訊息(紀錄之種類同Word開不了模板者), 皆不寫檔、不呼叫轉檔器(子程序以假轉檔器記錄)', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let noClose = tplOf('word/document.xml', '</Relationships>')
        let fps = [b64Bad, b64Broken, b64Ok.slice(0, 4000), noClose].map((b64, i) => {
            let fp = path.resolve(fdTmp, `in${i}.txt`)
            fs.writeFileSync(fp, b64)
            return fp
        })
        let r = runServerWithFake(async ({ fs, dirWork, start, params, logs }) => {
            let kinds = []
            let s = await start({ funLog: (label, safe) => kinds.push(safe.kind) })
            fs.rmSync(dirWork, { recursive: true, force: true }) //其後有寫入工作夾者即會重建之
            let rs = []
            for (let fp of params) {
                for (let out of ['docx', 'both', undefined, 'zz']) {
                    kinds.length = 0
                    let v = await s.post({ md: '# t', out, templateBase64: fs.readFileSync(fp, 'utf8') })
                    rs.push([v.status, v.body.error, kinds.join()])
                }
            }
            let hasWork = fs.existsSync(dirWork)
            let s2 = await start({ logDetail: true })
            await s2.post({ md: '# t', out: 'docx', templateBase64: fs.readFileSync(params[1], 'utf8') })
            return { rs, nCall: (globalThis.fakeHtml2docxOpts || []).length, hasWork, detail: logs.map((v) => v[2].err.message) }
        }, { dirWork: path.resolve(fdTmp, 'work-bad'), params: fps, fpDocx: fpFixture })
        assert.strict.deepEqual([r.nCall, r.hasWork], [0, false])
        assert.strict.deepEqual(r.detail, ['Failed to convert html to docx: can not read the template: invalid zip data']) //原因只見於服務端之紀錄(logDetail為true時)
        assert.strict.deepEqual(r.rs.slice(0, 4).map((v) => v.slice(0, 2)), Array(4).fill([400, msgOf('templateBase64')]))
        assert.strict.deepEqual(r.rs.slice(4), Array(12).fill([500, msgFixed, 'html2docxFailed']))
    })

    it('拒收與損壞者皆不呼叫轉檔器; 超連結者寫入暫存模板後交轉檔器, 用畢刪除(子程序以假轉檔器記錄)', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let r = runServerWithFake(async ({ start, lsWork, params }) => {
            let s = await start({})
            let rs = []
            for (let templateBase64 of params) {
                let v = await s.post({ md: '# t', out: 'docx', templateBase64 })
                rs.push([v.status, v.body.template ?? null, (globalThis.fakeHtml2docxOpts || []).length, globalThis.fakeHtml2docxTempSize ?? null, lsWork('')])
            }
            return rs
        }, { dirWork: path.resolve(fdTmp, 'work-fake'), params: [b64Bad, b64Broken, b64Link], fpDocx: fpFixture })
        assert.strict.deepEqual(r, [
            [400, null, 0, null, []],
            [500, null, 0, null, []],
            [200, 'request', 1, [Buffer.from(b64Link, 'base64').length], []],
        ])
    })

    it('本機以檔案給之模板不檢查: cvMdToDocx之fpInTemp含外部關聯者照常交轉檔器(子程序以假轉檔器記錄)', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let script = [
            `let m = await import(process.env.T_MOD)`,
            `await m.default('./test/report.md', process.env.T_OUT, { fpInTemp: process.env.T_TPL })`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify(globalThis.fakeHtml2docxOpts.map((v) => v.fpInTemp)))`,
        ].join('\n')
        let fpExt = path.resolve(dirTemplates, 'ext.docx')
        let r = runWithFakeHtml2docx(script, {
            fpDocx: fpFixture,
            env: { T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href, T_OUT: path.resolve(fdTmp, 'local.docx'), T_TPL: fpExt },
        })
        assert.strict.deepEqual(r, [fpExt])
    })

})
