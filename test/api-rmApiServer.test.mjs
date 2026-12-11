import fs from 'fs'
import path from 'path'
import { pathToFileURL } from 'url'
import assert from 'assert'
import rmApiServer from '../src/rmApiServer.mjs'
import runWithFakeHtml2docx from './tools/fakeHtml2docx.mjs'
import { parts, buildDocx } from './tools/docxFixture.mjs'
import { withForeignBinLock } from './tools/foreignBinLock.mjs'


//rmApiServer: 直打HTTP端點(不經UI); docx相關以html路徵替代, 不需Word
describe('rmApiServer', function() {

    let fdTmp = path.resolve('./test/_tmp/api-rmApiServer')
    let dirWork = path.resolve(fdTmp, 'work')
    let token = 'tk-test'
    let svgB64 = fs.readFileSync('./test/cocktail.svg').toString('base64')
    let portMain = 8201 //固定埠(8000以上), 與api-rmApiClient(8211)錯開以免並行撞埠
    let portStop = 8202
    let srv = null
    let url = ''

    let post = (body, q = '', tk = token) => {
        let headers = { 'content-type': 'application/json' }
        if (tk !== '') {
            headers['x-api-token'] = tk
        }
        return fetch(`${url}/api/convert${q}`, { method: 'POST', headers, body: JSON.stringify(body) })
    }

    before(async function() {
        fs.mkdirSync(fdTmp, { recursive: true })
        srv = await rmApiServer({ port: portMain, host: '127.0.0.1', token, dirWork })
        url = `http://127.0.0.1:${portMain}`
    })

    after(async function() {
        if (srv) {
            await srv.stop()
        }
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    it('回傳物件與settings', function() {
        assert.strict.equal(srv.server.info.port, portMain)
        assert.strict.equal(srv.settings.port, portMain)
        assert.strict.equal(typeof srv.getState, 'function')
        assert.strict.equal(typeof srv.stop, 'function')
        assert.strict.equal(srv.settings.host, '127.0.0.1')
        assert.strict.equal(srv.settings.token, token)
        assert.strict.equal(srv.settings.maxMb, 256)
        assert.strict.equal(srv.settings.maxBytes, 256 * 1024 * 1024)
        assert.strict.equal(srv.settings.dirWork, dirWork)
        assert.strict.equal(srv.settings.templateDef, 'temp.docx')
        assert.strict.equal(/src[\\/]templates$/.test(srv.settings.dirTemplates), true) //預設模板夾為套件 src/templates
        assert.strict.equal(fs.existsSync(dirWork), true) //啟動時建立工作夾
    })

    it('GET / 不需token, 回服務說明', async function() {
        let res = await fetch(`${url}/`)
        assert.strict.equal(res.status, 200)
        let r = await res.json()
        assert.strict.equal(r.service, 'w-md2docx')
        assert.strict.deepEqual(Object.keys(r.endpoints), ['GET /api/health', 'GET /api/selftest', 'POST /api/convert'])
    })

    it('/api/* 無token或錯token回401', async function() {
        let res = await fetch(`${url}/api/health`)
        assert.strict.equal(res.status, 401)
        let r = await res.json()
        assert.strict.deepEqual(r, { success: false, error: 'unauthorized: a valid x-api-token header is required' })
        let res2 = await post({ md: '# t', out: 'html' }, '', 'bad')
        assert.strict.equal(res2.status, 401)
    })

    //MD-D1: 有效權杖於/api/*必驗(含未定義之路由, 先401而非404); MD-D9: 等長而內容不同、前綴相同、大小寫不同者皆拒
    it('/api/* 權杖比對: 等長錯值、前綴、大小寫不同皆401; 未定義之/api/路由亦須權杖', async function() {
        for (let tk of ['tk-tesT', 'tk-tes', 'tk-test-', 'TK-TEST']) {
            let res = await fetch(`${url}/api/health`, { headers: { 'x-api-token': tk } })
            assert.strict.equal(res.status, 401, tk)
        }
        let res1 = await fetch(`${url}/api/nope`)
        assert.strict.equal(res1.status, 401)
        let res2 = await fetch(`${url}/api/nope`, { headers: { 'x-api-token': token } })
        assert.strict.equal(res2.status, 404)
    })

    it('GET /api/health 回環境狀態', async function() {
        let res = await fetch(`${url}/api/health`, { headers: { 'x-api-token': token } })
        assert.strict.equal(res.status, 200)
        let r = await res.json()
        assert.strict.equal(r.success, true)
        assert.strict.equal(r.platform, process.platform)
        assert.strict.equal(r.node, process.version)
        assert.strict.equal(r.tokenRequired, true)
        assert.strict.equal(r.dirWork, dirWork)
        assert.strict.deepEqual(r.templates, ['temp.docx']) //套件僅附中性模板 temp.docx
        assert.strict.equal(path.basename(r.templateDefault), 'temp.docx')
        assert.strict.equal(r.queue, 0)
        assert.strict.equal(typeof r.winwordProcesses, 'number')
        assert.strict.equal(r.maxBytes, 256 * 1024 * 1024)
        assert.strict.equal(typeof r.docxReady, 'boolean')
        assert.strict.equal(r.docxReady, process.platform === 'win32')
        assert.strict.equal(typeof r.exeFound, 'boolean') //轉檔器是否已在w-html2docx之快取(診斷用, 不下載)
        assert.strict.equal(r.exeFound, r.exePath !== '')
        if (r.exeFound) {
            assert.strict.equal(path.basename(r.exePath), 'htmlToDocx.exe')
            assert.strict.equal(fs.existsSync(r.exePath), true)
        }
        assert.strict.equal(typeof r.exeDownloading, 'boolean') //他行程正取得轉檔器(持鎖)時為true(預設快取可能正被他測試檔取得, 故只驗型別與一致性)
        if (r.exeDownloading) {
            assert.strict.equal(r.exeFound, false)
        }
        let st = await srv.getState()
        assert.strict.equal(st.docxReady, r.docxReady)
        assert.strict.equal(st.exeFound, r.exeFound)
    })

    //R-DIAG-2: 他行程持有轉檔器之取得鎖(替身持鎖, 不下載)時, health 不得被卡住
    //  同步點為 HTTP 回應(事件); 防懸置上限由 withForeignBinLock 持有(逾時移除替身鎖並令 guarded 為 true)
    it('GET /api/health: 他行程持有轉檔器取得鎖時不等候, 回200且exeFound為false、exeDownloading為true, 其餘環境欄位照給', async function() {
        this.timeout(30000)
        let { value: v, guarded } = await withForeignBinLock(path.resolve(fdTmp, 'cache-held'), async () => {
            let res = await fetch(`${url}/api/health`, { headers: { 'x-api-token': token } })
            return { status: res.status, r: await res.json() }
        })
        assert.strict.equal(guarded, false, 'GET /api/health should not wait for the lock held by another process')
        assert.strict.equal(v.status, 200)
        assert.strict.equal(v.r.success, true)
        assert.strict.equal(v.r.exeFound, false)
        assert.strict.equal(v.r.exePath, '')
        assert.strict.equal(v.r.exeDownloading, true)
        assert.strict.equal(v.r.docxReady, process.platform === 'win32') //docxReady不以轉檔器存在或取得中為條件
        assert.strict.equal(v.r.platform, process.platform)
        assert.strict.equal(v.r.tokenRequired, true)
        assert.strict.deepEqual(v.r.templates, ['temp.docx'])
        assert.strict.equal(v.r.queue, 0)
    })

    it('POST /api/convert out=html: 回傳結構與資產內嵌', async function() {
        let res = await post({
            md: '# 標題A\n\n![p](pics/圖.svg)',
            name: '報告',
            out: 'html',
            assets: [{ path: 'pics/圖.svg', base64: svgB64 }],
        })
        assert.strict.equal(res.status, 200)
        let r = await res.json()
        assert.strict.equal(r.success, true)
        assert.strict.equal(r.name, '報告')
        assert.strict.equal(r.out, 'html')
        assert.strict.equal(r.nAssets, 1)
        assert.strict.equal(r.template, 'default') //服務端預設模板(temp.docx)存在
        assert.strict.equal(typeof r.ms, 'number')
        assert.strict.equal(r.docx, undefined)
        assert.strict.equal(r.html.fileName, '報告.html')
        assert.strict.equal(r.html.mime, 'text/html; charset=utf-8')
        let h = Buffer.from(r.html.base64, 'base64').toString('utf8')
        assert.strict.equal(h.includes('標題A'), true)
        assert.strict.equal(h.includes('src="data:image/png;base64,'), true)
    })

    it('POST /api/convert mdBase64 與 templateName 指定服務端模板', async function() {
        let res = await post({ mdBase64: Buffer.from('# b64', 'utf8').toString('base64'), out: 'html', templateName: 'temp.docx' })
        assert.strict.equal(res.status, 200)
        let r = await res.json()
        assert.strict.equal(r.template, 'server')
    })

    it('POST /api/convert templateBase64 夾帶模板, 用畢刪除暫存模板', async function() {
        let tplB64 = fs.readFileSync('./src/templates/temp.docx').toString('base64')
        let res = await post({ md: '# t', out: 'html', templateBase64: tplB64 })
        assert.strict.equal(res.status, 200)
        let r = await res.json()
        assert.strict.equal(r.template, 'request')
        assert.strict.equal(fs.readdirSync(dirWork).filter((v) => v.startsWith('tmpl_')).length, 0)
    })

    //templateBase64、template.base64為null或空字串時視為未給(不拒收), 改用其後之模板來源
    it('POST /api/convert templateBase64、template.base64為null或空字串時視為未給', async function() {
        for (let tpl of [{ templateBase64: null }, { templateBase64: '' }, { template: { base64: null } }, { template: { base64: '' } }]) {
            let res = await post({ md: '# t', out: 'html', ...tpl })
            assert.strict.equal(res.status, 200, JSON.stringify(tpl))
            assert.strict.notEqual((await res.json()).template, 'request', JSON.stringify(tpl))
        }
    })

    it('POST /api/convert 非JSON物件回400', async function() {
        let res = await fetch(`${url}/api/convert`, { method: 'POST', headers: { 'content-type': 'application/json', 'x-api-token': token }, body: '"str"' })
        assert.strict.equal(res.status, 400)
        let r = await res.json()
        assert.strict.deepEqual(r, { success: false, error: 'parameters must be provided as a JSON object' })
    })

    //MD-D6(V20): 輸入錯誤之訊息不回顯輸入值(templateName、asset path), 格式為invalid <name>: must be <desc>(V19)
    it('POST /api/convert 輸入錯誤回400(md為空/templateName不存在/資產穿越), 訊息不回顯輸入值', async function() {
        let res1 = await post({ out: 'html' })
        assert.strict.equal(res1.status, 400)
        assert.strict.deepEqual(await res1.json(), { success: false, error: 'md is empty: md (string) or mdBase64 is required' })
        let res2 = await post({ md: '# t', out: 'html', templateName: 'nope-ZZECHO.docx' })
        assert.strict.equal(res2.status, 400)
        assert.strict.deepEqual(await res2.json(), { success: false, error: 'invalid templateName: must be one of the available templates (temp.docx)' })
        let res3 = await post({ md: '# t', out: 'html', assets: [{ path: '../ZZECHO.png', base64: 'QUI=' }] })
        assert.strict.equal(res3.status, 400)
        assert.strict.deepEqual(await res3.json(), { success: false, error: 'invalid assets[0].path: must be inside the working folder' })
        let res4 = await post({ md: '# t', out: 'html', assets: [{ path: 'a.png', base64: 'QUI=' }, { path: 'C:/ZZECHO.png', base64: 'QUI=' }] })
        assert.strict.equal(res4.status, 400)
        assert.strict.deepEqual(await res4.json(), { success: false, error: 'invalid assets[1].path: must be a relative path' })
    })

    //MD-D14(MD3): base64欄位含非base64字元時拒收(400), 不寬鬆解碼續轉; 夾帶模板不寫入暫存
    it('POST /api/convert mdBase64、templateBase64、assets[i].base64非base64時回400且不殘留暫存', async function() {
        let cases = [
            [{ mdBase64: '#ZZECHO!', out: 'html' }, 'invalid opt.mdBase64: must be a base64 string'],
            [{ md: '# t', mdBase64: 'QUI=\n', out: 'html' }, 'invalid opt.mdBase64: must be a base64 string'], //給了即檢查(含換行之MIME形式亦拒)
            [{ mdBase64: 'data:text/markdown;base64,IyB0', out: 'html' }, 'invalid opt.mdBase64: must be a base64 string'], //mdBase64不收data URI前綴(templateBase64與assets[i].base64才收)
            [{ md: '# t', out: 'html', templateBase64: 'UEsDBA==ZZECHO!' }, 'invalid templateBase64: must be a base64 string'],
            [{ md: '# t', out: 'html', template: { base64: 'data:application/zip;base64,%%%' } }, 'invalid template.base64: must be a base64 string'],
            [{ md: '# t', out: 'html', assets: [{ path: 'a.png', base64: 'QUI=!' }] }, 'invalid assets[0].base64: must be a non-empty base64 string'],
            [{ md: '# t', out: 'html', assets: [{ path: 'a.png', base64: 'data:image/png;base64,' }] }, 'invalid assets[0].base64: must be a non-empty base64 string'],
        ]
        for (let [body, msg] of cases) {
            let res = await post(body)
            assert.strict.equal(res.status, 400, msg)
            assert.strict.deepEqual(await res.json(), { success: false, error: msg })
        }
        assert.strict.deepEqual(fs.readdirSync(dirWork).filter((v) => v.startsWith('tmpl_') || v.startsWith('job_')), [])
    })

    //MD-D2: optMd2html只轉交排版類白名單鍵; htmlTemp(整份html外殼)、imgConvertToBase64等不轉交, 白名單鍵照常生效
    it('POST /api/convert optMd2html: 白名單鍵(tableBorderColor)生效, htmlTemp與未列之鍵不轉交', async function() {
        let res = await post({
            md: '# t\n\n| a | b |\n|---|---|\n| 1 | 2 |\n',
            out: 'html',
            optMd2html: {
                tableBorderColor: '#a1b2c3',
                htmlTemp: '<html><head><title>{title}</title></head><body>ZZHTMLTEMP{html}</body></html>',
                imgConvertToBase64: false,
            },
        })
        assert.strict.equal(res.status, 200)
        let h = Buffer.from((await res.json()).html.base64, 'base64').toString('utf8')
        assert.strict.equal(h.includes('#a1b2c3'), true) //正對照: 白名單鍵有轉交
        assert.strict.equal(h.includes('ZZHTMLTEMP'), false) //htmlTemp不轉交
    })

    it('POST /api/convert 轉檔錯誤(資產缺漏)回500', async function() {
        let res = await post({ md: '# t\n\n<img src="no.png" />', out: 'html' })
        assert.strict.equal(res.status, 500)
        assert.strict.deepEqual(await res.json(), { success: false, error: 'Failed to convert md to html: the referenced file (no.png) does not exist, please make sure it is included in assets' })
    })

    it('POST /api/convert?download=1 單一格式直接回二進位, 中文檔名走filename*', async function() {
        let res = await post({ md: '# hi', out: 'html', name: '報告' }, '?download=1')
        assert.strict.equal(res.status, 200)
        assert.strict.equal(res.headers.get('content-type').startsWith('text/html'), true)
        assert.strict.equal(res.headers.get('content-disposition'), `attachment; filename="__.html"; filename*=UTF-8''%E5%A0%B1%E5%91%8A.html`)
        let h = await res.text()
        assert.strict.equal(h.includes('hi'), true)
    })

    it('POST /api/convert?download=true out=both 轉檔前即回400', async function() {
        let res = await post({ md: '# hi', out: 'both' }, '?download=true')
        assert.strict.equal(res.status, 400)
        assert.strict.deepEqual(await res.json(), { success: false, error: 'download only supports out of html or docx (single format)' })
    })

    it('工作夾於請求後不殘留job_', async function() {
        assert.strict.equal(fs.readdirSync(dirWork).filter((v) => v.startsWith('job_')).length, 0)
    })

    //K3: 非安全、非寫入目標之鍵給了而無效時採預設; MD-D8(MD17): maxMb之Infinity與超過上限8589934591者(如1e308, 乘1024*1024後溢位)取預設(不得使上限失效)
    it('opt非法值(maxMb、templateDef、dirTemplates、autoStart)採預設; 未給port/host/token採預設; autoStart=false不啟動', async function() {
        for (let maxMb of [-1, 0, 'x', Infinity, 'Infinity', null, 1e308, 8589934592]) {
            let s2 = await rmApiServer({ maxMb, templateDef: '', dirTemplates: 5, autoStart: false, dirWork: path.resolve(fdTmp, 'work2') })
            assert.strict.equal(s2.settings.port, 22000)
            assert.strict.equal(s2.settings.host, '0.0.0.0')
            assert.strict.equal(s2.settings.token, '')
            assert.strict.equal(s2.settings.maxMb, 256, String(maxMb))
            assert.strict.equal(s2.settings.maxBytes, 256 * 1024 * 1024, String(maxMb))
            assert.strict.equal(s2.settings.templateDef, 'temp.docx')
            assert.strict.equal(/src[\\/]templates$/.test(s2.settings.dirTemplates), true)
            assert.strict.equal(s2.server.info.started, 0) //未啟動
            await s2.stop()
        }
        let s3 = await rmApiServer({ maxMb: 0.5, autoStart: 'x', port: 0, dirWork: path.resolve(fdTmp, 'work2') })
        try {
            assert.strict.equal(s3.settings.maxMb, 0.5)
            assert.strict.equal(s3.settings.port, 0) //0為由系統配置
            assert.strict.equal(s3.server.info.started > 0, true) //autoStart非布林採預設true
            assert.strict.equal(s3.server.info.port > 0, true)
        }
        finally {
            await s3.stop()
        }
        //K3、V11: opt.debug為true時, maxMb無效之警告指出鍵、應給之形式與所用預設(不含值)
        let logs = []
        let s4 = await rmApiServer({ maxMb: 'ZZECHO', autoStart: false, dirWork: path.resolve(fdTmp, 'work2'), debug: true, funLog: (m) => logs.push(m) })
        await s4.stop()
        assert.strict.deepEqual(logs.filter((m) => m.startsWith('[w-md2docx rmApiServer] invalid opt.maxMb')), ['[w-md2docx rmApiServer] invalid opt.maxMb: must be a positive number up to 8589934591, using default 256'])
        assert.strict.equal(logs.some((m) => m.includes('ZZECHO')), false)
    })

    //MD-D1、MD15、MD-D7(MD14)、MD-D13(MD2): 安全相關(token)、監聽位址(host、port)、寫入目標(dirWork)給了而無效即拒(Error, 固定訊息不含輸入值), 且拒收前無任何副作用(不建工作夾)
    it('opt之token、host、port、dirWork給了而無效即reject, 訊息固定且不建工作夾', async function() {
        let dirNew = path.resolve(fdTmp, 'work-reject')
        let msgToken = 'invalid opt.token: must be an empty string or a string that is not only whitespace'
        let msgHost = 'invalid opt.host: must be a non-empty string'
        let msgPort = 'invalid opt.port: must be an integer from 0 to 65535'
        let msgDirWork = 'invalid opt.dirWork: must be a non-blank path string without NUL (or an empty string for the default)'
        let cases = [
            [{ token: 5 }, msgToken],
            [{ token: '   ' }, msgToken],
            [{ token: true }, msgToken],
            [{ host: '' }, msgHost],
            [{ host: '  ' }, msgHost],
            [{ host: 5 }, msgHost],
            [{ port: 'x' }, msgPort],
            [{ port: 70000 }, msgPort],
            [{ port: 65536 }, msgPort],
            [{ port: -1 }, msgPort],
            [{ port: 1.5 }, msgPort],
            [{ port: '0x10' }, msgPort],
            [{ port: Infinity }, msgPort],
            [{ dirWork: 5 }, msgDirWork],
            [{ dirWork: '   ' }, msgDirWork],
            [{ dirWork: `a${String.fromCharCode(0)}b` }, msgDirWork],
        ]
        for (let [o, msg] of cases) {
            await assert.rejects(rmApiServer({ dirWork: dirNew, ...o, autoStart: false }), (e) => {
                assert.ok(e instanceof Error, msg)
                assert.strict.equal(e.message, msg)
                return true
            })
        }
        assert.strict.equal(fs.existsSync(dirNew), false)
        await assert.rejects(rmApiServer('x'), (e) => e instanceof Error && e.message === 'invalid opt: must be a readable object')
    })

    //MD-D1: token未給、null、''不啟用認證; 有效token去除前後空白後啟用
    it('token未給/null/空字串不啟用認證; 前後空白去除後啟用', async function() {
        for (let o of [{}, { token: null }, { token: '' }]) {
            let s = await rmApiServer({ ...o, autoStart: false, dirWork: path.resolve(fdTmp, 'work2') })
            assert.strict.equal(s.settings.token, '')
            assert.strict.equal((await s.getState()).tokenRequired, false)
            await s.stop()
        }
        let s = await rmApiServer({ token: ' tk ', autoStart: false, dirWork: path.resolve(fdTmp, 'work2') })
        assert.strict.equal(s.settings.token, 'tk')
        assert.strict.equal((await s.getState()).tokenRequired, true)
        await s.stop()
    })

    //MD-D7(MD14): port之上界65535可(下界0見上方之案); templateDef為非空字串時去除前後空白採用; MD-D8(MD17): maxMb之上限8589934591(maxBytes不超過安全整數)
    it('port為65535可; templateDef去除前後空白; maxMb為8589934591可', async function() {
        let s = await rmApiServer({ port: 65535, templateDef: ' my.docx ', maxMb: 8589934591, autoStart: false, dirWork: path.resolve(fdTmp, 'work2') })
        try {
            assert.strict.equal(s.settings.port, 65535)
            assert.strict.equal(s.settings.templateDef, 'my.docx')
            assert.strict.equal(s.settings.maxMb, 8589934591)
            assert.strict.equal(s.settings.maxBytes, 8589934591 * 1024 * 1024)
            assert.strict.equal(Number.isSafeInteger(s.settings.maxBytes), true)
        }
        finally {
            await s.stop()
        }
    })

    //模板名之錯誤訊息列出服務端可用之模板名, 無可用模板時為none(不回顯請求之值)
    it('服務端無可用模板時, templateName之錯誤訊息列為none', async function() {
        let dirTplNone = path.resolve(fdTmp, 'templates-none')
        fs.mkdirSync(dirTplNone, { recursive: true })
        let s = await rmApiServer({ port: 0, host: '127.0.0.1', dirTemplates: dirTplNone, dirWork: path.resolve(fdTmp, 'work-none') })
        try {
            let res = await fetch(`http://127.0.0.1:${s.server.info.port}/api/convert`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ md: '# t', out: 'html', templateName: 'a.docx' }) })
            assert.strict.equal(res.status, 400)
            assert.strict.deepEqual(await res.json(), { success: false, error: 'invalid templateName: must be one of the available templates (none)' })
        }
        finally {
            await s.stop()
        }
    })

    it('stop後不再回應', async function() {
        let s3 = await rmApiServer({ port: portStop, host: '127.0.0.1', dirWork: path.resolve(fdTmp, 'work3') })
        let u3 = `http://127.0.0.1:${portStop}`
        let res = await fetch(`${u3}/api/health`)
        assert.strict.equal(res.status, 200) //無token時不需標頭
        await s3.stop()
        await assert.rejects(fetch(`${u3}/api/health`, { signal: AbortSignal.timeout(3000) }))
    })

    it('模板夾之Word擁有者檔(~$開頭)與非docx檔不列為可用模板, 亦不可以templateName指定', async function() {
        //可用模板之列出(health之templates、錯誤訊息)與指定(templateName)為同一集合
        //why: Word開啟模板轉檔期間於同資料夾建~$開頭之擁有者檔(如temp.docx之~$mp.docx, 2026-10-10實測), 不得被列出或取用
        let portTpl = 8204 //固定埠, 與本檔 8201、8202、8203 錯開
        let dirTpl = path.resolve(fdTmp, 'templates')
        fs.mkdirSync(dirTpl, { recursive: true })
        fs.copyFileSync('./src/templates/temp.docx', path.resolve(dirTpl, 'a.docx'))
        fs.writeFileSync(path.resolve(dirTpl, '~$a.docx'), 'owner')
        fs.writeFileSync(path.resolve(dirTpl, 'b.txt'), 'b')
        let s4 = await rmApiServer({ port: portTpl, host: '127.0.0.1', dirTemplates: dirTpl, templateDef: 'a.docx', dirWork: path.resolve(fdTmp, 'work4') })
        try {
            let u4 = `http://127.0.0.1:${portTpl}`
            let convert = (templateName) => fetch(`${u4}/api/convert`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ md: '# t', out: 'html', templateName }) })
            let r = await (await fetch(`${u4}/api/health`)).json()
            assert.strict.deepEqual(r.templates, ['a.docx'])
            for (let fn of ['~$a.docx', 'b.txt']) {
                let res = await convert(fn)
                assert.strict.equal(res.status, 400)
                assert.strict.deepEqual(await res.json(), { success: false, error: 'invalid templateName: must be one of the available templates (a.docx)' })
            }
            let res2 = await convert('a.docx')
            assert.strict.equal(res2.status, 200)
            assert.strict.equal((await res2.json()).template, 'server')
        }
        finally {
            await s4.stop()
        }
    })

    it('POST /api/convert keepCaption與toc: 轉傳至轉檔且回應帶兩者之結果(子程序以假轉檔器取代w-html2docx, 文件無標題時目錄為skip)', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let fpFixture = path.resolve(fdTmp, 'fixture-fig-nohead.docx')
        fs.writeFileSync(fpFixture, buildDocx(parts.cover() + parts.pic() + parts.capFig('圖1 系統架構')))
        let portToc = 8203 //固定埠, 與本檔 8201、8202 錯開
        let script = [
            `let m = await import(process.env.T_MOD)`,
            `let s = await m.default({ port: ${portToc}, host: '127.0.0.1', dirWork: process.env.T_WORK })`,
            `let res = await fetch('http://127.0.0.1:${portToc}/api/convert', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ md: '# t', out: 'docx', keepCaption: 'true', toc: { maxLevels: 2, timeoutMs: 1 } }) })`,
            `let j = await res.json()`,
            `await s.stop()`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ status: res.status, success: j.success, toc: j.toc, keepCaption: j.keepCaption, hasDocx: typeof j.docx === 'object' }))`,
        ].join('\n')
        let res = runWithFakeHtml2docx(script, {
            fpDocx: fpFixture,
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/rmApiServer.mjs')).href,
                T_WORK: path.resolve(fdTmp, 'work-toc'),
            },
        })
        assert.strict.equal(res.status, 200)
        assert.strict.equal(res.success, true)
        assert.strict.equal(res.hasDocx, true)
        assert.strict.equal(res.toc.skip, 'no heading (paragraph with an outline level) is found, the TOC is not added')
        assert.strict.deepEqual([res.keepCaption.figs, res.keepCaption.keepNext, res.keepCaption.changed], [1, 1, true]) //字串'true'視同true
    })

    it('POST /api/convert 回傳內容超過可置於JSON字串之base64上限: 回500與指出原因之訊息, 服務行程不中止且之後的請求照常處理(子程序以假轉檔器產出稀疏檔)', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let portBig = 8206 //固定埠, 與本檔 8201～8205 錯開
        let script = [
            `let m = await import(process.env.T_MOD)`,
            `let s = await m.default({ port: ${portBig}, host: '127.0.0.1', dirWork: process.env.T_WORK })`,
            `let post = (body) => fetch('http://127.0.0.1:${portBig}/api/convert', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) })`,
            `let res = await post({ md: '# t', out: 'docx' })`,
            `let j = await res.json()`,
            `let res2 = await post({ md: '# t', out: 'html' })`,
            `let j2 = await res2.json()`,
            `await s.stop()`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ status: res.status, j, status2: res2.status, success2: j2.success }))`,
        ].join('\n')
        let res = runWithFakeHtml2docx(script, {
            size: 410000000, //稀疏檔(約410 MB), 不實寫
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/rmApiServer.mjs')).href,
                T_WORK: path.resolve(fdTmp, 'work-big'),
            },
        })
        assert.strict.equal(res.status, 500)
        assert.strict.deepEqual(res.j, { success: false, error: 'the result is too large to be returned as base64 in one JSON string: docx 410000000 bytes (546666668 chars of base64 in total), over the limit of 535822312 chars (about 401866734 bytes of files in total)' })
        assert.strict.equal(res.status2, 200) //行程仍存活, out=html 不經 docx 照常回傳
        assert.strict.equal(res.success2, true)
        assert.strict.equal(fs.readdirSync(path.resolve(fdTmp, 'work-big')).filter((v) => v.startsWith('job_')).length, 0)
    })

    it('POST /api/convert optHtml2docx: 未給imgHeightReserveLines時以4傳予w-html2docx, 給null(停用)或數字原樣傳下(子程序以假轉檔器記錄所收設定)', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let fpFixture = path.resolve(fdTmp, 'fixture-plain.docx')
        fs.writeFileSync(fpFixture, buildDocx(parts.cover() + parts.body('內容。')))
        let portOpt = 8205 //固定埠, 與本檔 8201～8204 錯開
        let script = [
            `let m = await import(process.env.T_MOD)`,
            `let s = await m.default({ port: ${portOpt}, host: '127.0.0.1', dirWork: process.env.T_WORK })`,
            `let status = []`,
            `for (let optHtml2docx of [undefined, { imgHeightReserveLines: null }, { imgHeightReserveLines: 6 }]) {`,
            `    let res = await fetch('http://127.0.0.1:${portOpt}/api/convert', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ md: '# t', out: 'docx', optHtml2docx }) })`,
            `    await res.json()`,
            `    status.push(res.status)`,
            `}`,
            `await s.stop()`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ status, got: globalThis.fakeHtml2docxOpts.map((v) => v.imgHeightReserveLines) }))`,
        ].join('\n')
        let res = runWithFakeHtml2docx(script, {
            fpDocx: fpFixture,
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/rmApiServer.mjs')).href,
                T_WORK: path.resolve(fdTmp, 'work-opt'),
            },
        })
        assert.strict.deepEqual(res.status, [200, 200, 200])
        assert.strict.deepEqual(res.got, [4, null, 6]) //經JSON傳遞: 未給即缺鍵而補4, null保留
    })

    //MD-D2: 請求之optHtml2docx只轉交排版類白名單鍵(fontFamilies、imgRatioWidthMax、imgRatioHeightMax、imgHeightReserveLines);
    //  timeout(逾時後經COM啟動之WINWORD殘留)、saveRetryCount、saveRetryInterval、fpInTemp(服務端本機路徑)與未列之鍵忽略而不拒絕;
    //  服務端無可用模板時請求之fpInTemp亦不得到達w-html2docx; optMd2html之htmlTemp亦不進入交予Word之中介html
    it('POST /api/convert optHtml2docx與optMd2html: 只轉交白名單鍵, timeout、saveRetry*、fpInTemp、htmlTemp與未列之鍵不轉交(子程序以假轉檔器記錄所收設定)', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let fpFixture = path.resolve(fdTmp, 'fixture-wl.docx')
        fs.writeFileSync(fpFixture, buildDocx(parts.cover() + parts.body('內容。')))
        let dirTplEmpty = path.resolve(fdTmp, 'templates-empty')
        fs.mkdirSync(dirTplEmpty, { recursive: true })
        let portWl = 8207 //固定埠, 與本檔 8201～8206 錯開
        let body = {
            md: '# t\n\n| a | b |\n|---|---|\n| 1 | 2 |\n',
            out: 'docx',
            optHtml2docx: {
                timeout: 1,
                saveRetryCount: 9,
                saveRetryInterval: 1,
                fpInTemp: path.resolve(fdTmp, 'evil.docx'),
                zzUnknown: 1,
                fontFamilies: ['ZzFont'],
                imgRatioWidthMax: 0.5,
                imgRatioHeightMax: 0.6,
                imgHeightReserveLines: 3,
            },
            optMd2html: {
                tableBorderColor: '#a1b2c3',
                htmlTemp: '<html><head><title>{title}</title></head><body>ZZHTMLTEMP{html}</body></html>',
            },
        }
        let script = [
            `let m = await import(process.env.T_MOD)`,
            `let s = await m.default({ port: ${portWl}, host: '127.0.0.1', dirWork: process.env.T_WORK, dirTemplates: process.env.T_TPL })`,
            `let res = await fetch('http://127.0.0.1:${portWl}/api/convert', { method: 'POST', headers: { 'content-type': 'application/json' }, body: process.env.T_BODY })`,
            `let j = await res.json()`,
            `await s.stop()`,
            `let h = globalThis.fakeHtml2docxHtml[0]`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ status: res.status, success: j.success, template: j.template, opts: globalThis.fakeHtml2docxOpts, border: h.includes('#a1b2c3'), temp: h.includes('ZZHTMLTEMP') }))`,
        ].join('\n')
        let res = runWithFakeHtml2docx(script, {
            fpDocx: fpFixture,
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/rmApiServer.mjs')).href,
                T_WORK: path.resolve(fdTmp, 'work-wl'),
                T_TPL: dirTplEmpty,
                T_BODY: JSON.stringify(body),
            },
        })
        assert.strict.equal(res.status, 200)
        assert.strict.equal(res.success, true)
        assert.strict.equal(res.template, 'none') //服務端無可用模板
        assert.strict.deepEqual(res.opts, [{ fontFamilies: ['ZzFont'], imgRatioWidthMax: 0.5, imgRatioHeightMax: 0.6, imgHeightReserveLines: 3 }])
        assert.strict.equal(res.border, true) //正對照: optMd2html之白名單鍵進入中介html
        assert.strict.equal(res.temp, false)
    })

    //templateBase64可帶data URI前綴; 夾帶之模板寫入工作夾之暫存檔(tmpl_前綴、.docx)後交轉檔器(內容完整), 用畢刪除
    it('POST /api/convert templateBase64(帶data URI前綴)轉docx: 暫存模板寫於工作夾(tmpl_前綴)且內容完整交轉檔器, 用畢刪除(子程序以假轉檔器記錄)', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let fpFixture = path.resolve(fdTmp, 'fixture-tpl.docx')
        fs.writeFileSync(fpFixture, buildDocx(parts.cover() + parts.body('內容。')))
        let fpTpl = path.resolve('./src/templates/temp.docx')
        let dirWorkTpl = path.resolve(fdTmp, 'work-tpl')
        let portTplB64 = 8209 //固定埠, 與本檔 8201～8208 錯開
        let script = [
            `let fs = await import('node:fs')`,
            `let m = await import(process.env.T_MOD)`,
            `let s = await m.default({ port: ${portTplB64}, host: '127.0.0.1', dirWork: process.env.T_WORK })`,
            `let body = { md: '# t', out: 'docx', templateBase64: 'data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,' + fs.readFileSync(process.env.T_TPLFILE).toString('base64') }`,
            `let res = await fetch('http://127.0.0.1:${portTplB64}/api/convert', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) })`,
            `let j = await res.json()`,
            `await s.stop()`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ status: res.status, template: j.template, fpTemps: globalThis.fakeHtml2docxOpts.map((v) => v.fpInTemp), sizes: globalThis.fakeHtml2docxTempSize }))`,
        ].join('\n')
        let res = runWithFakeHtml2docx(script, {
            fpDocx: fpFixture,
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/rmApiServer.mjs')).href,
                T_WORK: dirWorkTpl,
                T_TPLFILE: fpTpl,
            },
        })
        assert.strict.equal(res.status, 200)
        assert.strict.equal(res.template, 'request')
        assert.strict.equal(res.fpTemps.length, 1)
        assert.strict.equal(path.dirname(res.fpTemps[0]), dirWorkTpl)
        assert.strict.equal(path.basename(res.fpTemps[0]).startsWith('tmpl_'), true, res.fpTemps[0])
        assert.strict.equal(res.fpTemps[0].endsWith('.docx'), true, res.fpTemps[0])
        assert.strict.deepEqual(res.sizes, [fs.statSync(fpTpl).size]) //轉檔器被呼叫時暫存模板已完整寫入
        assert.strict.deepEqual(fs.readdirSync(dirWorkTpl).filter((v) => v.startsWith('tmpl_')), [])
    })

    //MD-D5: 轉檔失敗(非輸入錯誤)回500與固定訊息, 不回傳服務端內部訊息(含路徑); 詳情只記於服務端(console.error)
    it('POST /api/convert 轉檔器失敗: 回500與固定訊息, 內部訊息(含服務端路徑)只記於服務端(子程序以假轉檔器reject)', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let portErr = 8208 //固定埠, 與本檔 8201～8207 錯開
        let script = [
            `let logs = []`,
            `console.error = (...a) => { logs.push(a.join(' ')) }`,
            `let m = await import(process.env.T_MOD)`,
            `let s = await m.default({ port: ${portErr}, host: '127.0.0.1', dirWork: process.env.T_WORK })`,
            `let res = await fetch('http://127.0.0.1:${portErr}/api/convert', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ md: '# t', out: 'docx' }) })`,
            `let text = await res.text()`,
            `await s.stop()`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify({ status: res.status, text, logs }))`,
        ].join('\n')
        let res = runWithFakeHtml2docx(script, {
            reject: 'code[1]:\nerror: com_error at C:\\ZzSecretDir\\job\\x.docx',
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/rmApiServer.mjs')).href,
                T_WORK: path.resolve(fdTmp, 'work-err'),
            },
        })
        assert.strict.equal(res.status, 500)
        assert.strict.deepEqual(JSON.parse(res.text), { success: false, error: 'Failed to convert: an error occurred on the conversion service, please see the service log for details' })
        assert.strict.equal(res.text.includes('ZzSecretDir'), false)
        assert.strict.equal(res.logs.some((v) => v.includes('ZzSecretDir')), true) //詳情記於服務端
        assert.strict.equal(fs.readdirSync(path.resolve(fdTmp, 'work-err')).filter((v) => v.startsWith('job_')).length, 0)
    })

})
