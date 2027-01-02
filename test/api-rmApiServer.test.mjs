import fs from 'fs'
import path from 'path'
import http from 'http'
import { pathToFileURL } from 'url'
import assert from 'assert'
import rmApiServer from '../src/rmApiServer.mjs'
import cvMdTo from '../src/cvMdTo.mjs'
import runWithFakeHtml2docx from './tools/fakeHtml2docx.mjs'
import runServerWithFake from './tools/serverFake.mjs'
import { parts, buildDocx } from './tools/docxFixture.mjs'
import { genTallPng } from './tools/imgFixture.mjs'
import { withForeignBinLock } from './tools/foreignBinLock.mjs'
import { startServerChild, sendRaw } from './tools/serverChild.mjs'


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

    //fetchClose: 對共用伺服器之請求一律要求用畢關閉連線, 不留閒置連線給之後之請求(規則帳本 R-TEST-3)
    //why: 本檔有數案以同步子行程執行(tools/fakeHtml2docx.mjs), 其間事件迴圈停住; 停住約6秒者, 閒置連線已由伺服端關閉而用戶端尚未得知, 下一個請求即得ECONNRESET
    let fetchClose = (u, o = {}) => fetch(u, { ...o, headers: { ...o.headers, connection: 'close' } })

    let post = (body, q = '', tk = token) => {
        let headers = { 'content-type': 'application/json' }
        if (tk !== '') {
            headers['x-api-token'] = tk
        }
        return fetchClose(`${url}/api/convert${q}`, { method: 'POST', headers, body: JSON.stringify(body) })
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
        assert.strict.equal(srv.settings.token, '***') //settings不含權杖原值(啟用時為***)
        assert.strict.equal(JSON.stringify(srv.settings).includes(token), false)
        assert.strict.equal(srv.settings.maxMb, 256)
        assert.strict.equal(srv.settings.maxBytes, 256 * 1024 * 1024)
        assert.strict.equal(srv.settings.dirWork, dirWork)
        assert.strict.equal(Number.isSafeInteger(srv.settings.nClean) && srv.settings.nClean >= 0, true) //啟動時清除之逾時工作夾數
        assert.strict.equal(srv.settings.templateDef, 'temp.docx')
        assert.strict.equal(/src[\\/]templates$/.test(srv.settings.dirTemplates), true) //預設模板夾為套件 src/templates
        assert.strict.equal(fs.existsSync(dirWork), true) //啟動時建立工作夾
    })

    it('GET / 不需token, 回服務說明', async function() {
        let res = await fetchClose(`${url}/`)
        assert.strict.equal(res.status, 200)
        let r = await res.json()
        assert.strict.equal(r.service, 'w-md2docx')
        assert.strict.deepEqual(Object.keys(r.endpoints), ['GET /api/health', 'GET /api/selftest', 'POST /api/convert'])
    })

    it('/api/* 無token或錯token回401', async function() {
        let res = await fetchClose(`${url}/api/health`)
        assert.strict.equal(res.status, 401)
        let r = await res.json()
        assert.strict.deepEqual(r, { success: false, error: 'unauthorized' })
        let res2 = await post({ md: '# t', out: 'html' }, '', 'bad')
        assert.strict.equal(res2.status, 401)
    })

    //R-SEC-4: 驗證由各路由宣告, 未知路徑不屬任何路由, 不論有無權杖皆404; MD-D9: 等長而內容不同、前綴相同、大小寫不同者皆拒
    it('/api/* 權杖比對: 等長錯值、前綴、大小寫不同皆401; 未定義之/api/路由不論有無權杖皆404', async function() {
        for (let tk of ['tk-tesT', 'tk-tes', 'tk-test-', 'TK-TEST']) {
            let res = await fetchClose(`${url}/api/health`, { headers: { 'x-api-token': tk } })
            assert.strict.equal(res.status, 401, tk)
        }
        let res1 = await fetchClose(`${url}/api/nope`)
        assert.strict.equal(res1.status, 404)
        let res2 = await fetchClose(`${url}/api/nope`, { headers: { 'x-api-token': token } })
        assert.strict.equal(res2.status, 404)
    })

    it('GET /api/health 回環境狀態', async function() {
        let res = await fetchClose(`${url}/api/health`, { headers: { 'x-api-token': token } })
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
            let res = await fetchClose(`${url}/api/health`, { headers: { 'x-api-token': token } })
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

    //給了而不在清單內者一律拒絕, 不靜默改用預設模板(否則請求端得到版面不同之成功結果)
    it('POST /api/convert templateName給了而不在可用模板之清單內(含路徑、前後空白、大小寫不同、非字串)回400, 同時夾帶模板者亦同; undefined、null、空字串才用預設', async function() {
        let msg = 'invalid templateName: must be one of the available templates (temp.docx)'
        let tplB64 = fs.readFileSync('./src/templates/temp.docx').toString('base64')
        for (let v of ['templates/temp.docx', '../templates/temp.docx', './temp.docx', '.\\temp.docx', path.resolve('./src/templates/temp.docx'), ' temp.docx', 'temp.docx ', '   ', 'TEMP.docx', 'temp', 5, 0, true, false, {}, [], ['temp.docx']]) {
            for (let more of [{}, { templateBase64: tplB64 }]) {
                let res = await post({ md: '# t', out: 'html', templateName: v, ...more })
                assert.strict.equal(res.status, 400, JSON.stringify(v))
                assert.strict.deepEqual(await res.json(), { success: false, error: msg }, JSON.stringify(v))
            }
        }
        assert.strict.deepEqual(fs.readdirSync(dirWork).filter((v) => v.startsWith('tmpl_') || v.startsWith('job_')), [])
        for (let tpl of [{}, { templateName: null }, { templateName: '' }]) {
            let res = await post({ md: '# t', out: 'html', ...tpl })
            assert.strict.deepEqual([res.status, (await res.json()).template], [200, 'default'], JSON.stringify(tpl))
        }
    })

    it('模板檔為指向檔案之連結時照常採用(預設與以templateName指定者)', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let fpDocx = path.resolve(fdTmp, 'fixture-lnk.docx')
        fs.writeFileSync(fpDocx, buildDocx(parts.body('內容。')))
        let r = runServerWithFake(async ({ fs, path, start, dirWork }) => {
            let dirTemplates = path.join(dirWork, 'tpl')
            fs.mkdirSync(dirTemplates, { recursive: true })
            fs.writeFileSync(path.join(dirTemplates, 'lnk.docx'), 'TEMPLATE')
            //以替身令狀態查詢回報為連結(建立檔案之符號連結須另有權限)
            let ori = fs.lstatSync
            fs.lstatSync = (p, ...a) => {
                let s = ori.call(fs, p, ...a)
                if (path.basename(String(p)) === 'lnk.docx') {
                    s.isFile = () => false
                    s.isSymbolicLink = () => true
                }
                return s
            }
            let s = await start({ dirTemplates, templateDef: 'lnk.docx' })
            let health = await s.get('/api/health')
            let r1 = await s.post({ md: '# t', out: 'docx' })
            let r2 = await s.post({ md: '# t', out: 'docx', templateName: 'lnk.docx' })
            return [health.body.templateDefault === path.join(dirTemplates, 'lnk.docx'), r1.status, r1.body.template, r2.status, r2.body.template, globalThis.fakeHtml2docxTempSize]
        }, { dirWork: path.resolve(fdTmp, 'work-lnk'), fpDocx })
        assert.strict.deepEqual(r, [true, 200, 'default', 200, 'server', [8, 8]])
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
        let res = await fetchClose(`${url}/api/convert`, { method: 'POST', headers: { 'content-type': 'application/json', 'x-api-token': token }, body: '"str"' })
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

    //規則帳本 R-ASSET-1
    it('POST /api/convert 資產名稱為Windows保留裝置名或以點、空格結尾, 或寫不出(與另一資產之資料夾同名)時回400, 訊息不含路徑且不殘留作業夾', async function() {
        let msgName = (i) => `invalid assets[${i}].path: must not contain a name that is reserved on Windows or ends with a dot or space`
        for (let [paths, msg] of [
            [['NUL'], msgName(0)],
            [['a.png', 'pics/con'], msgName(1)],
            [['AUX/ZZECHO.png'], msgName(0)],
            [['ZZECHO.'], msgName(0)],
            [['ZZECHO%20/a.png'], msgName(0)],
            [['ZZECHO/a.png', 'ZZECHO'], 'invalid assets[1].path: must be a path that can be written as a file'],
        ]) {
            let res = await post({ md: '# t', out: 'html', assets: paths.map((v) => ({ path: v, base64: 'QUI=' })) })
            assert.strict.equal(res.status, 400, paths.join())
            assert.strict.deepEqual(await res.json(), { success: false, error: msg }, paths.join())
        }
        assert.strict.deepEqual(fs.readdirSync(dirWork).filter((v) => v.startsWith('job_')), [])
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
        assert.strict.deepEqual(await res.json(), { missing: ['no.png'], success: false, error: 'the referenced asset does not exist, please make sure it is included in assets' })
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
        let s4 = await rmApiServer({ maxMb: 'ZZECHO', keepWork: 'ZZECHO', autoStart: false, dirWork: path.resolve(fdTmp, 'work2'), debug: true, funLog: (m) => logs.push(m) })
        await s4.stop()
        assert.strict.deepEqual(logs.filter((m) => m.startsWith('[w-md2docx rmApiServer] invalid opt.maxMb')), ['[w-md2docx rmApiServer] invalid opt.maxMb: must be a positive number up to 8589934591, using default 256'])
        assert.strict.deepEqual(logs.filter((m) => m.startsWith('[w-md2docx rmApiServer] invalid opt.keepWork')), ['[w-md2docx rmApiServer] invalid opt.keepWork: must be a boolean, using the default']) //未給預設值說明時getOptReader用the default(autoStart同)
        assert.strict.equal(logs.some((m) => m.includes('ZZECHO')), false)
    })

    //MD-D1、MD15、MD-D7(MD14)、MD-D13(MD2): 安全相關(token)、監聽位址(host、port)、寫入目標(dirWork)給了而無效即拒(Error, 固定訊息不含輸入值), 且拒收前無任何副作用(不建工作夾)
    it('opt之token、host、port、dirWork給了而無效即reject, 訊息固定且不建工作夾', async function() {
        let dirNew = path.resolve(fdTmp, 'work-reject')
        let msgToken = 'invalid opt.token: must be an empty string or a string that is not only whitespace'
        let msgTokenFmt = 'createServGate: invalid opt.token: must be a string of 1 to 4096 visible ASCII characters without spaces' //格式由關卡判定
        let msgHost = 'invalid opt.host: must be a non-empty string'
        let msgPort = 'invalid opt.port: must be an integer from 0 to 65535'
        let msgDirWork = 'invalid opt.dirWork: must be a non-blank path string without NUL (or an empty string for the default)'
        let cases = [
            [{ token: 5 }, msgToken],
            [{ token: '   ' }, msgToken],
            [{ token: true }, msgToken],
            [{ token: 'a b' }, msgTokenFmt],
            [{ token: `${String.fromCharCode(233)}1` }, msgTokenFmt],
            [{ token: 'a'.repeat(4097) }, msgTokenFmt],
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
        //以夾具資料夾為cwd: 相對之dirWork(如全空白)一旦被放行即建於cwd下, 不得落在套件根(檢查被拿掉時曾於套件根留下空白名稱之殘留夾)
        let fdCwd = path.resolve(fdTmp, 'cwd-reject')
        fs.mkdirSync(fdCwd, { recursive: true })
        let cwd0 = process.cwd()
        process.chdir(fdCwd)
        try {
            for (let [o, msg] of cases) {
                await assert.rejects(rmApiServer({ dirWork: dirNew, ...o, autoStart: false }), (e) => {
                    assert.ok(e instanceof Error, msg)
                    assert.strict.equal(e.message, msg)
                    return true
                })
            }
        }
        finally {
            process.chdir(cwd0)
        }
        assert.strict.equal(fs.existsSync(dirNew), false)
        assert.strict.deepEqual(fs.readdirSync(fdCwd), []) //無殘留
        await assert.rejects(rmApiServer('x'), (e) => e instanceof Error && e.message === 'invalid opt: must be a readable object')
    })

    //規則帳本 R-STOP-1: 停止可重複呼叫
    it('stop: 停止進行中、停止事件內與停止後再呼叫者皆得同一結果而不拋錯; 經server再次啟動後可再停止', async function() {
        let s = await rmApiServer({ port: 0, host: '127.0.0.1', dirWork: path.resolve(fdTmp, 'work2') })
        let nStop = 0
        let inner = []
        s.server.events.on('stop', () => {
            nStop++
            inner.push(s.stop())
        })
        let rs = await Promise.allSettled([s.stop(), s.stop()])
        assert.strict.deepEqual(rs, [{ status: 'fulfilled', value: undefined }, { status: 'fulfilled', value: undefined }])
        await Promise.all(inner)
        await s.stop()
        assert.strict.deepEqual([nStop, s.server.info.started], [1, 0])
        await s.server.start()
        assert.strict.equal(s.server.info.started > 0, true)
        await s.stop()
        assert.strict.deepEqual([nStop, s.server.info.started], [2, 0])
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
        assert.strict.equal(s.settings.token, '***') //啟用者遮罩, 認證仍以去除前後空白之值
        let st = (tk) => s.server.inject({ method: 'GET', url: '/api/health', headers: { 'x-api-token': tk } }).then((r) => r.statusCode)
        assert.strict.deepEqual([await st('tk'), await st('x')], [200, 401])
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

    //MD-D7(MD14)、第1081項②: opt.port為監聽埠(0至65535之整數, 數字字串亦可; 0為由系統配置), 邊界值逐一斷言(讀取規則為wsemi之use: 'listenPort')
    //收: 0、65535(含數字字串, 轉為數值); 拒: -1、65536、1.5(含其數字字串), 拒收之訊息固定
    it('port邊界: 0、65535與數字字串收(轉為數值), -1、65536、1.5拒', async function() {
        let msgPort = 'invalid opt.port: must be an integer from 0 to 65535'
        let accepted = [[0, 0], [65535, 65535], ['0', 0], ['65535', 65535], ['80', 80], [' 80 ', 80]]
        for (let [v, expected] of accepted) {
            let s = await rmApiServer({ port: v, autoStart: false, dirWork: path.resolve(fdTmp, 'work2') })
            try {
                assert.strict.equal(s.settings.port, expected, `accept ${JSON.stringify(v)}`)
                assert.strict.equal(typeof s.settings.port, 'number', `accept ${JSON.stringify(v)}`)
            }
            finally {
                await s.stop()
            }
        }
        let rejected = [-1, 65536, 1.5, '-1', '65536', '1.5']
        for (let v of rejected) {
            await assert.rejects(rmApiServer({ port: v, autoStart: false, dirWork: path.resolve(fdTmp, 'work-reject-port') }), (e) => e instanceof Error && e.message === msgPort, `reject ${JSON.stringify(v)}`)
        }
        assert.strict.equal(fs.existsSync(path.resolve(fdTmp, 'work-reject-port')), false) //拒收前無任何副作用(不建工作夾)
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

    it('templateName所指為資料夾者(名稱以.docx結尾)回400, 不改用預設模板', async function() {
        let dirTpl = path.resolve(fdTmp, 'templates-fd')
        fs.mkdirSync(path.resolve(dirTpl, 'fd.docx'), { recursive: true })
        fs.copyFileSync('./src/templates/temp.docx', path.resolve(dirTpl, 'temp.docx'))
        let s = await rmApiServer({ port: 0, host: '127.0.0.1', dirTemplates: dirTpl, dirWork: path.resolve(fdTmp, 'work-fd') })
        try {
            let convert = (templateName) => fetchClose(`http://127.0.0.1:${s.server.info.port}/api/convert`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ md: '# t', out: 'html', templateName }) })
            let res = await convert('fd.docx')
            assert.strict.equal(res.status, 400)
            let r = await res.json()
            assert.strict.equal(r.success, false)
            assert.strict.equal(r.error, 'invalid templateName: must be one of the available templates (temp.docx)') //資料夾不在可用模板之列
            assert.strict.equal((await convert('temp.docx')).status, 200) //同一夾內為檔案者照常採用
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

    it('POST /api/convert 回傳內容超過可置於JSON字串之base64上限: 回500與指出原因之訊息, 服務行程不中止且之後的請求照常處理(子程序以假轉檔器產出該大小之docx)', function() {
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
            size: 410000000,
            isZip: true, //服務端須讀取docx內之欄位, 故為可讀之檔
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
    //  timeout(由服務端之opt.wordTimeoutMs決定, 預設30分鐘)、saveRetryCount、saveRetryInterval、fpInTemp(服務端本機路徑)與未列之鍵忽略而不拒絕;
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
        assert.strict.deepEqual(res.opts, [{ fontFamilies: ['ZzFont'], imgRatioWidthMax: 0.5, imgRatioHeightMax: 0.6, imgHeightReserveLines: 3, timeout: 1800000 }])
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
        assert.strict.equal(/^tmpl_\d+\.[0-9A-Za-z]{8}\.docx$/.test(path.basename(res.fpTemps[0])), true, res.fpTemps[0]) //清理依此命名辨認(R-LIM-6)
        assert.strict.deepEqual(res.sizes, [fs.statSync(fpTpl).size]) //轉檔器被呼叫時暫存模板已完整寫入
        assert.strict.deepEqual(fs.readdirSync(dirWorkTpl).filter((v) => v.startsWith('tmpl_')), [])
    })

    //MD-D5: 轉檔失敗(非輸入錯誤)回500與固定訊息, 不回傳服務端內部訊息(含路徑)
    //R-SEC-6: 紀錄由關卡輸出, 預設只記固定詞彙之摘要, 不含轉檔器原文; opt.logDetail為true時改記遮罩後之Error, opt.funLog收(label, safe, detail), detail為遮罩後之Error
    //  未設token者啟動時另有一則提示; selftest失敗亦回固定訊息(保留ms與env欄位)
    it('POST /api/convert與GET /api/selftest 轉檔器失敗: 回500與固定訊息; 日誌預設只記摘要, logDetail與funLog才有原文(子程序以假轉檔器reject)', function() {
        this.timeout(180000)
        if (process.platform !== 'win32') {
            this.skip()
        }
        let msgFailed = 'Failed to convert: an error occurred on the conversion service, please see the service log for details'
        let script = [
            `let util = await import('node:util')`,
            `let logs = []`,
            `let kinds = []`,
            `for (let k of ['error', 'warn', 'log']) { console[k] = (...a) => { kinds.push(k); logs.push(a.map((v) => typeof v === 'string' ? v : util.inspect(v)).join(' ')) } }`,
            `let m = await import(process.env.T_MOD)`,
            `let funs = []`,
            `let runs = []`,
            `let plain = (v) => v instanceof Error ? { isErr: true, message: v.message, stack: v.stack } : v`, //Error經JSON.stringify只得{}
            `for (let o of [{}, { logDetail: true }, { funLog: (...a) => { funs.push(a.map(plain)) } }, { logDetail: true, token: 'zz-secret-token' }]) {`,
            `    logs.length = 0`,
            `    kinds.length = 0`,
            `    funs.length = 0`,
            `    let s = await m.default({ port: 0, host: '127.0.0.1', dirWork: process.env.T_WORK, ...o })`,
            `    let startup = { logs: [...logs], kinds: [...kinds], funs: [...funs] }`,
            `    logs.length = 0`,
            `    kinds.length = 0`,
            `    funs.length = 0`,
            `    let u = 'http://127.0.0.1:' + s.server.info.port`,
            `    let hd = o.token ? { 'x-api-token': o.token } : {}`,
            `    let res = await fetch(u + '/api/convert', { method: 'POST', headers: { 'content-type': 'application/json', ...hd }, body: JSON.stringify({ md: '# t', out: 'docx' }) })`,
            `    let convert = { status: res.status, body: await res.json(), logs: [...logs], kinds: [...kinds], funs: [...funs] }`,
            `    logs.length = 0`,
            `    kinds.length = 0`,
            `    funs.length = 0`,
            `    let res2 = await fetch(u + '/api/selftest', { headers: hd })`,
            `    let selftest = { status: res2.status, body: await res2.json(), logs: [...logs], kinds: [...kinds], funs: [...funs] }`,
            `    await s.stop()`,
            `    runs.push({ startup, convert, selftest })`,
            `}`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify(runs))`,
        ].join('\n')
        let runs = runWithFakeHtml2docx(script, {
            reject: 'code[1]:\nerror: com_error at C:\\ZzSecretDir\\job\\x.docx ref zz-secret-token end',
            env: {
                T_MOD: pathToFileURL(path.resolve('./src/rmApiServer.mjs')).href,
                T_WORK: path.resolve(fdTmp, 'work-err'),
            },
        })
        let hasRaw = (v) => v.includes('ZzSecretDir') || v.includes('com_error')
        for (let [i, r] of runs.entries()) {
            for (let k of ['convert', 'selftest']) {
                assert.strict.equal(r[k].status, 500, `${i} ${k}`)
                assert.strict.equal(r[k].body.success, false, `${i} ${k}`)
                assert.strict.equal(r[k].body.error, msgFailed, `${i} ${k}`)
                assert.strict.equal(hasRaw(JSON.stringify(r[k].body.error)), false, `${i} ${k}`)
            }
            assert.strict.deepEqual(r.convert.body, { success: false, error: msgFailed }, String(i))
            assert.strict.deepEqual(Object.keys(r.selftest.body), ['ms', 'env', 'success', 'error'], String(i))
            assert.strict.equal(r.selftest.body.env.dirWork, path.resolve(fdTmp, 'work-err'), String(i))
        }
        //啟動提示: 未設token者一則, 有funLog者只交給它; 有token者沒有
        let notice = '[w-md2docx rmApiServer] no verification is set, anyone who can connect can use this service; set opt.token to require it'
        assert.strict.deepEqual(runs.map((r) => r.startup), [
            { logs: [notice], kinds: ['warn'], funs: [] },
            { logs: [notice], kinds: ['warn'], funs: [] },
            { logs: [], kinds: [], funs: [[notice, { reasonCode: 'noVerification' }]] },
            { logs: [], kinds: [], funs: [] },
        ])
        //標籤一律相同, 來源由摘要之route分辨
        let label = '[w-md2docx rmApiServer] request failed'
        let routes = { convert: 'POST /api/convert', selftest: 'GET /api/selftest' }
        //預設: 每次失敗經console.error記一則摘要, 帶標籤、kind(固定詞彙)與錯誤類型, 不含原文
        for (let k of ['convert', 'selftest']) {
            let logs = runs[0][k].logs
            assert.strict.equal(logs.length, 1, `${k} ${logs.join(' | ')}`)
            assert.strict.equal(logs[0].startsWith(label + ' '), true, logs[0])
            assert.strict.equal(logs[0].includes('html2docxFailed'), true, logs[0])
            assert.strict.equal(logs[0].includes('errType'), true, logs[0])
            assert.strict.equal(hasRaw(logs[0]), false, logs[0])
            assert.strict.deepEqual(runs[0][k].kinds, ['error'], k)
        }
        //logDetail: 經console.error記摘要與原文(原錯誤在err)
        for (let k of ['convert', 'selftest']) {
            assert.strict.equal(runs[1][k].logs.length, 1, runs[1][k].logs.join(' | '))
            assert.strict.equal(runs[1][k].logs[0].startsWith(label), true, runs[1][k].logs[0])
            assert.strict.equal(hasRaw(runs[1][k].logs[0]), true, runs[1][k].logs[0])
            assert.strict.deepEqual(runs[1][k].kinds, ['error'], k)
        }
        //funLog: 取代console輸出, 收(label, safe, detail); 轉檔器以字串reject者, detail仍為Error而原文在其message
        for (let k of ['convert', 'selftest']) {
            assert.strict.deepEqual(runs[2][k].logs, [], k)
            assert.strict.equal(runs[2][k].funs.length, 1, k)
            let [tag, safe, detail] = runs[2][k].funs[0]
            assert.strict.equal(tag, label, k)
            assert.strict.deepEqual(safe, { kind: 'html2docxFailed', reason: 'genFail', reasonCode: 'genFail', status: 500, route: routes[k], errType: 'Error' }, k)
            assert.strict.equal(hasRaw(JSON.stringify(safe)), false, k)
            assert.strict.equal(detail.isErr, true, k)
            assert.strict.equal(hasRaw(detail.message), true, k)
        }
        //logDetail且設token: 原文中之權杖遮罩
        for (let k of ['convert', 'selftest']) {
            let logs = runs[3][k].logs
            assert.strict.equal(logs.length, 1, logs.join(' | '))
            assert.strict.equal(hasRaw(logs[0]), true, logs[0])
            assert.strict.equal(logs[0].includes('zz-secret-token'), false, logs[0])
            assert.strict.deepEqual(runs[3][k].kinds, ['error'], k)
        }
        assert.strict.equal(fs.readdirSync(path.resolve(fdTmp, 'work-err')).filter((v) => v.startsWith('job_')).length, 0)
    })

    //請求之keepWork、keepTmp忽略, 工作夾是否保留由服務端opt.keepWork決定(預設不保留; 非布林值採預設)
    it('請求之keepWork、keepTmp忽略; 工作夾是否保留由服務端opt.keepWork決定(預設不保留)', async function() {
        let nJob = (dir) => fs.readdirSync(dir).filter((v) => v.startsWith('job_')).length
        let res = await post({ md: '# t', out: 'html', keepWork: true, keepTmp: 'true' })
        assert.strict.equal(res.status, 200)
        await res.json()
        assert.strict.equal(nJob(dirWork), 0)
        for (let [keepWork, n] of [[undefined, 0], ['true', 0], [false, 0], [true, 1]]) {
            let dir = path.resolve(fdTmp, `work-keep-${String(keepWork)}-${typeof keepWork}`)
            let s = await rmApiServer({ port: 0, host: '127.0.0.1', dirWork: dir, keepWork })
            try {
                let r = await fetch(`http://127.0.0.1:${s.server.info.port}/api/convert`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ md: '# t', out: 'html', keepWork: false }) })
                assert.strict.equal(r.status, 200)
                await r.json()
                assert.strict.equal(nJob(dir), n, String(keepWork))
            }
            finally {
                await s.stop()
            }
        }
    })

    //md1080①(安全): 服務端將資源來源限定於該請求之工作夾(w-md2html之imgFdLimit): 請求之md引用工作夾外之資源即回400固定訊息, 不讀該檔、不查網路分享、不連線
    //  分類依w-md2html之imgFdLimit: <img>之src須為工作夾內之本機檔(即assets)或data:; srcset、video、audio、source、track、svg之href、background、style之url()等只准data:與#…
    describe('資源來源限定(imgFdLimit)', function() {

        let msgRefs = 'invalid md: must not reference resources outside the working folder (images must be files given in assets or data URIs, other resources only data URIs)'
        let fpSentinel = path.resolve(fdTmp, 'zz-sentinel.png') //工作夾(dirWork/job_x)之外, 相對為../../zz-sentinel.png
        let png = genTallPng(4, 4, 7).toString('base64')
        let hits = [] //本機記錄伺服器收到之請求
        let rec = null
        let base = ''

        //getCases: [分類, md]; base與哨兵於before後始確定
        let getCases = () => {
            let abs = fpSentinel.replace(/\\/g, '/')
            let fileUrl = pathToFileURL(fpSentinel).href
            return [
                ['絕對路徑(md語法)', `![x](<${abs}>)`],
                ['絕對路徑(img標籤)', `<img src="${fpSentinel}">`],
                ['..跳出(md語法)', '![x](../../zz-sentinel.png)'],
                ['..跳出(img標籤)', '<img src="..\\..\\zz-sentinel.png">'],
                ['UNC', '<img src="\\\\127.0.0.1\\zz-nope-share\\a.png">'],
                ['裝置命名空間', `<img src="\\\\?\\${fpSentinel}">`],
                ['協定相對//', `![x](${base.replace('http:', '')}/p.png)`],
                ['http網址', `![x](${base}/h.png)`],
                ['file網址(md語法)', `![x](${fileUrl})`],
                ['file網址(img標籤)', `<img src="${fileUrl}">`],
                ['srcset', `<img src="data:image/png;base64,${png}" srcset="${base}/s.png 2x">`],
                ['video之src與poster', `<video src="${base}/v.mp4" poster="${base}/po.png"></video>`],
                ['audio之source', `<audio><source src="${base}/a.mp3"></audio>`],
                ['video之track', `<video><track src="${base}/t.vtt"></video>`],
                ['svg之image href', `<svg><image href="${base}/svg.png" width="1" height="1"></image></svg>`],
                ['background屬性', `<table background="${base}/bg.png"><tr><td>1</td></tr></table>`],
                ['style屬性url()', `<div style="background-image:url(${base}/st.png)">x</div>`],
                ['參照式(md語法)', `![x][r]\n\n[r]: ${base}/ref.png`],
                ['單引號src', `<img src='${base}/sq.png'>`],
                ['無引號src', `<img src=${base}/uq.png>`],
                ['大寫標籤與協定', `<IMG SRC="${base.replace('http', 'HTTP')}/up.png">`],
                ['picture之source srcset', `<picture><source srcset="${base}/pic.png"><img src="data:image/png;base64,${png}"></picture>`],
                ['input type=image', `<input type="image" src="${base}/in.png">`],
                ['svg之xlink:href', `<svg><image xlink:href="${base}/xl.png" width="1" height="1"></image></svg>`],
                ['svg之fill url()', `<svg><rect width="1" height="1" fill="url(${base}/f.svg#g)"></rect></svg>`],
                ['style之image-set()', `<div style="background-image:image-set('${base}/is.png' 1x)">x</div>`],
                ['CSS跳脫之url()', `<div style="background-image:\\75rl(${base}/esc.png)">x</div>`],
                ['template內之img', `<template><img src="${base}/tpl.png"></template>`],
                ['ftp網址', '![x](ftp://127.0.0.1/zz.png)'],
            ].map(([name, v]) => [name, `# t\n\n${v}\n`])
        }

        //spyFs: 記錄以哨兵或網路分享路徑呼叫之讀檔與查詢, 回傳{seen,restore}
        let spyFs = () => {
            let seen = { read: [], share: [] }
            let restores = []
            let wrap = (obj, name, isRead) => {
                let org = obj[name]
                let w = function(p, ...rest) {
                    let s = String(p)
                    if (isRead && s.includes('zz-sentinel')) {
                        seen.read.push(name)
                    }
                    if (s.includes('zz-nope-share')) {
                        seen.share.push(name)
                    }
                    return org.call(this, p, ...rest)
                }
                Object.assign(w, org) //保留realpathSync.native等屬性
                obj[name] = w
                restores.push(() => {
                    obj[name] = org
                })
            }
            for (let k of ['readFileSync', 'openSync', 'readFile', 'open', 'createReadStream', 'copyFileSync']) {
                wrap(fs, k, true)
            }
            for (let k of ['readFile', 'open']) {
                wrap(fs.promises, k, true)
            }
            for (let k of ['statSync', 'lstatSync', 'existsSync', 'accessSync', 'realpathSync']) {
                wrap(fs, k, false)
            }
            return {
                seen,
                restore: () => {
                    restores.reverse().forEach((f) => f())
                },
            }
        }

        before(async function() {
            fs.writeFileSync(fpSentinel, genTallPng(4, 4, 99))
            rec = http.createServer((req, res) => {
                hits.push(req.url)
                res.writeHead(200, { 'content-type': 'image/png' })
                res.end(genTallPng(4, 4, 200))
            })
            await new Promise((resolve) => rec.listen(0, '127.0.0.1', resolve))
            base = `http://127.0.0.1:${rec.address().port}`
        })

        after(async function() {
            await new Promise((resolve) => rec.close(resolve))
        })

        it('偵測器自檢: 程式庫直接呼叫(未限定)引用工作夾外之哨兵時, 讀檔偵測有紀錄', async function() {
            let spy = spyFs()
            try {
                await cvMdTo({ md: `# t\n\n![x](../../zz-sentinel.png)`, out: 'html', dirWork })
            }
            finally {
                spy.restore()
            }
            assert.strict.equal(spy.seen.read.length > 0, true)
        })

        it('POST /api/convert out=html: 各類引用皆回400固定訊息, 不讀哨兵檔、不查網路分享、不連線', async function() {
            this.timeout(60000)
            let got = []
            let want = []
            for (let [name, md] of getCases()) {
                hits.length = 0
                let spy = spyFs()
                let status = 0
                let body = null
                try {
                    let res = await post({ md, out: 'html' })
                    status = res.status
                    body = await res.json()
                }
                finally {
                    spy.restore()
                }
                got.push([name, status, body.success, body.error || '', spy.seen.read.length, spy.seen.share.length, hits.length])
                want.push([name, 400, false, msgRefs, 0, 0, 0])
            }
            assert.strict.deepEqual(got, want)
        })

        //請求之optMd2html非白名單鍵一律忽略, 不得放寬服務端之限定
        it('POST /api/convert: 請求給optMd2html.imgFdLimit=false亦不放寬, 引用夾外資源仍回400', async function() {
            let res = await post({ md: `![x](${base}/o.png)`, out: 'html', optMd2html: { imgFdLimit: false } })
            let body = await res.json()
            assert.strict.deepEqual([res.status, body.success, body.error], [400, false, msgRefs])
        })

        //link、iframe、object、embed、meta、svg之use由清洗(w-md2html)移除, 轉換照常且不讀不連
        it('POST /api/convert: 清洗移除之載入元素(link、iframe、object、embed、meta refresh、svg use)照常轉換、輸出不含其網址、不連線', async function() {
            hits.length = 0
            let md = [
                '# t',
                `<link rel="stylesheet" href="${base}/l.css">`,
                `<iframe src="${base}/if.html"></iframe>`,
                `<object data="${base}/ob.png"></object>`,
                `<embed src="${base}/em.png">`,
                `<meta http-equiv="refresh" content="0;url=${base}/me">`,
                `<svg><use href="${base}/use.svg#a"></use></svg>`,
            ].join('\n\n')
            let res = await post({ md, out: 'html' })
            let body = await res.json()
            assert.strict.equal(res.status, 200, JSON.stringify(body).slice(0, 300))
            let h = Buffer.from(body.html.base64, 'base64').toString('utf8')
            for (let s of ['/l.css', '/if.html', '/ob.png', '/em.png', '/me"', '/use.svg']) {
                assert.strict.equal(h.includes(`${base}${s}`), false, s)
            }
            assert.strict.deepEqual(hits, [])
        })

        it('POST /api/convert: 工作夾內之相對圖(含夾內之..)、data:圖、超連結、頁內錨點與data:之url()照常轉換', async function() {
            hits.length = 0
            let md = [
                '# t',
                '![a](pics/圖.svg)',
                '<img src="pics/../pics/圖.svg">',
                `![d](data:image/png;base64,${png})`,
                `[外部連結](${base}/link)`,
                '[錨點](#t)',
                `<div style="background-image:url(data:image/png;base64,${png})">x</div>`,
                `<style>p{background:url(${base}/se.png)}</style>`, //style元素於清洗時連同CSS移除(w-md2html), 非輸出中之引用
            ].join('\n\n')
            let res = await post({ md, out: 'html', assets: [{ path: 'pics/圖.svg', base64: svgB64 }] })
            let body = await res.json()
            assert.strict.equal(res.status, 200, JSON.stringify(body).slice(0, 300))
            let h = Buffer.from(body.html.base64, 'base64').toString('utf8')
            assert.strict.equal([...h.matchAll(/<img\b[^>]*?\ssrc="data:image\/png;base64,/g)].length, 3)
            assert.strict.equal(h.includes(`href="${base}/link"`), true)
            assert.strict.equal(h.includes('/se.png'), false)
            assert.strict.deepEqual(hits, [])
        })

        it('POST /api/convert out=docx: 各類引用皆回400, 中介html不交予轉檔器(Word); 工作夾內之相對圖照常(子程序以假轉檔器記錄)', function() {
            this.timeout(180000)
            if (process.platform !== 'win32') {
                this.skip()
            }
            let fpFixture = path.resolve(fdTmp, 'fixture-refs.docx')
            fs.writeFileSync(fpFixture, buildDocx(parts.cover() + parts.body('內容。')))
            let script = [
                `let m = await import(process.env.T_MOD)`,
                `let s = await m.default({ port: 0, host: '127.0.0.1', dirWork: process.env.T_WORK })`,
                `let post = async (body) => { let res = await fetch('http://127.0.0.1:' + s.server.info.port + '/api/convert', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) }); let j = await res.json(); return { status: res.status, error: j.error || '' } }`,
                `let got = []`,
                `for (let [name, md] of JSON.parse(process.env.T_CASES)) { got.push({ name, ...await post({ md, out: 'docx' }) }) }`,
                `let nBad = (globalThis.fakeHtml2docxHtml || []).length`,
                `let ok = await post({ md: '# t\\n\\n![a](pics/a.png)', out: 'docx', assets: [{ path: 'pics/a.png', base64: process.env.T_PNG }] })`,
                `let htmls = globalThis.fakeHtml2docxHtml || []`,
                `await s.stop()`,
                `process.stdout.write('@@RESULT@@' + JSON.stringify({ got, nBad, ok, nHtml: htmls.length, hasRel: htmls.length === 1 && htmls[0].includes('pics\\\\a.png') }))`,
            ].join('\n')
            let res = runWithFakeHtml2docx(script, {
                fpDocx: fpFixture,
                env: {
                    T_MOD: pathToFileURL(path.resolve('./src/rmApiServer.mjs')).href,
                    T_WORK: path.resolve(fdTmp, 'work-refs'),
                    T_CASES: JSON.stringify(getCases()),
                    T_PNG: png,
                },
            })
            assert.strict.deepEqual(res.got, getCases().map(([name]) => ({ name, status: 400, error: msgRefs })))
            assert.strict.equal(res.nBad, 0)
            assert.strict.deepEqual(res.ok, { status: 200, error: '' })
            assert.strict.equal(res.nHtml, 1)
            assert.strict.equal(res.hasRel, true)
        })

    })

    //請求目標不含路徑者一律由關卡回400, 不論有無設定token; 含路徑者不受影響(規則帳本 R-SEC-7)
    //  請求目標須逐字送出, 故以原始socket送(fetch會將網址正規化); 服務以子行程啟動, 每格另以一般請求確認其後照常受理
    describe('請求目標之檢查', function() {

        let methods = ['GET', 'HEAD', 'POST', 'PUT', 'OPTIONS']
        let targets = ['x://h.test', 'x://h.test?a=1']
        let errNoPath = 'bad request'
        let json = { 'content-type': 'application/json' }

        let runNoPath = async (tk, dir) => {
            let opt = { port: 0, host: '127.0.0.1', token: tk, dirWork: path.resolve(fdTmp, dir) }
            let rs = []
            let nStart = 0
            let s = null
            let convert = null
            try {
                for (let method of methods) {
                    for (let target of targets) {
                        if (s === null) {
                            s = await startServerChild(opt)
                            nStart++
                        }
                        let r = await sendRaw(s.port, method, target, json, method === 'POST' || method === 'PUT' ? '{}' : '')
                        let next = await sendRaw(s.port, 'GET', '/')
                        rs.push({ method, target, status: r.status, body: r.body, next: next.status })
                        if (next.status === 0) { //一般請求未得到回應時, 下一格改用新啟動之服務, 使各格結果互相獨立
                            await s.stop()
                            s = null
                        }
                    }
                }
                if (s !== null) {
                    convert = await sendRaw(s.port, 'POST', '/api/convert', tk === '' ? json : { ...json, 'x-api-token': tk }, JSON.stringify({ md: '# t', out: 'html' }))
                }
            }
            finally {
                if (s !== null) {
                    await s.stop()
                }
            }
            return { rs, nStart, convert }
        }

        let expected = methods.flatMap((method) => targets.map((target) => {
            return { method, target, status: 400, body: method === 'HEAD' ? '' : JSON.stringify({ success: false, error: errNoPath }), next: 200 } //HEAD之回應無本體
        }))

        for (let [name, tk, dir] of [['未設定token', '', 'work-nopath'], ['設定token而請求未帶', token, 'work-nopath-tk']]) {
            it(`${name}: 不含路徑者各方法皆回400固定訊息(不回顯輸入), 其後之一般請求與轉檔照常受理`, async function() {
                this.timeout(180000)
                let { rs, nStart, convert } = await runNoPath(tk, dir)
                assert.strict.deepEqual(rs, expected)
                assert.strict.equal(nStart, 1) //同一服務受理全部請求
                assert.strict.equal(convert.status, 200)
                assert.strict.equal(JSON.parse(convert.body).success, true)
            })
        }

        it('含路徑者不受影響: 絕對形式之目標仍依其路徑受理並須權杖; 查無路由為404, OPTIONS * 為400, 皆為本套件之回覆形狀', async function() {
            this.timeout(180000)
            let s = await startServerChild({ port: 0, host: '127.0.0.1', token, dirWork: path.resolve(fdTmp, 'work-haspath') })
            try {
                let get = async (method, target, headers) => {
                    let r = await sendRaw(s.port, method, target, headers)
                    let j = JSON.parse(r.body)
                    return { status: r.status, res: j.service || j.error, message: j.message }
                }
                let service = { status: 200, res: 'w-md2docx', message: undefined }
                assert.strict.deepEqual(await get('GET', 'x://h.test/'), service)
                assert.strict.deepEqual(await get('GET', 'x://h.test/?a=1'), service)
                assert.strict.deepEqual(await get('GET', 'http://h.test'), service) //http之網址無路徑時依網址標準為'/'
                assert.strict.deepEqual(await get('GET', '/?a=1'), service)
                assert.strict.deepEqual(await get('GET', 'x://h.test/api/health'), { status: 401, res: 'unauthorized', message: undefined })
                assert.strict.deepEqual(await get('GET', 'x://h.test/none'), { status: 404, res: 'not found', message: undefined })
                assert.strict.deepEqual(await get('OPTIONS', '*'), { status: 400, res: 'bad request', message: undefined })
            }
            finally {
                await s.stop()
            }
        })

    })

})
