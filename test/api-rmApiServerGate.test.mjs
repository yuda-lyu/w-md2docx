import fs from 'fs'
import path from 'path'
import http from 'http'
import assert from 'assert/strict'
import rmApiServer from '../src/rmApiServer.mjs'
import runServerWithFake from './tools/serverFake.mjs'
import { startServerChild, sendRaw } from './tools/serverChild.mjs'


//rmApiServer 之關卡(規則帳本 R-SEC-3、R-SEC-4、R-SEC-6、R-SEC-7): 誰能使用、失敗之回覆形狀、失敗之紀錄
//  一律用埠0; 使用轉檔器者於子程序內以假轉檔器執行, 不啟動 Word
describe('rmApiServer之關卡', function() {

    let fdTmp = path.resolve('./test/_tmp/api-rmApiServerGate')
    let token = 'tk-test'
    let json = { 'content-type': 'application/json' }
    let auth = { 'x-api-token': token }
    let label = '[w-md2docx rmApiServer] request failed'
    let notice = '[w-md2docx rmApiServer] no verification is set, anyone who can connect can use this service; set opt.token to require it'
    let msgFailed = 'Failed to convert: an error occurred on the conversion service, please see the service log for details'
    let msgAsset = 'the referenced asset does not exist, please make sure it is included in assets'
    let fail = (error) => ({ success: false, error })

    //gates: 權限宣告表, 寫死於此; 服務多一條、少一條路由或改變宣告皆不相等
    let gates = {
        'GET /': 'public',
        'GET /api/health': 'login',
        'GET /api/selftest': 'login',
        'POST /api/convert': 'login',
    }

    before(function() {
        fs.mkdirSync(fdTmp, { recursive: true })
    })

    after(function() {
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    //withConsole: 執行期間收集主控台輸出, 每則為 [方法, ...引數], 結束即還原
    let withConsole = async (fun) => {
        let logs = []
        let ori = {}
        for (let k of ['error', 'warn', 'log']) {
            ori[k] = console[k]
            console[k] = (...a) => {
                logs.push([k, ...a])
            }
        }
        try {
            return { value: await fun(logs), logs }
        }
        finally {
            Object.assign(console, ori)
        }
    }

    //withServer: 啟動一個設有token之服務執行fun, 結束即停止; call送出請求並回傳{ status, headers, body }
    let withServer = async (name, opt, fun) => {
        let dirWork = path.resolve(fdTmp, name)
        let srv = await rmApiServer({ port: 0, host: '127.0.0.1', token, dirWork, ...opt })
        let url = `http://127.0.0.1:${srv.server.info.port}`
        let call = async (method, p, headers = {}, body = undefined) => {
            let res = await fetch(`${url}${p}`, { method, headers, body })
            let text = await res.text()
            return { status: res.status, headers: res.headers, body: text === '' ? '' : JSON.parse(text) }
        }
        try {
            return await fun({ srv, url, dirWork, call })
        }
        finally {
            await srv.stop()
        }
    }

    //is: 狀態碼與本文皆須全等
    let is = (res, status, body, name = '') => {
        assert.deepEqual({ name, status: res.status, body: res.body }, { name, status, body })
    }

    describe('路由之宣告', function() {

        it('實際註冊之路由與權限宣告表全等, 且沒有未列入者; server.app.gate只有route與table', async function() {
            await withServer('g1', {}, async ({ srv }) => {
                let rows = srv.server.app.gate.table()
                assert.deepEqual(Object.fromEntries(rows.map((r) => [`${r.method} ${r.path}`, r.gate])), gates)
                assert.equal(rows.length, srv.server.table().length)
                assert.deepEqual(Object.keys(srv.server.app.gate), ['route', 'table'])
            })
        })

        it('回傳物件之成員為server、getState、stop、settings', async function() {
            await withServer('g1b', {}, ({ srv }) => {
                assert.deepEqual(Object.keys(srv).sort(), ['getState', 'server', 'settings', 'stop'])
            })
        })

        it('每條非公開路由於未帶權杖時皆401, 不受理轉檔也不寫檔', async function() {
            await withServer('g2', {}, async ({ srv, dirWork, call }) => {
                let rows = srv.server.app.gate.table().filter((r) => r.gate !== 'public')
                assert.equal(rows.length, 3)
                for (let r of rows) {
                    let body = r.method === 'POST' ? JSON.stringify({ md: '# t', out: 'html' }) : undefined
                    is(await call(r.method, r.path, json, body), 401, fail('unauthorized'), r.path)
                }
                assert.equal((await srv.getState()).pending, 0)
                assert.deepEqual(fs.readdirSync(dirWork), [])
            })
        })

        it('權杖等長而不同、只有前綴、大小寫不同者401; 相同者200; opt.token之頭尾空白不計', async function() {
            await withServer('g3', { token: `  ${token} ` }, async ({ call }) => {
                for (let tk of ['tk-tesT', 'tk-tes', 'TK-TEST']) {
                    is(await call('GET', '/api/health', { 'x-api-token': tk }), 401, fail('unauthorized'), tk)
                }
                assert.equal((await call('GET', '/api/health', auth)).status, 200)
            })
        })

        it('未知路徑與方法不合者404, 不論有無權杖', async function() {
            await withServer('g4', {}, async ({ call }) => {
                is(await call('GET', '/api/nope'), 404, fail('not found'))
                is(await call('GET', '/api/nope', auth), 404, fail('not found'))
                is(await call('GET', '/nope'), 404, fail('not found'))
                is(await call('GET', '/api/convert', auth), 404, fail('not found'))
            })
        })

        for (let [name, opt] of [['有設token', {}], ['未設token', { token: '', funLog: () => {} }]]) {
            it(`瀏覽器之預檢得200, 允許該來源與x-api-token標頭: ${name}`, async function() {
                await withServer('g5', opt, async ({ call }) => {
                    let res = await call('OPTIONS', '/api/convert', {
                        'origin': 'https://app.example.com',
                        'access-control-request-method': 'POST',
                        'access-control-request-headers': 'content-type, x-api-token',
                    })
                    assert.equal(res.status, 200)
                    assert.equal(res.headers.get('access-control-allow-origin'), 'https://app.example.com')
                    let allowed = res.headers.get('access-control-allow-headers').toLowerCase().split(',').map((v) => v.trim())
                    assert.equal(allowed.includes('x-api-token'), true, allowed.join(','))
                })
            })
        }

        it('於server自行加路由: 啟動前加入者不能啟動; 啟動後加入者403', async function() {
            let route = { method: 'GET', path: '/v2', handler: () => 'v2' }
            let srv = await rmApiServer({ port: 0, host: '127.0.0.1', token, dirWork: path.resolve(fdTmp, 'g8'), autoStart: false })
            try {
                srv.server.route(route)
                await assert.rejects(srv.server.start(), (e) => {
                    assert.equal(e instanceof Error, true)
                    assert.equal(e.message, 'attach: invalid routes: must be registered with gate.route or listed in opt.selfGuarded of gate.attach, use opt.external for a server of others (GET /v2)')
                    return true
                })
            }
            finally {
                await srv.stop()
            }
            await withServer('g8b', { funLog: () => {} }, async ({ srv, call }) => {
                srv.server.route(route)
                is(await call('GET', '/v2', auth), 403, fail('forbidden'))
            })
        })

        it('以server.app.gate.route加入之路由於啟動後亦可, 依其宣告驗證', async function() {
            await withServer('g8c', {}, async ({ srv, call }) => {
                srv.server.app.gate.route({ method: 'GET', path: '/v3', gate: 'login', handler: () => ({ v: 3 }) })
                is(await call('GET', '/v3'), 401, fail('unauthorized'))
                is(await call('GET', '/v3', auth), 200, { v: 3 })
            })
        })

        it('未帶權杖者不等本體即401', async function() {
            await withServer('g9', { maxMb: 1 }, async ({ srv }) => {
                let res = await new Promise((resolve, reject) => {
                    let req = http.request({ host: '127.0.0.1', port: srv.server.info.port, method: 'POST', path: '/api/convert', headers: { ...json, 'content-length': 2 * 1024 * 1024 } })
                    req.setTimeout(8000, () => {
                        req.destroy(new Error('no response while the body is pending')) //低於關卡結束本體之時限, 故在此之前之回覆不是逾時所致
                    })
                    req.on('error', reject)
                    req.on('response', (r) => {
                        let s = ''
                        r.on('data', (b) => {
                            s += b
                        })
                        r.on('end', () => {
                            resolve({ status: r.statusCode, body: JSON.parse(s) })
                            req.destroy()
                        })
                    })
                    req.flushHeaders() //只送標頭, 不送本體
                })
                is(res, 401, fail('unauthorized'))
            })
        })

    })

    describe('啟動時之提示與檢查', function() {

        it('未設token(undefined、null、空字串)者提示恰一則; 有funLog者只交給它', async function() {
            for (let tk of [undefined, null, '']) {
                let run = (opt) => withConsole(async () => {
                    let srv = await rmApiServer({ port: 0, token: tk, autoStart: false, dirWork: path.resolve(fdTmp, 'g6'), ...opt })
                    await srv.stop()
                })
                assert.deepEqual((await run({})).logs, [['warn', notice]], String(tk))
                let funs = []
                let r = await run({ funLog: (...a) => funs.push(a) })
                assert.deepEqual(r.logs, [], String(tk))
                assert.deepEqual(funs, [[notice, { reasonCode: 'noVerification' }]], String(tk))
            }
        })

        it('有設token者沒有提示', async function() {
            let funs = []
            for (let opt of [{}, { funLog: (...a) => funs.push(a) }]) {
                let r = await withConsole(async () => {
                    let srv = await rmApiServer({ port: 0, token, autoStart: false, dirWork: path.resolve(fdTmp, 'g6b'), ...opt })
                    await srv.stop()
                })
                assert.deepEqual(r.logs, [])
            }
            assert.deepEqual(funs, [])
        })

        it('token含空白、非ASCII字元或逾4096字者不能啟動, 訊息不含所給之值, 不建立資料夾; 4096字者可啟動', async function() {
            let dirWork = path.resolve(fdTmp, 'g7')
            for (let tk of ['zz zz', `${String.fromCharCode(233)}zz`, 'z'.repeat(4097)]) {
                await assert.rejects(rmApiServer({ port: 0, token: tk, autoStart: false, dirWork }), (e) => {
                    assert.equal(e instanceof Error, true)
                    assert.equal(e.message, 'createServGate: invalid opt.token: must be a string of 1 to 4096 visible ASCII characters without spaces')
                    return true
                })
            }
            assert.equal(fs.existsSync(dirWork), false)
            let srv = await rmApiServer({ port: 0, token: 'z'.repeat(4096), autoStart: false, dirWork })
            assert.equal(srv.settings.token, '***')
            await srv.stop()
        })

    })

    describe('範圍請求', function() {

        //R-SEC-3: 回覆一律經關卡; hapi預設會依Range截斷GET之JSON(206), 範圍不合者以自己之形狀回416
        it('三個GET路由帶Range者皆為200與完整內容, 沒有失敗之紀錄', function() {
            if (process.platform !== 'win32') {
                this.skip()
            }
            let r = runServerWithFake(async ({ start, logs }) => {
                let s = await start({})
                let rs = []
                for (let p of ['/', '/api/health', '/api/selftest']) {
                    for (let range of [null, 'bytes=0-3', 'bytes=2-', 'bytes=-4', 'bytes=99999999-', 'bytes=zz']) {
                        let res = await fetch(`${s.url}${p}`, { headers: range === null ? {} : { range } })
                        let text = await res.text()
                        let body = null
                        try {
                            body = JSON.parse(text)
                        }
                        catch (err) {}
                        rs.push({ p, range, status: res.status, contentRange: res.headers.get('content-range'), keys: body === null ? text : Object.keys(body) })
                    }
                }
                return { rs, logs }
            }, { dirWork: path.resolve(fdTmp, 'range'), fpDocx: path.resolve('./src/templates/temp.docx') })
            assert.equal(r.rs.length, 18)
            let keysOf = (p) => r.rs.find((v) => v.p === p && v.range === null).keys //對照: 未帶Range者
            assert.equal(keysOf('/').includes('endpoints'), true)
            assert.equal(keysOf('/api/health').includes('success'), true)
            assert.equal(keysOf('/api/selftest').includes('docxSize'), true)
            for (let { p, range, ...res } of r.rs) {
                assert.deepEqual(res, { status: 200, contentRange: null, keys: keysOf(p) }, `${p} ${range}`)
            }
            assert.deepEqual(r.logs, [])
        })

    })

    //以原始socket逐字送出標頭, 服務以子行程啟動
    describe('標頭之檢查', function() {

        let srv = null

        before(async function() {
            this.timeout(60000)
            srv = await startServerChild({ port: 0, host: '127.0.0.1', token, dirWork: path.resolve(fdTmp, 'raw') })
        })

        after(async function() {
            if (srv) {
                await srv.stop()
            }
        })

        it('請求目標之主機與Host標頭不同、Host標頭重複、Host標頭格式不合者403', async function() {
            let exp = { status: 403, body: JSON.stringify(fail('forbidden host')) }
            assert.deepEqual(await sendRaw(srv.port, 'GET', 'http://other.test/api/health', auth), exp)
            assert.deepEqual(await sendRaw(srv.port, 'GET', '/api/health', { ...auth, Host: 'h.test' }), exp) //sendRaw自帶host, 故成為兩個
            assert.deepEqual(await sendRaw(srv.port, 'GET', '/api/health', { ...auth, host: 'a b' }), exp)
        })

        it('本體之後還有不合語法之內容者400, 服務照常(由w-serv-gate 1.0.2提供)', async function() {
            let exp = { status: 400, body: JSON.stringify(fail('bad request')) }
            //字元數少於位元組數, 即本體之後還有內容
            for (let body of ['{"md":"中文內容"', '{"md":"中文"}']) {
                for (let i = 0; i < 5; i++) {
                    let hs = { ...auth, 'content-type': 'application/json', 'content-length': String(body.length) }
                    assert.deepEqual(await sendRaw(srv.port, 'POST', '/api/convert', hs, `${body}\r\n\r\n`), exp)
                }
            }
            assert.equal((await sendRaw(srv.port, 'GET', '/api/health', auth)).status, 200)
        })

        it('Cookie標頭格式不合者400, 先於權杖檢查', async function() {
            let exp = { status: 400, body: JSON.stringify(fail('bad request')) }
            let cookie = 'a=b c"d;;=x'
            assert.deepEqual(await sendRaw(srv.port, 'GET', '/api/health', { cookie }), exp)
            assert.deepEqual(await sendRaw(srv.port, 'GET', '/api/health', { ...auth, cookie }), exp)
            assert.deepEqual(await sendRaw(srv.port, 'GET', '/', { cookie }), exp)
        })

    })

    describe('本體之檢查', function() {

        it('本體超過maxMb者413; 恰等於上限者受理', async function() {
            await withServer('b1', { maxMb: 0.001 }, async ({ srv, call }) => {
                let genBody = (n) => {
                    let base = JSON.stringify({ md: '# t', out: 'html', pad: '' }).length
                    return JSON.stringify({ md: '# t', out: 'html', pad: 'x'.repeat(n - base) })
                }
                let { maxBytes } = srv.settings
                is(await call('POST', '/api/convert', { ...json, ...auth }, genBody(maxBytes + 1)), 413, fail('payload too large'))
                assert.equal((await call('POST', '/api/convert', { ...json, ...auth }, genBody(maxBytes))).status, 200)
            })
        })

        it('不是合法JSON、壓縮本體損壞者400; 內容型別不是JSON者415', async function() {
            await withServer('b2', {}, async ({ call }) => {
                is(await call('POST', '/api/convert', { ...json, ...auth }, '{'), 400, fail('bad request'))
                is(await call('POST', '/api/convert', { ...json, ...auth, 'content-encoding': 'gzip' }, '{}'), 400, fail('bad request'))
                is(await call('POST', '/api/convert', { ...auth, 'content-type': 'text/plain' }, '{}'), 415, fail('unsupported media type'))
            })
        })

        it('輸入錯誤者400與原訊息: 本體不是物件、md空、download與out之組合', async function() {
            await withServer('b3', {}, async ({ call }) => {
                for (let body of ['[]', 'null', '"x"', '']) {
                    is(await call('POST', '/api/convert', { ...json, ...auth }, body), 400, fail('parameters must be provided as a JSON object'), body)
                }
                is(await call('POST', '/api/convert', { ...json, ...auth }, JSON.stringify({ md: '', out: 'html' })), 400, fail('md is empty: md (string) or mdBase64 is required'))
                is(await call('POST', '/api/convert?download=1', { ...json, ...auth }, JSON.stringify({ md: '# t', out: 'both' })), 400, fail('download only supports out of html or docx (single format)'))
            })
        })

    })

    describe('失敗之紀錄', function() {

        let raw = 'code[1]: failed at C:\\ZzSecretDir\\x.docx ref zz-secret-token end'
        let hasRaw = (v) => JSON.stringify(v).includes('ZzSecretDir')
        let safeOf = (route) => ({ kind: 'html2docxFailed', reason: 'genFail', reasonCode: 'genFail', status: 500, route, errType: 'Error' })
        let routes = { convert: 'POST /api/convert', selftest: 'GET /api/selftest' }

        //runFail: 轉檔器以字串失敗時, 兩個路由各送一次; opts為各服務之設定, funLog給true者換成收集用函數
        let runFail = (name, opts) => runServerWithFake(async ({ start, logs, plain, params }) => {
            let rs = []
            for (let o of params) {
                let funs = []
                let s = await start({ ...o, ...(o.funLog ? { funLog: (...a) => funs.push(a.map(plain)) } : {}) })
                let one = {}
                for (let k of ['convert', 'selftest']) {
                    logs.length = 0
                    funs.length = 0
                    let r = k === 'convert' ? await s.post({ md: '# t', out: 'docx' }) : await s.get('/api/selftest')
                    one[k] = { ...r, logs: [...logs], funs: [...funs] }
                }
                rs.push(one)
            }
            return rs
        }, { dirWork: path.resolve(fdTmp, name), reject: raw, params: opts })

        before(function() {
            if (process.platform !== 'win32') {
                this.skip()
            }
        })

        it('轉檔失敗: 500固定訊息, 主控台恰一則摘要而不含原文', function() {
            let [r] = runFail('f1', [{}])
            assert.deepEqual({ status: r.convert.status, body: r.convert.body }, { status: 500, body: fail(msgFailed) })
            assert.equal(r.selftest.status, 500)
            assert.deepEqual(Object.keys(r.selftest.body), ['ms', 'env', 'success', 'error'])
            assert.equal(Number.isInteger(r.selftest.body.ms), true)
            assert.equal(r.selftest.body.success, false)
            assert.equal(r.selftest.body.error, msgFailed)
            for (let k of ['convert', 'selftest']) {
                assert.deepEqual(r[k].logs, [['error', label, safeOf(routes[k])]])
                assert.equal(hasRaw(r[k]), false, k)
            }
        })

        it('logDetail之輸出另含原錯誤(err); funLog收摘要與原錯誤且主控台沒有輸出; 原文中之權杖皆遮罩', function() {
            let tk = 'zz-secret-token'
            let [rDetail, rFun, rDetailTk, rFunTk] = runFail('f2', [{ logDetail: true }, { funLog: true }, { logDetail: true, token: tk }, { funLog: true, token: tk }])
            for (let k of ['convert', 'selftest']) {
                for (let r of [rDetail, rDetailTk]) {
                    assert.equal(r[k].logs.length, 1, k)
                    let [method, text, { err, ...info }, ...others] = r[k].logs[0]
                    let { errType, ...safe } = safeOf(routes[k])
                    assert.deepEqual([method, text, info, err.isErr, others.length], ['error', label, safe, true, 0], k)
                    assert.equal(hasRaw(err.message), true, k)
                }
                for (let r of [rFun, rFunTk]) {
                    assert.deepEqual(r[k].logs, [], k)
                    assert.equal(r[k].funs.length, 1, k)
                    let [text, safe, err] = r[k].funs[0]
                    assert.deepEqual([text, safe, err.isErr], [label, safeOf(routes[k]), true], k)
                    assert.equal(hasRaw(err.message), true, k)
                }
                //對照: 未設token者原文照錄, 故下列之不含係遮罩所致
                assert.equal(rDetail[k].logs[0][2].err.message.includes(tk), true, k)
                assert.equal(JSON.stringify(rDetailTk[k].logs).includes(tk), false, k)
                assert.equal(JSON.stringify(rFunTk[k].funs).includes(tk), false, k)
            }
        })

        it('缺圖: 500固定文字, 檔名只在missing且為相對名; 紀錄恰一則而不含檔名', async function() {
            let cases = [
                ['f3', '<img src="no.png" />', ['no.png']],
                ['f3', '<img src="pics/no1.png" />\n\n<img src="no2.png" />', ['pics/no1.png', 'no2.png']],
                ['f3', '<img src="a, b.png" />', ['a, b.png']], //只缺一個者整段為一名
                ['f3', '<img src="a\u2028b.png" />', ['a\u2028b.png']], //檔名含列分隔字元
                ['job_app/f3', '<img src="no.png" />', ['no.png']], //工作夾之上層另有job_開頭之資料夾
            ]
            for (let [name, imgs, missing] of cases) {
                await withServer(name, {}, async ({ call }) => {
                    let { value, logs } = await withConsole(() => call('POST', '/api/convert', { ...json, ...auth }, JSON.stringify({ md: `# t\n\n${imgs}`, out: 'html' })))
                    is(value, 500, { missing, ...fail(msgAsset) }, name)
                    assert.deepEqual(logs, [['error', label, { kind: 'assetMissing', reason: 'genFail', reasonCode: 'genFail', status: 500, route: routes.convert, errType: 'Error' }]], name)
                })
            }
        })

        it('轉docx時缺圖: 檔名同為相對名, 不呼叫轉檔器', function() {
            let r = runServerWithFake(async ({ start }) => {
                let s = await start({})
                let res = await s.post({ md: '<img src="no.png" />', out: 'docx' })
                return { res, nCall: (globalThis.fakeHtml2docxOpts || []).length }
            }, { dirWork: path.resolve(fdTmp, 'job_app/f3b') })
            assert.deepEqual(r, { res: { status: 500, body: { missing: ['no.png'], ...fail(msgAsset) } }, nCall: 0 })
        })

        it('各種轉檔失敗之kind、狀態碼與對外訊息', function() {
            let r = runServerWithFake(async ({ fs, start }) => {
                let kinds = []
                let s = await start({ funLog: (text, safe) => kinds.push(safe.kind) })
                let rs = {}
                let send = async (name, data) => {
                    kinds.length = 0
                    let { status, body } = await s.post(data)
                    rs[name] = { status, error: body.error, kinds: [...kinds] }
                }
                await send('refRefused', { md: '![x](https://host.invalid/a.png)', out: 'html' })

                //讀不到作業夾內之md
                let ori = fs.readFileSync
                fs.readFileSync = (fp, ...a) => {
                    if (/job_[^\\/]+[\\/][^\\/]+\.md$/.test(String(fp))) {
                        throw new Error('can not read')
                    }
                    return ori(fp, ...a)
                }
                await send('md2htmlFailed', { md: '# t', out: 'html' })
                fs.readFileSync = ori

                //轉檔器產出者讀不出、沒有本文、或大小超過可回傳之上限; 服務端須讀取其內之欄位, 後二者為可讀之檔
                process.env.FAKE_HTML2DOCX_SIZE = '10'
                await send('html2docxFailed', { md: '# t', out: 'docx' })
                process.env.FAKE_HTML2DOCX_ZIP = '1'
                process.env.FAKE_HTML2DOCX_SIZE = '200'
                await send('keepCaptionFailed', { md: '# t', out: 'docx', keepCaption: true })
                process.env.FAKE_HTML2DOCX_SIZE = '410000000'
                await send('resultTooLarge', { md: '# t', out: 'docx' })

                //100 MiB之圖: w-md2html以檔案大小判定, 不讀內容
                await send('imagesTooLarge', { md: '![](a.png)', out: 'html', assets: [{ path: 'a.png', base64: Buffer.alloc(100 * 1024 * 1024).toString('base64') }] })
                return rs
            }, { dirWork: path.resolve(fdTmp, 'f7') })
            let sizes = {}
            for (let k of ['resultTooLarge', 'imagesTooLarge']) {
                sizes[k] = r[k].error
                r[k].error = ''
            }
            assert.deepEqual(r, {
                refRefused: { status: 400, error: 'invalid md: must not reference resources outside the working folder (images must be files given in assets or data URIs, other resources only data URIs)', kinds: ['refRefused'] },
                md2htmlFailed: { status: 500, error: msgFailed, kinds: ['md2htmlFailed'] },
                html2docxFailed: { status: 500, error: msgFailed, kinds: ['html2docxFailed'] },
                keepCaptionFailed: { status: 500, error: msgFailed, kinds: ['keepCaptionFailed'] },
                resultTooLarge: { status: 500, error: '', kinds: ['resultTooLarge'] },
                imagesTooLarge: { status: 500, error: '', kinds: ['imagesTooLarge'] },
            })
            assert.equal(sizes.resultTooLarge.startsWith('the result is too large to be returned as base64 in one JSON string: docx 410000000 bytes '), true, sizes.resultTooLarge)
            assert.equal(sizes.imagesTooLarge.startsWith('Failed to convert md to html: images are too large to embed as base64 (imgConvertToBase64=true): 1 image file(s), '), true, sizes.imagesTooLarge)
        })

        it('自我測試失敗而又取不到環境狀態: 仍回覆並記錄轉檔之失敗, env為null', function() {
            let r = runServerWithFake(async ({ fs, path, start, logs, dirWork }) => {
                let dirTemplates = path.join(dirWork, 'templates')
                fs.mkdirSync(dirTemplates, { recursive: true })
                fs.copyFileSync('./src/templates/temp.docx', path.join(dirTemplates, 'temp.docx'))
                let s = await start({ dirTemplates })
                let ori = fs.readdirSync
                fs.readdirSync = (fd, ...a) => {
                    if (path.resolve(String(fd)) === path.resolve(dirTemplates)) {
                        throw new Error('can not list')
                    }
                    return ori(fd, ...a)
                }
                let res = await s.get('/api/selftest')
                return { status: res.status, env: res.body.env, error: res.body.error, logs }
            }, { dirWork: path.resolve(fdTmp, 'f8'), reject: raw })
            assert.deepEqual(r, { status: 500, env: null, error: msgFailed, logs: [['error', label, safeOf(routes.selftest)]] })
        })

        it('funLog亦收4xx, 主控台沒有輸出; 沒有原錯誤者第3引數為undefined', async function() {
            let funs = []
            await withServer('f4', { funLog: (...a) => funs.push(a) }, async ({ call }) => {
                let { logs } = await withConsole(async () => {
                    await call('GET', '/api/health', { 'x-api-token': 'bad' })
                    await call('POST', '/api/convert', { ...json, ...auth }, '{')
                    await call('POST', '/api/convert', { ...json, ...auth }, JSON.stringify({ md: '' }))
                })
                assert.deepEqual(logs, [])
                assert.deepEqual(funs.map(([text, safe, detail]) => [text, safe.kind, safe.status, detail === undefined ? 'undefined' : detail instanceof Error]), [
                    [label, 'unauthorized', 401, 'undefined'],
                    [label, 'badRequest', 400, true],
                    [label, 'badInput', 400, 'undefined'],
                ])
            })
        })

        it('沒有funLog時4xx不寫主控台', async function() {
            await withServer('f4b', {}, async ({ call }) => {
                let { logs } = await withConsole(async () => {
                    await call('GET', '/api/health')
                    await call('POST', '/api/convert', { ...json, ...auth }, JSON.stringify({ md: '' }))
                })
                assert.deepEqual(logs, [])
            })
        })

        for (let E of [TypeError, Error]) {
            it(`處理函數未預期之拋錯: 500固定訊息, 恰一則handlerError而不含原文: ${E.name}`, async function() {
                await withServer('f5', {}, async ({ call }) => {
                    let ori = fs.readdirSync
                    let r = await withConsole(async () => {
                        fs.readdirSync = () => {
                            throw new E('failed at C:\\ZzSecretDir')
                        }
                        try {
                            return await call('GET', '/api/health', auth)
                        }
                        finally {
                            fs.readdirSync = ori
                        }
                    })
                    is(r.value, 500, fail('internal server error'))
                    assert.equal(r.logs.length, 1)
                    let [method, text, safe, ...others] = r.logs[0]
                    assert.deepEqual([method, text, safe.kind, safe.status, safe.route, safe.errType, others.length], ['error', label, 'handlerError', 500, 'GET /api/health', E.name, 0])
                    assert.equal(hasRaw(r.logs), false)
                })
            })
        }

        it('轉檔以Error失敗: 錯誤代碼列於摘要之errCode, 原Error交予funLog', async function() {
            let funs = []
            await withServer('f6', { funLog: (...a) => funs.push(a) }, async ({ dirWork, call }) => {
                fs.rmSync(dirWork, { recursive: true })
                fs.writeFileSync(dirWork, 'x') //工作夾之位置改為一般檔案, 使建立作業夾失敗
                is(await call('POST', '/api/convert', { ...json, ...auth }, JSON.stringify({ md: '# t', out: 'html' })), 500, fail(msgFailed))
                assert.equal(funs.length, 1)
                let [text, safe, detail] = funs[0]
                assert.equal(text, label)
                assert.deepEqual(safe, { kind: 'convertFailed', reason: 'genFail', reasonCode: 'genFail', status: 500, route: routes.convert, errType: 'Error', errCode: 'ENOTDIR' })
                assert.equal(detail instanceof Error, true)
                assert.equal(detail.message.startsWith('ENOTDIR'), true, detail.message)
            })
        })

    })

})
