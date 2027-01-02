import fs from 'fs'
import path from 'path'
import http from 'http'
import assert from 'assert'
import rmApiServer from '../src/rmApiServer.mjs'
import rmApiClient, { cvMdTo, health, scanAssetPaths, readAssets } from '../src/rmApiClient.mjs'
import runServerWithFake from './tools/serverFake.mjs'
import { genTallPng } from './tools/imgFixture.mjs'


describe('rmApiClient', function() {

    let fdTmpRoot = path.resolve('./test/_tmp/api-rmApiClient')

    after(function() {
        fs.rmSync(fdTmpRoot, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    //withoutEnv: 暫時移除服務位置之環境變數後執行, 使預設值測試不受執行環境影響
    let withoutEnv = async (fun) => {
        let keys = ['WMD2DOCX_URL', 'WMD2DOCX_HOST', 'WMD2DOCX_PORT']
        let kp = {}
        for (let k of keys) {
            kp[k] = process.env[k]
            delete process.env[k]
        }
        try {
            return await fun()
        }
        finally {
            for (let k of keys) {
                if (kp[k] !== undefined) {
                    process.env[k] = kp[k]
                }
            }
        }
    }

    //withFetchSpy: 暫以記錄用替身取代全域fetch(不連網), impl(u, o)決定回應; 回傳{ value, calls }(calls為各次之網址與設定)
    //why: 驗證用戶端組出之網址、重試與逾時設定, 不依賴本機某埠是否有服務; finally還原
    let withFetchSpy = async (impl, fun) => {
        let fetchOri = globalThis.fetch
        let calls = []
        globalThis.fetch = (u, o) => {
            calls.push({ url: String(u), opt: o })
            return impl(u, o, calls.length)
        }
        try {
            let value = await fun()
            return { value, calls }
        }
        finally {
            globalThis.fetch = fetchOri
        }
    }

    //withLogSpy: 暫收集console.log之輸出(重試提示), finally還原
    let withLogSpy = async (fun) => {
        let logOri = console.log
        let logs = []
        console.log = (...a) => {
            logs.push(a.join(' '))
        }
        try {
            let value = await fun()
            return { value, logs }
        }
        finally {
            console.log = logOri
        }
    }

    //fakeRes: 假服務之成功回應(out=html)
    let fakeRes = () => new Response(JSON.stringify({ success: true, ms: 1, nAssets: 1, template: 'default', out: 'html', html: { base64: Buffer.from('<p>h</p>').toString('base64') } }), { status: 200, headers: { 'content-type': 'application/json' } })

    //errFetch: 連線層失敗(同fetch之TypeError)
    let errFetch = (msg = 'fetch failed') => Promise.reject(new TypeError(msg))

    describe('服務位置、權杖、逾時與重試之opt(以fetch替身, 不連網)', function() {

        let fdTmp = path.resolve(fdTmpRoot, 'opt')
        let fpOutHtml = path.resolve(fdTmp, 'o.html')

        before(function() {
            fs.mkdirSync(fdTmp, { recursive: true })
        })

        //MD-D11(MD20): port與環境變數皆未給時預設22000; 訊息之網址經maskDiagUrl(MD-D15)
        it('port與環境變數皆未給時預設22000, 連線失敗之訊息網址已遮罩', async function() {
            let { calls } = await withoutEnv(() => withFetchSpy(() => errFetch(), () => assert.rejects(health({ host: 'nonexistent.invalid', token: 'tk' }), (e) => e === 'Unable to connect to the conversion service http://***: fetch failed')))
            assert.strict.deepEqual(calls.map((v) => v.url), ['http://nonexistent.invalid:22000/api/health'])
        })

        //MD-D11(MD20): port給了而無效即拒(不連線); 環境變數WMD2DOCX_PORT非空而無效亦拒, 空字串視為未給
        it('port或環境變數WMD2DOCX_PORT給了而無效即reject且不連線', async function() {
            let msgPort = 'invalid opt.port: must be an integer from 1 to 65535'
            for (let port of ['x', 0, 70000, 1.5, '0x10', Infinity, -1]) {
                let { calls } = await withFetchSpy(() => errFetch(), () => assert.rejects(health({ host: '127.0.0.1', port, timeoutMs: 3000 }), (e) => e === msgPort))
                assert.strict.equal(calls.length, 0, String(port))
                let r2 = await withFetchSpy(() => errFetch(), () => assert.rejects(cvMdTo({ host: '127.0.0.1', port, fpInMd: './test/report.md', fpOutHtml, retries: 0 }), (e) => e === msgPort))
                assert.strict.equal(r2.calls.length, 0, String(port))
            }
            await withoutEnv(async () => {
                try {
                    process.env.WMD2DOCX_PORT = 'x'
                    let { calls } = await withFetchSpy(() => errFetch(), () => assert.rejects(health({ host: '127.0.0.1' }), (e) => e === 'invalid WMD2DOCX_PORT: must be an integer from 1 to 65535'))
                    assert.strict.equal(calls.length, 0)
                    process.env.WMD2DOCX_PORT = ''
                    let r3 = await withFetchSpy(() => errFetch(), () => assert.rejects(health({ host: '127.0.0.1' })))
                    assert.strict.deepEqual(r3.calls.map((v) => v.url), ['http://127.0.0.1:22000/api/health'])
                    process.env.WMD2DOCX_PORT = ' 8299 '
                    let r4 = await withFetchSpy(() => errFetch(), () => assert.rejects(health({ host: '127.0.0.1' })))
                    assert.strict.deepEqual(r4.calls.map((v) => v.url), ['http://127.0.0.1:8299/api/health'])
                }
                finally {
                    delete process.env.WMD2DOCX_PORT //withoutEnv只還原原有之值, 原本未設者由此刪除
                }
            })
        })

        //MD-D11(MD20): url須為http(s)網址, 給了而無效即拒; ''視為未給(文件預設值)
        it('url非http(s)網址即reject且不連線; 空字串視為未給', async function() {
            for (let u of ['ftp://127.0.0.1', 'x', '   ', 5, 'http://']) {
                let { calls } = await withFetchSpy(() => errFetch(), () => assert.rejects(health({ url: u }), (e) => e === 'invalid opt.url: must be an http or https URL'))
                assert.strict.equal(calls.length, 0, String(u))
            }
            let { calls } = await withFetchSpy(() => errFetch(), () => assert.rejects(health({ url: '', host: '127.0.0.1', port: 8298 })))
            assert.strict.deepEqual(calls.map((v) => v.url), ['http://127.0.0.1:8298/api/health'])
        })

        //MD-D15: 訊息與重試之console.log之服務網址皆遮罩(maskDiagUrl); MD-D12(MD23): retries之Infinity取預設3, 首次重試等候3秒
        it('reject訊息與重試提示皆遮罩網址; retries為Infinity時採預設3(提示為1/3)', async function() {
            this.timeout(20000)
            let u = 'http://127.0.0.1:8297'
            let { value, logs } = await withLogSpy(() => withFetchSpy((x, o, n) => (n === 1 ? errFetch(`fetch failed for ${x}`) : Promise.resolve(fakeRes())), () => cvMdTo({ url: u, fpInMd: './test/report.md', fpOutHtml, retries: Infinity })))
            assert.strict.equal(value.calls.length, 2)
            assert.strict.deepEqual(logs, ['connection failed, retrying in 3s (1/3): fetch failed for http://***/api/convert'])
            let r2 = await withFetchSpy(() => errFetch(`fetch failed for ${u}/api/convert`), () => assert.rejects(cvMdTo({ url: u, fpInMd: './test/report.md', fpOutHtml, retries: 0 }), (e) => e === 'Unable to connect to the conversion service http://*** (retried 0 times): fetch failed for http://***/api/convert'))
            assert.strict.equal(r2.calls.length, 1)
        })

        //網址帶帳密(user:pass@)於讀opt時即拒收(fetch不支援帶帳密之網址, 原本會當成連線失敗而重試): 不連線、不重試、訊息不含帳密
        it('url、host、WMD2DOCX_HOST帶帳密即reject且不連線、不重試, 訊息不含帳密', async function() {
            let msg = (k) => `invalid ${k}: must not contain a username or password`
            let cases = [
                [{ url: 'http://u:ZZSECRET@127.0.0.1:8297' }, 'opt.url'],
                [{ url: 'https://ZZSECRET@127.0.0.1:8297/p' }, 'opt.url'],
                [{ url: 'http://:ZZSECRET@127.0.0.1:8297' }, 'opt.url'],
                [{ host: 'u:ZZSECRET@127.0.0.1', port: 8297 }, 'opt.host'],
                [{ host: 'ZZSECRET@127.0.0.1', port: 8297 }, 'opt.host'],
            ]
            for (let [o, k] of cases) {
                let { value, logs } = await withLogSpy(() => withFetchSpy(() => errFetch(), () => assert.rejects(cvMdTo({ ...o, fpInMd: './test/report.md', fpOutHtml, retries: 3 }), (e) => e === msg(k))))
                assert.strict.equal(value.calls.length, 0, JSON.stringify(o))
                assert.strict.deepEqual(logs, [], JSON.stringify(o))
                let r2 = await withFetchSpy(() => errFetch(), () => assert.rejects(health(o), (e) => e === msg(k)))
                assert.strict.equal(r2.calls.length, 0, JSON.stringify(o))
            }
            await withoutEnv(async () => {
                try {
                    process.env.WMD2DOCX_HOST = 'u:ZZSECRET@127.0.0.1'
                    let { calls } = await withFetchSpy(() => errFetch(), () => assert.rejects(health({ port: 8297 }), (e) => e === msg('WMD2DOCX_HOST')))
                    assert.strict.equal(calls.length, 0)
                }
                finally {
                    delete process.env.WMD2DOCX_HOST
                }
            })
        })

        //MD-D12(MD23): 逾時不重試
        //  以加速計時器(同下〈重試等候〉案)使「誤把逾時當連線失敗而重試」時不實等, 以呼叫次數之斷言現形
        it('逾時(TimeoutError)不重試, 訊息之網址已遮罩', async function() {
            let stOri = globalThis.setTimeout
            let ms = []
            globalThis.setTimeout = (f, t, ...a) => {
                ms.push(t)
                return stOri(f, 0, ...a)
            }
            let calls = null
            try {
                ({ calls } = await withFetchSpy(() => Promise.reject(new DOMException('timeout', 'TimeoutError')), () => assert.rejects(cvMdTo({ host: '127.0.0.1', port: 8296, fpInMd: './test/report.md', fpOutHtml, retries: 3, timeoutMs: 5000 }), (e) => e === 'Conversion timed out (no response within 5000 ms): http://***')))
            }
            finally {
                globalThis.setTimeout = stOri
            }
            assert.strict.equal(calls.length, 1)
            assert.strict.deepEqual(ms.filter((t) => t >= 1000), [])
        })

        //MD-D3、MD-D4(MD22): timeoutMs為0、小數、大於計時上限(2147483647)時採預設, 不得使請求立即逾時
        it('timeoutMs非1至2147483647之整數時採預設, 請求不立即逾時', async function() {
            for (let timeoutMs of [0, 2147483648, 1.5, 'x', Infinity]) {
                //否定斷言: 30ms之觀察窗內訊號不得已中止(預設600000ms); 舊寫法以2147483648交AbortSignal.timeout時被降為1ms而立即中止
                let { value } = await withFetchSpy((x, o) => new Promise((resolve, reject) => {
                    setTimeout(() => {
                        if (o.signal.aborted) {
                            reject(o.signal.reason)
                        }
                        else {
                            resolve(fakeRes())
                        }
                    }, 30)
                }), () => cvMdTo({ host: '127.0.0.1', port: 8295, fpInMd: './test/report.md', fpOutHtml, timeoutMs, retries: 0 }))
                assert.strict.equal(value.html.fp, fpOutHtml, String(timeoutMs))
            }
        })

        //MD-D16: 權杖去除前後空白; 全空白視為無效而改取環境變數WMD2DOCX_TOKEN
        it('token全空白視為未給而取環境變數; 前後空白去除後送出', async function() {
            process.env.WMD2DOCX_TOKEN = '  tk-env  '
            try {
                let { calls } = await withFetchSpy(() => errFetch(), () => assert.rejects(health({ host: '127.0.0.1', port: 8294, token: '   ' })))
                assert.strict.equal(calls[0].opt.headers['x-api-token'], 'tk-env')
                let r2 = await withFetchSpy(() => errFetch(), () => assert.rejects(health({ host: '127.0.0.1', port: 8294, token: ' tk-opt ' })))
                assert.strict.equal(r2.calls[0].opt.headers['x-api-token'], 'tk-opt')
            }
            finally {
                delete process.env.WMD2DOCX_TOKEN
            }
        })

        //V4: opt非一般物件即拒
        it('opt非一般物件即reject且不連線', async function() {
            let { calls } = await withFetchSpy(() => errFetch(), async () => {
                for (let o of ['x', 5, []]) {
                    await assert.rejects(health(o), (e) => e === 'invalid opt: must be a readable object')
                    await assert.rejects(cvMdTo(o), (e) => e === 'invalid opt: must be a readable object')
                }
            })
            assert.strict.equal(calls.length, 0)
        })

        //MD-D12(MD23): 第n次重試前等候 [0, 3000, 8000, 15000][n](其後皆15000); 連線錯誤無訊息時提示為unknown error; 請求為POST
        //  以加速計時器(全域setTimeout暫改為0毫秒執行並記錄所求之毫秒)驗等待, finally還原; mocha已於載入時保存自身之計時器
        it('重試等候依序3、8、15、15秒(提示與計時器皆是), 錯誤無訊息時提示unknown error; 每次皆為POST', async function() {
            let stOri = globalThis.setTimeout
            let ms = []
            globalThis.setTimeout = (f, t, ...a) => {
                ms.push(t)
                return stOri(f, 0, ...a)
            }
            let r = null
            try {
                r = await withLogSpy(() => withFetchSpy((x, o, n) => (n < 4 ? errFetch() : (n === 4 ? Promise.reject('') : Promise.resolve(fakeRes()))), () => cvMdTo({ host: '127.0.0.1', port: 8293, fpInMd: './test/report.md', fpOutHtml, retries: 4 })))
            }
            finally {
                globalThis.setTimeout = stOri
            }
            assert.strict.deepEqual(r.logs, [
                'connection failed, retrying in 3s (1/4): fetch failed',
                'connection failed, retrying in 8s (2/4): fetch failed',
                'connection failed, retrying in 15s (3/4): fetch failed',
                'connection failed, retrying in 15s (4/4): unknown error',
            ])
            assert.strict.deepEqual(ms.filter((t) => t >= 1000), [3000, 8000, 15000, 15000])
            assert.strict.deepEqual(r.value.calls.map((v) => v.opt.method), ['POST', 'POST', 'POST', 'POST', 'POST'])
            assert.strict.equal(r.value.value.html.fp, fpOutHtml)
        })

        //MD-D15、診斷輸出與遮罩P2: 權杖列入秘密清單, 連線錯誤之原因若含權杖亦遮罩; MD-D3: timeoutMs未給時cvMdTo預設600000
        //note: 權杖不以 token=… 之形式出現(wsemi maskDiagText 之內建樣式本即遮 token=…, 權杖未列入秘密清單亦遮, 測不出秘密清單之接線)
        it('連線錯誤之原因含權杖時遮罩(cvMdTo與health); cvMdTo之timeoutMs未給時預設600000', async function() {
            let tk = 'tkZZSECRET42'
            await withFetchSpy(() => errFetch(`fetch failed (${tk})`), () => assert.rejects(cvMdTo({ host: '127.0.0.1', port: 8292, token: tk, fpInMd: './test/report.md', fpOutHtml, retries: 0 }), (e) => e === 'Unable to connect to the conversion service http://*** (retried 0 times): fetch failed (***)'))
            await withFetchSpy(() => errFetch(`fetch failed (${tk})`), () => assert.rejects(health({ host: '127.0.0.1', port: 8292, token: tk }), (e) => e === 'Unable to connect to the conversion service http://***: fetch failed (***)'))
            //權杖未給(或全空白)時不列入秘密清單, 其他字串原樣保留
            await withFetchSpy(() => errFetch(`fetch failed (${tk})`), () => assert.rejects(health({ host: '127.0.0.1', port: 8292, token: '  ' }), (e) => e === `Unable to connect to the conversion service http://***: fetch failed (${tk})`))
            await withFetchSpy(() => Promise.reject(new DOMException('timeout', 'TimeoutError')), () => assert.rejects(cvMdTo({ host: '127.0.0.1', port: 8292, fpInMd: './test/report.md', fpOutHtml, retries: 0 }), (e) => e === 'Conversion timed out (no response within 600000 ms): http://***'))
        })

        //R-SEC-2: 寫入目標給了而無效者一律拒絕, 不取預設; 取預設會改寫到md旁同名之docx, 使用者既有之檔即被覆寫
        it('fpOutDocx、fpOutHtml給了而非字串或不合路徑規則即reject: 不送出請求, md旁原有之同名檔內容不變', async function() {
            let fd = path.resolve(fdTmpRoot, 'out-invalid')
            let fpInMd = path.resolve(fd, 'r.md')
            let kp = { 'r.md': '# t', 'r.docx': 'USER DOCX', 'r.html': 'USER HTML' }
            fs.mkdirSync(fd, { recursive: true })
            for (let k of Object.keys(kp)) {
                fs.writeFileSync(path.resolve(fd, k), kp[k])
            }
            let read = () => Object.fromEntries(fs.readdirSync(fd).map((k) => [k, fs.readFileSync(path.resolve(fd, k), 'utf8')]))
            let fpOk = path.resolve(fd, 'ok.out')
            let bads = [123, 0, NaN, true, false, ['a.docx'], [], { fp: 'a.docx' }, {}, () => 'a.docx', Object('a.docx'), Buffer.from('a.docx'), '   ', '\t', '\u3000', './  ', 'a/ /ZZECHO.docx', 'a/\u3000/ZZECHO.docx', 'ZZECHO\u0000.docx']
            for (let [key, other] of [['fpOutDocx', 'fpOutHtml'], ['fpOutHtml', 'fpOutDocx']]) {
                let msg = `invalid opt.${key}: must be a non-blank path string without NUL (or an empty string for the default)`
                let opts = bads.map((v) => ({ [key]: v }))
                let get = () => {
                    throw new Error('ZZECHO')
                }
                opts.push(Object.defineProperty({}, key, { enumerable: true, get })) //讀取即拋錯者
                for (let [k, o] of opts.entries()) {
                    //另一鍵未給與另一鍵有效時相同
                    for (let ext of [{}, { [other]: fpOk }]) {
                        let opt = Object.defineProperties({ host: '127.0.0.1', port: 8290, fpInMd, retries: 0, ...ext }, Object.getOwnPropertyDescriptors(o))
                        let r = await withFetchSpy(() => Promise.resolve(fakeRes()), () => cvMdTo(opt).then(() => 'resolved', (e) => e))
                        assert.strict.deepEqual([r.value, r.calls.length], [msg, 0], `${key}[${k}]`)
                        assert.strict.deepEqual(read(), kp, `${key}[${k}]`)
                    }
                }
            }
        })

        it('fpOutDocx、fpOutHtml未給、undefined、null、空字串: 於md旁產出同名docx; 只給其一者只寫出該檔', async function() {
            let fd = path.resolve(fdTmpRoot, 'out-default')
            let fpInMd = path.resolve(fd, 'r.md')
            fs.mkdirSync(fd, { recursive: true })
            fs.writeFileSync(fpInMd, '# t')
            let res = () => new Response(JSON.stringify({ success: true, ms: 1, nAssets: 0, template: 'default', docx: { base64: Buffer.from('NEW DOCX').toString('base64') }, html: { base64: Buffer.from('NEW HTML').toString('base64') } }), { status: 200 })
            let call = async (ext) => {
                let r = await withFetchSpy(() => Promise.resolve(res()), () => cvMdTo({ host: '127.0.0.1', port: 8290, fpInMd, retries: 0, ...ext }))
                let names = fs.readdirSync(fd).filter((v) => v !== 'r.md')
                let texts = names.map((v) => fs.readFileSync(path.resolve(fd, v), 'utf8'))
                names.forEach((v) => fs.unlinkSync(path.resolve(fd, v)))
                return [JSON.parse(r.calls[0].opt.body).out, names, texts]
            }
            let exts = [{}]
            for (let v of [undefined, null, '']) {
                exts.push({ fpOutDocx: v }, { fpOutHtml: v }, { fpOutDocx: v, fpOutHtml: v })
            }
            for (let ext of exts) {
                assert.strict.deepEqual(await call(ext), ['docx', ['r.docx'], ['NEW DOCX']], JSON.stringify(ext))
            }

            //有給name者以其為檔名(不能作檔名之字元同轉檔端之處理); 無效者同未給
            for (let [name, fn] of [['報告', '報告.docx'], ['my/x:y', 'x_y.docx'], [' a.md ', 'a.docx'], ['CON', '_CON.docx'], ['  ', 'output.docx'], ['', 'r.docx'], [undefined, 'r.docx'], [null, 'r.docx'], [5, 'r.docx']]) {
                assert.strict.deepEqual(await call({ name }), ['docx', [fn], ['NEW DOCX']], `${name}`)
            }
            assert.strict.deepEqual(await call({ name: '報告', fpOutDocx: path.resolve(fd, 'a.docx') }), ['docx', ['a.docx'], ['NEW DOCX']]) //有給輸出位置者照所給
            assert.strict.deepEqual(await call({ name: '報告', fpOutHtml: path.resolve(fd, 'b.html') }), ['html', ['b.html'], ['NEW HTML']])

            let fpA = path.resolve(fd, 'a.docx')
            let fpB = path.resolve(fd, 'b.html')
            assert.strict.deepEqual(await call({ fpOutDocx: fpA, fpOutHtml: '' }), ['docx', ['a.docx'], ['NEW DOCX']])
            assert.strict.deepEqual(await call({ fpOutDocx: '', fpOutHtml: fpB }), ['html', ['b.html'], ['NEW HTML']])
            assert.strict.deepEqual(await call({ fpOutDocx: fpA, fpOutHtml: fpB }), ['both', ['a.docx', 'b.html'], ['NEW DOCX', 'NEW HTML']])
        })

        //請求主體: optMd2html、optHtml2docx為物件時才送出(否則不帶該鍵)
        it('optMd2html、optHtml2docx為物件時才送出, 否則請求不帶該鍵', async function() {
            let r1 = await withFetchSpy(() => Promise.resolve(fakeRes()), () => cvMdTo({ host: '127.0.0.1', port: 8291, fpInMd: './test/report.md', fpOutHtml, retries: 0, optMd2html: { linkBlank: true }, optHtml2docx: { imgRatioWidthMax: 0.5 } }))
            let b1 = JSON.parse(r1.calls[0].opt.body)
            assert.strict.deepEqual([b1.optMd2html, b1.optHtml2docx], [{ linkBlank: true }, { imgRatioWidthMax: 0.5 }])
            assert.strict.equal(b1.name, 'report') //name未給時取md檔名而不含副檔名
            let r2 = await withFetchSpy(() => Promise.resolve(fakeRes()), () => cvMdTo({ host: '127.0.0.1', port: 8291, fpInMd: './test/report.md', fpOutHtml, retries: 0, optMd2html: 'x', optHtml2docx: null }))
            let b2 = JSON.parse(r2.calls[0].opt.body)
            assert.strict.deepEqual(['optMd2html' in b2, 'optHtml2docx' in b2], [false, false])
        })

        //回應缺產物時指出缺哪一項; 寫檔失敗時指出哪一項(訊息不含路徑); health之回應非JSON物件時附HTTP狀態
        it('服務回應缺產物、產物為空或寫檔失敗時指出項目; 缺其一者不動另一輸出位置之既有檔', async function() {
            let resNoHtml = () => new Response(JSON.stringify({ success: true, ms: 1, nAssets: 1, template: 'default', out: 'html' }), { status: 200, headers: { 'content-type': 'application/json' } })
            await withFetchSpy(() => Promise.resolve(resNoHtml()), () => assert.rejects(cvMdTo({ host: '127.0.0.1', port: 8290, fpInMd: './test/report.md', fpOutHtml, retries: 0 }), (e) => e === 'the service did not return html'))
            await withFetchSpy(() => Promise.resolve(fakeRes()), () => assert.rejects(cvMdTo({ host: '127.0.0.1', port: 8290, fpInMd: './test/report.md', fpOutHtml: fdTmp, retries: 0 }), (e) => typeof e === 'string' && /^Failed to write html: \S/.test(e) && !e.includes(fdTmp))) //須帶原因
            //base64為'='(解碼為0位元組): 訊息指出哪一項
            let resEmptyHtml = () => new Response(JSON.stringify({ success: true, ms: 1, nAssets: 1, template: 'default', out: 'html', html: { base64: '=' } }), { status: 200, headers: { 'content-type': 'application/json' } })
            await withFetchSpy(() => Promise.resolve(resEmptyHtml()), () => assert.rejects(cvMdTo({ host: '127.0.0.1', port: 8290, fpInMd: './test/report.md', fpOutHtml, retries: 0 }), (e) => e === 'the service returned an empty html'))
            //兩種產物皆要求而只回其一: 兩個輸出位置之既有檔皆不變
            let fpD = path.resolve(fdTmp, 'both.docx')
            let fpH = path.resolve(fdTmp, 'both.html')
            fs.writeFileSync(fpD, 'OLD DOCX')
            fs.writeFileSync(fpH, 'OLD HTML')
            let b64 = Buffer.from('NEW').toString('base64')
            for (let [ext, msg] of [[{ html: { base64: b64 } }, 'the service did not return docx'], [{ html: { base64: b64 }, docx: { base64: '=' } }, 'the service returned an empty docx'], [{ docx: { base64: b64 } }, 'the service did not return html']]) {
                let res = () => new Response(JSON.stringify({ success: true, ms: 1, nAssets: 1, template: 'default', out: 'both', ...ext }), { status: 200 })
                await withFetchSpy(() => Promise.resolve(res()), () => assert.rejects(cvMdTo({ host: '127.0.0.1', port: 8290, fpInMd: './test/report.md', fpOutDocx: fpD, fpOutHtml: fpH, retries: 0 }), (e) => e === msg))
                assert.strict.deepEqual([fs.readFileSync(fpD, 'utf8'), fs.readFileSync(fpH, 'utf8')], ['OLD DOCX', 'OLD HTML'], msg)
            }
        })

        //health與cvMdTo之失敗回報同一形式: 服務端之error, 沒有者為HTTP狀態; 狀態為成功而內容不合者指明內容不合
        it('health: 回應非成功者一律reject, 訊息依序取服務端之error(遮罩與清理同cvMdTo)、HTTP狀態、內容不合', async function() {
            let tk = 'tkZZSECRET42'
            let bad = 'the response is not the expected JSON'
            for (let [text, status, exp] of [
                [JSON.stringify({ success: false, error: 'unauthorized' }), 401, 'unauthorized'],
                [JSON.stringify({ success: false, error: `a${String.fromCharCode(27)}[2J ${tk} http://127.0.0.1:8290/x` }), 500, 'a [2J *** http://***/x'],
                [JSON.stringify({ success: false }), 500, 'HTTP 500'],
                [JSON.stringify({ success: true }), 503, 'HTTP 503'],
                ['not json', 502, 'HTTP 502'],
                ['not json', 200, bad],
                ['', 200, bad],
                ['[]', 200, bad],
                ['null', 200, bad],
                [JSON.stringify({ success: 'true' }), 200, bad],
                [JSON.stringify({ success: false }), 200, bad],
                [JSON.stringify({ success: false, error: 'x' }), 200, 'x'],
            ]) {
                let { calls } = await withFetchSpy(() => Promise.resolve(new Response(text, { status })), () => assert.rejects(health({ host: '127.0.0.1', port: 8290, token: tk }), (e) => {
                    assert.strict.equal(e, `Health check failed: ${exp}`)
                    return true
                }))
                assert.strict.equal(calls.length, 1)
                await withFetchSpy(() => Promise.resolve(new Response(text, { status })), () => assert.rejects(cvMdTo({ host: '127.0.0.1', port: 8290, token: tk, fpInMd: './test/report.md', fpOutHtml, retries: 0 }), (e) => {
                    assert.strict.equal(e, `Conversion failed: ${exp}`)
                    return true
                }))
            }
            let r = await withFetchSpy(() => Promise.resolve(new Response(JSON.stringify({ success: true, a: 1 }), { status: 200 })), () => health({ host: '127.0.0.1', port: 8290 }))
            assert.strict.deepEqual(r.value, { success: true, a: 1 })
        })

        //讀完回應本體才算一次嘗試: 標頭到達後之斷線與連線失敗同樣重試, 逾時同樣回報逾時
        it('回應本體讀到一半斷線者依既有規則重試; 讀取本體期間逾時者回報逾時而不重試', async function() {
            let brokenRes = (err) => new Response(new ReadableStream({
                start(c) {
                    c.enqueue(new TextEncoder().encode('{"success":tr'))
                },
                pull(c) {
                    c.error(err)
                },
            }), { status: 200, headers: { 'content-type': 'application/json' } })
            let stOri = globalThis.setTimeout
            globalThis.setTimeout = (f, t, ...a) => stOri(f, 0, ...a)
            try {
                let r = await withLogSpy(() => withFetchSpy((x, o, n) => Promise.resolve(n < 3 ? brokenRes(new TypeError('terminated')) : fakeRes()), () => cvMdTo({ host: '127.0.0.1', port: 8290, fpInMd: './test/report.md', fpOutHtml, retries: 3 })))
                assert.strict.equal(r.value.value.html.fp, fpOutHtml)
                assert.strict.equal(r.value.calls.length, 3)
                assert.strict.deepEqual(r.logs, ['connection failed, retrying in 3s (1/3): terminated', 'connection failed, retrying in 8s (2/3): terminated'])
                let r2 = await withLogSpy(() => withFetchSpy(() => Promise.resolve(brokenRes(new TypeError('terminated'))), () => assert.rejects(cvMdTo({ host: '127.0.0.1', port: 8290, fpInMd: './test/report.md', fpOutHtml, retries: 1 }), (e) => e === 'Unable to connect to the conversion service http://*** (retried 1 times): terminated')))
                assert.strict.equal(r2.value.calls.length, 2)
                let r3 = await withLogSpy(() => withFetchSpy(() => Promise.resolve(brokenRes(new DOMException('timeout', 'TimeoutError'))), () => assert.rejects(cvMdTo({ host: '127.0.0.1', port: 8290, fpInMd: './test/report.md', fpOutHtml, retries: 3, timeoutMs: 5000 }), (e) => e === 'Conversion timed out (no response within 5000 ms): http://***')))
                assert.strict.deepEqual([r3.value.calls.length, r3.logs], [1, []])
                let r4 = await withFetchSpy(() => Promise.resolve(brokenRes(new TypeError('terminated'))), () => assert.rejects(health({ host: '127.0.0.1', port: 8290 }), (e) => e === 'Unable to connect to the conversion service http://***: terminated'))
                assert.strict.equal(r4.calls.length, 1)
            }
            finally {
                globalThis.setTimeout = stOri
            }
        })

        it('回應本體斷線與逾時(真實之本機連線)', async function() {
            let nReq = 0
            let mode = 'cut'
            let srv = http.createServer((req, res) => {
                nReq++
                req.resume()
                req.on('end', () => {
                    let ok = JSON.stringify({ success: true, ms: 1, nAssets: 1, template: 'default', out: 'html', html: { base64: Buffer.from('<p>h</p>').toString('base64') } })
                    if (mode === 'cut' && nReq > 1) {
                        res.end(ok)
                        return
                    }
                    res.writeHead(200, { 'content-type': 'application/json', 'content-length': String(ok.length) })
                    res.write(ok.slice(0, 10), () => {
                        if (mode === 'cut') {
                            res.destroy()
                        }
                    })
                })
            })
            await new Promise((resolve) => srv.listen(0, '127.0.0.1', resolve))
            let port = srv.address().port
            try {
                let r = await withLogSpy(() => cvMdTo({ host: '127.0.0.1', port, fpInMd: './test/report.md', fpOutHtml, retries: 1 })) //等候3秒後重試
                assert.strict.equal(r.value.html.fp, fpOutHtml)
                assert.strict.deepEqual([nReq, r.logs.length], [2, 1])
                nReq = 0
                mode = 'hang'
                await assert.rejects(cvMdTo({ host: '127.0.0.1', port, fpInMd: './test/report.md', fpOutHtml, retries: 1, timeoutMs: 1000 }), (e) => e === 'Conversion timed out (no response within 1000 ms): http://***')
                assert.strict.equal(nReq, 1)
                //health亦受timeoutMs所限(讀取本體期間亦同)
                let over = new Promise((resolve) => setTimeout(resolve, 10000, 'not limited').unref())
                let eHealth = await Promise.race([health({ host: '127.0.0.1', port, timeoutMs: 1000 }).then(() => 'resolved', (e) => e), over])
                assert.strict.equal(/^Unable to connect to the conversion service http:\/\/\*\*\*: .*timeout/.test(eHealth), true, eHealth)
            }
            finally {
                srv.closeAllConnections()
                await new Promise((resolve) => srv.close(resolve))
            }
        })

        //IPv6位址組網址時加中括號, 已帶者照用; 環境變數同一規則, cvMdTo與health共用
        it('host為IPv6位址: 網址加中括號, 已帶中括號者照用(opt.host與環境變數WMD2DOCX_HOST)', async function() {
            let cases = [['::1', '[::1]'], ['[::1]', '[::1]'], [' 2001:db8::1 ', '[2001:db8::1]'], ['::ffff:127.0.0.1', '[::ffff:127.0.0.1]'], ['127.0.0.1', '127.0.0.1'], ['localhost', 'localhost']]
            for (let [host, exp] of cases) {
                let r = await withFetchSpy(() => errFetch(), () => assert.rejects(health({ host, port: 8290 })))
                assert.strict.deepEqual(r.calls.map((v) => v.url), [`http://${exp}:8290/api/health`])
                let r2 = await withFetchSpy(() => Promise.resolve(fakeRes()), () => cvMdTo({ host, port: 8290, fpInMd: './test/report.md', fpOutHtml, retries: 0 }))
                assert.strict.deepEqual(r2.calls.map((v) => v.url), [`http://${exp}:8290/api/convert`])
                await withoutEnv(async () => {
                    try {
                        process.env.WMD2DOCX_HOST = host
                        let r3 = await withFetchSpy(() => errFetch(), () => assert.rejects(health({ port: 8290 })))
                        assert.strict.deepEqual(r3.calls.map((v) => v.url), [`http://${exp}:8290/api/health`])
                    }
                    finally {
                        delete process.env.WMD2DOCX_HOST
                    }
                })
            }
        })

        it('templateName: 原樣送出(不去空白、不取檔名), 空字串不送出; 非字串即reject且不連線', async function() {
            let call = (v) => withFetchSpy(() => Promise.resolve(fakeRes()), () => cvMdTo({ host: '127.0.0.1', port: 8290, fpInMd: './test/report.md', fpOutHtml, retries: 0, templateName: v }).then(() => 'ok', (e) => e))
            for (let v of ['temp.docx', ' temp.docx ', '../temp.docx', '  ']) {
                let r = await call(v)
                assert.strict.deepEqual([r.value, JSON.parse(r.calls[0].opt.body).templateName], ['ok', v])
            }
            for (let v of [undefined, null, '']) {
                let r = await call(v)
                assert.strict.deepEqual([r.value, 'templateName' in JSON.parse(r.calls[0].opt.body)], ['ok', false], String(v))
            }
            for (let v of [5, true, ['temp.docx'], {}]) {
                let r = await call(v)
                assert.strict.deepEqual([r.value, r.calls.length], ['invalid opt.templateName: must be a string', 0], String(v))
            }
        })

        //設定物件於呼叫當下取快照: 讀取拋錯之鍵視為未給, 其餘照送
        it('optMd2html、optHtml2docx、keepCaption、toc內讀取拋錯之鍵視為未給; 內層無法轉為JSON者以固定訊息reject且不連線', async function() {
            let bad = (o, k) => Object.defineProperty(o, k, {
                enumerable: true,
                get: () => {
                    throw new Error('ZZECHO')
                },
            })
            let keep = { figs: 0 }
            let res = () => new Response(JSON.stringify({ success: true, ms: 1, nAssets: 1, template: 'default', out: 'docx', docx: { base64: Buffer.from('PK').toString('base64') }, keepCaption: keep, toc: keep }), { status: 200 })
            let base = { host: '127.0.0.1', port: 8290, fpInMd: './test/report.md', fpOutDocx: path.resolve(fdTmp, 'snap.docx'), retries: 0 }
            let r = await withFetchSpy(() => Promise.resolve(res()), () => cvMdTo({ ...base, optMd2html: bad({ linkBlank: true }, 'x'), optHtml2docx: bad({ imgRatioWidthMax: 0.5 }, 'x'), keepCaption: bad({ labels: { fig: 'F' } }, 'x'), toc: bad({ maxLevels: 2 }, 'x') }))
            let b = JSON.parse(r.calls[0].opt.body)
            assert.strict.deepEqual([b.optMd2html, b.optHtml2docx, b.keepCaption, b.toc], [{ linkBlank: true }, { imgRatioWidthMax: 0.5 }, { labels: { fig: 'F' } }, { maxLevels: 2 }])
            let cyc = {}
            cyc.a = cyc
            for (let ext of [{ optMd2html: { a: bad({}, 'x') } }, { optHtml2docx: { a: cyc } }, { toc: { a: 1n } }]) {
                let r2 = await withFetchSpy(() => Promise.resolve(res()), () => cvMdTo({ ...base, ...ext }).then(() => 'ok', (e) => e))
                assert.strict.deepEqual([r2.value, r2.calls.length], ['invalid opt: must be serializable as JSON', 0])
            }
        })

        //輸出位置不得與來源md、模板檔、另一輸出為同一檔(含大小寫不同、..、經連結之資料夾): 於送出請求與任何寫檔之前拒絕
        it('輸出位置與來源md、模板檔或另一輸出為同一檔即reject: 不送出請求, 各檔內容不變', async function() {
            let fd = path.resolve(fdTmpRoot, 'out-same')
            let fdLink = path.resolve(fdTmpRoot, 'out-same-link')
            fs.mkdirSync(path.resolve(fd, 'sub'), { recursive: true })
            fs.symlinkSync(fd, fdLink, 'junction')
            let kp = { 'r.md': '# t', 't.docx': 'USER TEMPLATE', 'm.docx': '# md而副檔名為docx', 'o.docx': 'USER DOCX' }
            for (let k of Object.keys(kp)) {
                fs.writeFileSync(path.resolve(fd, k), kp[k])
            }
            let read = () => Object.fromEntries(fs.readdirSync(fd).filter((k) => k !== 'sub').map((k) => [k, fs.readFileSync(path.resolve(fd, k), 'utf8')]))
            let at = (k) => path.resolve(fd, k)
            let same = (name, name2) => `invalid opt.${name}: must not be the same file as opt.${name2}`
            let win = process.platform === 'win32'
            let cases = [
                [{ fpInMd: at('r.md'), fpOutDocx: at('r.md') }, same('fpOutDocx', 'fpInMd')],
                [{ fpInMd: at('r.md'), fpOutHtml: at('r.md') }, same('fpOutHtml', 'fpInMd')],
                [{ fpInMd: at('r.md'), fpOutDocx: `${fd}/sub/../r.md` }, same('fpOutDocx', 'fpInMd')],
                [{ fpInMd: at('r.md'), fpOutDocx: path.relative('.', at('r.md')) }, same('fpOutDocx', 'fpInMd')],
                [{ fpInMd: at('r.md'), fpOutHtml: path.resolve(fdLink, 'r.md') }, same('fpOutHtml', 'fpInMd')],
                [{ fpInMd: path.resolve(fdLink, 'r.md'), fpOutHtml: at('r.md') }, same('fpOutHtml', 'fpInMd')],
                ...(win ? [[{ fpInMd: at('r.md'), fpOutDocx: at('R.MD') }, same('fpOutDocx', 'fpInMd')]] : []),
                [{ fpInMd: at('r.md'), fpInTemp: at('t.docx'), fpOutDocx: at('t.docx') }, same('fpOutDocx', 'fpInTemp')],
                [{ fpInMd: at('r.md'), fpInTemp: at('t.docx'), fpOutHtml: path.resolve(fdLink, 't.docx') }, same('fpOutHtml', 'fpInTemp')],
                [{ fpInMd: at('r.md'), fpOutDocx: at('o.docx'), fpOutHtml: at('o.docx') }, same('fpOutDocx', 'fpOutHtml')],
                [{ fpInMd: at('r.md'), fpOutDocx: at('new.x'), fpOutHtml: `${fd}/sub/../new.x` }, same('fpOutDocx', 'fpOutHtml')],
                //未給輸出時由md檔名推得之位置同樣檢查
                [{ fpInMd: at('m.docx') }, 'done'],
                [{ fpInMd: at('r.md'), fpInTemp: at('t.docx') }, 'done'],
            ]
            fs.writeFileSync(at('x'), '# 無副檔名')
            kp.x = '# 無副檔名'
            let res = () => new Response(JSON.stringify({ success: true, ms: 1, nAssets: 0, template: 'default', docx: { base64: Buffer.from('NEW DOCX').toString('base64') }, html: { base64: Buffer.from('NEW HTML').toString('base64') } }), { status: 200 })
            try {
                for (let [o, exp] of cases) {
                    let r = await withFetchSpy(() => Promise.resolve(res()), () => cvMdTo({ host: '127.0.0.1', port: 8290, retries: 0, ...o }).then(() => 'done', (e) => e))
                    assert.strict.deepEqual([r.value, r.calls.length], [exp, exp === 'done' ? 1 : 0], JSON.stringify(Object.keys(o)))
                    if (exp === 'done') { //推得者為不同檔: 產出於md旁, 來源不變
                        fs.rmSync(at(`${path.basename(o.fpInMd).replace(/\.md$/, '')}.docx`))
                    }
                    assert.strict.deepEqual(read(), kp, JSON.stringify(Object.keys(o)))
                }
                //推得之位置即模板檔: r.md旁之r.docx
                fs.writeFileSync(at('r.docx'), 'USER R')
                let r = await withFetchSpy(() => Promise.resolve(res()), () => cvMdTo({ host: '127.0.0.1', port: 8290, retries: 0, fpInMd: at('r.md'), fpInTemp: at('r.docx') }).then(() => 'done', (e) => e))
                assert.strict.deepEqual([r.value, r.calls.length, fs.readFileSync(at('r.docx'), 'utf8')], [same('fpOutDocx', 'fpInTemp'), 0, 'USER R'])
            }
            finally {
                fs.rmdirSync(fdLink) //只移除連結
            }
            assert.strict.equal(fs.existsSync(at('r.md')), true)
        })

        //絕對路徑(任何平台之寫法)不讀取、不夾帶: 判定先於任何檔案系統呼叫
        it('md以絕對路徑引用之圖(含以反斜線開頭、磁碟相對、解碼後才成為絕對路徑者): 不讀取、不夾帶, 對該路徑之檔案系統呼叫為0次', async function() {
            let fd = path.resolve(fdTmpRoot, 'abs')
            fs.mkdirSync(fd, { recursive: true })
            fs.writeFileSync(path.resolve(fd, 'ok.png'), 'OK')
            let fpInMd = path.resolve(fd, 'r.md')
            let refs = ['/ZZABS/a.png', '\\ZZABS\\a.png', '\\\\127.0.0.1\\ZZABS\\a.png', '//127.0.0.1/ZZABS/a.png', 'C:\\ZZABS\\a.png', 'C:/ZZABS/a.png', 'C:ZZABS.png', '%5CZZABS%5Ca.png', '%5C%5C127.0.0.1%5CZZABS%5Ca.png', '%2FZZABS%2Fa.png', 'C%3A%5CZZABS%5Ca.png', 'C%3AZZABS.png']
            fs.writeFileSync(fpInMd, ['# t', '![ok](ok.png)', ...refs.map((v) => `<img src="${v}">`)].join('\n\n'), 'utf8')
            let seen = []
            let ori = {}
            for (let k of ['statSync', 'lstatSync', 'readFileSync', 'openSync', 'existsSync', 'accessSync', 'realpathSync', 'readlinkSync', 'readdirSync']) {
                ori[k] = fs[k]
                fs[k] = Object.assign((...a) => {
                    if (/ZZABS/.test(String(a[0]))) {
                        seen.push([k, String(a[0])])
                    }
                    return ori[k](...a)
                }, ori[k])
            }
            let r = null
            try {
                r = await withFetchSpy(() => Promise.resolve(fakeRes()), () => cvMdTo({ host: '127.0.0.1', port: 8290, fpInMd, fpOutHtml, retries: 0 }))
            }
            finally {
                Object.assign(fs, ori)
            }
            assert.strict.deepEqual(seen, [])
            assert.strict.deepEqual(JSON.parse(r.calls[0].opt.body).assets, [{ path: 'ok.png', base64: Buffer.from('OK').toString('base64') }])
        })

        //輸入檔為連結者讀其所指之檔
        it('來源md、模板檔、圖檔為指向檔案之連結時照常讀取', async function() {
            let fd = path.resolve(fdTmpRoot, 'link-in')
            fs.mkdirSync(fd, { recursive: true })
            let kp = { 'r.md': '![a](a.png)', 't.docx': 'TEMPLATE', 'a.png': 'IMG' }
            for (let k of Object.keys(kp)) {
                fs.writeFileSync(path.resolve(fd, k), kp[k])
            }
            //替身使三個檔於lstat皆為連結(建立檔案之符號連結須另有權限): 不跟進連結者以lstat判定而視為不存在, 跟進者以stat判定其所指
            let lstatOri = fs.lstatSync
            fs.lstatSync = (p, ...a) => {
                let s = lstatOri(p, ...a)
                if (Object.keys(kp).includes(path.basename(String(p)))) {
                    return Object.assign(Object.create(Object.getPrototypeOf(s)), s, { isFile: () => false, isSymbolicLink: () => true })
                }
                return s
            }
            let r = null
            try {
                r = await withFetchSpy(() => Promise.resolve(fakeRes()), () => cvMdTo({ host: '127.0.0.1', port: 8290, fpInMd: path.resolve(fd, 'r.md'), fpInTemp: path.resolve(fd, 't.docx'), fpOutHtml, retries: 0 }).then(() => 'done', (e) => e))
            }
            finally {
                fs.lstatSync = lstatOri
            }
            assert.strict.equal(r.value, 'done')
            let b = JSON.parse(r.calls[0].opt.body)
            assert.strict.deepEqual([b.md, Buffer.from(b.templateBase64, 'base64').toString('utf8'), b.assets.map((v) => [v.path, Buffer.from(v.base64, 'base64').toString('utf8')])], ['![a](a.png)', 'TEMPLATE', [['a.png', 'IMG']]])
        })

        //R-SEC-3: 服務端之缺圖訊息為固定文字, 檔名只在missing; 用戶端附於訊息之後, 使用者才知道缺哪些
        //規則帳本 R-SEC-3: 訊息不回顯本機路徑
        it('來源md、模板檔、圖檔存在而讀取失敗: 不送出請求, 訊息為固定說明與錯誤碼, 不含本機路徑', async function() {
            let fd = path.resolve(fdTmpRoot, 'unread')
            fs.mkdirSync(path.resolve(fd, 'imgs'), { recursive: true })
            let fps = { md: path.resolve(fd, 'a.md'), temp: path.resolve(fd, 't.docx'), img: path.resolve(fd, 'imgs', 'p.png') }
            fs.writeFileSync(fps.md, '![p](imgs/p.png)')
            fs.writeFileSync(fps.temp, 'T')
            fs.writeFileSync(fps.img, genTallPng(4, 4))
            let opt = { fpInMd: fps.md, fpInTemp: fps.temp, fpOutHtml: path.resolve(fd, 'o.html'), url: 'http://127.0.0.1:1', retries: 0 }
            let msgs = { md: 'can not read opt.fpInMd: EBUSY', temp: 'can not read opt.fpInTemp: EBUSY', img: 'can not read the asset file referenced in md (imgs/p.png): EBUSY' }
            let ori = fs.readFileSync
            for (let k of Object.keys(msgs)) {
                fs.readFileSync = (fp, ...a) => {
                    if (path.resolve(String(fp)) === fps[k]) {
                        throw Object.assign(new Error(`EBUSY: resource busy or locked, open '${fp}'`), { code: 'EBUSY' })
                    }
                    return ori.call(fs, fp, ...a)
                }
                try {
                    let { calls } = await withFetchSpy(async () => fakeRes(), () => assert.rejects(cvMdTo(opt), (e) => e === msgs[k], k))
                    assert.strict.equal(calls.length, 0, k)
                    if (k === 'img') {
                        await assert.rejects(readAssets('![p](imgs/p.png)', fd), (e) => e instanceof Error && e.message === msgs.img)
                    }
                }
                finally {
                    fs.readFileSync = ori
                }
            }
            let { value, calls } = await withFetchSpy(async () => fakeRes(), () => cvMdTo(opt)) //對照: 讀得到時照常送出
            assert.strict.deepEqual([typeof value, calls.length], ['object', 1])
        })

        it('服務回覆之missing附於訊息之後: 只取非空白字串, 至多10個, 每個單行並以200字元為限; 沒有可列者訊息不變', async function() {
            let base = 'Conversion failed: zz'
            let many = Array.from({ length: 11 }, (v, k) => `p${k}.png`)
            let cases = [
                [undefined, base],
                [null, base],
                [[], base],
                ['a.png', base],
                [{ length: 1, 0: 'a.png' }, base],
                [[1, null, {}, ['a.png'], '', '  '], base],
                [['pics/a.png'], `${base} (pics/a.png)`],
                [['pics/a.png', 1, ' ', 'b.png'], `${base} (pics/a.png, b.png)`],
                [many.slice(0, 10), `${base} (${many.slice(0, 10).join(', ')})`],
                [many, `${base} (${many.slice(0, 10).join(', ')}, ... (11 in total))`],
                [[...many, 1, ''], `${base} (${many.slice(0, 10).join(', ')}, ... (11 in total))`],
                [['x'.repeat(200)], `${base} (${'x'.repeat(200)})`],
                [['x'.repeat(201)], `${base} (${'x'.repeat(200)}...)`],
                [['a\r\nb\u2028c.png'], `${base} (a b c.png)`],
            ]
            for (let [missing, exp] of cases) {
                let res = () => new Response(JSON.stringify({ missing, success: false, error: 'zz' }), { status: 500, headers: { 'content-type': 'application/json' } })
                await withFetchSpy(() => Promise.resolve(res()), () => assert.rejects(cvMdTo({ host: '127.0.0.1', port: 8290, fpInMd: './test/report.md', fpOutHtml, retries: 0 }), (e) => {
                    assert.strict.equal(e, exp)
                    return true
                }))
            }
        })

        //R-SEC-3: 服務可能是別人的, 而訊息常直接印到終端機; error與missing之處理相同
        it('服務回覆之error與missing: 遮罩服務網址與權杖, 控制字元與雙向控制字元換為空白並壓成單行, error以2000字元為限; 一般文字不變', async function() {
            let tk = 'tkZZSECRET42' //不以 token=… 之形式出現, 才測得到權杖有列入遮罩
            let codes = []
            let addRange = (a, b) => {
                for (let c = a; c <= b; c++) {
                    codes.push(c)
                }
            }
            addRange(0x00, 0x1f) //控制字元(\p{Cc})
            addRange(0x7f, 0x9f)
            addRange(0x061c, 0x061c) //雙向控制字元
            addRange(0x200e, 0x200f)
            addRange(0x202a, 0x202e)
            addRange(0x2066, 0x2069)
            assert.strict.equal(codes.length, 77)
            let general = '轉檔失敗: 圖「a_b-c (1).png」 👨\u200d👩\u200d👧 שלום [x] 50% <b> token header is required'
            let cases = [
                //error, missing, 預期之訊息(不含固定前綴)
                ['\u001b[2J\u001b[31mfail\u001b[0m', ['\u001b[31ma.png\u001b[0m'], '[2J [31mfail [0m ([31ma.png [0m)'],
                ['a\u0000b', ['a\u0000b.png'], 'a b (a b.png)'],
                ['a\u0085b', ['a\u0085b.png'], 'a b (a b.png)'],
                ['a\u202egnp.exe', ['a\u202egnp.exe'], 'a gnp.exe (a gnp.exe)'],
                ['a\r\nb\n\n c\u2028d', ['a\nb.png'], 'a b c d (a b.png)'],
                [codes.map((c, k) => `${k}${String.fromCharCode(c)}y`).join('|'), undefined, codes.map((c, k) => `${k} y`).join('|')],
                [`refused ${tk} at http://127.0.0.1:8290/api`, [`${tk}.png`, 'http://127.0.0.1:8290/b.png'], 'refused *** at http://***/api (***.png, http://***/b.png)'],
                //跨越截斷處之權杖不留前段
                [`${'x'.repeat(1995)}${tk}`, [`${'x'.repeat(195)}${tk}`], `${'x'.repeat(1995)}*** (${'x'.repeat(195)}***)`],
                ['x'.repeat(2000), undefined, 'x'.repeat(2000)],
                ['x'.repeat(2001), undefined, `${'x'.repeat(2000)}...`],
                [general, [general], `${general} (${general})`],
                ['轉檔失敗', ['圖.png'], '轉檔失敗 (圖.png)'], //只有中文者亦為可顯示之文字
                ['Failed to convert: an error occurred on the conversion service, please see the service log for details', undefined, 'Failed to convert: an error occurred on the conversion service, please see the service log for details'],
                //沒有可顯示之文字者: error視為未給, missing不列也不計入
                ['\u0000\u001b \u202e', ['\u0000', ' \u202e\u0007'], 'HTTP 500'],
                [undefined, ['\u0000', 'a.png'], 'HTTP 500 (a.png)'],
                [1, ['\u001b', ...Array.from({ length: 11 }, (v, k) => `${k}`)], 'HTTP 500 (0, 1, 2, 3, 4, 5, 6, 7, 8, 9, ... (11 in total))'],
            ]
            for (let [error, missing, exp] of cases) {
                let res = () => new Response(JSON.stringify({ missing, success: false, error }), { status: 500, headers: { 'content-type': 'application/json' } })
                await withFetchSpy(() => Promise.resolve(res()), () => assert.rejects(cvMdTo({ host: '127.0.0.1', port: 8290, token: tk, fpInMd: './test/report.md', fpOutHtml, retries: 0 }), (e) => {
                    assert.strict.equal(e, `Conversion failed: ${exp}`)
                    return true
                }))
            }
        })

    })

    describe('scanAssetPaths(純函數)', function() {

        it('涵蓋<img src>與![]() , 去重, 保留原字串', async function() {
            let md = [
                '![a](pics/a.png)',
                '<img src="pics/b.png" />',
                `<IMG class='x' SRC='pics/c.png'>`,
                '![a2](pics/a.png)',
                '![e](<pics/e.png>)',
                '![enc](pics/%E5%9C%96.png)',
            ].join('\n')
            assert.strict.deepEqual(await scanAssetPaths(md), ['pics/a.png', 'pics/b.png', 'pics/c.png', 'pics/e.png', 'pics/%E5%9C%96.png'])
        })

        it('排除網路位址/data/mailto/錨點/絕對路徑', async function() {
            let md = [
                '![1](https://x.com/1.png)',
                '![2](//x.com/2.png)',
                '![3](data:image/png;base64,AAAA)',
                '[m](mailto:a@b.c)',
                '![4](#top)',
                '![5](C:/x/5.png)',
                '![6](/abs/6.png)',
                '![ok](rel/ok.png)',
            ].join('\n')
            assert.strict.deepEqual(await scanAssetPaths(md), ['rel/ok.png'])
        })

        //轉檔端以整個引用為檔名, 去除後夾帶者與其不符而仍回報缺圖
        it('錨點與查詢字串為檔名之一部分, 原樣保留', async function() {
            assert.strict.deepEqual(await scanAssetPaths('![a](pics/a.png?v=1#x)'), ['pics/a.png?v=1#x'])
        })

        //服務端照原樣寫檔, 兩端須為同一字串才對得上
        it('引用之起首與結尾空白照原樣保留', async function() {
            assert.strict.deepEqual(await scanAssetPaths('![a](< p/a.png>)\n<img src=" p/b.png">\n<img src="p/c.png ">'), [' p/a.png', ' p/b.png', 'p/c.png '])
        })

        it('非字串回空陣列', async function() {
            assert.strict.deepEqual(await scanAssetPaths(null), [])
            assert.strict.deepEqual(await scanAssetPaths(123), [])
        })

    })

    describe('readAssets(讀本機檔)', function() {

        let fdTmp = path.resolve(fdTmpRoot, 'readAssets')

        before(function() {
            fs.mkdirSync(path.resolve(fdTmp, 'pics'), { recursive: true })
            fs.writeFileSync(path.resolve(fdTmp, 'pics/圖.png'), 'IMG')
            fs.writeFileSync(path.resolve(fdTmp, 'pics/a b.png'), 'IMG2')
        })

        it('URL編碼引用可對應解碼後實體檔, path保留原字串', async function() {
            let { assets, missing } = await readAssets('![p](pics/%E5%9C%96.png)\n<img src="pics/a%20b.png">', fdTmp)
            assert.strict.deepEqual(missing, [])
            assert.strict.deepEqual(assets.map((v) => [v.path, Buffer.from(v.base64, 'base64').toString('utf8')]), [['pics/%E5%9C%96.png', 'IMG'], ['pics/a%20b.png', 'IMG2']])
        })

        it('百分比編碼不合法之引用無法解碼, 以原字串為檔名', async function() {
            fs.writeFileSync(path.resolve(fdTmp, 'pics/100%.png'), 'IMG3')
            let { assets, missing } = await readAssets('![p](pics/100%.png)\n![n](pics/%zz.png)', fdTmp)
            assert.strict.deepEqual(missing, ['pics/%zz.png'])
            assert.strict.deepEqual(assets.map((v) => [v.path, Buffer.from(v.base64, 'base64').toString('utf8')]), [['pics/100%.png', 'IMG3']])
        })

        it('找不到者列入missing', async function() {
            let { assets, missing } = await readAssets('![p](pics/圖.png)\n![n](pics/no.png)', fdTmp)
            assert.strict.equal(assets.length, 1)
            assert.strict.deepEqual(missing, ['pics/no.png'])
        })

        it('dirMd未給以cwd為基準', async function() {
            let { assets, missing } = await readAssets('![c](test/cocktail.svg)')
            assert.strict.equal(assets.length, 1)
            assert.strict.deepEqual(missing, [])
        })

        //規則帳本 R-IMG-3: 轉檔時引用內之{title}為來源檔名, 讀檔與送出之路徑須各自換成該端之名稱
        it('title: 引用內之{title}換成來源檔名後讀檔, 回傳之path為服務端之檔名; 未給或空字串者不取代', async function() {
            fs.mkdirSync(path.resolve(fdTmp, 'r.md'), { recursive: true })
            fs.writeFileSync(path.resolve(fdTmp, 'r.md/r.md.png'), 'IMG4')
            let md = '![p](<{title}/{title}.png>)\n![n]({title}x.png)'
            let read = async (...a) => {
                let { assets, missing } = await readAssets(md, fdTmp, ...a)
                return [assets.map((v) => [v.path, Buffer.from(v.base64, 'base64').toString('utf8')]), missing]
            }
            assert.strict.deepEqual(await read({ title: 'r.md' }), [[['r/r.png', 'IMG4']], ['r.mdx.png']]) //服務端之名稱去除副檔名
            for (let a of [[], [{}], [{ title: '' }], [{ title: undefined }], [{ title: null }], [undefined]]) {
                assert.strict.deepEqual(await read(...a), [[], ['{title}/{title}.png', '{title}x.png']], JSON.stringify(a))
            }
            for (let title of [1, true, ['a'], {}]) {
                await assert.rejects(readAssets(md, fdTmp, { title }), (e) => {
                    assert.strict.equal(e, 'invalid opt.title: must be a string')
                    return true
                })
            }
        })

        it('相對之dirMd以呼叫當時之工作資料夾為準', async function() {
            let cwd = process.cwd()
            let p = readAssets('![p](pics/圖.png)', path.relative(cwd, fdTmp))
            process.chdir(fdTmp)
            try {
                let { assets, missing } = await p
                assert.strict.deepEqual([assets.length, missing], [1, []])
            }
            finally {
                process.chdir(cwd)
            }
        })

    })

    describe('cvMdTo/health(對接rmApiServer, html路徑不需Word)', function() {

        let fdTmp = path.resolve(fdTmpRoot, 'service')
        let dirWork = path.resolve(fdTmp, 'work')
        let token = 'tk-client'
        let srv = null
        let host = '127.0.0.1'
        let port = 8211 //固定埠(8000以上), 與api-rmApiServer(8201, 8202)錯開以免並行撞埠
        let url = `http://${host}:${port}`
        let hostInvalid = 'nonexistent.invalid' //.invalid為保留網域(RFC 2606)必定解析失敗, 使預設埠之驗證不受本機22000埠是否有服務影響
        let fpOutHtml = path.resolve(fdTmp, 'out/report.html')

        before(async function() {
            fs.mkdirSync(fdTmp, { recursive: true })
            srv = await rmApiServer({ port, host, token, dirWork })
        })

        after(async function() {
            if (srv) {
                await srv.stop()
            }
        })

        it('default export匯整四函數', function() {
            assert.strict.deepEqual(Object.keys(rmApiClient), ['cvMdTo', 'health', 'scanAssetPaths', 'readAssets'])
            assert.strict.equal(rmApiClient.cvMdTo, cvMdTo)
        })

        it('health', async function() {
            let r = await health({ host, port, token })
            assert.strict.equal(r.success, true)
            assert.strict.equal(r.tokenRequired, true)
            assert.strict.deepEqual(r.templates, ['temp.docx']) //套件僅附中性模板 temp.docx
        })

        it('host/port未給時取環境變數WMD2DOCX_HOST/WMD2DOCX_PORT', async function() {
            process.env.WMD2DOCX_HOST = host
            process.env.WMD2DOCX_PORT = String(port)
            try {
                let r = await health({ token })
                assert.strict.equal(r.success, true)
            }
            finally {
                delete process.env.WMD2DOCX_HOST
                delete process.env.WMD2DOCX_PORT
            }
        })

        it('host與環境變數皆未給時預設127.0.0.1', async function() {
            let r = await withoutEnv(() => health({ port, token })) //僅給port, 須連到127.0.0.1上之測試服務
            assert.strict.equal(r.success, true)
        })

        it('port與環境變數皆未給時預設22000(與rmApiServer預設埠一致), 實際連線失敗之訊息網址已遮罩', async function() {
            await withoutEnv(() => assert.rejects(health({ host: hostInvalid, token, timeoutMs: 3000 }), (e) => String(e).startsWith('Unable to connect to the conversion service http://***: ')))
        })

        it('url給予時覆寫host/port', async function() {
            let r = await health({ url, host: '10.255.255.1', port: 1, token })
            assert.strict.equal(r.success, true)
        })

        it('health 連不上則reject', async function() {
            await assert.rejects(health({ host: '127.0.0.1', port: 1, token, timeoutMs: 3000 }), (e) => /^Unable to connect to the conversion service http:\/\/\*\*\*: /.test(e))
        })

        it('cvMdTo fpOutHtml: 寫出檔案並回傳大小(自動夾帶md引用之圖)', async function() {
            let r = await cvMdTo({ host, port, token, fpInMd: './test/report.md', fpOutHtml })
            assert.strict.equal(r.nAssets, 1) //report.md 引用 ./cocktail.svg
            assert.strict.equal(r.template, 'default')
            assert.strict.equal(typeof r.ms, 'number')
            assert.strict.equal(r.docx, undefined)
            assert.strict.equal(r.html.fp, fpOutHtml)
            assert.strict.equal(r.html.size, fs.statSync(fpOutHtml).size)
            let h = fs.readFileSync(fpOutHtml, 'utf8')
            assert.strict.equal(h.includes('計畫報告'), true)
            assert.strict.equal(h.includes('<title>report</title>'), true) //name預設取md檔名
            assert.strict.equal(h.includes('src="data:image/png;base64,'), true)
        })

        it('cvMdTo name/url尾斜線/環境變數token', async function() {
            let fpOut2 = path.resolve(fdTmp, 'out/n.html')
            process.env.WMD2DOCX_TOKEN = token
            try {
                let r = await cvMdTo({ url: `${url}///`, fpInMd: './test/report.md', fpOutHtml: fpOut2, name: '自訂名' })
                assert.strict.equal(r.html.fp, fpOut2)
                assert.strict.equal(fs.readFileSync(fpOut2, 'utf8').includes('<title>自訂名</title>'), true)
            }
            finally {
                delete process.env.WMD2DOCX_TOKEN
            }
        })

        //資產之名稱與轉檔時實際引用者為同一字串, 起首空白者亦然
        it('cvMdTo 圖檔所在資料夾之名稱以空白起首者照常轉檔', async function() {
            let fd = path.resolve(fdTmp, 'space')
            fs.mkdirSync(path.resolve(fd, ' p'), { recursive: true })
            fs.writeFileSync(path.resolve(fd, ' p/a.png'), genTallPng(8, 8))
            fs.writeFileSync(path.resolve(fd, 's.md'), '![a](< p/a.png>)\n\n<img src=" p/a.png">')
            let r = await cvMdTo({ host, port, token, fpInMd: path.resolve(fd, 's.md'), fpOutHtml: path.resolve(fd, 's.html') })
            assert.strict.equal(r.nAssets, 1)
            assert.strict.equal(fs.readFileSync(path.resolve(fd, 's.html'), 'utf8').split('src="data:image/png;base64,').length, 3)
        })

        //MD-D6(V20): 本機檔不存在之訊息不回顯路徑
        it('cvMdTo 輸入檢查', async function() {
            await assert.rejects(cvMdTo({ host, port, token, fpOutHtml }), (e) => e === 'fpInMd must be a non-empty string')
            await assert.rejects(cvMdTo({ host, port, token, fpInMd: './test/nope.md', fpOutHtml }), (e) => e === 'fpInMd does not exist')
            await assert.rejects(cvMdTo({ host, port, token, fpInMd: './test/report.md', fpOutHtml, fpInTemp: './nope.docx' }), (e) => e === 'fpInTemp does not exist')
        })

        it('cvMdTo 資產缺漏於送出前即reject(轉檔端一律拒絕缺圖, 無放行選項)', async function() {
            let fpMd = path.resolve(fdTmp, 'missing.md')
            fs.writeFileSync(fpMd, '# m\n\n![x](nope.png)\n![y](nope2.png)\n', 'utf8')
            await assert.rejects(cvMdTo({ host, port, token, fpInMd: fpMd, fpOutHtml }), (e) => e === '2 asset file(s) referenced in md do not exist: nope.png, nope2.png')
        })

        it('cvMdTo 參照式圖片、沒有引號之src所引用之缺圖亦於送出前即reject, 訊息列出檔名', async function() {
            let fpMd = path.resolve(fdTmp, 'missing-service.md')
            for (let [md, names] of [
                ['![a][p1]\n\n[p1]: pics/a.png\n', 'pics/a.png'],
                ['<img src=pics/b.png>\n', 'pics/b.png'],
                ['![a][p1] ![b][p2]\n\n[p1]: pics/a.png\n[p2]: b.png\n', 'pics/a.png, b.png'],
            ]) {
                fs.writeFileSync(fpMd, md, 'utf8')
                await assert.rejects(cvMdTo({ host, port, token, fpInMd: fpMd, fpOutHtml }), (e) => {
                    assert.strict.equal(e, `${names.split(', ').length} asset file(s) referenced in md do not exist: ${names}`)
                    return true
                })
            }
        })

        //R-IMG-4: 用戶端夾帶者即服務端轉檔時引用者
        it('cvMdTo 各種寫法之圖皆夾帶, 程式碼與註解內者不要求: 服務端轉檔成功且夾帶數相符', async function() {
            let fdP = path.resolve(fdTmp, 'pics')
            fs.mkdirSync(fdP, { recursive: true })
            let names = ['a b.png', 'c(1).png', 'd.png', 'e.png', '圖.png', 'forms.png']
            for (let name of names) {
                fs.writeFileSync(path.resolve(fdP, name), genTallPng(4, 4))
            }
            let fpMd = path.resolve(fdTmp, 'forms.md')
            fs.writeFileSync(fpMd, [
                '![a](<pics/a b.png>)',
                '![c](pics/c(1).png)',
                '![d][d1]',
                '<img src=pics/e.png>',
                '![f](pics/%E5%9C%96.png)',
                '![g](pics/{title}.png)',
                '`![x](pics/no1.png)` <!-- <img src="pics/no2.png"> -->',
                '```\n![x](pics/no3.png)\n```',
                '[d1]: pics/d.png "圖"',
            ].join('\n\n'), 'utf8')
            let fpOut = path.resolve(fdTmp, 'out/forms.html')
            let r = await cvMdTo({ host, port, token, fpInMd: fpMd, fpOutHtml: fpOut, name: 'x/報告' }) //name與md檔名不同, 且含須換掉之字元
            assert.strict.equal(r.nAssets, 6)
            assert.strict.equal((fs.readFileSync(fpOut, 'utf8').match(/src="data:image\/png;base64,/g) || []).length, 6)
        })

        it('cvMdTo fpInTemp 以base64夾帶模板(template=request)', async function() {
            let r = await cvMdTo({ host, port, token, fpInMd: './test/report.md', fpOutHtml, fpInTemp: './src/templates/temp.docx' })
            assert.strict.equal(r.template, 'request')
        })

        it('cvMdTo templateName 指定服務端模板(template=server), 不存在則HTTP錯誤不重試', async function() {
            let r = await cvMdTo({ host, port, token, fpInMd: './test/report.md', fpOutHtml, templateName: 'temp.docx' })
            assert.strict.equal(r.template, 'server')
            await assert.rejects(cvMdTo({ host, port, token, fpInMd: './test/report.md', fpOutHtml, templateName: 'nope.docx' }), (e) => e === 'Conversion failed: invalid templateName: must be one of the available templates (temp.docx)')
        })

        it('health token錯誤: 回報服務端之訊息', async function() {
            await assert.rejects(health({ host, port, token: 'bad' }), (e) => e === 'Health check failed: unauthorized')
        })

        it('cvMdTo token錯誤', async function() {
            await assert.rejects(cvMdTo({ host, port, token: 'bad', fpInMd: './test/report.md', fpOutHtml }), (e) => e === 'Conversion failed: unauthorized')
        })

        it('cvMdTo 請求超過服務之大小上限: 取得服務之訊息', async function() {
            let srvSmall = await rmApiServer({ port: 0, host, token, maxMb: 0.001, dirWork: path.resolve(fdTmpRoot, 'work-small') })
            try {
                await assert.rejects(cvMdTo({ host, port: srvSmall.server.info.port, token, fpInMd: './test/report.md', fpOutHtml }), (e) => e === 'Conversion failed: payload too large')
            }
            finally {
                await srvSmall.stop()
            }
        })

        //服務已受理至上限: 用戶端取得服務之訊息, 不自行重試(由使用端決定)
        it('cvMdTo 服務滿額: 取得服務之訊息, 只送出1次請求', function() {
            if (process.platform !== 'win32') {
                this.skip()
            }
            let r = runServerWithFake(async ({ path, load, start, hold, waitQueue, dirWork, params }) => {
                await hold()
                let s = await start({ maxQueue: 0 })
                s.post({ md: '# t', out: 'docx' }).catch(() => {}) //占用唯一之名額, 於佇列內等候
                await waitQueue(2)
                let nReq = 0
                s.srv.server.listener.on('request', () => {
                    nReq += 1
                })
                let { default: client } = await load('rmApiClient.mjs')
                let err = await client.cvMdTo({ host: '127.0.0.1', port: s.srv.server.info.port, fpInMd: params, fpOutHtml: path.join(dirWork, 'a.html') }).then(() => 'done', (e) => e)
                return { err, nReq }
            }, { dirWork: path.resolve(fdTmpRoot, 'work-full'), params: path.resolve('./test/report.md') })
            assert.strict.deepEqual(r, { err: 'Conversion failed: too many conversions are waiting', nReq: 1 })
        })

        it('cvMdTo 連不上: retries=0不重試', async function() {
            let t0 = Date.now()
            await assert.rejects(cvMdTo({ host: '127.0.0.1', port: 1, token, fpInMd: './test/report.md', fpOutHtml, retries: 0 }), (e) => /^Unable to connect to the conversion service http:\/\/\*\*\* \(retried 0 times\): /.test(e))
            assert.strict.equal(Date.now() - t0 < 3000, true) //無重試等待
        })

        it('cvMdTo 逾時: 不重試, 訊息含timeoutMs', async function() {
            //以極短timeout使fetch逾時(轉檔需時>1ms)
            await assert.rejects(cvMdTo({ host, port, token, fpInMd: './test/report.md', fpOutHtml, timeoutMs: 1 }), (e) => e === 'Conversion timed out (no response within 1 ms): http://***')
        })

    })

    //toc與keepCaption: 以假服務回應(不需 Word)驗證請求內容與回應之處理
    describe('cvMdTo toc與keepCaption(對接假服務, 不需Word)', function() {

        let fdTmp = path.resolve(fdTmpRoot, 'toc')
        let portFake = 8212 //固定埠, 與rmApiServer(8211)錯開
        let urlFake = `http://127.0.0.1:${portFake}`
        let srvFake = null
        let resp = null
        let bodies = []
        let b64Docx = Buffer.from('PK fake docx').toString('base64')

        before(async function() {
            fs.mkdirSync(fdTmp, { recursive: true })
            srvFake = http.createServer((req, res) => {
                let cs = []
                req.on('data', (c) => cs.push(c))
                req.on('end', () => {
                    bodies.push(JSON.parse(Buffer.concat(cs).toString('utf8')))
                    res.writeHead(200, { 'content-type': 'application/json' })
                    res.end(JSON.stringify(resp))
                })
            })
            await new Promise((resolve) => srvFake.listen(portFake, '127.0.0.1', resolve))
        })

        after(async function() {
            if (srvFake) {
                await new Promise((resolve) => srvFake.close(resolve))
            }
        })

        it('要求toc而服務端回應未帶toc(服務端版本不支援)時reject且不寫出docx', async function() {
            resp = { success: true, ms: 1, nAssets: 1, template: 'default', out: 'docx', docx: { base64: b64Docx } }
            let fpOut = path.resolve(fdTmp, 'old.docx')
            await assert.rejects(cvMdTo({ url: urlFake, fpInMd: './test/report.md', fpOutDocx: fpOut, toc: true, retries: 0 }), (e) => e === 'The conversion service did not report the TOC result, it may not support toc, please update w-md2docx on the service: http://***')
            assert.strict.equal(fs.existsSync(fpOut), false)
            assert.strict.equal(bodies[bodies.length - 1].toc, true)
        })

        it('服務端回應帶toc時結果含toc並寫出docx; 設定物件原樣送出', async function() {
            let toc = { skip: '', cover: true, lists: ['toc'], toc: 3 }
            resp = { success: true, ms: 1, nAssets: 1, template: 'default', out: 'docx', docx: { base64: b64Docx }, toc }
            let fpOut = path.resolve(fdTmp, 'new.docx')
            let r = await cvMdTo({ url: urlFake, fpInMd: './test/report.md', fpOutDocx: fpOut, toc: { maxLevels: 2 }, retries: 0 })
            assert.strict.deepEqual(r.toc, toc)
            assert.strict.equal(r.docx.fp, fpOut)
            assert.strict.equal(fs.readFileSync(fpOut, 'utf8'), 'PK fake docx')
            assert.strict.deepEqual(bodies[bodies.length - 1].toc, { maxLevels: 2 })
        })

        it('未要求toc時請求不帶toc; 僅產出html時不要求回應帶toc', async function() {
            resp = { success: true, ms: 1, nAssets: 1, template: 'default', out: 'docx', docx: { base64: b64Docx } }
            let r = await cvMdTo({ url: urlFake, fpInMd: './test/report.md', fpOutDocx: path.resolve(fdTmp, 'plain.docx'), retries: 0 })
            assert.strict.equal(r.toc, undefined)
            assert.strict.equal('toc' in bodies[bodies.length - 1], false)
            resp = { success: true, ms: 1, nAssets: 1, template: 'default', out: 'html', html: { base64: Buffer.from('<p>h</p>').toString('base64') } }
            let r2 = await cvMdTo({ url: urlFake, fpInMd: './test/report.md', fpOutHtml: path.resolve(fdTmp, 'only.html'), toc: true, retries: 0 })
            assert.strict.equal(r2.html.size > 0, true)
            assert.strict.equal(bodies[bodies.length - 1].toc, true)
        })

        it('要求keepCaption而服務端回應未帶其結果(服務端版本不支援)時reject且不寫出docx; 同時要求toc而回應只帶toc時亦同', async function() {
            resp = { success: true, ms: 1, nAssets: 1, template: 'default', out: 'docx', docx: { base64: b64Docx } }
            let fpOut = path.resolve(fdTmp, 'oldkeep.docx')
            let msg = 'The conversion service did not report the keepCaption result, it may not support keepCaption, please update w-md2docx on the service: http://***'
            await assert.rejects(cvMdTo({ url: urlFake, fpInMd: './test/report.md', fpOutDocx: fpOut, keepCaption: true, retries: 0 }), (e) => e === msg)
            assert.strict.equal(fs.existsSync(fpOut), false)
            assert.strict.equal(bodies[bodies.length - 1].keepCaption, true)
            resp = { ...resp, toc: { skip: '', toc: 3 } }
            await assert.rejects(cvMdTo({ url: urlFake, fpInMd: './test/report.md', fpOutDocx: fpOut, keepCaption: true, toc: true, retries: 0 }), (e) => e === msg)
            assert.strict.equal(fs.existsSync(fpOut), false)
        })

        it('服務端回應帶keepCaption時結果含之並寫出docx; 設定物件原樣送出', async function() {
            let keepCaption = { figs: 1, tabs: 0, keepNext: 1, keepLines: 1, changed: true, warns: [], ms: 3 }
            resp = { success: true, ms: 1, nAssets: 1, template: 'default', out: 'docx', docx: { base64: b64Docx }, keepCaption }
            let fpOut = path.resolve(fdTmp, 'newkeep.docx')
            let r = await cvMdTo({ url: urlFake, fpInMd: './test/report.md', fpOutDocx: fpOut, keepCaption: { labels: { fig: 'Figure', tab: 'Table' } }, retries: 0 })
            assert.strict.deepEqual(r.keepCaption, keepCaption)
            assert.strict.equal(fs.existsSync(fpOut), true)
            assert.strict.deepEqual(bodies[bodies.length - 1].keepCaption, { labels: { fig: 'Figure', tab: 'Table' } })
            assert.strict.equal('toc' in bodies[bodies.length - 1], false)
        })

    })

})
