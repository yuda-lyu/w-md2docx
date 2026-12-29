import fs from 'fs'
import path from 'path'
import diagnosticsChannel from 'diagnostics_channel'
import assert from 'assert/strict'
import rmApiServer from '../src/rmApiServer.mjs'
import runServerWithFake from './tools/serverFake.mjs'
import { parts, buildDocx } from './tools/docxFixture.mjs'
import { bodyWord } from './tools/tocFixture.mjs'


//rmApiServer 之受理件數、等候與使用Word之時限(規則帳本 rulebook_limit.md)、自我測試與健康檢查之共用、輸出檔名
//  一律用埠0; 會走到轉docx者皆於子程序內以假轉檔器執行(見 tools/serverFake.mjs), 不啟動 Word; 以輪詢 pending 同步, 不以固定秒數
describe('rmApiServer之上限與檔名', function() {

    let fdTmp = path.resolve('./test/_tmp/api-rmApiServerLimit')
    let fpDocx = path.resolve(fdTmp, 'fixture.docx')
    let token = 'tk-test'
    let label = '[w-md2docx rmApiServer] request failed'
    let msgBusy = 'too many conversions are waiting'
    let msgQueueTimeout = 'the conversion did not start in time'
    let msgFailed = 'Failed to convert: an error occurred on the conversion service, please see the service log for details'
    let fail = (error) => ({ success: false, error })

    before(function() {
        fs.mkdirSync(fdTmp, { recursive: true })
        fs.writeFileSync(fpDocx, buildDocx(parts.cover() + parts.body('內容。')))
    })

    after(function() {
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    //run: 於子程序內以假轉檔器執行, 各案用自己之工作夾
    let run = (name, body, opt = {}) => runServerWithFake(body, { dirWork: path.resolve(fdTmp, name), fpDocx, ...opt })

    let skipNonWindows = function() {
        if (process.platform !== 'win32') {
            this.skip()
        }
    }

    describe('受理件數', function() {

        before(skipNonWindows)

        it('滿額時立即503, 不建立作業夾也不寫模板檔, 紀錄一則busy; health之pending、maxQueue、queue為實際值; 等候者其後照常完成', function() {
            let r = run('q1', async ({ start, hold, waitQueue, logs, lsWork, params }) => {
                let release = await hold()
                let s = await start({ maxQueue: 1 })
                let docx = { md: '# t', out: 'docx' }
                let pms = [s.post(docx), s.post(docx)]
                await waitQueue(3)
                let busy = await s.post({ ...docx, templateBase64: params })
                let logsBusy = [...logs]
                let health = (await s.get('/api/health')).body
                let work = { job: lsWork('job_').length, tmpl: lsWork('tmpl_').length }
                let nCall = (globalThis.fakeHtml2docxOpts || []).length
                await release()
                let rs = await Promise.all(pms)
                return { busy, logsBusy, health: { pending: health.pending, maxQueue: health.maxQueue, queue: health.queue }, work, nCall, status: rs.map((v) => v.status), pending: (await s.srv.getState()).pending, left: lsWork('') }
            }, { params: fs.readFileSync(fpDocx).toString('base64') })
            assert.deepEqual(r.busy, { status: 503, body: fail(msgBusy) })
            assert.deepEqual(r.logsBusy, [['error', label, { kind: 'busy', reason: 'genFail', reasonCode: 'genFail', status: 503, route: 'POST /api/convert', errType: 'Error' }]])
            assert.deepEqual(r.work, { job: 2, tmpl: 0 })
            assert.deepEqual(r.health, { pending: 2, maxQueue: 1, queue: 3 }) //queue為整個行程之佇列, 含占住者
            assert.equal(r.nCall, 0)
            assert.deepEqual(r.status, [200, 200])
            assert.equal(r.pending, 0)
            assert.deepEqual(r.left, [])
        })

        it('滿額時轉html者亦503; 等候者到期後再送即受理', function() {
            let r = run('q3', async ({ start, hold, waitQueue }) => {
                await hold()
                let s = await start({ maxQueue: 0, queueTimeoutMs: 4000 })
                let pm = s.post({ md: '# t', out: 'docx' })
                await waitQueue(2)
                let first = await s.post({ md: '# t', out: 'html' })
                let waited = await pm
                let second = await s.post({ md: '# t', out: 'html' })
                return { first, waited, second: second.status }
            })
            assert.deepEqual(r, { first: { status: 503, body: fail(msgBusy) }, waited: { status: 503, body: fail(msgQueueTimeout) }, second: 200 })
        })

        it('maxQueue為0者一次只收一件', function() {
            let r = run('q4', async ({ start, hold, waitQueue }) => {
                let release = await hold()
                let s = await start({ maxQueue: 0 })
                let pm = s.post({ md: '# t', out: 'docx' })
                await waitQueue(2)
                let busy = await s.post({ md: '# t', out: 'docx' })
                await release()
                return { busy, first: (await pm).status }
            })
            assert.deepEqual(r, { busy: { status: 503, body: fail(msgBusy) }, first: 200 })
        })

        it('連續失敗之件皆釋出名額', function() {
            let r = run('q5', async ({ start }) => {
                let s = await start({ maxQueue: 1 })
                let rs = []
                for (let i = 0; i < 3; i++) {
                    rs.push((await s.post({ md: '# t', out: 'docx' })).status)
                }
                rs.push((await s.post({ md: '# t', out: 'html' })).status)
                return rs
            }, { reject: 'code[1]: failed' })
            assert.deepEqual(r, [500, 500, 500, 200])
        })

        it('兩個服務各自計數', function() {
            let r = run('q9', async ({ start, hold, waitQueue }) => {
                let release = await hold()
                let s1 = await start({ maxQueue: 0 })
                let s2 = await start({ maxQueue: 0 })
                let pm = s1.post({ md: '# t', out: 'docx' })
                await waitQueue(2)
                let other = await s2.post({ md: '# t', out: 'html' })
                await release()
                return { other: other.status, first: (await pm).status }
            })
            assert.deepEqual(r, { other: 200, first: 200 })
        })

    })

    describe('等候Word之時限', function() {

        before(skipNonWindows)

        it('逾時503; 該件不再執行, 作業夾已刪除, pending與queue歸零, 紀錄一則queueTimeout', function() {
            let r = run('q2', async ({ start, hold, logs, lsWork, utils }) => {
                let release = await hold()
                let s = await start({ queueTimeoutMs: 300 })
                let res = await s.post({ md: '# t', out: 'docx' })
                let logsTimeout = [...logs]
                let left = lsWork('')
                await release()
                await utils.runExclusive(() => {}) //排在該件之後者已執行完, 該件若仍會執行必已執行
                let st = await s.srv.getState()
                return { res, logsTimeout, left, nCall: (globalThis.fakeHtml2docxOpts || []).length, pending: st.pending, queue: st.queue }
            })
            assert.deepEqual(r, {
                res: { status: 503, body: fail(msgQueueTimeout) },
                logsTimeout: [['error', label, { kind: 'queueTimeout', reason: 'genFail', reasonCode: 'genFail', status: 503, route: 'POST /api/convert', errType: 'Error' }]],
                left: [],
                nCall: 0,
                pending: 0,
                queue: 0,
            })
        })

        it('等候中之請求端離開: 該件到期後釋出名額, 服務可再受理', function() {
            let r = run('q6', async ({ start, hold, waitQueue }) => {
                await hold()
                let s = await start({ maxQueue: 0, queueTimeoutMs: 1500 })
                let ac = new AbortController()
                let pm = s.post({ md: '# t', out: 'docx' }, { signal: ac.signal }).catch((err) => err.name)
                await waitQueue(2)
                ac.abort()
                let left = await pm
                await s.waitPending(0)
                return { left, next: (await s.post({ md: '# t', out: 'html' })).status }
            })
            assert.deepEqual(r, { left: 'AbortError', next: 200 })
        })

        it('更新目錄時等候逾時者亦為503; 訊息只有開頭相同者為一般之轉檔失敗', function() {
            let r = run('q10', async ({ start, logs, params }) => {
                let s = await start({})
                let rs = []
                for (let msg of params) {
                    process.env.FAKE_TOC_REJECT = msg
                    logs.length = 0
                    let res = await s.post({ md: '# t', out: 'docx', toc: true })
                    rs.push({ ...res, kinds: logs.map((v) => v[2].kind) })
                }
                return rs
            }, { fakeToc: true, params: [msgQueueTimeout, `${msgQueueTimeout}: x`, 'x'] })
            assert.deepEqual(r, [
                { status: 503, body: fail(msgQueueTimeout), kinds: ['queueTimeout'] },
                { status: 500, body: fail(msgFailed), kinds: ['tocFailed'] },
                { status: 500, body: fail(msgFailed), kinds: ['tocFailed'] },
            ])
        })

    })

    describe('使用Word之時限', function() {

        before(skipNonWindows)

        it('轉docx之timeout為服務端之wordTimeoutMs, 請求所給者不採用', function() {
            let r = run('t1', async ({ start }) => {
                let s = await start({ wordTimeoutMs: 12345 })
                let res = await s.post({ md: '# t', out: 'docx', optHtml2docx: { timeout: 1 } })
                return { status: res.status, timeouts: globalThis.fakeHtml2docxOpts.map((v) => v.timeout) }
            })
            assert.deepEqual(r, { status: 200, timeouts: [12345] })
        })

        it('更新目錄之timeoutMs與queueTimeoutMs為服務端之值, 請求所給之其餘設定照轉', function() {
            let r = run('t2', async ({ start }) => {
                let s = await start({ wordTimeoutMs: 12345, queueTimeoutMs: 23456 })
                let status = []
                for (let toc of [true, { timeoutMs: 1, queueTimeoutMs: 2, maxLevels: 2 }, false]) {
                    status.push((await s.post({ md: '# t', out: 'docx', toc })).status)
                }
                return { status, tocs: globalThis.fakeTocOpts }
            }, { fakeToc: true })
            assert.deepEqual(r, {
                status: [200, 200, 200],
                tocs: [
                    { timeoutMs: 12345, queueTimeoutMs: 23456 },
                    { maxLevels: 2, timeoutMs: 12345, queueTimeoutMs: 23456 },
                ],
            })
        })

    })

    //函式庫入口未給時限者照舊: 不限等候、不限轉檔時間; 給了queueTimeoutMs者傳到每一次等候
    describe('直接呼叫之等候時限', function() {

        before(skipNonWindows)

        it('cvMdToDocx未給時限: 傳予轉檔器之設定沒有timeout, 等候不逾時', function() {
            let r = run('t3', async ({ fs, path, load, utils, dirWork, hold, waitFor }) => {
                fs.mkdirSync(dirWork, { recursive: true })
                let fpMd = path.join(dirWork, 'a.md')
                let fpOut = path.join(dirWork, 'a.docx')
                fs.writeFileSync(fpMd, '# t')
                let { default: cvMdToDocx } = await load('cvMdToDocx.mjs')
                let release = await hold()
                let pm = cvMdToDocx(fpMd, fpOut)
                await waitFor(() => utils.getQueueSize() === 2, 'the conversion to be queued')
                await release()
                await pm
                return { keys: globalThis.fakeHtml2docxOpts.map((v) => Object.keys(v).includes('timeout')), done: fs.existsSync(fpOut) }
            })
            assert.deepEqual(r, { keys: [false], done: true })
        })

        it('cvMdTo、cvMdToDocx、addDocxToc之queueTimeoutMs: 逾時reject而不使用Word', function() {
            let fpToc = path.resolve(fdTmp, 'fixture-toc.docx')
            fs.writeFileSync(fpToc, buildDocx(parts.cover() + bodyWord)) //有標題, addDocxToc才會排隊等候Word
            let r = run('t4', async ({ fs, path, load, dirWork, hold, sleep, params }) => {
                fs.mkdirSync(dirWork, { recursive: true })
                let fpMd = path.join(dirWork, 'a.md')
                let fpIn = path.join(dirWork, 'toc.docx')
                fs.writeFileSync(fpMd, '# t')
                fs.copyFileSync(params, fpIn)
                let size = fs.statSync(fpIn).size
                let { default: cvMdTo } = await load('cvMdTo.mjs')
                let { default: cvMdToDocx } = await load('cvMdToDocx.mjs')
                let { default: addDocxToc } = await load('addDocxToc.mjs')
                await hold() //不釋放: 時限若未生效, 各件停在佇列內而不會走到Word
                let get = (pm) => Promise.race([pm.then(() => 'done', (err) => err), sleep(120000).then(() => 'still waiting')])
                let queueTimeoutMs = 50
                return {
                    cvMdTo: await get(cvMdTo({ md: '# t', dirWork, queueTimeoutMs })),
                    cvMdToDocx: await get(cvMdToDocx(fpMd, path.join(dirWork, 'a.docx'), { queueTimeoutMs })),
                    addDocxToc: await get(addDocxToc(fpIn, { queueTimeoutMs })),
                    nCall: (globalThis.fakeHtml2docxOpts || []).length,
                    same: fs.statSync(fpIn).size === size,
                }
            }, { params: fpToc })
            assert.deepEqual(r, {
                cvMdTo: `Failed to convert html to docx: ${msgQueueTimeout}`,
                cvMdToDocx: `Failed to convert html to docx: ${msgQueueTimeout}`,
                addDocxToc: msgQueueTimeout,
                nCall: 0,
                same: true,
            })
        })

        it('cvMdToDocx: 外層有給queueTimeoutMs才取代toc內之同名鍵, 且不改動所給之toc', function() {
            let r = run('t5', async ({ fs, path, load, dirWork }) => {
                fs.mkdirSync(dirWork, { recursive: true })
                let fpMd = path.join(dirWork, 'a.md')
                fs.writeFileSync(fpMd, '# t')
                let { default: cvMdToDocx } = await load('cvMdToDocx.mjs')
                let toc = { queueTimeoutMs: 111 }
                for (let opt of [{ toc, queueTimeoutMs: 222000 }, { toc }, { toc, queueTimeoutMs: null }, { toc: true }, { toc: true, queueTimeoutMs: 222000 }]) {
                    await cvMdToDocx(fpMd, path.join(dirWork, 'a.docx'), opt)
                }
                return { tocs: globalThis.fakeTocOpts, toc }
            }, { fakeToc: true })
            assert.deepEqual(r, {
                tocs: [{ queueTimeoutMs: 222000 }, { queueTimeoutMs: 111 }, { queueTimeoutMs: 111 }, {}, { queueTimeoutMs: 222000 }],
                toc: { queueTimeoutMs: 111 },
            })
        })

    })

    describe('設定之讀法', function() {

        it('maxQueue、queueTimeoutMs、wordTimeoutMs: 給了而無效者採預設, 數字字串照用, debug時各提示一則', async function() {
            let read = async (opt) => {
                let srv = await rmApiServer({ port: 0, token, autoStart: false, dirWork: path.resolve(fdTmp, 'q7'), ...opt })
                await srv.stop()
                let { maxQueue, queueTimeoutMs, wordTimeoutMs } = srv.settings
                return { maxQueue, queueTimeoutMs, wordTimeoutMs }
            }
            let all = (v) => ({ maxQueue: v, queueTimeoutMs: v, wordTimeoutMs: v })
            let def = { maxQueue: 20, queueTimeoutMs: 300000, wordTimeoutMs: 1800000 }
            for (let v of [undefined, null, -1, 1.5, 'x', Infinity, {}, 4294967296]) {
                assert.deepEqual(await read(all(v)), def, String(v))
            }
            assert.deepEqual(await read(all('3')), all(3))
            assert.deepEqual(await read({ maxQueue: 0, queueTimeoutMs: 1, wordTimeoutMs: 1 }), { maxQueue: 0, queueTimeoutMs: 1, wordTimeoutMs: 1 })
            assert.deepEqual(await read({ maxQueue: 4294967295, queueTimeoutMs: 2147483647, wordTimeoutMs: 2147483647 }), { maxQueue: 4294967295, queueTimeoutMs: 2147483647, wordTimeoutMs: 2147483647 })
            assert.deepEqual(await read({ maxQueue: 1, queueTimeoutMs: 0, wordTimeoutMs: 0 }), { ...def, maxQueue: 1 }) //時限不接受0
            let msgs = []
            await read({ ...all('x'), debug: true, funLog: (m) => msgs.push(m) })
            assert.deepEqual(msgs.filter((m) => /maxQueue|TimeoutMs/.test(m)).sort(), [
                '[w-md2docx rmApiServer] invalid opt.maxQueue: must be an integer from 0 to 4294967295, using default 20',
                '[w-md2docx rmApiServer] invalid opt.queueTimeoutMs: must be an integer of milliseconds from 1 to 2147483647, using default 300000',
                '[w-md2docx rmApiServer] invalid opt.wordTimeoutMs: must be an integer of milliseconds from 1 to 2147483647, using default 1800000',
            ])
        })

    })

    describe('自我測試與健康檢查', function() {

        before(skipNonWindows)

        it('同時到達之自我測試共用一次轉檔, 只占一個名額; 完成後再呼叫者重跑', function() {
            let r = run('s1', async ({ start, hold, waitFor }) => {
                let release = await hold()
                let s = await start({ maxQueue: 0 })
                let nReq = 0
                s.srv.server.listener.on('request', () => {
                    nReq += 1
                })
                let pms = [1, 2, 3].map(() => s.get('/api/selftest'))
                await waitFor(() => nReq === 3, 'the requests to arrive')
                let pending = (await s.get('/api/health')).body.pending //晚於三者到達, 其回覆時三者皆已進入處理函數
                await release()
                let rs = await Promise.all(pms)
                let nFirst = globalThis.fakeHtml2docxOpts.length
                let again = await s.get('/api/selftest')
                return { pending, status: rs.map((v) => v.status), ok: rs.map((v) => v.body.success), nFirst, again: again.status, nAll: globalThis.fakeHtml2docxOpts.length }
            })
            assert.deepEqual(r, { pending: 1, status: [200, 200, 200], ok: [true, true, true], nFirst: 1, again: 200, nAll: 2 })
        })

        it('自我測試失敗後再呼叫者重跑', function() {
            let r = run('s1b', async ({ start }) => {
                let s = await start({})
                process.env.FAKE_HTML2DOCX_REJECT = 'code[1]: failed'
                let first = (await s.get('/api/selftest')).status
                delete process.env.FAKE_HTML2DOCX_REJECT
                return [first, (await s.get('/api/selftest')).status]
            })
            assert.deepEqual(r, [500, 200])
        })

        it('滿額時之自我測試503, 仍附ms與env', function() {
            let r = run('s2', async ({ start, hold, waitQueue }) => {
                let release = await hold()
                let s = await start({ maxQueue: 0 })
                let pm = s.post({ md: '# t', out: 'docx' })
                await waitQueue(2)
                let res = await s.get('/api/selftest')
                await release()
                await pm
                return { status: res.status, keys: Object.keys(res.body), success: res.body.success, error: res.body.error, ms: Number.isInteger(res.body.ms), pending: res.body.env.pending }
            })
            assert.deepEqual(r, { status: 503, keys: ['ms', 'env', 'success', 'error'], success: false, error: msgBusy, ms: true, pending: 1 })
        })

        it('同時之健康檢查只查詢一次Word行程; 完成後再呼叫者重查', async function() {
            let srv = await rmApiServer({ port: 0, host: '127.0.0.1', token, autoStart: false, dirWork: path.resolve(fdTmp, 's3') })
            let ps = []
            let onProcess = (msg) => ps.push(msg.process) //通知到達時spawnfile尚未填入, 故先留下該物件
            let count = () => ps.filter((p) => /tasklist/i.test(String(p.spawnfile))).length
            let health = () => srv.server.inject({ method: 'GET', url: '/api/health', headers: { 'x-api-token': token } })
            diagnosticsChannel.subscribe('child_process', onProcess)
            try {
                let rs = await Promise.all([1, 2, 3, 4, 5].map(() => health()))
                assert.deepEqual(rs.map((res) => res.statusCode), [200, 200, 200, 200, 200])
                assert.equal(count(), 1)
                assert.equal(typeof rs[0].result, 'string') //server.inject之res.result為JSON字串
                for (let res of rs) {
                    let { success, winwordProcesses, pending, maxQueue, queue } = JSON.parse(res.payload)
                    assert.deepEqual({ success, pending, maxQueue, queue }, { success: true, pending: 0, maxQueue: 20, queue: 0 })
                    assert.equal(Number.isInteger(winwordProcesses) && winwordProcesses >= 0, true, String(winwordProcesses))
                }
                await health()
                assert.equal(count(), 2)
            }
            finally {
                diagnosticsChannel.unsubscribe('child_process', onProcess)
                await srv.stop()
            }
        })

        it('查詢Word行程隱藏視窗並以8秒為限; 查詢失敗者為-1', function() {
            let r = run('s4', async ({ start }) => {
                let { default: cp } = await import('child_process')
                let { syncBuiltinESMExports } = await import('module')
                let ori = cp.execFile
                let err = null
                let opts = []
                cp.execFile = (prog, args, opt, cb) => {
                    if (prog !== 'tasklist') {
                        return ori(prog, args, opt, cb)
                    }
                    opts.push(opt)
                    cb(err, 'WINWORD.EXE 1\r\nWINWORD.EXE 2\r\n')
                }
                syncBuiltinESMExports()
                let s = await start()
                let get = async () => (await s.get('/api/health')).body.winwordProcesses
                let rs = [await get()]
                err = new Error('failed')
                rs.push(await get())
                return { rs, opts }
            })
            assert.deepEqual(r, { rs: [2, -1], opts: [{ windowsHide: true, timeout: 8000 }, { windowsHide: true, timeout: 8000 }] })
        })

        //環境損壞時execFile可能直接拋錯而不呼叫回調; 健康檢查須仍可回覆其餘狀態
        it('起子行程即拋錯者, Word行程數為-1而健康檢查仍為200, 其後恢復者照常取得; 沒有失敗之紀錄', function() {
            let r = run('s5', async ({ start, logs }) => {
                let { default: cp } = await import('child_process')
                let { syncBuiltinESMExports } = await import('module')
                let isBroken = true
                let ori = cp.execFile
                cp.execFile = (prog, args, opt, cb) => {
                    if (prog !== 'tasklist') {
                        return ori(prog, args, opt, cb)
                    }
                    if (isBroken) {
                        throw Object.assign(new Error('spawn UNKNOWN'), { code: 'UNKNOWN' })
                    }
                    cb(null, 'WINWORD.EXE 1\r\n')
                }
                syncBuiltinESMExports()
                let s = await start()
                let get = async () => {
                    let { status, body } = await s.get('/api/health')
                    return { status, success: body.success, winwordProcesses: body.winwordProcesses }
                }
                let rs = [await get(), await get()]
                isBroken = false
                rs.push(await get())
                return { rs, logs }
            })
            assert.deepEqual(r, {
                rs: [
                    { status: 200, success: true, winwordProcesses: -1 },
                    { status: 200, success: true, winwordProcesses: -1 },
                    { status: 200, success: true, winwordProcesses: 1 },
                ],
                logs: [],
            })
        })

    })

    //R-LIM-6: 啟動時與其後每小時清除本服務所留之作業夾與暫存模板(名稱與種類之判定見unit-utils)
    describe('殘留之清理', function() {

        let msHour = 3600 * 1000
        let labelClean = '[w-md2docx rmApiServer] cleanup failed'
        let names = { job: 'job_aaaaaaaaaaaaaaaa', tmpl: 'tmpl_123.aaaaaaaa.docx', mine: 'tmpl_company.docx' }

        //putOld: 於工作夾放入逾6小時之作業夾、暫存模板與使用者自己之檔案各一
        let putOld = (dirWork) => {
            fs.mkdirSync(path.resolve(dirWork, names.job), { recursive: true })
            fs.writeFileSync(path.resolve(dirWork, names.tmpl), 'x')
            fs.writeFileSync(path.resolve(dirWork, names.mine), 'x')
            let t = (Date.now() - 7 * msHour) / 1000
            for (let fn of Object.values(names)) {
                fs.utimesSync(path.resolve(dirWork, fn), t, t)
            }
        }

        //withTick: 啟動服務並取得每小時清理之回調(替換setInterval, 只留下間隔為1小時者), 交fun執行; 主控台之輸出收於logs
        let withTick = async (name, opt, fun) => {
            let dirWork = path.resolve(fdTmp, name)
            let ticks = []
            let logs = []
            let oriSet = globalThis.setInterval
            let oriErr = console.error
            let srv = null
            globalThis.setInterval = (f, ms, ...a) => {
                if (ms === msHour) {
                    ticks.push(f)
                }
                return oriSet(f, ms, ...a)
            }
            console.error = (...a) => {
                logs.push(a)
            }
            try {
                srv = await rmApiServer({ port: 0, host: '127.0.0.1', token, dirWork, ...opt })
                assert.equal(ticks.length, 1)
                let status = async () => {
                    let res = await fetch(`http://127.0.0.1:${srv.server.info.port}/api/health`, { headers: { 'x-api-token': token } })
                    await res.arrayBuffer()
                    return res.status
                }
                await fun({ srv, dirWork, tick: ticks[0], logs, status })
            }
            finally {
                globalThis.setInterval = oriSet
                console.error = oriErr
                if (srv) {
                    await srv.stop()
                }
            }
        }

        it('啟動時清除兩類各一, 件數於settings.nClean; 其後每小時再清除; 使用者自己之檔案保留', async function() {
            putOld(path.resolve(fdTmp, 'c1'))
            await withTick('c1', {}, async ({ srv, dirWork, tick, logs }) => {
                assert.equal(srv.settings.nClean, 2)
                assert.deepEqual(fs.readdirSync(dirWork), [names.mine])
                putOld(dirWork)
                assert.equal(fs.readdirSync(dirWork).length, 3)
                tick()
                assert.deepEqual(fs.readdirSync(dirWork), [names.mine])
                assert.deepEqual(logs, [])
            })
        })

        //回調拋錯即成為未捕捉之例外而結束行程; 此處直接呼叫, 故拋錯者本案即失敗
        it('每小時之清理失敗: 不拋錯, 記一則固定標籤與摘要而不含路徑, 服務照常回覆, 恢復後下一次照常清除', async function() {
            await withTick('c2', {}, async ({ dirWork, tick, logs, status }) => {
                fs.rmSync(dirWork, { recursive: true })
                fs.writeFileSync(dirWork, 'x') //工作夾之位置改為一般檔案, 使其無法建立
                tick()
                assert.deepEqual(logs, [[labelClean, { kind: 'cleanFailed', errType: 'Error', errCode: 'EEXIST' }]])
                assert.equal(await status(), 200)
                fs.rmSync(dirWork)
                putOld(dirWork)
                tick()
                assert.deepEqual(fs.readdirSync(dirWork), [names.mine])
                assert.equal(logs.length, 1)
            })
        })

        it('每小時之清理失敗: 有funLog者只交給它, 摘要同上, 原錯誤於第3引數; logDetail改印原錯誤', async function() {
            let funs = []
            let breakAndTick = ({ dirWork, tick }) => {
                fs.rmSync(dirWork, { recursive: true })
                fs.writeFileSync(dirWork, 'x')
                tick()
            }
            await withTick('c3', { funLog: (...a) => funs.push(a) }, async (ctx) => {
                breakAndTick(ctx)
                assert.deepEqual(ctx.logs, [])
                assert.equal(funs.length, 1)
                let [text, safe, detail] = funs[0]
                assert.deepEqual([text, safe], [labelClean, { kind: 'cleanFailed', errType: 'Error', errCode: 'EEXIST' }])
                assert.equal(detail instanceof Error, true)
                assert.equal(detail.message.startsWith('EEXIST'), true, detail.message)
            })
            await withTick('c4', { logDetail: true }, async (ctx) => {
                breakAndTick(ctx)
                assert.equal(ctx.logs.length, 1)
                assert.equal(ctx.logs[0][0], labelClean)
                assert.equal(ctx.logs[0][1] instanceof Error, true)
                assert.equal(ctx.logs[0][1].message.startsWith('EEXIST'), true, ctx.logs[0][1].message)
            })
        })

        it('啟動時之清理失敗者不能啟動', async function() {
            let dirWork = path.resolve(fdTmp, 'c5')
            fs.writeFileSync(dirWork, 'x')
            await assert.rejects(rmApiServer({ port: 0, token, autoStart: false, dirWork }), (e) => e instanceof Error && e.code === 'EEXIST')
        })

        it('工作夾與模板夾本身為連結: 啟動時清除逾時者, 轉檔照常, 模板列於health且可指定', function() {
            if (process.platform !== 'win32') {
                this.skip()
            }
            let dirWork = path.resolve(fdTmp, 'c6')
            let dirReal = path.resolve(fdTmp, 'c6_real')
            let dirTemplates = path.resolve(fdTmp, 'c6_templates')
            let dirTemplatesReal = path.resolve(fdTmp, 'c6_templates_real')
            putOld(dirReal)
            fs.mkdirSync(dirTemplatesReal)
            fs.copyFileSync('./src/templates/temp.docx', path.resolve(dirTemplatesReal, 'mine.docx'))
            fs.symlinkSync(dirReal, dirWork, 'junction')
            fs.symlinkSync(dirTemplatesReal, dirTemplates, 'junction')
            let r = run('c6', async ({ start, params }) => {
                let s = await start({ dirTemplates: params })
                let { templates } = (await s.get('/api/health')).body
                let html = await s.post({ md: '![a](pics/a.svg)', out: 'html', assets: [{ path: 'pics/a.svg', base64: Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"/>').toString('base64') }] })
                let docx = await s.post({ md: '# t', out: 'docx', templateName: 'mine.docx' })
                return { nClean: s.srv.settings.nClean, templates, html: html.status, docx: { status: docx.status, template: docx.body.template } }
            }, { params: dirTemplates })
            assert.deepEqual(r, { nClean: 2, templates: ['mine.docx'], html: 200, docx: { status: 200, template: 'server' } })
            assert.deepEqual(fs.readdirSync(dirReal), [names.mine])
        })

    })

    describe('輸出檔名', function() {

        let srv = null
        let post = (body, q = '') => fetch(`http://127.0.0.1:${srv.server.info.port}/api/convert${q}`, { method: 'POST', headers: { 'content-type': 'application/json', 'x-api-token': token }, body: JSON.stringify(body) })

        before(async function() {
            srv = await rmApiServer({ port: 0, host: '127.0.0.1', token, dirWork: path.resolve(fdTmp, 'n') })
        })

        after(async function() {
            if (srv) {
                await srv.stop()
            }
        })

        it('保留裝置名、含控制字元、第120字為表情符號者皆得到可用之檔名, JSON與直接下載相同', async function() {
            let face = String.fromCodePoint(0x1F600)
            let cases = [
                ['CON', '_CON.html'],
                ['COM1.x', '_COM1.x.html'],
                [`a${String.fromCharCode(7)}b`, 'a_b.html'],
                [`${'a'.repeat(119)}${face}b`, `${'a'.repeat(119)}${face}.html`],
            ]
            for (let [name, exp] of cases) {
                let res = await post({ md: '# t', out: 'html', name })
                assert.equal(res.status, 200, exp)
                assert.equal((await res.json()).html.fileName, exp)
                let res2 = await post({ md: '# t', out: 'html', name }, '?download=1')
                await res2.arrayBuffer()
                assert.equal(res2.status, 200, exp)
                assert.equal(decodeURIComponent(res2.headers.get('content-disposition').split(`filename*=UTF-8''`)[1]), exp)
            }
        })

        it('附檔標頭之filename*依RFC 5987編碼單引號與括號', async function() {
            let res = await post({ md: '# t', out: 'html', name: `it's (1)*` }, '?download=1')
            await res.arrayBuffer()
            assert.equal(res.headers.get('content-disposition'), `attachment; filename="it's (1)_.html"; filename*=UTF-8''it%27s%20%281%29_.html`)
        })

    })

})
