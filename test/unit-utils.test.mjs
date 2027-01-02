import fs from 'fs'
import path from 'path'
import { constants } from 'buffer'
import assert from 'assert'
import {
    mimeHtml,
    mimeDocx,
    toErrText,
    retryBusy,
    runExclusive,
    getQueueSize,
    checkDocxReady,
    assertReadable,
    assertB64Fit,
    toSafeName,
    resolveAssetPaths,
    writeAssets,
    cleanWorkDir,
    transErrAsset,
    normReqOpt,
    normTocReq,
    normKeepReq
} from '../src/utils.mjs'
import * as U from '../src/utils.mjs' //新增之具名匯出(normMd2htmlReq、normHtml2docxReq、genJobName、genFpTmpl、kindOfWorkName、snapOpt、chkOutsApart)以命名空間取得, 使改前之src仍可載入而只紅新案
import { BIN_ENSURE_TIMEOUT_MS, ensureHtmlToDocxBin } from './tools/binEnsure.mjs'
import { withForeignBinLock } from './tools/foreignBinLock.mjs'


let sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms))


describe('utils', function() {

    let fdTmp = path.resolve('./test/_tmp/unit-utils')

    before(function() {
        fs.mkdirSync(fdTmp, { recursive: true })
    })

    after(function() {
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    describe('mime', function() {

        it('mimeHtml/mimeDocx', function() {
            assert.strict.equal(mimeHtml, 'text/html; charset=utf-8')
            assert.strict.equal(mimeDocx, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
        })

    })

    describe('toErrText', function() {

        it('字串原樣回傳', function() {
            assert.strict.equal(toErrText('abc'), 'abc')
            assert.strict.equal(toErrText(''), '')
        })

        it('Error取message', function() {
            assert.strict.equal(toErrText(new Error('boom')), 'boom')
        })

        it('物件無message則JSON化', function() {
            assert.strict.equal(toErrText({ code: 'E1' }), '{"code":"E1"}')
        })

        //MD7: 以getErrorMessage取訊息, 取不到者為'', 使呼叫端之'unknown error'等後備生效
        it('null/undefined/空訊息之Error回空字串', function() {
            assert.strict.equal(toErrText(null), '')
            assert.strict.equal(toErrText(undefined), '')
            assert.strict.equal(toErrText(new Error('')), '')
        })

    })

    //cvMdTo、cvMdToDocx之opt.imgFdLimit有效值: true、false、非全空白且不含NUL之字串; 其餘(含未給)為無效(未給由呼叫端以預設false處理)
    describe('isImgFdLimit', function() {

        it('true、false與非全空白字串為有效; 空字串、全空白、含NUL之字串、數值、null、undefined、陣列、物件為無效', function() {
            for (let v of [true, false, 'a', ' a ', './d', 'C:/x']) {
                assert.strict.equal(U.isImgFdLimit(v), true, JSON.stringify(v))
            }
            for (let v of ['', '   ', `a${String.fromCharCode(0)}b`, 0, 1, null, undefined, [], ['a'], {}]) {
                assert.strict.equal(U.isImgFdLimit(v), false, JSON.stringify(v))
            }
        })

    })

    //呼叫端設定物件之快照: 讀取拋錯之鍵視為未給, 其後呼叫端再改動亦不影響
    describe('snapOpt', function() {

        it('各自有且可列舉之鍵讀取一次; 讀取拋錯與值為undefined者略去, null保留; 回傳新物件且不改動輸入', function() {
            let n = 0
            let o = { a: 1, b: null, c: undefined, d: { x: 1 } }
            let thr = () => {
                throw new Error('ZZECHO')
            }
            Object.defineProperty(o, 'bad', { enumerable: true, get: thr })
            Object.defineProperty(o, 'once', { enumerable: true, get: () => ++n })
            Object.defineProperty(o, 'hid', { enumerable: false, value: 5 })
            let r = U.snapOpt(o)
            assert.strict.deepEqual(r, { a: 1, b: null, d: { x: 1 }, once: 1 })
            assert.strict.equal(n, 1)
            assert.strict.equal(r.d === o.d, true) //值不深拷貝(可含函數)
            o.a = 9
            assert.strict.equal(r.a, 1)
        })

        it('只取自有之鍵; 名為__proto__之自有鍵不改掉快照之原型', function() {
            assert.strict.deepEqual(U.snapOpt(Object.create({ a: 1 })), {})
            let r = U.snapOpt(JSON.parse('{"__proto__":{"zz":1},"k":2}'))
            assert.strict.deepEqual([Object.keys(r), r.zz, Object.getPrototypeOf(r) === Object.prototype], [['k'], undefined, true])
        })

        it('非一般物件、列不出鍵者為空物件', function() {
            let thr = () => {
                throw new Error('ZZECHO')
            }
            let bad = new Proxy({}, { ownKeys: thr })
            for (let v of [undefined, null, 'ab', 5, true, ['a'], () => 1, bad]) {
                assert.strict.deepEqual(U.snapOpt(v), {})
            }
        })

    })

    //同 snapOpt, 內層之一般物件與陣列亦複製
    describe('snapDeep', function() {

        it('內層之一般物件與陣列各自複製; 函數與類別實例(含一般物件之內者)沿用原物件; 非一般物件者為空物件', function() {
            class K {}
            let k = new K()
            let f = () => 1
            let o = { a: { b: [1, { c: 2 }], k, f }, k, f, s: 'x' }
            let r = U.snapDeep(o)
            assert.strict.deepEqual([r.k === k, r.f === f, r.a.k === k, r.a.f === f], [true, true, true, true])
            o.a.b[1].c = 9
            o.a.z = 1
            o.s = 'y'
            assert.strict.deepEqual([r.a.b, r.a.z, r.s], [[1, { c: 2 }], undefined, 'x'])
            for (let v of [undefined, null, 'ab', new K()]) {
                assert.strict.deepEqual(U.snapDeep(v), {})
            }
        })

    })

    //規則帳本 R-OUT-2
    //dspec V25: 相對路徑於呼叫當時定案; V4: 只處理自有屬性
    describe('fixPath', function() {

        it('字串之路徑鍵就地改為絕對路徑並回傳同一物件; 不是字串、空字串、全空白者與其他鍵不改', function() {
            let o = { a: 'x/y.docx', b: 'z' }
            assert.strict.equal(U.fixPath(o, 'a') === o, true)
            assert.strict.deepEqual(o, { a: path.resolve('x/y.docx'), b: 'z' })
            for (let v of ['', '  ', true, null, undefined, 1, ['a']]) {
                assert.strict.deepEqual(U.fixPath({ a: v }, 'a'), { a: v })
            }
        })

        it('原型上之同名鍵不採用', function() {
            let o = Object.create({ a: 'x' })
            U.fixPath(o, 'a')
            assert.strict.deepEqual([Object.keys(o), o.a], [[], 'x'])
        })

    })

    describe('chkOutsApart', function() {

        let at = (k) => path.resolve(fdTmp, 'apart', k)
        let io = (name, fp) => ({ name, fp })

        before(function() {
            fs.mkdirSync(at('sub'), { recursive: true })
            fs.writeFileSync(at('a.md'), 'A')
            fs.writeFileSync(at('b.docx'), 'B')
            fs.linkSync(at('a.md'), at('hard.md'))
        })

        it('彼此與輸入皆不同者回空字串; 位置為空字串(未給)者不檢查; 不建立任何檔', function() {
            let s0 = fs.readdirSync(at('.')).join()
            assert.strict.equal(U.chkOutsApart([io('o1', at('new.docx')), io('o2', at('new.html'))], [io('i1', at('a.md')), io('i2', at('b.docx'))]), '')
            assert.strict.equal(U.chkOutsApart([io('o1', ''), io('o2', '')], [io('i1', ''), io('i2', at('a.md'))]), '')
            assert.strict.equal(U.chkOutsApart([], []), '')
            assert.strict.equal(fs.readdirSync(at('.')).join(), s0)
        })

        it('任一輸出與任一輸入、或輸出彼此為同一檔(含大小寫、上層路徑、硬連結、尚不存在者)時回傳固定訊息, 不含路徑', function() {
            let isWin = process.platform === 'win32'
            for (let [outs, ins, msg] of [
                [[io('o1', at('a.md'))], [io('i1', at('b.docx')), io('i2', at('a.md'))], 'invalid o1: must not be the same file as i2'],
                [[io('o1', at('x')), io('o2', at('sub') + '/../a.md')], [io('i1', at('a.md'))], 'invalid o2: must not be the same file as i1'],
                [[io('o1', at('hard.md'))], [io('i1', at('a.md'))], 'invalid o1: must not be the same file as i1'],
                [[io('o1', at('new.x')), io('o2', at('new.x'))], [], 'invalid o1: must not be the same file as o2'],
                ...(isWin ? [[[io('o1', at('A.MD'))], [io('i1', at('a.md'))], 'invalid o1: must not be the same file as i1'], [[io('o1', at('new.x')), io('o2', at('NEW.X'))], [], 'invalid o1: must not be the same file as o2']] : []),
            ]) {
                assert.strict.equal(U.chkOutsApart(outs, ins), msg)
            }
        })

        it('實際位置判不出來者(指向處不存在之連結之內)不通過: 回傳固定訊息, 名稱為該輸出', function() {
            fs.mkdirSync(at('gone'))
            fs.symlinkSync(at('gone'), at('jn'), 'junction')
            fs.rmdirSync(at('gone'))
            try {
                assert.strict.equal(U.chkOutsApart([io('o1', at('jn/x.docx'))], [io('i1', at('a.md'))]), 'invalid o1: must be a file or not exist')
                assert.strict.equal(U.chkOutsApart([io('o1', ''), io('o2', at('jn/x.docx'))], [io('i1', ''), io('i2', at('a.md'))]), 'invalid o2: must be a file or not exist')
            }
            finally {
                fs.rmdirSync(at('jn')) //只移除連結
            }
        })

    })

    //dspec D2: 服務端診斷摘要之階段名(固定詞彙), 依cvMdToDocx、cvMdTo之reject訊息之固定前綴判定, 其餘為other
    describe('stageOfFail', function() {

        it('各前綴對應md2html、html2docx、keepCaption、toc; 其餘與非字串為other', function() {
            let cases = [
                ['Failed to convert md to html: html was not generated or is empty', 'md2html'],
                ['Failed to convert md to html: ', 'md2html'],
                ['Failed to convert html to docx: code[1]: error', 'html2docx'],
                ['docx was not generated: please make sure Microsoft Word is installed', 'html2docx'],
                ['docx was not generated', 'html2docx'],
                ['Failed to keep the captions with their figures and tables: x', 'keepCaption'],
                ['Failed to keep the captions', 'keepCaption'],
                ['Failed to add the TOC: x', 'toc'],
                ['Failed to add the TOC: ', 'toc'],
                //前綴不全相符者(缺尾端之冒號與空白、前面多字、大小寫不同)為other
                ['Failed to convert md to html:', 'other'],
                ['Failed to convert html to docx:', 'other'],
                ['Failed to add the TOC:', 'other'],
                ['Failed to keep the caption', 'other'],
                ['x Failed to convert md to html: ', 'other'],
                ['x docx was not generated', 'other'],
                ['failed to keep the captions', 'other'],
                ['', 'other'],
                ['Error: boom', 'other'],
                [undefined, 'other'],
                [null, 'other'],
                [5, 'other'],
                [{}, 'other'],
            ]
            for (let [msg, stage] of cases) {
                assert.strict.equal(U.stageOfFail(msg), stage, JSON.stringify(msg))
            }
        })

    })

    //MD-D2: 服務端請求之optMd2html、optHtml2docx只取排版類白名單鍵(自有屬性), 其餘忽略; 不改動輸入物件
    describe('normMd2htmlReq/normHtml2docxReq', function() {

        it('optHtml2docx只留fontFamilies、imgRatioWidthMax、imgRatioHeightMax、imgHeightReserveLines(null保留), 其餘忽略', function() {
            let inp = { timeout: 1, saveRetryCount: 9, saveRetryInterval: 1, fpInTemp: 'C:/x.docx', zz: 1, fontFamilies: ['A'], imgRatioWidthMax: 0.5, imgRatioHeightMax: '0.6', imgHeightReserveLines: null }
            let cp = JSON.parse(JSON.stringify(inp))
            assert.strict.deepEqual(U.normHtml2docxReq(inp), { fontFamilies: ['A'], imgRatioWidthMax: 0.5, imgRatioHeightMax: '0.6', imgHeightReserveLines: null })
            assert.strict.deepEqual(inp, cp) //不改動輸入
            assert.strict.deepEqual(U.normHtml2docxReq({}), {})
            assert.strict.deepEqual(U.normHtml2docxReq({ timeout: 1 }), {})
        })

        it('optMd2html只留排版類鍵, htmlTemp、imgConvertToBase64、funProcFpOut、funWalkTokens、mergeStyle與未列之鍵忽略', function() {
            let keys = ['linkBlank', 'tableHorizontalAlignmentCenter', 'tableBorderColor', 'fontFamilies', 'fontSizeUnit', 'fontSizeScale', 'fontSizeDef', 'fontSizeH1', 'fontSizeH2', 'fontSizeH3', 'fontSizeH4', 'fontSizeH5', 'fontSizeH6', 'fontSizeP', 'fontSizeTab', 'fontSizeCode', 'textAlignH1', 'textAlignH2', 'textAlignH3', 'textAlignH4', 'textAlignH5', 'textAlignH6', 'imgWidthMax']
            let inp = { htmlTemp: '<x>', imgConvertToBase64: false, funProcFpOut: 'f', funWalkTokens: 'f', mergeStyle: 'f', zz: 1 }
            let exp = {}
            keys.forEach((k, i) => {
                inp[k] = `v${i}`
                exp[k] = `v${i}`
            })
            assert.strict.deepEqual(U.normMd2htmlReq(inp), exp)
        })

        it('非一般物件回空物件; 只取自有屬性(原型鏈上之鍵不取)', function() {
            for (let v of [null, undefined, 'x', 5, true, ['fontFamilies']]) {
                assert.strict.deepEqual(U.normMd2htmlReq(v), {}, String(v))
                assert.strict.deepEqual(U.normHtml2docxReq(v), {}, String(v))
            }
            let o = Object.create({ fontFamilies: ['P'], imgRatioWidthMax: 0.1 })
            assert.strict.deepEqual(U.normHtml2docxReq(o), {})
            assert.strict.deepEqual(U.normMd2htmlReq(JSON.parse('{"__proto__":{"fontSizeH1":"9pt"},"fontSizeH2":"8pt"}')), { fontSizeH2: '8pt' })
        })

    })

    describe('retryBusy', function() {

        it('fun非函數則reject', async function() {
            await assert.rejects(retryBusy('x'), (e) => e === 'fun must be a function')
        })

        it('EBUSY/EPERM重試至成功', async function() {
            let n = 0
            let r = await retryBusy(async () => {
                n++
                if (n <= 2) {
                    let e = new Error('locked')
                    e.code = (n === 1) ? 'EBUSY' : 'EPERM'
                    throw e
                }
                return 'ok'
            }, { delayMs: 5 })
            assert.strict.equal(r, 'ok')
            assert.strict.equal(n, 3)
        })

        //R-SEC-2: 可重試之代碼為EBUSY、EPERM、EACCES三者, 其餘(如ENOENT)只試一次
        it('EACCES重試至成功; ENOENT不重試', async function() {
            let run = async (code) => {
                let n = 0
                let r = await retryBusy(async () => {
                    n++
                    if (n === 1) {
                        throw Object.assign(new Error('x'), { code })
                    }
                    return 'ok'
                }, { delayMs: 5 })
                    .catch((err) => err.code)
                return { r, n }
            }
            assert.strict.deepEqual(await run('EACCES'), { r: 'ok', n: 2 })
            assert.strict.deepEqual(await run('ENOENT'), { r: 'ENOENT', n: 1 })
        })

        it('非busy錯誤不重試, 直接拋出', async function() {
            let n = 0
            await assert.rejects(retryBusy(async () => {
                n++
                throw new Error('other')
            }, { delayMs: 5 }), /other/)
            assert.strict.equal(n, 1)
        })

        it('字串reject(底層轉檔器慣例)不重試, 原樣拋出', async function() {
            let n = 0
            await assert.rejects(retryBusy(() => {
                n++
                return Promise.reject('fpIn[x] does not exist')
            }, { delayMs: 5 }), (e) => e === 'fpIn[x] does not exist')
            assert.strict.equal(n, 1)
        })

        it('tries耗盡則拋出最後錯誤', async function() {
            let n = 0
            await assert.rejects(retryBusy(async () => {
                n++
                let e = new Error('locked')
                e.code = 'EBUSY'
                throw e
            }, { tries: 3, delayMs: 5 }), /locked/)
            assert.strict.equal(n, 3)
        })

        it('tries/delayMs非法值採預設(tries=6)', async function() {
            let n = 0
            await assert.rejects(retryBusy(async () => {
                n++
                let e = new Error('locked')
                e.code = 'EBUSY'
                throw e
            }, { tries: -1, delayMs: 'x' }), /locked/)
            assert.strict.equal(n, 6)
        })

        //MD8: 改用pmRetry後tries以rd.int讀取, '0x10'與小數取預設6(舊寫法'0x10'解為16)
        it('tries為十六進位字串、小數時採預設6; reject為原錯誤物件', async function() {
            for (let tries of ['0x10', 2.5]) {
                let n = 0
                let eLast = null
                await assert.rejects(retryBusy(async () => {
                    n++
                    eLast = new Error('locked')
                    eLast.code = 'EPERM'
                    throw eLast
                }, { tries, delayMs: 1 }), (e) => e === eLast)
                assert.strict.equal(n, 6, String(tries))
            }
        })

        //MD8: tries為正整數(0採預設6); delayMs為大於0至2147483647之數照用(可帶小數、數字字串), 非預期(0、負數、超過上限、非數字)採預設400
        //  以加速計時器(全域setTimeout暫改為0毫秒執行並記錄所求之毫秒)驗等待, finally還原; mocha已於載入時保存自身之計時器
        it('tries為0採預設6; delayMs大於0至2147483647照用, 非預期採預設400(以加速計時器記錄等待之毫秒)', async function() {
            let run = async (opt) => {
                let stOri = globalThis.setTimeout
                let ms = []
                let n = 0
                globalThis.setTimeout = (f, t, ...a) => {
                    ms.push(t)
                    return stOri(f, 0, ...a)
                }
                try {
                    await assert.rejects(retryBusy(async () => {
                        n++
                        let e = new Error('locked')
                        e.code = 'EBUSY'
                        throw e
                    }, opt), /locked/)
                }
                finally {
                    globalThis.setTimeout = stOri
                }
                return { n, ms }
            }
            assert.strict.deepEqual(await run({ tries: 0, delayMs: 1 }), { n: 6, ms: [1, 1, 1, 1, 1] })
            //tries最小為1(只試一次、不等待)
            assert.strict.deepEqual(await run({ tries: 1, delayMs: 1 }), { n: 1, ms: [] })
            let kp = [[1, 1], [0.5, 0.5], ['7', 7], [2147483647, 2147483647], [undefined, 400], [0, 400], [-1, 400], [2147483648, 400], ['x', 400], [Infinity, 400]]
            for (let [delayMs, e] of kp) {
                assert.strict.deepEqual(await run({ tries: 2, delayMs }), { n: 2, ms: [e] }, JSON.stringify(delayMs))
            }
            //K3、V11: opt.debug為true時警告指出鍵、應給之形式與所用預設(不含值)
            let logs = []
            await run({ tries: 'ZZECHO', delayMs: 'ZZECHO', debug: true, funLog: (m) => logs.push(m) })
            assert.strict.deepEqual(logs.filter((m) => m.startsWith('[w-md2docx retryBusy]')), [
                '[w-md2docx retryBusy] invalid opt.tries: must be a positive integer, using default 6',
                '[w-md2docx retryBusy] invalid opt.delayMs: must be a positive number of milliseconds, using default 400',
            ])
            assert.strict.equal(logs.some((m) => m.includes('ZZECHO')), false)
        })

    })

    describe('runExclusive/getQueueSize', function() {

        it('fun非函數則reject', async function() {
            await assert.rejects(runExclusive(null), (e) => e === 'fun must be a function')
        })

        it('依序執行, 佇列數隨進出增減', async function() {
            let order = []
            assert.strict.equal(getQueueSize(), 0)
            let p1 = runExclusive(async () => {
                await sleep(60)
                order.push(1)
                return 'a'
            })
            let p2 = runExclusive(async () => {
                order.push(2)
                return 'b'
            })
            assert.strict.equal(getQueueSize(), 2)
            let rs = await Promise.all([p1, p2])
            await sleep(5) //佇列減量於pm.then之後, 給予一個tick
            assert.strict.deepEqual(rs, ['a', 'b'])
            assert.strict.deepEqual(order, [1, 2]) //後進者須等前者完成
            assert.strict.equal(getQueueSize(), 0)
        })

        it('前一件失敗不阻斷後續', async function() {
            let p1 = runExclusive(() => Promise.reject('fail1'))
            let p2 = runExclusive(async () => 'ok2')
            await assert.rejects(p1, (e) => e === 'fail1')
            assert.strict.equal(await p2, 'ok2')
            await sleep(5)
            assert.strict.equal(getQueueSize(), 0)
        })

    })

    //R-LIM-4: 等候Word之時限由opt.queueTimeoutMs決定, 未給或無效為不限; 只限等候, 已開始者不受限
    describe('runExclusive之queueTimeoutMs', function() {

        //hold: 占住佇列直到呼叫release
        let hold = () => {
            let release = null
            let pm = runExclusive(() => new Promise((resolve) => {
                release = resolve
            }))
            return { pm, release: () => release() }
        }

        //getErr: 取失敗之錯誤; 10秒內未落定者回固定字串, 使案子轉紅而不懸置(佇列仍由finally釋放)
        let getErr = (pm) => Promise.race([pm.then(() => 'done', (err) => err), sleep(10000).then(() => 'still waiting')])

        it('等候逾時: reject固定字串, fun不執行, 佇列數立即少1; 其後之件照常執行', async function() {
            let h = hold()
            let nRun = 0
            try {
                let pm = runExclusive(() => {
                    nRun++
                }, { queueTimeoutMs: 30 })
                assert.strict.equal(getQueueSize(), 2)
                assert.strict.equal(await getErr(pm), 'the conversion did not start in time')
                assert.strict.equal(getQueueSize(), 1) //只剩占住者
            }
            finally {
                h.release()
            }
            await h.pm
            assert.strict.equal(await runExclusive(() => 'next', { queueTimeoutMs: 30000 }), 'next')
            assert.strict.equal(nRun, 0) //逾時者於輪到時亦不執行
            assert.strict.equal(getQueueSize(), 0)
        })

        it('已開始者不受限', async function() {
            let r = await runExclusive(async () => {
                await sleep(80)
                return 'done'
            }, { queueTimeoutMs: 20 })
            assert.strict.equal(r, 'done')
        })

        it('fun自己以exceeded waitMs失敗者原樣交出, 不當成等候逾時', async function() {
            await assert.rejects(runExclusive(() => Promise.reject('exceeded waitMs'), { queueTimeoutMs: 30000 }), (e) => e === 'exceeded waitMs')
            await assert.rejects(runExclusive(() => {
                throw new Error('sync')
            }, { queueTimeoutMs: 30000 }), (e) => e instanceof Error && e.message === 'sync')
        })

        it('無效值與未給為不限等候; 數字字串照用', async function() {
            let h = hold()
            let pms = [0, -1, 1.5, 'x', Infinity, 2147483648, null, undefined].map((queueTimeoutMs) => runExclusive(() => 'ok', { queueTimeoutMs }))
            try {
                assert.strict.equal(await getErr(runExclusive(() => 'ok', { queueTimeoutMs: '40' })), 'the conversion did not start in time') //已等過40毫秒, 其餘仍在等候
                assert.strict.equal(getQueueSize(), 1 + pms.length)
            }
            finally {
                h.release()
            }
            assert.strict.deepEqual(await Promise.all(pms), pms.map(() => 'ok'))
            await h.pm
        })

    })

    describe('checkDocxReady', function() {

        //manifest: w-html2docx 的外部執行檔清單, 快取位置為 <W_BIN_CACHE>/w-html2docx/<sha256>/htmlToDocx.exe
        let manifest = JSON.parse(fs.readFileSync('./node_modules/w-html2docx/bin/manifest.json', 'utf8'))
        let sha = manifest.files[0].sha256
        let fnExe = manifest.files[0].name

        //withEnv: 暫時設定環境變數(值 undefined 為刪除), 結束後還原
        let withEnv = async (kv, fun) => {
            let ori = {}
            for (let k of Object.keys(kv)) {
                ori[k] = process.env[k]
                if (kv[k] === undefined) {
                    delete process.env[k]
                }
                else {
                    process.env[k] = kv[k]
                }
            }
            try {
                return await fun()
            }
            finally {
                for (let k of Object.keys(ori)) {
                    if (ori[k] === undefined) {
                        delete process.env[k]
                    }
                    else {
                        process.env[k] = ori[k]
                    }
                }
            }
        }

        //fpExeReal: 本機快取內已備妥之轉檔器, 無則為空字串(其下 2 案略過)
        //  於 before 取得後才判定, 不於載入時判定: mocha --parallel 下載入時快取可能尚空(剛安裝或 w-html2docx 升版後), 該 2 案會隨他檔之取得時序略過而非恆執行
        //  Windows 時經 test/tools/binEnsure.mjs 集中取得(帶跨程序鎖, 與 unit-cvMdToDocx 等他檔同時取得時只下載一次, 規則帳本 R-TEST-2);
        //  取得失敗(如無法連網下載)時維持原行為: 該 2 案略過並印出原因; 非 Windows 時不取得, 快取內已有者仍使用
        let fpExeReal = ''

        before(async function() {
            this.timeout(BIN_ENSURE_TIMEOUT_MS)
            if (process.platform === 'win32') {
                await ensureHtmlToDocxBin()
                    .then((r) => {
                        fpExeReal = r.fp
                    })
                    .catch((err) => {
                        console.log(`[unit-utils] htmlToDocx.exe could not be obtained: ${err}`)
                    })
            }
            if (fpExeReal === '') {
                let fp = path.resolve('./node_modules/w-html2docx/bin-cache', sha, fnExe)
                fpExeReal = fs.existsSync(fp) ? fp : ''
            }
        })

        it('欄位與一致性: exePath與exeFound同進退, ready僅以作業系統為Windows判定', async function() {
            let r = await checkDocxReady()
            assert.strict.equal(r.platform, process.platform)
            assert.strict.equal(r.isWindows, process.platform === 'win32')
            assert.strict.equal(r.cwd, path.resolve())
            assert.strict.equal(r.exeFound, r.exePath !== '')
            if (r.exeFound) {
                assert.strict.equal(fs.existsSync(r.exePath), true)
                assert.strict.equal(path.basename(r.exePath), fnExe)
            }
            assert.strict.equal(typeof r.exeDownloading, 'boolean') //他行程正取得轉檔器(持鎖)時為true; 預設快取可能正被他測試檔取得, 故只驗型別與一致性
            if (r.exeDownloading) {
                assert.strict.equal(r.exeFound, false)
            }
            assert.strict.equal(r.ready, r.isWindows) //ready不以轉檔器存在為條件(缺檔於首次轉檔時由w-html2docx取得)
        })

        it('快取空: exeFound為false且exePath為空字串, 但ready不因此為false; 不下載(快取夾仍空)', async function() {
            let fdCache = path.resolve(fdTmp, 'cache-empty')
            fs.mkdirSync(fdCache, { recursive: true })
            let r = await withEnv({ W_BIN_CACHE: fdCache, W_BIN_OFFLINE: undefined, W_BIN_MIRROR: undefined }, () => checkDocxReady())
            assert.strict.equal(r.exeFound, false)
            assert.strict.equal(r.exePath, '')
            assert.strict.equal(r.exeDownloading, false) //無他方持鎖
            assert.strict.equal(r.ready, process.platform === 'win32')
            assert.strict.deepEqual(fs.readdirSync(fdCache), [])
        })

        it('快取內有檔但內容與清單之SHA-256不符: 視為未備妥(命中亦校驗)', async function() {
            let fdCache = path.resolve(fdTmp, 'cache-corrupt')
            fs.mkdirSync(path.resolve(fdCache, 'w-html2docx', sha), { recursive: true })
            fs.writeFileSync(path.resolve(fdCache, 'w-html2docx', sha, fnExe), 'not an executable')
            let r = await withEnv({ W_BIN_CACHE: fdCache, W_BIN_OFFLINE: undefined, W_BIN_MIRROR: undefined }, () => checkDocxReady())
            assert.strict.equal(r.exeFound, false)
            assert.strict.equal(r.exePath, '')
        })

        it('快取內有校驗相符之轉檔器: exeFound為true且exePath為該快取內之檔', async function() {
            if (fpExeReal === '') {
                console.log('[unit-utils] htmlToDocx.exe is not in the default cache of w-html2docx on this machine, skip')
                this.skip()
            }
            let fdCache = path.resolve(fdTmp, 'cache-hit')
            let fpHit = path.resolve(fdCache, 'w-html2docx', sha, fnExe)
            fs.mkdirSync(path.dirname(fpHit), { recursive: true })
            fs.copyFileSync(fpExeReal, fpHit)
            let r = await withEnv({ W_BIN_CACHE: fdCache, W_BIN_OFFLINE: undefined, W_BIN_MIRROR: undefined }, () => checkDocxReady())
            assert.strict.equal(r.exeFound, true)
            assert.strict.equal(r.exePath, fpHit)
            assert.strict.equal(r.exeDownloading, false)
        })

        it('只看快取: 環境變數之鏡像內有檔也不取用(不複製入快取)', async function() {
            if (fpExeReal === '') {
                console.log('[unit-utils] htmlToDocx.exe is not in the default cache of w-html2docx on this machine, skip')
                this.skip()
            }
            let fdCache = path.resolve(fdTmp, 'cache-mirror')
            let fdMirror = path.resolve(fdTmp, 'mirror')
            let fpMirror = path.resolve(fdMirror, 'w-html2docx', sha, fnExe) //鏡像結構: <鏡像>/<pkg>/<sha256>/<name>
            fs.mkdirSync(fdCache, { recursive: true })
            fs.mkdirSync(path.dirname(fpMirror), { recursive: true })
            fs.copyFileSync(fpExeReal, fpMirror)
            let r = await withEnv({ W_BIN_CACHE: fdCache, W_BIN_MIRROR: fdMirror, W_BIN_OFFLINE: undefined }, () => checkDocxReady())
            assert.strict.equal(r.exeFound, false)
            assert.strict.equal(r.exePath, '')
            assert.strict.deepEqual(fs.readdirSync(fdCache), [])
        })

        //他行程持有取得鎖(R-DIAG-2): 以替身持鎖(test/tools/foreignBinLock.mjs, 不下載), 被測物不得等候他方之鎖
        //  同步點為「checkDocxReady 之 Promise 落定」(事件), 非延時; 防懸置上限由 withForeignBinLock 持有(逾時移除替身鎖並令 guarded 為 true), 不以 sleep 後斷言
        describe('他行程持有取得鎖', function() {

            it('持鎖時不等候: exeFound為false、exePath為空字串、exeDownloading為true, ready仍僅以作業系統判定; 仍經w-html2docx之ensureBins(離線、不用鏡像)判斷, 他方之鎖原樣保留、不下載', async function() {
                this.timeout(30000)
                let { value: v, guarded } = await withForeignBinLock(path.resolve(fdTmp, 'cache-held'), async (ctx) => {
                    let r = await checkDocxReady()
                    return {
                        r,
                        nCalls: ctx.calls.length,
                        optCall: ctx.calls.length > 0 ? ctx.calls[0].opt : null,
                        keptOwner: fs.existsSync(path.resolve(ctx.fdLock, 'owner.json')),
                        entries: fs.readdirSync(ctx.fdPkg),
                        nameLock: path.basename(ctx.fdLock),
                    }
                })
                assert.strict.equal(guarded, false, 'checkDocxReady should not wait for the lock held by another process')
                assert.strict.equal(v.r.exeFound, false)
                assert.strict.equal(v.r.exePath, '')
                assert.strict.equal(v.r.exeDownloading, true)
                assert.strict.equal(v.r.ready, process.platform === 'win32') //ready不以轉檔器存在或取得中為條件
                assert.strict.equal(v.r.platform, process.platform)
                assert.strict.equal(v.r.cwd, path.resolve())
                assert.strict.equal(v.nCalls, 1)
                assert.strict.equal(v.optCall.offline, true) //R-DIAG-1: 仍只看快取(離線)
                assert.strict.equal(v.optCall.mirror, '') //不用鏡像
                assert.strict.equal(v.keptOwner, true) //他方之鎖原樣保留
                assert.strict.deepEqual(v.entries, [v.nameLock]) //快取夾內只有他方之鎖, 沒有下載之檔
            })

            it('持鎖期間重複與併發之呼叫不累積等候者: 6次呼叫(含3次併發)皆立即回exeDownloading為true, 對w-html2docx之ensureBins只呼叫1次', async function() {
                this.timeout(30000)
                let { value: v, guarded } = await withForeignBinLock(path.resolve(fdTmp, 'cache-held-many'), async (ctx) => {
                    let rs = await Promise.all([checkDocxReady(), checkDocxReady(), checkDocxReady()])
                    rs.push(await checkDocxReady())
                    rs.push(await checkDocxReady())
                    rs.push(await checkDocxReady())
                    return { rs, nCalls: ctx.calls.length }
                })
                assert.strict.equal(guarded, false, 'checkDocxReady should not wait for the lock held by another process')
                assert.strict.equal(v.rs.length, 6)
                for (let r of v.rs) {
                    assert.strict.equal(r.exeFound, false)
                    assert.strict.equal(r.exePath, '')
                    assert.strict.equal(r.exeDownloading, true)
                }
                assert.strict.equal(v.nCalls, 1) //單一探測在背景等候他方之鎖, 其餘呼叫共用其狀態(不每次新起一個等候者)
            })

            it('他方釋放後恢復: 取得落定後再呼叫為exeDownloading為false, 並反映快取現況(快取空則exeFound為false); 另起新探測(不沿用已落定者)', async function() {
                this.timeout(30000)
                let { value: v, guarded } = await withForeignBinLock(path.resolve(fdTmp, 'cache-held-release'), async (ctx) => {
                    let r1 = await checkDocxReady()
                    ctx.release() //他方釋放(快取仍空)
                    await ctx.settle() //等記錄之取得落定(事件, 非延時): 產品碼之處理先於本處之後續登記, 故此後探測狀態已清除
                    let r2 = await checkDocxReady()
                    return { r1, r2, nCalls: ctx.calls.length }
                })
                assert.strict.equal(guarded, false)
                assert.strict.equal(v.r1.exeDownloading, true)
                assert.strict.equal(v.r2.exeDownloading, false)
                assert.strict.equal(v.r2.exeFound, false)
                assert.strict.equal(v.r2.exePath, '')
                assert.strict.equal(v.nCalls, 2)
            })

            it('他方下載完成(快取已有校驗相符之檔)後釋放: 再呼叫為exeFound為true且exeDownloading為false', async function() {
                if (fpExeReal === '') {
                    console.log('[unit-utils] htmlToDocx.exe is not in the default cache of w-html2docx on this machine, skip')
                    this.skip()
                }
                this.timeout(30000)
                let { value: v, guarded } = await withForeignBinLock(path.resolve(fdTmp, 'cache-held-done'), async (ctx) => {
                    let r1 = await checkDocxReady()
                    let fpHit = path.resolve(ctx.fdPkg, sha, fnExe)
                    fs.mkdirSync(path.dirname(fpHit), { recursive: true })
                    fs.copyFileSync(fpExeReal, fpHit) //他方先發布檔案、後釋放鎖
                    ctx.release()
                    await ctx.settle()
                    let r2 = await checkDocxReady()
                    return { r1, r2, fpHit }
                })
                assert.strict.equal(guarded, false)
                assert.strict.equal(v.r1.exeDownloading, true)
                assert.strict.equal(v.r1.exeFound, false)
                assert.strict.equal(v.r2.exeDownloading, false)
                assert.strict.equal(v.r2.exeFound, true)
                assert.strict.equal(v.r2.exePath, v.fpHit)
            })

            it('快取命中者不受他方持鎖影響(命中不取鎖): exeFound為true且exeDownloading為false', async function() {
                if (fpExeReal === '') {
                    console.log('[unit-utils] htmlToDocx.exe is not in the default cache of w-html2docx on this machine, skip')
                    this.skip()
                }
                this.timeout(30000)
                let { value: v, guarded } = await withForeignBinLock(path.resolve(fdTmp, 'cache-held-hit'), async (ctx) => {
                    let fpHit = path.resolve(ctx.fdPkg, sha, fnExe)
                    fs.mkdirSync(path.dirname(fpHit), { recursive: true })
                    fs.copyFileSync(fpExeReal, fpHit)
                    let r = await checkDocxReady()
                    return { r, fpHit }
                })
                assert.strict.equal(guarded, false)
                assert.strict.equal(v.r.exeFound, true)
                assert.strict.equal(v.r.exePath, v.fpHit)
                assert.strict.equal(v.r.exeDownloading, false)
            })

        })

    })

    describe('assertReadable', function() {

        it('單檔大小以fs.readFileSync上限(2 GiB - 1位元組)為界: 以內不拋錯, 超過則於讀檔前拋出指出原因之錯誤', function() {
            let fp = path.resolve(fdTmp, 'sparse.docx')
            let mk = (n) => {
                let h = fs.openSync(fp, 'w')
                fs.ftruncateSync(h, n) //稀疏檔, 不實寫
                fs.closeSync(h)
            }
            mk(0)
            assertReadable(fp, 'docx')
            mk(2 ** 31 - 1)
            assertReadable(fp, 'docx')
            mk(2 ** 31)
            assert.throws(() => assertReadable(fp, 'docx'), (e) => {
                assert.strict.equal(e instanceof Error, true)
                assert.strict.equal(e.message, 'docx is too large to be read into memory in one piece (2147483648 bytes, over the limit of 2147483647 bytes = 2 GiB)')
                return true
            })
            fs.unlinkSync(fp)
        })

    })

    describe('assertB64Fit', function() {

        //maxChars: 回傳內容以 base64 置於單一 JSON 字串, 受 V8 字串長度上限限制, 另預留 1 MiB 給 JSON 外殼與其他欄位
        let maxChars = constants.MAX_STRING_LENGTH - 1024 * 1024
        let maxBytes = Math.floor(maxChars / 4) * 3 //base64 每 3 位元組成 4 字元

        it('各檔 base64 字元數(含進位)合計以上限為界: 以內不拋錯', function() {
            assertB64Fit({ docx: 0, html: 0 })
            assertB64Fit({ docx: maxBytes })
            assertB64Fit({ docx: maxBytes - 3, html: 3 })
        })

        it('超過上限時於轉 base64 前拋出指出原因之錯誤(列出各檔位元組數與上限)', function() {
            assert.throws(() => assertB64Fit({ docx: maxBytes + 1 }), (e) => {
                assert.strict.equal(e instanceof Error, true)
                assert.strict.equal(e.message, `the result is too large to be returned as base64 in one JSON string: docx ${maxBytes + 1} bytes (${4 * Math.ceil((maxBytes + 1) / 3)} chars of base64 in total), over the limit of ${maxChars} chars (about ${maxBytes} bytes of files in total)`)
                return true
            })
        })

        it('docx與html合計超過上限(各自未超過)亦拋錯, 訊息列出兩者', function() {
            let half = Math.floor(maxBytes / 2)
            assertB64Fit({ docx: half })
            assert.throws(() => assertB64Fit({ docx: half + 3, html: half + 3 }), (e) => {
                assert.strict.equal(e.message.startsWith(`the result is too large to be returned as base64 in one JSON string: docx ${half + 3} bytes, html ${half + 3} bytes (`), true, e.message)
                return true
            })
        })

    })

    describe('toSafeName', function() {

        it('去除路徑成分與副檔名', function() {
            assert.strict.equal(toSafeName('../report/報告R00.01.md'), '報告R00.01')
            assert.strict.equal(toSafeName('a\\b\\c.docx'), 'c')
            assert.strict.equal(toSafeName('x.HTML'), 'x')
        })

        it('非法字元替換為底線', function() {
            //note: 冒號不置於第2字元, 否則 Windows 之 path.basename 視 'a:' 為磁碟機前綴(路徑成分)而剝除
            assert.strict.equal(toSafeName('a*b?c"d<e>f|g:h'), 'a_b_c_d_e_f_g_h')
            assert.strict.equal(toSafeName('a\tb\rc\nd'), 'a_b_c_d')
        })

        it('去除開頭點號, 空值回output', function() {
            assert.strict.equal(toSafeName('..hidden'), 'hidden')
            assert.strict.equal(toSafeName(''), 'output')
            assert.strict.equal(toSafeName('   '), 'output')
            assert.strict.equal(toSafeName(null), 'output')
            assert.strict.equal(toSafeName(123), 'output')
            assert.strict.equal(toSafeName('...'), 'output')
        })

        it('長度以碼位計而截至120: 補充平面之字元算1個且不切成半個, 由多個碼位組成之表情符號與組合字元逐碼位計, 放不下者整個略去', function() {
            assert.strict.equal(toSafeName('x'.repeat(200)).length, 120)
            let face = String.fromCodePoint(0x1F600)
            assert.strict.equal(toSafeName(face.repeat(130)), face.repeat(120))
            let zwj = String.fromCodePoint(0x1F468, 0x200D, 0x1F469)
            assert.strict.equal(toSafeName('a'.repeat(118) + zwj), 'a'.repeat(118))
            assert.strict.equal(toSafeName('a'.repeat(117) + zwj + 'b'), 'a'.repeat(117) + zwj)
            let accent = `e${String.fromCodePoint(0x301)}`
            assert.strict.equal(toSafeName('a'.repeat(119) + accent), 'a'.repeat(119))
            assert.strict.equal(toSafeName('a'.repeat(118) + accent + 'b'), 'a'.repeat(118) + accent)
        })

        it('去除開頭點號後再去空白; 副檔名前後之空白不影響其移除; 副檔名md、markdown、html、htm皆去除', function() {
            for (let name of ['. a', ' a.md ', 'a.md', 'a.markdown', 'a.html', 'a.htm']) {
                assert.strict.equal(toSafeName(name), 'a', JSON.stringify(name))
            }
        })

        //dspec: 一律得到Windows可用之檔名(保留裝置名、結尾點號、控制字元、切成半個之補充平面字元皆會使寫檔失敗)
        it('保留裝置名前加底線; 結尾點號移除; 控制字元換為底線; 長度以碼位計而不把單一碼位切成半個', function() {
            let bell = String.fromCharCode(7)
            let face = String.fromCodePoint(0x1F600)
            let cases = [
                ['CON', '_CON'],
                ['nul.md', '_nul'],
                ['COM1.x', '_COM1.x'],
                ['end.', 'end'],
                ['end..md', 'end'],
                [`a${bell}b`, 'a_b'],
                [`${'a'.repeat(119)}${face}b`, `${'a'.repeat(119)}${face}`],
            ]
            for (let [name, exp] of cases) {
                assert.strict.equal(toSafeName(name), exp, JSON.stringify(name))
            }
        })

    })

    describe('resolveAssetPaths', function() {

        it('一般相對路徑回傳單一絕對路徑', function() {
            let rs = resolveAssetPaths(fdTmp, 'pics/a.png')
            assert.strict.deepEqual(rs, [path.resolve(fdTmp, 'pics/a.png')])
        })

        it('反斜線正規化', function() {
            let rs = resolveAssetPaths(fdTmp, 'pics\\a.png')
            assert.strict.deepEqual(rs, [path.resolve(fdTmp, 'pics/a.png')])
            for (let p of ['\\a.png', '\\\\host\\share\\a.png']) { //以反斜線起首者為絕對路徑, 同以斜線起首者
                assert.strict.throws(() => resolveAssetPaths(fdTmp, p), { message: 'invalid asset.path: must be a relative path' }, p)
            }
        })

        it('URL編碼路徑回傳原字串與解碼後兩者', function() {
            let rs = resolveAssetPaths(fdTmp, 'pics/%E5%9C%96.png')
            assert.strict.deepEqual(rs, [path.resolve(fdTmp, 'pics/%E5%9C%96.png'), path.resolve(fdTmp, 'pics/圖.png')])
        })

        it('非法percent序列視為未編碼', function() {
            let rs = resolveAssetPaths(fdTmp, 'pics/100%.png')
            assert.strict.deepEqual(rs, [path.resolve(fdTmp, 'pics/100%.png')])
        })

        //訊息依dspec V19「invalid <name>: must be <desc>」, 且依V20不回顯輸入值
        let msgEmpty = /^Error: invalid asset\.path: must be a non-empty string$/
        let msgRel = /^Error: invalid asset\.path: must be a relative path$/
        let msgIn = /^Error: invalid asset\.path: must be inside the working folder$/

        it('空路徑/非字串拋錯', function() {
            assert.throws(() => resolveAssetPaths(fdTmp, ''), msgEmpty)
            assert.throws(() => resolveAssetPaths(fdTmp, null), msgEmpty)
            assert.throws(() => resolveAssetPaths(fdTmp, 5), msgEmpty)
        })

        it('起首之空白為名稱之一部分, 照原樣; 全空白視為空, 以空格結尾者拒收; 上層資料夾含Windows不允許之字元者亦拒收', function() {
            for (let p of [' a.png', ' p/a.png', 'p/ a.png']) {
                assert.strict.deepEqual(resolveAssetPaths(fdTmp, p), [path.resolve(fdTmp, p)], p)
            }
            for (let p of [' ', '  ', '\t', '\n']) {
                assert.throws(() => resolveAssetPaths(fdTmp, p), msgEmpty)
            }
            assert.throws(() => resolveAssetPaths(fdTmp, 'a.png '), /^Error: invalid asset\.path: must not contain a name that is reserved on Windows or ends with a dot or space$/)
            for (let p of ['\tp/c.png', 'a?/c.png', 'p/a|b/c.png', 'p/a:b/c.png']) {
                assert.throws(() => resolveAssetPaths(fdTmp, p), /^Error: invalid asset\.path: must not contain a parent folder name with control characters or <>:"\|\?\*$/, JSON.stringify(p))
            }
            for (let p of ['p/a:b.png', 'p/a?.png', 'ab:c.png', 'p/a%3Ab.png', 'p/a\tb.png', 'p/a<b>.png', 'p/a"b.png', 'p/a|b.png', 'p/*.png']) { //檔名
                assert.throws(() => resolveAssetPaths(fdTmp, p), /^Error: invalid asset\.path: must not contain a name with control characters or <>:"\|\?\*$/, JSON.stringify(p))
            }
        })

        it('絕對路徑(磁碟機/根/UNC)拋錯且訊息不回顯路徑', function() {
            assert.throws(() => resolveAssetPaths(fdTmp, 'C:/zzEcho.png'), msgRel)
            assert.throws(() => resolveAssetPaths(fdTmp, '/x.png'), msgRel)
            assert.throws(() => resolveAssetPaths(fdTmp, '//srv/x.png'), msgRel)
        })

        it('路徑穿越(含編碼形式)拋錯且訊息不回顯路徑', function() {
            assert.throws(() => resolveAssetPaths(fdTmp, '../zzEcho.png'), msgIn)
            assert.throws(() => resolveAssetPaths(fdTmp, 'a/../../x.png'), msgIn)
            assert.throws(() => resolveAssetPaths(fdTmp, '%2e%2e/x.png'), msgIn)
        })

        //規則帳本 R-ASSET-1: 寫得出而其他程式開不了、刪不掉之名稱, 於寫檔前拒收
        it('任一層名稱為Windows保留裝置名或以點、空格結尾者拋錯且訊息不回顯路徑(含編碼形式); 保留名帶副檔名、名稱中間之點與空格照收', function() {
            let msgName = /^Error: invalid asset\.path: must not contain a name that is reserved on Windows or ends with a dot or space$/
            for (let p of ['NUL', 'con', 'pics/NUL', 'NUL/a.png', 'COM1', 'a.', 'a./b.png', 'a /b.png', 'pics%20/b.png', 'pics/a%2e']) {
                assert.throws(() => resolveAssetPaths(fdTmp, p), msgName, p)
            }
            for (let p of ['nul.png', 'NULL', 'a.b c.png', 'v1.0/a b.png', '.hid/a.png']) {
                assert.strict.deepEqual(resolveAssetPaths(fdTmp, p), [path.resolve(fdTmp, p)], p)
            }
        })

        it('名稱之限制不依執行平台: 於其他平台執行者亦拒收Windows保留裝置名', function() {
            let desc = Object.getOwnPropertyDescriptor(process, 'platform')
            let msg = ''
            Object.defineProperty(process, 'platform', { ...desc, value: 'linux' })
            try {
                resolveAssetPaths(fdTmp, 'pics/NUL')
            }
            catch (err) {
                msg = err.message
            }
            finally {
                Object.defineProperty(process, 'platform', desc)
            }
            assert.strict.equal(msg, 'invalid asset.path: must not contain a name that is reserved on Windows or ends with a dot or space')
        })

        it('同前綴兄弟資料夾不放行', function() {
            let dirJob = path.resolve(fdTmp, 'job_1')
            assert.throws(() => resolveAssetPaths(dirJob, '../job_1x/x.png'), msgIn)
        })

    })

    describe('writeAssets', function() {

        it('非陣列回0', function() {
            assert.strict.equal(writeAssets(fdTmp, null), 0)
            assert.strict.equal(writeAssets(fdTmp, 'x'), 0)
        })

        it('寫入檔案(含子資料夾), 編碼路徵同時寫出兩檔, 容許data URI與contentBase64', function() {
            let dirJob = path.resolve(fdTmp, 'job_w')
            let n = writeAssets(dirJob, [
                { path: 'pics/%E5%9C%96.png', base64: Buffer.from('AB').toString('base64') },
                { path: 'b.txt', base64: `data:text/plain;base64,${Buffer.from('CD').toString('base64')}` },
                { path: 'c.txt', contentBase64: Buffer.from('EF').toString('base64') },
            ])
            assert.strict.equal(n, 3)
            assert.strict.equal(fs.readFileSync(path.resolve(dirJob, 'pics/%E5%9C%96.png'), 'utf8'), 'AB')
            assert.strict.equal(fs.readFileSync(path.resolve(dirJob, 'pics/圖.png'), 'utf8'), 'AB')
            assert.strict.equal(fs.readFileSync(path.resolve(dirJob, 'b.txt'), 'utf8'), 'CD')
            assert.strict.equal(fs.readFileSync(path.resolve(dirJob, 'c.txt'), 'utf8'), 'EF')
        })

        it('data URI前綴: 型別後可有參數, 不分大小寫; contentBase64亦同', function() {
            let dirJob = path.resolve(fdTmp, 'job_du')
            let b64 = Buffer.from('AB').toString('base64')
            let vs = [`data:image/png;name=a.png;base64,${b64}`, `data:text/plain;charset=utf-8;x="1;2";base64,${b64}`, `DATA:Image/PNG;Base64,${b64}`]
            writeAssets(dirJob, [...vs.map((v, i) => ({ path: `${i}.png`, base64: v })), { path: 'c.png', contentBase64: vs[0] }])
            for (let fn of ['0.png', '1.png', '2.png', 'c.png']) {
                assert.strict.equal(fs.readFileSync(path.resolve(dirJob, fn), 'utf8'), 'AB', fn)
            }
        })

        it('base64為空/非字串/非法base64拋錯, 訊息帶索引而不回顯路徑與內容', function() {
            let msg0 = /^Error: invalid assets\[0\]\.base64: must be a non-empty base64 string$/
            assert.throws(() => writeAssets(fdTmp, [{ path: 'zzEcho.png' }]), msg0)
            assert.throws(() => writeAssets(fdTmp, [{ path: 'x.png', base64: 123 }]), msg0)
            assert.throws(() => writeAssets(fdTmp, [{ path: 'x.png', base64: 'QUI=!' }]), msg0) //MD-D14: 非法base64拒收(isb64)
            assert.throws(() => writeAssets(fdTmp, [{ path: 'x.png', base64: 'data:image/png;base64,' }]), msg0) //data URI去前綴後為空
            let dirJob = path.resolve(fdTmp, 'job_b64')
            assert.throws(() => writeAssets(dirJob, [{ path: 'ok.txt', base64: 'QUI=' }, { path: 'y.png', base64: '#bad' }]), /^Error: invalid assets\[1\]\.base64: must be a non-empty base64 string$/)
            assert.strict.equal(fs.existsSync(path.resolve(dirJob, 'ok.txt')), false) //全部檢查通過才寫檔, 不留半套
        })

        it('寫不出之資產(與另一資產之資料夾同名、同一路徑既為檔又為資料夾)以帶索引之固定訊息拋錯, 不含本機路徑', function() {
            let b64 = 'QUI='
            let dirJob = path.resolve(fdTmp, 'job_wf')
            let msg = (i) => new RegExp(`^Error: invalid assets\\[${i}\\]\\.path: must be a path that can be written as a file$`)
            assert.throws(() => writeAssets(dirJob, [{ path: 'd/a.png', base64: b64 }, { path: 'd', base64: b64 }]), msg(1))
            assert.throws(() => writeAssets(dirJob, [{ path: 'f', base64: b64 }, { path: 'g', base64: b64 }, { path: 'f/a.png', base64: b64 }]), msg(2))
        })

        it('名稱為Windows保留裝置名或以點結尾者拋錯(帶索引), 全部資產皆不寫檔', function() {
            let dirJob = path.resolve(fdTmp, 'job_wn')
            for (let p of ['NUL', 'pics/a.']) {
                assert.throws(() => writeAssets(dirJob, [{ path: 'ok.png', base64: 'QUI=' }, { path: p, base64: 'QUI=' }]), /^Error: invalid assets\[1\]\.path: must not contain a name that is reserved on Windows or ends with a dot or space$/, p)
            }
            assert.strict.equal(fs.existsSync(dirJob), false)
        })

        it('路徑穿越拋錯(帶索引)且不寫檔', function() {
            assert.throws(() => writeAssets(fdTmp, [{ path: '../zt_evil.txt', base64: 'QUI=' }]), /^Error: invalid assets\[0\]\.path: must be inside the working folder$/)
            assert.strict.equal(fs.existsSync(path.resolve(fdTmp, '../zt_evil.txt')), false)
            assert.throws(() => writeAssets(fdTmp, [{ path: 'a.txt', base64: 'QUI=' }, { path: 'C:/zt_abs.txt', base64: 'QUI=' }]), /^Error: invalid assets\[1\]\.path: must be a relative path$/)
            assert.throws(() => writeAssets(fdTmp, [{ path: '', base64: 'QUI=' }]), /^Error: invalid assets\[0\]\.path: must be a non-empty string$/)
            assert.throws(() => writeAssets(fdTmp, [{ base64: 'QUI=' }]), /^Error: invalid assets\[0\]\.path: must be a non-empty string$/) //未給path同空字串
        })

    })

    describe('cleanWorkDir', function() {

        //job, tmpl: 本套件自己之命名(作業夾為16個英數, 暫存模板為wsemi genTmpFilePath之格式), 以k區分各項
        let job = (k) => `job_${k.padEnd(16, '0')}`
        let tmpl = (k) => `tmpl_123.${k.padEnd(8, '0')}.docx`

        //age: 把檔案或資料夾之時間設為數小時前
        let age = (fp, hours = 2) => {
            let t = (Date.now() - hours * 3600 * 1000) / 1000
            fs.utimesSync(fp, t, t)
        }

        //put: 於夾內建立一項逾時者, 種類為file或folder; 資料夾內放一檔, 亦為逾時者
        let put = (d, fn, kind) => {
            let fp = path.resolve(d, fn)
            if (kind === 'folder') {
                fs.mkdirSync(fp, { recursive: true })
                fs.writeFileSync(path.resolve(fp, 'keep.txt'), fn)
                age(path.resolve(fp, 'keep.txt'))
            }
            else {
                fs.writeFileSync(fp, fn)
            }
            age(fp)
        }

        it('非有效字串回0', function() {
            assert.strict.equal(cleanWorkDir(''), 0)
            assert.strict.equal(cleanWorkDir(null), 0)
        })

        it('資料夾不存在則建立並回0', function() {
            let d = path.resolve(fdTmp, 'work_new')
            assert.strict.equal(fs.existsSync(d), false)
            assert.strict.equal(cleanWorkDir(d), 0)
            assert.strict.equal(fs.existsSync(d), true)
        })

        it('僅刪逾時之job_夾, 非job_與未逾時者保留', function() {
            let d = path.resolve(fdTmp, 'work_clean')
            let dOld = path.resolve(d, job('old'))
            let dNew = path.resolve(d, job('new'))
            let dOther = path.resolve(d, 'other_old')
            fs.mkdirSync(dOld, { recursive: true })
            fs.mkdirSync(dNew, { recursive: true })
            fs.mkdirSync(dOther, { recursive: true })
            let tOld = (Date.now() - 2 * 3600 * 1000) / 1000
            fs.utimesSync(dOld, tOld, tOld)
            fs.utimesSync(dOther, tOld, tOld)
            let n = cleanWorkDir(d, { msAge: 3600 * 1000 })
            assert.strict.equal(n, 1)
            assert.strict.equal(fs.existsSync(dOld), false)
            assert.strict.equal(fs.existsSync(dNew), true)
            assert.strict.equal(fs.existsSync(dOther), true)
        })

        //暫存模板(tmpl_)依同一msAge清除; 連結依自身之時間判定
        it('逾時之tmpl_檔一併刪除並計入回傳值; 新建之連結不因目標舊而被刪; 其他名稱不動', function() {
            let d = path.resolve(fdTmp, 'work_tmpl')
            let dTarget = path.resolve(fdTmp, 'work_tmpl_target')
            fs.mkdirSync(d, { recursive: true })
            fs.mkdirSync(dTarget, { recursive: true })
            fs.writeFileSync(path.resolve(dTarget, 'keep.txt'), 'keep')
            let tOld = (Date.now() - 2 * 3600 * 1000) / 1000
            for (let fn of [tmpl('x'), tmpl('y'), 'other.docx', `x${tmpl('z')}`]) {
                fs.writeFileSync(path.resolve(d, fn), fn)
                if (fn !== tmpl('y')) {
                    fs.utimesSync(path.resolve(d, fn), tOld, tOld)
                }
            }
            fs.symlinkSync(dTarget, path.resolve(d, job('link')), 'junction')
            fs.utimesSync(dTarget, tOld, tOld)
            assert.strict.equal(cleanWorkDir(d, { msAge: 3600 * 1000 }), 1)
            assert.strict.deepEqual(fs.readdirSync(d).sort(), [job('link'), 'other.docx', tmpl('y'), `x${tmpl('z')}`])
            assert.strict.equal(fs.readFileSync(path.resolve(dTarget, 'keep.txt'), 'utf8'), 'keep')
        })

        for (let kind of ['新', '舊', '已不存在']) {
            it(`逾時之連結刪除而不動其目標: 目標${kind}`, function() {
                let k = { 新: 'new', 舊: 'old', 已不存在: 'gone' }[kind]
                let d = path.resolve(fdTmp, `work_link_${k}`)
                let dTarget = path.resolve(fdTmp, `work_link_${k}_target`)
                let fpLink = path.resolve(d, job('link'))
                let fpKeep = path.resolve(dTarget, 'keep.txt')
                fs.mkdirSync(d, { recursive: true })
                fs.mkdirSync(dTarget, { recursive: true })
                fs.writeFileSync(fpKeep, 'keep')
                fs.symlinkSync(dTarget, fpLink, 'junction')
                let tOld = (Date.now() - 2 * 3600 * 1000) / 1000
                fs.lutimesSync(fpLink, tOld, tOld)
                if (k === 'old') {
                    fs.utimesSync(dTarget, tOld, tOld)
                }
                if (k === 'gone') {
                    fs.rmSync(dTarget, { recursive: true })
                }
                assert.strict.equal(cleanWorkDir(d, { msAge: 3600 * 1000 }), 1)
                assert.strict.deepEqual(fs.readdirSync(d), [])
                if (k !== 'gone') {
                    assert.strict.equal(fs.readFileSync(fpKeep, 'utf8'), 'keep')
                }
            })
        }

        //R-LIM-6: 對既有之檔寫入不更新所在資料夾之修改時間, 故以其內各項目最新者計
        it('作業夾之時間以其自身與其內各項目最新者計: 任一層有新寫之檔即保留, 全部逾時才刪; 其內之連結只看其自身', function() {
            let d = path.resolve(fdTmp, 'work_newest')
            let dTarget = path.resolve(fdTmp, 'work_newest_target')
            fs.mkdirSync(dTarget, { recursive: true })
            fs.writeFileSync(path.resolve(dTarget, 'keep.txt'), 'keep') //連結之目標為新
            let mk = (k, isNew) => {
                let dJob = path.resolve(d, job(k))
                let dSub = path.resolve(dJob, 'imgs', 'a')
                fs.mkdirSync(dSub, { recursive: true })
                let fps = [path.resolve(dJob, 'in.md'), path.resolve(dSub, 'b.png')]
                for (let fp of fps) {
                    fs.writeFileSync(fp, 'x')
                    age(fp)
                }
                if (isNew !== null) {
                    age(fps[isNew], 0) //其後又寫入
                }
                else {
                    let fpLink = path.resolve(dSub, 'lnk')
                    fs.symlinkSync(dTarget, fpLink, 'junction')
                    let t = (Date.now() - 2 * 3600 * 1000) / 1000
                    fs.lutimesSync(fpLink, t, t)
                }
                for (let fp of [dSub, path.dirname(dSub), dJob]) {
                    age(fp)
                }
            }
            mk('top', 0)
            mk('deep', 1)
            mk('old', null)
            assert.strict.equal(cleanWorkDir(d, { msAge: 3600 * 1000 }), 1)
            assert.strict.deepEqual(fs.readdirSync(d).sort(), [job('deep'), job('top')])
            assert.strict.deepEqual(fs.readdirSync(dTarget), ['keep.txt'])
        })

        it('作業夾內有讀不到時間之項目者不刪', function() {
            let d = path.resolve(fdTmp, 'work_unread')
            put(d, job('a'), 'folder')
            put(d, job('b'), 'folder')
            let bad = path.resolve(d, job('a'), 'keep.txt')
            for (let k of ['a', 'b']) {
                age(path.resolve(d, job(k), 'keep.txt'))
                age(path.resolve(d, job(k)))
            }
            let ori = fs.lstatSync
            fs.lstatSync = (fp, ...a) => {
                if (path.resolve(String(fp)) === bad) {
                    throw Object.assign(new Error('EPERM: operation not permitted'), { code: 'EPERM' })
                }
                return ori.call(fs, fp, ...a)
            }
            try {
                assert.strict.equal(cleanWorkDir(d, { msAge: 3600 * 1000 }), 1)
            }
            finally {
                fs.lstatSync = ori
            }
            assert.strict.deepEqual([fs.readdirSync(d), fs.existsSync(bad)], [[job('a')], true])
        })

        it('逾msAge才刪: 存放時間恰為msAge者保留, 多1毫秒即刪', function() {
            let d = path.resolve(fdTmp, 'work_edge')
            put(d, job('a'), 'folder')
            let t = 1700000000 //整數秒, 存入檔案系統後不失真
            fs.utimesSync(path.resolve(d, job('a'), 'keep.txt'), t, t)
            fs.utimesSync(path.resolve(d, job('a')), t, t)
            let ori = Date.now
            let run = (ms) => {
                Date.now = () => t * 1000 + ms
                try {
                    return cleanWorkDir(d, { msAge: 5000 })
                }
                finally {
                    Date.now = ori
                }
            }
            assert.strict.deepEqual([run(5000), fs.readdirSync(d)], [0, [job('a')]])
            assert.strict.deepEqual([run(5001), fs.readdirSync(d)], [1, []])
        })

        //MD12(K3例外: 決定刪除時機之鍵): msAge給了而無效即拋錯且不刪除; 未給採預設6小時
        it('msAge給了而非正數即拋錯且不刪除任何作業夾; 未給採預設6小時', function() {
            let d = path.resolve(fdTmp, 'work_def')
            let d5h = path.resolve(d, job('5h'))
            let d7h = path.resolve(d, job('7h'))
            fs.mkdirSync(d5h, { recursive: true })
            fs.mkdirSync(d7h, { recursive: true })
            let t5 = (Date.now() - 5 * 3600 * 1000) / 1000
            let t7 = (Date.now() - 7 * 3600 * 1000) / 1000
            fs.utimesSync(d5h, t5, t5)
            fs.utimesSync(d7h, t7, t7)
            for (let msAge of ['x', 0, -1, Infinity, 'Infinity', '0x10']) {
                assert.throws(() => cleanWorkDir(d, { msAge }), (e) => e instanceof Error && e.message === 'invalid opt.msAge: must be a positive number of milliseconds', String(msAge))
            }
            assert.strict.equal(fs.existsSync(d7h), true)
            assert.strict.equal(cleanWorkDir(d), 1)
            assert.strict.equal(fs.existsSync(d5h), true)
            assert.strict.equal(fs.existsSync(d7h), false)
        })

        //MD12: 預設6小時(21600000毫秒)之界線: 超過3秒者刪除, 未達1分鐘者保留
        it('msAge未給: 以21600000毫秒為界, 超過者刪除、未達者保留', function() {
            let d = path.resolve(fdTmp, 'work_edge')
            let dOver = path.resolve(d, job('over'))
            let dUnder = path.resolve(d, job('under'))
            fs.mkdirSync(dOver, { recursive: true })
            fs.mkdirSync(dUnder, { recursive: true })
            let tOver = (Date.now() - 21600000 - 3000) / 1000
            let tUnder = (Date.now() - 21600000 + 60000) / 1000
            fs.utimesSync(dOver, tOver, tOver)
            fs.utimesSync(dUnder, tUnder, tUnder)
            assert.strict.equal(cleanWorkDir(d), 1)
            assert.strict.equal(fs.existsSync(dOver), false)
            assert.strict.equal(fs.existsSync(dUnder), true)
        })

        //R-LIM-6: 刪錯無法復原, 故名稱須全文相符; 相近之名稱不論檔案或資料夾、放了多久皆保留
        for (let kind of ['file', 'folder']) {
            it(`名稱相近而非本套件所寫出者皆保留: ${kind === 'file' ? '檔案' : '資料夾'}`, function() {
                let d = path.resolve(fdTmp, `work_near_${kind}`)
                fs.mkdirSync(d, { recursive: true })
                let names = [
                    'tmpl.docx',
                    'tmpl-x.docx',
                    'tmpl_company.docx',
                    'tmpl_dir',
                    'jobs_old',
                    'xjob_a',
                    'JOB_OLD',
                    'job_short',
                    `job_${'a'.repeat(15)}`, //少一字
                    `job_${'a'.repeat(17)}`, //多一字
                    `job_${'b'.repeat(16)}.txt`,
                    `xjob_${'c'.repeat(16)}`,
                    `JOB_${'d'.repeat(16)}`,
                    `job_${'e'.repeat(8)}_${'e'.repeat(7)}`, //含底線而共16字
                    'tmpl_123.aaaaaaa.docx', //少一字
                    'tmpl_123.aaaaaaaaa.docx', //多一字
                    'tmpl_123.bbbbbbbb.docx.bak',
                    'tmpl_123.bbbbbbbb.doc',
                    'tmpl_123.bbbbbbbb_docx',
                    'tmpl_123-bbbbbbbb.docx',
                    'tmpl_123.cccccccc.DOCX',
                    'TMPL_123.dddddddd.docx',
                    'tmpl_abc.bbbbbbbb.docx',
                    'tmpl_.bbbbbbbb.docx',
                    'xtmpl_123.bbbbbbbb.docx',
                    'job_170000000000_ab12cd', //時戳少一位
                    'job_17000000000000_ab12cd', //時戳多一位
                    'job_1700000000000_ab12cde', //尾碼多一字
                    'job_1700000000000_',
                    'job_1700000000000_AB12CE',
                    'xjob_1700000000000_ab12cd',
                    'tmpl_170000000000_ab12cd.docx', //時戳少一位
                    'tmpl_17000000000000_ab12cd.docx', //時戳多一位
                    'tmpl_1700000000000_.docx',
                    'tmpl_1700000000000_ab12cd',
                    'tmpl_1700000000000_ab12cde.docx',
                    'tmpl_1700000000000_AB12CE.docx',
                    'tmpl_1700000000000_ab12cd.docx.bak',
                ]
                for (let fn of names) {
                    put(d, fn, kind)
                }
                assert.strict.equal(cleanWorkDir(d, { msAge: 3600 * 1000 }), 0)
                assert.strict.deepEqual(fs.readdirSync(d).sort(), [...names].sort())
                if (kind === 'folder') {
                    assert.strict.deepEqual(names.filter((fn) => fs.readdirSync(path.resolve(d, fn)).length !== 1), [])
                }
            })
        }

        it('名稱相符而種類不符者保留; 種類亦相符者刪除, 含1.0.90(含)以前之命名', function() {
            let d = path.resolve(fdTmp, 'work_kind')
            fs.mkdirSync(d, { recursive: true })
            let keep = [
                ['job_aaaaaaaaaaaaaaaa', 'file'],
                ['job_1700000000001_ab12cd', 'file'],
                ['tmpl_123.aaaaaaaa.docx', 'folder'],
                ['tmpl_1700000000001_ab12cd.docx', 'folder'],
            ]
            let gone = [
                ['job_Zz09bbbbbbbbbbbb', 'folder'],
                ['job_1700000000000_ab12cd', 'folder'],
                ['job_1700000000000_z', 'folder'],
                ['tmpl_1.Zz09bbbb.docx', 'file'],
                ['tmpl_1700000000000_ab12cd.docx', 'file'],
                ['tmpl_1700000000000_z.docx', 'file'],
            ]
            for (let [fn, kind] of [...keep, ...gone]) {
                put(d, fn, kind)
            }
            assert.strict.equal(cleanWorkDir(d, { msAge: 3600 * 1000 }), gone.length)
            assert.strict.deepEqual(fs.readdirSync(d).sort(), keep.map(([fn]) => fn).sort())
        })

        //產生與辨認互相釘住: 改了任一邊之命名而未改另一邊者, 服務自己之殘留即不再清除
        it('產生作業夾名與暫存模板名者之產出皆可辨認, 逾時即刪除', function() {
            let d = path.resolve(fdTmp, 'work_gen')
            fs.mkdirSync(d, { recursive: true })
            let n = 20
            for (let i = 0; i < n; i++) {
                let fnJob = U.genJobName()
                let fpTmpl = U.genFpTmpl(d)
                assert.strict.equal(path.dirname(fpTmpl), d)
                assert.strict.equal(U.kindOfWorkName(fnJob), 'job', fnJob)
                assert.strict.equal(U.kindOfWorkName(path.basename(fpTmpl)), 'tmpl', fpTmpl)
                put(d, fnJob, 'folder')
                put(d, path.basename(fpTmpl), 'file')
            }
            assert.strict.equal(fs.readdirSync(d).length, 2 * n)
            assert.strict.equal(U.kindOfWorkName('output.docx'), '')
            assert.strict.equal(cleanWorkDir(d, { msAge: 3600 * 1000 }), 2 * n)
            assert.strict.deepEqual(fs.readdirSync(d), [])
        })

        it('工作資料夾本身為連結: 兩類逾時者皆刪除, 未逾時與其他名稱者保留, 連結不變', function() {
            let dReal = path.resolve(fdTmp, 'work_junction_real')
            let d = path.resolve(fdTmp, 'work_junction')
            fs.mkdirSync(path.resolve(dReal, job('new')), { recursive: true })
            fs.symlinkSync(dReal, d, 'junction')
            put(d, job('old'), 'folder')
            put(d, tmpl('old'), 'file')
            put(d, 'tmpl_company.docx', 'file')
            assert.strict.equal(cleanWorkDir(d, { msAge: 3600 * 1000 }), 2)
            assert.strict.deepEqual(fs.readdirSync(dReal).sort(), [job('new'), 'tmpl_company.docx'])
            assert.strict.equal(fs.lstatSync(d).isSymbolicLink(), true)
        })

        it('逾時之作業夾內另有連結: 整夾刪除, 連結之目標不變', function() {
            let d = path.resolve(fdTmp, 'work_inner')
            let dTarget = path.resolve(fdTmp, 'work_inner_target')
            fs.mkdirSync(d, { recursive: true })
            fs.mkdirSync(dTarget, { recursive: true })
            fs.writeFileSync(path.resolve(dTarget, 'keep.txt'), 'keep')
            put(d, job('inner'), 'folder')
            let fpLink = path.resolve(d, job('inner'), 'link')
            fs.symlinkSync(dTarget, fpLink, 'junction')
            let tOld = (Date.now() - 2 * 3600 * 1000) / 1000
            fs.lutimesSync(fpLink, tOld, tOld)
            age(path.resolve(d, job('inner')))
            assert.strict.equal(cleanWorkDir(d, { msAge: 3600 * 1000 }), 1)
            assert.strict.deepEqual(fs.readdirSync(d), [])
            assert.strict.equal(fs.readFileSync(path.resolve(dTarget, 'keep.txt'), 'utf8'), 'keep')
        })

        //R-LIM-6: 一項被占用時不可拋錯(服務會不能啟動), 也不可停在該項(其後各項會不清理)
        it('個別項目暫時刪不掉者略過: 不拋錯, 其後之項目照刪且只計已刪者; 可刪後再呼叫即刪除', function() {
            let d = path.resolve(fdTmp, 'work_busy')
            let fnBusy = job('a')
            let fnNext = job('b')
            fs.mkdirSync(d, { recursive: true })
            put(d, fnBusy, 'folder')
            put(d, fnNext, 'folder')
            assert.strict.deepEqual(fs.readdirSync(d), [fnBusy, fnNext]) //前提: 刪不掉者先處理
            let rmOri = fs.rmSync
            for (let code of ['EBUSY', 'EPERM']) { //被占用之資料夾, 執行中之檔案
                put(d, fnNext, 'folder')
                let nBusy = 0
                let n = null
                fs.rmSync = (fp, ...a) => {
                    if (path.resolve(fp) === path.resolve(d, fnBusy)) {
                        nBusy++
                        throw Object.assign(new Error(`${code}: can not remove`), { code })
                    }
                    return rmOri(fp, ...a)
                }
                try {
                    n = cleanWorkDir(d, { msAge: 3600 * 1000 })
                }
                finally {
                    fs.rmSync = rmOri
                }
                assert.strict.deepEqual({ code, n, nBusy, left: fs.readdirSync(d) }, { code, n: 1, nBusy: 1, left: [fnBusy] })
            }
            assert.strict.equal(cleanWorkDir(d, { msAge: 3600 * 1000 }), 1)
            assert.strict.deepEqual(fs.readdirSync(d), [])
        })

    })

    describe('transErrAsset', function() {

        //w-md2html(≥1.1.12)缺圖之 reject 訊息: `N image file(s) do not exist:` 後每行一個絕對路徑
        it('缺1個圖: 轉為可行動之英文提示並隱去工作夾路徑(正斜線路徑)', function() {
            let msg = 'Failed to convert md to html: 1 image file(s) do not exist:\nC:/tmp/w-md2docx/job_123_abc/pics/圖.png'
            assert.strict.equal(transErrAsset(msg), 'Failed to convert md to html: the referenced file (pics/圖.png) does not exist, please make sure it is included in assets')
        })

        it('缺1個圖: 反斜線路徑與無前綴之訊息亦可解析', function() {
            let msg = '1 image file(s) do not exist:\r\nC:\\tmp\\job_1_a\\pics\\a.png'
            assert.strict.equal(transErrAsset(msg), 'Failed to convert md to html: the referenced file (pics/a.png) does not exist, please make sure it is included in assets')
        })

        it('缺多個圖: 全數列出(依訊息順序), 複數形', function() {
            let msg = 'Failed to convert md to html: 2 image file(s) do not exist:\nC:\\tmp\\job_1_a\\pics\\a.png\nC:\\tmp\\job_1_a\\b.png\n'
            assert.strict.equal(transErrAsset(msg), 'Failed to convert md to html: the referenced files (pics/a.png, b.png) do not exist, please make sure they are included in assets')
        })

        it('缺圖之路徑不全在工作夾內(如md內寫絕對路徑)則原樣回傳', function() {
            let msg = 'Failed to convert md to html: 2 image file(s) do not exist:\nC:\\tmp\\job_1_a\\a.png\nD:\\other\\b.png'
            assert.strict.equal(transErrAsset(msg), msg)
            let msg2 = 'Failed to convert md to html: 1 image file(s) do not exist:\nD:\\other\\b.png'
            assert.strict.equal(transErrAsset(msg2), msg2)
        })

        it('Word解析不到之圖(unresolved linked picture): 來源在工作夾內者隱去工作夾路徑, 網址與工作夾外之路徑原樣', function() {
            let msg = 'Failed to convert html to docx: code[1]:\r\nunresolved linked picture: C:\\tmp\\w-md2docx\\job_1_a\\pics\\圖 a.png\r\nunresolved linked picture: http://127.0.0.1:1/job_9/x.png\r\nunresolved linked picture: D:\\other\\b.png\r\nunresolved linked picture: C:/tmp/job_2_b/c.png\r\nerror: LinkedPictureError: 4 linked picture(s) can not be embedded'
            let exp = 'Failed to convert html to docx: code[1]:\r\nunresolved linked picture: pics/圖 a.png\r\nunresolved linked picture: http://127.0.0.1:1/job_9/x.png\r\nunresolved linked picture: D:\\other\\b.png\r\nunresolved linked picture: c.png\r\nerror: LinkedPictureError: 4 linked picture(s) can not be embedded'
            assert.strict.equal(transErrAsset(msg), exp)
        })

        it('非資產缺漏訊息原樣回傳', function() {
            assert.strict.equal(transErrAsset('other error'), 'other error')
            assert.strict.equal(transErrAsset('fpInMd[x] does not exist'), 'fpInMd[x] does not exist')
            assert.strict.equal(transErrAsset('Failed to convert md to html: images are too large to embed as base64 (imgConvertToBase64=true): 3 image file(s)'), 'Failed to convert md to html: images are too large to embed as base64 (imgConvertToBase64=true): 3 image file(s)')
        })

        it('非字串轉為文字', function() {
            assert.strict.equal(transErrAsset(new Error('e1')), 'e1')
            assert.strict.equal(transErrAsset(new Error('e1'), 'C:/x/w/job_abc'), 'e1')
        })

        //V20: 給了dirJob者只列相對於作業夾之名, 不帶出其上層之資料夾名
        describe('給dirJob', function() {

            let dirNested = 'C:\\x\\job_app\\w\\job_abc' //上層另含job_段
            let dirPlain = 'C:\\x\\w\\job_abc'
            let lost = (...fps) => `Failed to convert md to html: ${fps.length} image file(s) do not exist:\n${fps.join('\n')}`
            let link = (...srcs) => `Failed to convert html to docx: code[1]:\n${srcs.map((v) => `unresolved linked picture: ${v}`).join('\n')}`
            let hint = (rp) => `Failed to convert md to html: the referenced file (${rp}) does not exist, please make sure it is included in assets`

            it('缺圖: 作業夾上層另含job_段者只留相對名', function() {
                assert.strict.equal(transErrAsset(lost(`${dirNested}\\pics\\a.png`), dirNested), hint('pics/a.png'))
                assert.strict.equal(transErrAsset(lost('C:/x/job_app/w/job_abc/pics/a.png'), dirNested), hint('pics/a.png')) //兩邊之斜線寫法可不同
            })

            it('缺圖: 資產位於作業夾下之job_1者保留該段', function() {
                assert.strict.equal(transErrAsset(lost(`${dirPlain}\\job_1\\a.png`), dirPlain), hint('job_1/a.png'))
            })

            it('缺圖: 路徑不在作業夾內而含job_段者原樣回傳', function() {
                for (let fp of ['D:\\o\\job_9\\a.png', `${dirPlain}2\\a.png`]) { //後者之名稱只有開頭相同
                    assert.strict.equal(transErrAsset(lost(fp), dirPlain), lost(fp))
                }
                let msg = lost(`${dirPlain}\\a.png`, 'D:\\o\\job_9\\a.png') //任一不在其內即原樣
                assert.strict.equal(transErrAsset(msg, dirPlain), msg)
            })

            it('缺圖: 路徑不在作業夾內且不含job_段者原樣回傳', function() {
                assert.strict.equal(transErrAsset(lost('D:\\o\\b.png'), dirPlain), lost('D:\\o\\b.png'))
            })

            it('Word解析不到之圖: 作業夾上層另含job_段者只留相對名', function() {
                assert.strict.equal(transErrAsset(link(`${dirNested}\\pics\\a.png`), dirNested), link('pics/a.png'))
            })

            it('Word解析不到之圖: 磁碟代號大小寫不同者仍視為作業夾內', function() {
                assert.strict.equal(transErrAsset(link(`c${dirNested.slice(1)}\\pics\\a.png`), dirNested), link('pics/a.png'))
            })

            it('Word解析不到之圖: job_1下之資產保留該段; 作業夾外含job_段者移除至該段; 其他路徑與網址原樣', function() {
                let cases = [
                    [`${dirPlain}\\job_1\\a.png`, 'job_1/a.png'],
                    ['D:\\o\\job_9\\a.png', 'a.png'],
                    ['D:\\other\\b.png', 'D:\\other\\b.png'],
                    ['http://h.test/job_9/x.png', 'http://h.test/job_9/x.png'],
                ]
                for (let [src, exp] of cases) {
                    assert.strict.equal(transErrAsset(link(src), dirPlain), link(exp), src)
                }
            })

            it('Word解析不到之圖: 多行並存者逐行各自處理', function() {
                let msg = link(`${dirNested}\\pics\\a.png`, 'D:\\o\\job_9\\a.png', 'D:\\other\\b.png')
                assert.strict.equal(transErrAsset(msg, dirNested), link('pics/a.png', 'a.png', 'D:\\other\\b.png'))
            })

        })

    })

    describe('normReqOpt/normKeepReq', function() {

        it('normReqOpt: true與字串true回true; 物件回移除omit之鍵後之複本且不改原物件; 其餘回false', function() {
            assert.strict.equal(normReqOpt(true), true)
            assert.strict.equal(normReqOpt('true'), true)
            let o = { a: 1, b: 2 }
            assert.strict.deepEqual(normReqOpt(o, ['b']), { a: 1 })
            assert.strict.deepEqual(o, { a: 1, b: 2 })
            assert.strict.deepEqual(normReqOpt(o, 'b'), { a: 1, b: 2 }) //omit非陣列視為無
            let t = normReqOpt({
                a: 1,
                get b() {
                    throw new Error('from getter')
                },
            })
            assert.strict.equal(t.a, 1)
            assert.strict.throws(() => t.b, { message: 'invalid opt.b: must be a readable value' }) //讀取拋錯之鍵於取用時才拋, 訊息不含原錯誤之文字
            for (let v of [false, undefined, null, 'false', '', 1, []]) {
                assert.strict.equal(normReqOpt(v), false, JSON.stringify(v))
            }
        })

        it('normKeepReq: true、字串true與設定物件(複本)原樣通過, 其餘回false', function() {
            assert.strict.equal(normKeepReq(true), true)
            assert.strict.equal(normKeepReq('true'), true)
            let o = { labels: { fig: 'Figure', tab: 'Table' } }
            assert.strict.deepEqual(normKeepReq(o), o)
            assert.strict.notEqual(normKeepReq(o), o)
            assert.strict.equal(normKeepReq('x'), false)
        })

    })

    describe('normTocReq', function() {

        it('true與字串true回傳true', function() {
            assert.strict.equal(normTocReq(true), true)
            assert.strict.equal(normTocReq('true'), true)
        })

        it('設定物件回傳移除timeoutMs之複本(逾時由服務端決定), 不改動請求物件', function() {
            let o = { maxLevels: 2, labels: { fig: 'Figure' }, timeoutMs: 1 }
            assert.strict.deepEqual(normTocReq(o), { maxLevels: 2, labels: { fig: 'Figure' } })
            assert.strict.deepEqual(o, { maxLevels: 2, labels: { fig: 'Figure' }, timeoutMs: 1 })
        })

        it('設定物件之queueTimeoutMs一併移除(等候時限由服務端決定)', function() {
            assert.strict.deepEqual(normTocReq({ maxLevels: 2, timeoutMs: 1, queueTimeoutMs: 1 }), { maxLevels: 2 })
        })

        it('其餘值回傳false', function() {
            for (let v of [false, undefined, null, 'false', '', 1, []]) {
                assert.strict.equal(normTocReq(v), false, JSON.stringify(v))
            }
        })

    })

})
