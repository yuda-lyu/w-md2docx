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
import * as U from '../src/utils.mjs' //新增之具名匯出(isTokenEqual、normMd2htmlReq、normHtml2docxReq)以命名空間取得, 使改前之src仍可載入而只紅新案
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

    //MD-D9: 權杖以兩邊之等長摘要經crypto.timingSafeEqual比對
    describe('isTokenEqual', function() {

        it('相同為true; 等長而內容不同、前綴、大小寫、非字串皆為false', function() {
            assert.strict.equal(U.isTokenEqual('tk-test', 'tk-test'), true)
            assert.strict.equal(U.isTokenEqual('中文權杖', '中文權杖'), true)
            for (let [a, b] of [['tk-tesT', 'tk-test'], ['tk-tes', 'tk-test'], ['tk-test-', 'tk-test'], ['', 'tk-test'], ['TK-TEST', 'tk-test'], [['tk-test'], 'tk-test'], [null, 'tk-test'], [undefined, 'tk-test'], [5, '5']]) {
                assert.strict.equal(U.isTokenEqual(a, b), false, JSON.stringify([a, b]))
            }
        })

    })

    //cvMdTo、cvMdToDocx之opt.imgFdLimit有效值: true、false、非全空白字串; 其餘(含未給)為無效(未給由呼叫端以預設false處理)
    describe('isImgFdLimit', function() {

        it('true、false與非全空白字串為有效; 空字串、全空白、數值、null、undefined、陣列、物件為無效', function() {
            for (let v of [true, false, 'a', ' a ', './d', 'C:/x']) {
                assert.strict.equal(U.isImgFdLimit(v), true, JSON.stringify(v))
            }
            for (let v of ['', '   ', 0, 1, null, undefined, [], ['a'], {}]) {
                assert.strict.equal(U.isImgFdLimit(v), false, JSON.stringify(v))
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

        it('長度截至120', function() {
            assert.strict.equal(toSafeName('x'.repeat(200)).length, 120)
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

        it('路徑穿越拋錯(帶索引)且不寫檔', function() {
            assert.throws(() => writeAssets(fdTmp, [{ path: '../zt_evil.txt', base64: 'QUI=' }]), /^Error: invalid assets\[0\]\.path: must be inside the working folder$/)
            assert.strict.equal(fs.existsSync(path.resolve(fdTmp, '../zt_evil.txt')), false)
            assert.throws(() => writeAssets(fdTmp, [{ path: 'a.txt', base64: 'QUI=' }, { path: 'C:/zt_abs.txt', base64: 'QUI=' }]), /^Error: invalid assets\[1\]\.path: must be a relative path$/)
            assert.throws(() => writeAssets(fdTmp, [{ path: '', base64: 'QUI=' }]), /^Error: invalid assets\[0\]\.path: must be a non-empty string$/)
            assert.throws(() => writeAssets(fdTmp, [{ base64: 'QUI=' }]), /^Error: invalid assets\[0\]\.path: must be a non-empty string$/) //未給path同空字串
        })

    })

    describe('cleanWorkDir', function() {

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
            let dOld = path.resolve(d, 'job_old')
            let dNew = path.resolve(d, 'job_new')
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

        //MD12(K3例外: 決定刪除時機之鍵): msAge給了而無效即拋錯且不刪除; 未給採預設6小時
        it('msAge給了而非正數即拋錯且不刪除任何作業夾; 未給採預設6小時', function() {
            let d = path.resolve(fdTmp, 'work_def')
            let d5h = path.resolve(d, 'job_5h')
            let d7h = path.resolve(d, 'job_7h')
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
            let dOver = path.resolve(d, 'job_over')
            let dUnder = path.resolve(d, 'job_under')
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

        it('其餘值回傳false', function() {
            for (let v of [false, undefined, null, 'false', '', 1, []]) {
                assert.strict.equal(normTocReq(v), false, JSON.stringify(v))
            }
        })

    })

})
