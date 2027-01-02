import fs from 'fs'
import path from 'path'
import { constants } from 'buffer'
import get from 'lodash-es/get.js'
import isstr from 'wsemi/src/isstr.mjs'
import isestr from 'wsemi/src/isestr.mjs'
import isarr from 'wsemi/src/isarr.mjs'
import isbol from 'wsemi/src/isbol.mjs'
import isfun from 'wsemi/src/isfun.mjs'
import isb64 from 'wsemi/src/isb64.mjs'
import isPlainObj from 'wsemi/src/isPlainObj.mjs'
import cloneData from 'wsemi/src/cloneData.mjs'
import genID from 'wsemi/src/genID.mjs'
import genTmpFilePath from 'wsemi/src/genTmpFilePath.mjs'
import chkPath from 'wsemi/src/chkPath.mjs'
import isPathInside from 'wsemi/src/isPathInside.mjs'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import getErrorMessage from 'wsemi/src/getErrorMessage.mjs'
import pmRetry from 'wsemi/src/pmRetry.mjs'
import pmKeyMutex from 'wsemi/src/pmKeyMutex.mjs'
import sanitizeFileName from 'wsemi/src/sanitizeFileName.mjs'
import fsIsFolder from 'wsemi/src/fsIsFolder.mjs'
import fsIsPathOverlap from 'wsemi/src/fsIsPathOverlap.mjs'
import WHtml2docx from 'w-html2docx/src/WHtml2docx.mjs'


//mime
let mimeHtml = 'text/html; charset=utf-8'
let mimeDocx = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'


//isImgFdLimit: cvMdTo、cvMdToDocx之opt.imgFdLimit有效值, true為限定於md所在資料夾, false為不限定, 非全空白且不含NUL之字串為限定之資料夾(字串判定同w-md2html之imgFdLimit, 皆為wsemi之chkPath)
//descImgFdLimit: 無效時訊息之種類描述
let isImgFdLimit = (v) => v === true || v === false || chkPath(v, 'opt.imgFdLimit', { nonBlank: true }) === ''
let descImgFdLimit = 'true, false or a non-blank path string without NUL'


//keysMd2htmlReq: 服務端請求之optMd2html可轉交w-md2html之鍵(白名單, 只取排版類; 未列之鍵一律忽略, 不拒收)
//  linkBlank: 連結是否另開新頁, 只影響<a>之target屬性
//  tableHorizontalAlignmentCenter: 表格是否水平置中, 只影響樣式
//  tableBorderColor: 表格邊框顏色, 只影響樣式
//  fontFamilies: 內文字型優先順序, 只影響樣式
//  fontSizeUnit、fontSizeScale、fontSizeDef、fontSizeH1~H6、fontSizeP、fontSizeTab、fontSizeCode: 各元素字型大小與單位、倍率, 只影響樣式
//  textAlignH1~H6: 各層標題對齊, 只影響樣式
//  imgWidthMax: 圖片最大寬度, 只影響樣式
//不列入者與其原因:
//  htmlTemp: 整份html外殼模板字串, 不經清洗即成為交予Word開啟之html, 可引用本機或網路資源, 屬服務端決定
//  imgConvertToBase64: 回傳之html恆內嵌、轉docx之中介html恆以本機路徑引用, 由服務端決定(見cvMdTo、cvMdToDocx)
//  funProcFpOut、funWalkTokens、mergeStyle: 函數或內部用鍵, JSON請求無法提供有效值, 亦不應由請求端決定
let keysMd2htmlReq = [
    'linkBlank',
    'tableHorizontalAlignmentCenter',
    'tableBorderColor',
    'fontFamilies',
    'fontSizeUnit',
    'fontSizeScale',
    'fontSizeDef',
    'fontSizeH1',
    'fontSizeH2',
    'fontSizeH3',
    'fontSizeH4',
    'fontSizeH5',
    'fontSizeH6',
    'fontSizeP',
    'fontSizeTab',
    'fontSizeCode',
    'textAlignH1',
    'textAlignH2',
    'textAlignH3',
    'textAlignH4',
    'textAlignH5',
    'textAlignH6',
    'imgWidthMax',
]


//keysHtml2docxReq: 服務端請求之optHtml2docx可轉交w-html2docx之鍵(白名單, 只取排版類; 未列之鍵一律忽略, 不拒收)
//  fontFamilies: 轉出docx時強制之字型, 只影響排版
//  imgRatioWidthMax、imgRatioHeightMax: 圖片最大寬高比例, 只影響排版
//  imgHeightReserveLines: 行格線模板之圖片下方預留格數(給null停用), 只影響排版
//不列入者與其原因:
//  fpInTemp: 服務端本機之模板路徑, 模板一律經templateName、templateBase64或template(服務端模板夾或上傳內容)指定
//  timeout: Word轉檔逾時屬服務端資源控管, 請求端給極短逾時可反覆中斷Word而使經COM啟動之WINWORD殘留
//  saveRetryCount、saveRetryInterval: 另存重試之次數與間隔屬服務端資源控管, 請求端給極大值可使單件長時間占用Word佇列
let keysHtml2docxReq = [
    'fontFamilies',
    'imgRatioWidthMax',
    'imgRatioHeightMax',
    'imgHeightReserveLines',
]


/**
 * 取錯誤訊息文字
 *
 * 底層轉檔器之reject可能為字串或Error物件，統一轉為文字供組合訊息使用；以wsemi之getErrorMessage取得，取不到訊息者(null、undefined、空訊息之Error)回傳空字串。
 *
 * @param {*} err 輸入錯誤資料，可為字串、Error物件或任意資料
 * @returns {String} 回傳錯誤訊息字串，取不到時為空字串
 * @example
 *
 * console.log(toErrText('abc'))
 * // => 'abc'
 *
 * console.log(toErrText(new Error('abc')))
 * // => 'abc'
 *
 * console.log(toErrText(null))
 * // => ''
 *
 */
function toErrText(err) {
    return getErrorMessage(err)
}


//snapOpt: 取設定物件之快照(各自有且可列舉之鍵讀取一次, 讀取拋錯與值為undefined者視為未給; 非一般物件或列不出鍵者為{}), 不改動輸入
//why: 直接展開(...)設定物件時, 任一鍵讀取拋錯即整個失敗, 且原錯誤(可能含使用端內容)會原樣傳出
function snapOpt(v) {
    let ks = []
    try {
        ks = Object.keys(v).filter((k) => k !== '__proto__') //以該名稱賦值會改掉快照之原型
    }
    catch (err) {
        //列不出鍵者視為沒有設定
    }
    return pickReqKeys(v, ks)
}


//snapDeep: 同snapOpt, 內層之一般物件與陣列亦各自複製(wsemi之cloneData), 使呼叫端其後之改動不影響本次轉檔; 內層讀取拋錯而無法複製者照用原值, 由使用該值者判定
function snapDeep(v) {
    let o = snapOpt(v)
    for (let k of Object.keys(o)) {
        try {
            o[k] = cloneData(o[k], { keepInstance: true })
        }
        catch (err) {
            //照用原值
        }
    }
    return o
}


//readSwitchOpt: 由選項讀取器rd讀「true或設定物件」型之選項(toc、keepCaption), 回傳false、true或設定物件之快照; 其餘(含類別實例與自訂原型之物件)視為無效而回傳false, opt.debug為true時警告
//  cvMdTo、cvMdToDocx、rmApiClient共用; 以isPlainObj判定, 與快照之讀取器相同, 不會有判為有效而快照為空者
function readSwitchOpt(rd, key) {
    let v = rd(key, false, (v) => isbol(v) || isPlainObj(v), 'true, false or a plain object')
    return isbol(v) ? v : snapDeep(v)
}


//stripDataUri: 移除data:網址之前綴(data:<型別>[;參數…];base64, 不分大小寫), 沒有該前綴者與非字串原樣回傳; 請求之資產與模板共用
//note: 參數不以(?:;[^;,]*)*逐段比對, 內容極長而分號很多時會用盡堆疊而拋錯
function stripDataUri(v) {
    return isstr(v) ? v.replace(/^data:[^;]+;(?:[^,]*;)?base64,/i, '') : v
}


//chkOutsApart: 輸出位置不得與輸入檔、彼此指到同一檔; outs、ins為[{ name, fp }](name為訊息用之參數名, 程式常數; fp為絕對路徑, ''為未給), 通過回傳'', 否則回傳固定訊息(不含路徑)
//  以wsemi之fsIsPathOverlap依實際位置判定(連結、大小寫、'..'、短檔名、硬連結, 尚不存在者依其既有之上層), 位置判不出來者(如指向處不存在之連結)一律不通過
//why: 兩者為同一檔時, 寫出結果即毀掉來源或模板, 且仍回報成功; 須於任何寫入與連線之前檢查
function chkOutsApart(outs, ins) {
    let outsUse = outs.filter((v) => v.fp !== '')
    let insUse = ins.filter((v) => v.fp !== '')
    for (let [i, o] of outsUse.entries()) {
        for (let v of [...insUse, ...outsUse.slice(i + 1)]) {
            try {
                if (fsIsPathOverlap([v.fp, o.fp])) {
                    return `invalid ${o.name}: must not be the same file as ${v.name}`
                }
            }
            catch (err) {
                return `invalid ${o.name}: must be a file or not exist`
            }
        }
    }
    return ''
}


//stageOfFail: 依轉檔錯誤訊息之固定前綴取轉檔階段名, 供服務端決定失敗之kind(固定詞彙, 不含訊息內容, 見rmApiServer之toFail); 前綴須與cvMdToDocx、cvMdTo之reject訊息一致
//  md2html、html2docx、keepCaption、toc, 其餘(含非字串)為other; 等候Word逾時者亦帶階段前綴, 由服務端先以全文辨認
function stageOfFail(msg) {
    if (!isstr(msg)) {
        return 'other'
    }
    if (msg.startsWith('Failed to convert md to html: ')) {
        return 'md2html'
    }
    if (msg.startsWith('Failed to convert html to docx: ') || msg.startsWith('docx was not generated')) {
        return 'html2docx'
    }
    if (msg.startsWith('Failed to keep the captions')) {
        return 'keepCaption'
    }
    if (msg.startsWith('Failed to add the TOC: ')) {
        return 'toc'
    }
    return 'other'
}


/**
 * 重試短暫被鎖定之檔案操作
 *
 * Windows下新建檔案常被防毒或索引器即時掃描而短暫鎖定(EBUSY、EPERM、EACCES)，遇此類錯誤時延遲後重試以提高穩定性，其餘錯誤直接拋出；重試以wsemi之pmRetry執行。
 *
 * @param {Function} fun 輸入欲執行之函數，可回傳Promise
 * @param {Object} [opt={}] 輸入設定物件，預設{}
 * @param {Integer} [opt.tries=6] 輸入最多嘗試次數正整數(數字字串亦可)，非預期之輸入(0、負數、小數、'0x10'、Infinity等)採預設，預設6
 * @param {Number} [opt.delayMs=400] 輸入每次重試前延遲毫秒數(大於0至2147483647)，非預期之輸入採預設，預設400
 * @returns {Promise} 回傳Promise，resolve回傳fun之結果，reject回傳最後一次之錯誤(原物件)；fun非函數時reject字串'fun must be a function'
 * @example
 *
 * let r = await retryBusy(() => fs.promises.readFile('./a.txt', 'utf8'), { tries: 3 })
 *
 */
async function retryBusy(fun, opt = {}) {

    //check
    if (!isfun(fun)) {
        return Promise.reject('fun must be a function')
    }

    //tries, delayMs: 執行參數, 無效採預設(K3); tries 不用 use 'count'(上限 4294967295), 安全整數範圍內之正整數皆照用, 同修前(ispint)與 pmRetry 之 maxAttempts
    let rd = getOptReader('w-md2docx retryBusy', opt)
    let tries = rd.int('tries', 6, { min: 1 }, 'a positive integer')
    let delayMs = rd.num('delayMs', 400, { gt: 0, max: 2147483647 }, 'a positive number of milliseconds')

    return pmRetry(() => fun(), {
        maxAttempts: tries,
        delayMs,
        shouldRetry: (r) => {
            let code = get(r, 'reason.code', '')
            return r.status === 'rejected' && (code === 'EBUSY' || code === 'EPERM' || code === 'EACCES')
        },
    })
}


//runWordOne: docx 轉檔須逐一序列化(wsemi pmKeyMutex, 整個行程共用一條佇列)
//why: 底層係調用本機 Word(win32com)進行轉檔, 同時執行多份會相互干擾(共用 Word 實例、模板檔遭鎖定),
//     故不論同時進來幾個請求, docx 階段一律排隊逐一執行; md 轉 html 為純 JS 不受此限
let runWordOne = pmKeyMutex()
let nQueue = 0

//msgQueueTimeout: 等候Word逾opt.queueTimeoutMs而未開始者之固定訊息
let msgQueueTimeout = 'the conversion did not start in time'


//readQueueTimeoutMs: 由選項讀取器rd讀queueTimeoutMs(執行參數: 1至2147483647之整數毫秒, 數字字串亦可), 未給或非預期之輸入為null(不限等候)
//  cvMdTo、cvMdToDocx、addDocxToc、runExclusive共用
function readQueueTimeoutMs(rd) {
    return rd.int('queueTimeoutMs', null, { use: 'timer', min: 1 }, 'an integer of milliseconds from 1 to 2147483647')
}


/**
 * 將函數排入Word轉檔佇列並逐一執行
 *
 * 底層係調用本機Word(win32com)轉檔，同時執行多份會相互干擾，故docx階段一律排隊逐一執行；前一件不論成敗均續行下一件。佇列為整個行程共用。
 *
 * @param {Function} fun 輸入欲執行之函數，可回傳Promise
 * @param {Object} [opt={}] 輸入設定物件，預設{}
 * @param {Integer} [opt.queueTimeoutMs=null] 輸入等候開始之時限毫秒數，1至2147483647之整數(數字字串亦可)，逾時未輪到者reject且fun永不執行，已開始者不受限；未給或非預期之輸入為不限等候，預設null
 * @returns {Promise} 回傳Promise，resolve回傳fun之結果，reject回傳fun之錯誤；fun非函數時reject字串'fun must be a function'，等候逾時者reject字串'the conversion did not start in time'
 * @example
 *
 * let r = await runExclusive(() => WHtml2docx('./a.html', './a.docx'))
 *
 */
function runExclusive(fun, opt = {}) {

    //check
    if (!isfun(fun)) {
        return Promise.reject('fun must be a function')
    }

    //queueTimeoutMs
    let queueTimeoutMs = readQueueTimeoutMs(getOptReader('w-md2docx runExclusive', opt))

    let started = false
    nQueue++
    return runWordOne('word', () => {
        started = true
        return fun()
    }, queueTimeoutMs === null ? {} : { waitMs: queueTimeoutMs })
        .catch((err) => Promise.reject(started ? err : msgQueueTimeout)) //未開始而被拒者只有等候逾時; 不比對'exceeded waitMs', 因fun自己也可能以同一字串失敗
        .finally(() => {
            nQueue--
        })
}


/**
 * 取當前排隊中(含執行中)之docx轉檔數，等候逾時者於reject時即不計
 *
 * @returns {Integer} 回傳排隊數整數
 * @example
 *
 * console.log(getQueueSize())
 * // => 0
 *
 */
function getQueueSize() {
    return nQueue
}


//fnExe: w-html2docx 之轉檔器檔名(其 bin/manifest.json 之 name)
let fnExe = 'htmlToDocx.exe'

//maxBytesRead: fs.readFileSync 讀入單一檔案之上限(2 GiB - 1 位元組), 超過即 ERR_FS_FILE_TOO_LARGE
let maxBytesRead = 2 ** 31 - 1

//maxCharsB64: 回傳內容以 base64 置於單一 JSON 字串, 該字串受 V8 字串長度上限(constants.MAX_STRING_LENGTH)限制,
//  另預留 1 MiB 給 JSON 外殼與其他欄位(名稱、檔名、keepCaption 與 toc 之結果等)
let maxCharsB64 = constants.MAX_STRING_LENGTH - 1024 * 1024


/**
 * 檢查本機是否具備docx轉檔條件
 *
 * ready僅以作業系統為Windows判定，不以轉檔器是否存在為條件：exeFound為false代表轉檔器目前尚未備妥(不在w-html2docx之快取內)，將於首次轉檔時由w-html2docx取得，並非不可用。
 *
 * exeFound與exePath以w-html2docx之ensureBins({offline:true,mirror:''})判斷：只看快取、不連網、不用鏡像，快取命中者亦校驗SHA-256與大小，故不會下載；校驗不符之快取檔會被其刪除。
 *
 * 他程序正取得(下載)轉檔器而持有跨程序取得鎖時，ensureBins於快取未命中時會等候該鎖(至多一個取得預算，可達十餘分鐘)；本函數不等候該下載：依ensureBins之onProgress通知(step為wait，即開始等候他程序持有之鎖)立即回傳exeFound為false、exePath為空字串、exeDownloading為true，其餘欄位照給。此時exeFound為false並非缺檔，待他程序取得完成後再呼叫即反映快取現況。
 * 行程內同一時間只有一個探測(進行中者共用，不因每次呼叫另起一個等候者)；背景之等候於他程序釋放鎖或逾其預算後自行結束，結果丟棄(下次呼叫另起新探測)。
 *
 * 注意：不得作為轉檔前之守門。查無不代表無法轉檔——w-html2docx於轉檔當下會取得缺少之轉檔器，上層以此攔截會使該機制永遠不被執行；亦僅代表環境條件成立，不代表轉檔器可取得或Word確實可被調用，後二者須實際轉一份小檔驗證。
 *
 * @returns {Promise} 回傳Promise，resolve回傳狀態物件{platform,isWindows,cwd,exePath,exeFound,exeDownloading,ready}，exePath與exeFound為轉檔器在快取內之位置與是否已備妥，exeDownloading為他程序是否正取得轉檔器(診斷用)
 * @example
 *
 * console.log(await checkDocxReady())
 * // => { platform: 'win32', isWindows: true, cwd: '...', exePath: 'C:\\proj\\node_modules\\w-html2docx\\bin-cache\\b9d244e2…\\htmlToDocx.exe', exeFound: true, exeDownloading: false, ready: true }
 *
 */
async function checkDocxReady() {
    if (binProbe === null) {
        binProbe = startBinProbe()
    }
    let rb = await Promise.race([binProbe.pmDone, binProbe.pmWait])
    let isWindows = process.platform === 'win32'
    return {
        platform: process.platform,
        isWindows,
        cwd: path.resolve(),
        exePath: rb.exePath,
        exeFound: rb.exePath !== '',
        exeDownloading: rb.exeDownloading,
        ready: isWindows,
    }
}


//binProbe: 行程內進行中之轉檔器快取探測({ pmDone, pmWait }, 見 startBinProbe), 無進行中者為 null
//  同一時間只有一個: 進行中者之 onProgress 只通知最先呼叫者(wsemi 對來源設定相同之併發呼叫共用同一次取得), 後來者另行呼叫 ensureBins 會共用該次取得而收不到通知, 故由本層保存「是否已進入等候」之狀態供所有呼叫共用
let binProbe = null


//startBinProbe: 起一次轉檔器快取探測(ensureBins 離線、不用鏡像)
//  pmDone: 探測落定時 resolve { exePath, exeDownloading: false }(任何失敗皆為 exePath ''; 落定時同步清除 binProbe, 故其後之呼叫另起新探測)
//  pmWait: ensureBins 通知開始等候他程序持有之鎖(onProgress 之 step 為 wait)時 resolve { exePath: '', exeDownloading: true }; 探測落定而未曾等候者永不 resolve
//  背景之等候由 ensureBins 自身之預算上限收尾(他程序釋放鎖或逾預算), 不由本層另設計時器; 不讀鎖檔、不推算快取位置(規則 R-DIAG-2)
function startBinProbe() {
    let probe = { pmDone: null, pmWait: null }
    let onWait = null
    probe.pmWait = new Promise((resolve) => {
        onWait = resolve
    })
    let fin = (exePath) => {
        if (binProbe === probe) {
            binProbe = null
        }
        return { exePath, exeDownloading: false }
    }
    probe.pmDone = (async () => {
        return await WHtml2docx.ensureBins({
            offline: true,
            mirror: '',
            onProgress: (ev) => {
                if (get(ev, 'step') === 'wait') {
                    onWait({ exePath: '', exeDownloading: true })
                }
            },
        })
    })()
        .then((r) => {
            return fin(isestr(get(r, [fnExe])) ? r[fnExe] : '')
        })
        .catch(() => {
            //未備妥(E_OFFLINE_MISSING)或清單、校驗等其他失敗, 診斷上一律視為未備妥
            return fin('')
        })
    return probe
}


/**
 * 確認單一檔案可由fs.readFileSync一次讀入
 *
 * fs.readFileSync讀入單一檔案有2 GiB-1位元組之上限，超過即拋出ERR_FS_FILE_TOO_LARGE(訊息未指出是哪個檔)；此處於讀檔前以檔案大小檢查，超過時拋出指出原因之錯誤。
 *
 * @param {String} fp 輸入檔案位置字串
 * @param {String} what 輸入檔案種類說明字串，用於錯誤訊息開頭，如'docx'
 * @example
 *
 * assertReadable('./report.docx', 'docx')
 * // => 超過2 GiB-1位元組時拋出Error: docx is too large to be read into memory in one piece (2147483648 bytes, over the limit of 2147483647 bytes = 2 GiB)
 *
 */
function assertReadable(fp, what) {
    let size = fs.statSync(fp).size
    if (size > maxBytesRead) {
        throw new Error(`${what} is too large to be read into memory in one piece (${size} bytes, over the limit of ${maxBytesRead} bytes = 2 GiB)`)
    }
}


/**
 * 確認各檔轉為base64後可合併置於單一JSON字串回傳
 *
 * 回傳內容(docx、html)以base64置於JSON字串，字串長度有上限(V8，並預留1 MiB給JSON外殼)；各檔base64字元數(每3位元組4字元，含進位)合計超過時拋出指出原因之錯誤，使呼叫端於讀檔與轉base64前即得到明確訊息，而非ERR_STRING_TOO_LONG。
 *
 * @param {Object} sizes 輸入各檔大小物件，格式{名稱:位元組數}，如{docx:409114973,html:3200}
 * @example
 *
 * assertB64Fit({ docx: 409114973 })
 * // => 拋出Error: the result is too large to be returned as base64 in one JSON string: docx 409114973 bytes (545486632 chars of base64 in total), over the limit of 535822312 chars (about 401866734 bytes of files in total)
 *
 */
function assertB64Fit(sizes) {
    let ks = Object.keys(sizes)
    let nChars = 0
    for (let k of ks) {
        nChars += 4 * Math.ceil(sizes[k] / 3)
    }
    if (nChars > maxCharsB64) {
        let cSizes = ks.map((k) => `${k} ${sizes[k]} bytes`).join(', ')
        throw new Error(`the result is too large to be returned as base64 in one JSON string: ${cSizes} (${nChars} chars of base64 in total), over the limit of ${maxCharsB64} chars (about ${Math.floor(maxCharsB64 / 4) * 3} bytes of files in total)`)
    }
}


/**
 * 將設定物件內之路徑鍵改為絕對路徑，使相對路徑於呼叫當時依工作目錄定案，其後改變工作目錄者不受影響
 *
 * 只處理自有屬性，原型上之同名鍵不採用；不是字串、空字串與全空白者不改，交由使用該設定之套件判定。
 *
 * @param {Object} o 輸入設定物件，就地改寫
 * @param {String} key 輸入路徑鍵名字串
 * @returns {Object} 回傳同一設定物件
 * @example
 *
 * console.log(fixPath({ fpInTemp: 'a.docx' }, 'fpInTemp'))
 * // => { fpInTemp: 'C:\\work\\a.docx' }
 *
 */
function fixPath(o, key) {
    if (Object.hasOwn(o, key) && isstr(o[key]) && o[key].trim() !== '') {
        o[key] = path.resolve(o[key])
    }
    return o
}


/**
 * 取安全檔名主體
 *
 * 移除路徑成分、常見副檔名與開頭點號後，以wsemi之sanitizeFileName轉為Windows可用之檔名，避免路徑穿越與寫檔失敗：非法字元與控制字元各換為'_'，結尾之點與空格移除，Windows保留裝置名(如CON、NUL、COM1)前加'_'，超過120個碼位者截短(以Unicode碼位計，由多個碼位組成之表情符號或組合字元以多個計，放不下者整個略去而不於其間截斷；最後一個點起之部分視為副檔名而儘量保留，故含點之長檔名所刪者為點之前之文字)；無效輸入回傳'output'。
 *
 * @param {String} name 輸入檔名字串
 * @returns {String} 回傳安全檔名主體字串
 * @example
 *
 * console.log(toSafeName('../report/報告R00.01.md'))
 * // => '報告R00.01'
 *
 * console.log(toSafeName('CON'))
 * // => '_CON'
 *
 * console.log(toSafeName(''))
 * // => 'output'
 *
 */
function toSafeName(name) {
    let s = isstr(name) ? name.trim() : ''
    s = path.basename(s) //去除任何路徑成分
    s = s.replace(/\.(md|markdown|html|htm|docx)$/i, '') //去除常見副檔名
    s = s.replace(/^\.+/, '').trim() //去除開頭點號(避免隱藏檔與相對路徑)
    return sanitizeFileName(s, { def: 'output', maxLength: 120 })
}


//checkAssetPath: 單一相對路徑之落點檢查, name 為訊息用之參數名稱(程式常數)
//why: 路徑可能來自外部輸入, 以 wsemi isPathInside 判定落於作業夾內(同前綴之兄弟資料夾、作業夾本身皆不放行); 訊息不帶輸入值(dspec V20)
function checkAssetPath(dirJob, rp, name) {

    //拒絕絕對路徑(含磁碟機代號與 UNC)
    if (/^[a-zA-Z]:/.test(rp) || rp.startsWith('/') || rp.startsWith('//')) {
        throw new Error(`invalid ${name}: must be a relative path`)
    }

    //落點檢查
    let fp = path.resolve(dirJob, rp)
    if (!isPathInside(dirJob, fp)) {
        throw new Error(`invalid ${name}: must be inside the working folder`)
    }

    //各層名稱須為Windows之其他程式開得了、刪得掉者(保留裝置名、以點或空格結尾、含冒號等字元者不行): 否則寫得出而轉檔端讀不到, 作業夾亦清不掉
    let msg = chkPath(rp, name, { winName: true, platform: 'win32' })
    if (msg !== '') {
        throw new Error(msg)
    }

    return fp
}


//resolveAssetPathsCore: 同 resolveAssetPaths, name 為訊息用之參數名稱(如 'asset.path'、'assets[0].path')
function resolveAssetPathsCore(dirJob, p, name) {

    //raw, 前後空白照原樣(轉檔器以md內之原字串取圖, 移除者即取不到); 全空白視為空
    if (!isstr(p) || p.trim() === '') {
        throw new Error(`invalid ${name}: must be a non-empty string`)
    }
    let raw = p.replace(/\\/g, '/')

    //解碼; 非法 percent 序列則視為未編碼
    let dec = raw
    try {
        dec = decodeURIComponent(raw)
    }
    catch (err) {
        dec = raw
    }

    let rps = (raw === dec) ? [raw] : [raw, dec]
    return rps.map((rp) => checkAssetPath(dirJob, rp, name))
}


/**
 * 解析資產之相對路徑並防護路徑穿越
 *
 * md內之圖片路徑可能為URL編碼(中文或空白)，而轉檔器係以md內之原字串組路徑取圖；故原字串與解碼後字串不同時回傳兩者，供呼叫端寫入同一內容確保圖片必能被解析。
 *
 * 路徑照原樣使用，開頭之空白為檔名之一部分，不移除。
 *
 * 無效時拋出Error，訊息不帶輸入值：非字串、空字串或全空白為'invalid asset.path: must be a non-empty string'，絕對路徑(磁碟機代號、根、UNC)為'invalid asset.path: must be a relative path'，落於工作資料夾外(含編碼之穿越、同前綴之兄弟資料夾)為'invalid asset.path: must be inside the working folder'，任一層名稱為Windows保留裝置名(如con)、以點或空格結尾者為'invalid asset.path: must not contain a name that is reserved on Windows or ends with a dot or space'(他程式開不了也刪不掉)。名稱之規則以Windows為準，於各作業系統皆同；名稱含控制字元或<>:"|?*者亦拒絕，最末段為'invalid asset.path: must not contain a name with control characters or <>:"|?*'，上層資料夾為'invalid asset.path: must not contain a parent folder name with control characters or <>:"|?*'。
 *
 * @param {String} dirJob 輸入工作資料夾位置字串
 * @param {String} p 輸入資產相對路徑字串
 * @returns {Array} 回傳實際寫入之絕對路徑陣列
 * @example
 *
 * console.log(resolveAssetPaths('C:\\job', 'pics/%E5%9C%96.png'))
 * // => [ 'C:\\job\\pics\\%E5%9C%96.png', 'C:\\job\\pics\\圖.png' ]
 *
 */
function resolveAssetPaths(dirJob, p) {
    return resolveAssetPathsCore(dirJob, p, 'asset.path')
}


/**
 * 將夾帶之資產(圖片等)還原至工作資料夾
 *
 * 使md內之相對路徑得以解析；base64容許data URI形式。全部資產之路徑與內容檢查通過後才開始寫檔(任一無效即不寫任何檔)。
 *
 * 無效時拋出Error，訊息帶資產之索引而不帶輸入值：路徑同resolveAssetPaths(參數名稱為'assets[i].path')；base64(或contentBase64)非字串、去除data URI前綴後為空、或非合法base64字串(wsemi之isb64，不容許空白與換行)時為'invalid assets[i].base64: must be a non-empty base64 string'。檢查通過而寫不成檔案者(如與另一資產之資料夾同名)為'invalid assets[i].path: must be a path that can be written as a file'，此時先寫之資產已在工作資料夾內。
 *
 * @param {String} dirJob 輸入工作資料夾位置字串
 * @param {Array} assets 輸入資產陣列，格式[{path,base64}]，亦接受contentBase64欄位
 * @returns {Integer} 回傳寫入之資產數整數
 * @example
 *
 * let n = writeAssets('C:\\job', [{ path: 'pics/圖.png', base64: '…' }])
 * // => 1
 *
 */
function writeAssets(dirJob, assets) {
    if (!isarr(assets)) {
        return 0
    }

    //先檢查全部資產, 通過後才寫檔
    let items = assets.map((v, i) => {
        let fps = resolveAssetPathsCore(dirJob, get(v, 'path', ''), `assets[${i}].path`)
        let b64 = get(v, 'base64', '')
        if (!isestr(b64)) {
            b64 = get(v, 'contentBase64', '')
        }
        b64 = stripDataUri(b64) //容許 data URI 形式
        if (!isestr(b64) || !isb64(b64)) {
            throw new Error(`invalid assets[${i}].base64: must be a non-empty base64 string`)
        }
        return { fps, buf: Buffer.from(b64, 'base64') }
    })

    for (let [i, { fps, buf }] of items.entries()) {
        for (let fp of fps) {
            try {
                fs.mkdirSync(path.dirname(fp), { recursive: true })
                fs.writeFileSync(fp, buf)
            }
            catch (err) {
                //如與另一資產之資料夾同名、名稱含不可用之字元; 原訊息含本機路徑故不傳出
                throw new Error(`invalid assets[${i}].path: must be a path that can be written as a file`)
            }
        }
    }
    return items.length
}


//工作資料夾內本套件自己寫出之兩類項目, 其命名之產生(genJobName、genFpTmpl)與辨認(kindOfWorkName)集中於此, 改名時須一併改
//  作業夾: job_<16個英數>
//  暫存模板: tmpl_<pid>.<8個英數>.docx, 為wsemi genTmpFilePath之格式
//  兩類於1.0.90(含)以前皆為<前綴><毫秒時戳>_<1至6個小寫英數>, 舊版留下者仍須認得


//genJobName: 產生作業夾之名稱
function genJobName() {
    return `job_${genID(16)}`
}


//genFpTmpl: 產生暫存模板之絕對路徑(不建檔)
function genFpTmpl(dirWork) {
    return genTmpFilePath('docx', { prefix: 'tmpl_', fd: dirWork })
}


//kindOfWorkName: 依名稱全文辨認, 作業夾為'job', 暫存模板為'tmpl', 其餘為''
//why: 只比前綴會把使用者自己之檔案與資料夾(如 tmpl_company.docx)當成本套件所留而刪除, 無法復原
function kindOfWorkName(fn) {
    if (/^job_(?:[0-9A-Za-z]{16}|\d{13}_[0-9a-z]{1,6})$/.test(fn)) {
        return 'job'
    }
    if (/^tmpl_(?:\d+\.[0-9A-Za-z]{8}|\d{13}_[0-9a-z]{1,6})\.docx$/.test(fn)) {
        return 'tmpl'
    }
    return ''
}


//msNewest: 取檔案, 或資料夾與其內各項目, 最新之修改時刻(Unix毫秒); 連結只看其自身; 任一項讀不到時間者拋錯
//why: 對既有之檔寫入不會更新所在資料夾之修改時間, 只看資料夾會誤判使用中之作業夾為逾時
function msNewest(fp) {
    let st = fs.lstatSync(fp)
    let fns = st.isDirectory() ? fs.readdirSync(fp) : []
    return fns.reduce((ms, fn) => Math.max(ms, msNewest(path.join(fp, fn))), st.mtimeMs)
}


/**
 * 清除工作資料夾內逾時未刪之作業夾與暫存模板
 *
 * 只刪本套件自己寫出之名稱與種類：作業夾為名稱全文符合'job_<16個英數>'之資料夾，暫存模板為名稱全文符合'tmpl_<pid>.<8個英數>.docx'之一般檔案，1.0.90(含)以前之命名('job_<毫秒時戳>_<1至6個小寫英數>'與'tmpl_<毫秒時戳>_<1至6個小寫英數>.docx')亦認得；其餘不論名稱多相近、放了多久，一律不動。兩類依同一msAge判定，作業夾以其自身與其內各項目最新之修改時間計，任一項讀不到時間者不刪。
 *
 * 名稱相符之連結依其自身之時間判定，只刪連結而不動其目標；作業夾內之連結亦同。工作資料夾本身可以是連結，不存在時自動建立。msAge決定刪除時機，給了而無效時拋錯而不刪除(dspec K3例外之鍵)。工作資料夾無法建立或列出時拋錯，個別項目刪不掉者略過，留待其後之清理(其內已刪去部分內容者時間會更新，約再過msAge才刪)。
 *
 * 轉檔服務於啟動時與其後每小時呼叫本函數；直接呼叫cvMdTo而沒有起服務者，行程被強制結束時留下之作業夾不會自動清除，可自行呼叫本函數。
 *
 * @param {String} dirWork 輸入工作資料夾位置字串
 * @param {Object} [opt={}] 輸入設定物件，預設{}
 * @param {Number} [opt.msAge=21600000] 輸入視為逾時之毫秒數正數(數字字串亦可)，給了而非正數(0、負數、Infinity、'0x10'、非數字等)時同步拋出Error('invalid opt.msAge: must be a positive number of milliseconds')，opt給了而非一般物件時拋出Error('invalid opt: must be a readable object')，預設6小時(21600000)
 * @returns {Integer} 回傳刪除之作業夾與暫存模板合計數整數
 * @example
 *
 * let n = cleanWorkDir('./tmp', { msAge: 3600 * 1000 })
 * // => 2
 *
 */
function cleanWorkDir(dirWork, opt = {}) {

    //msAge: 決定刪除時機, 給了而無效即拋錯(K3例外), 先於任何檔案操作讀取
    let rd = getOptReader('w-md2docx cleanWorkDir', opt)
    let msAge = rd.strictNum('msAge', 6 * 3600 * 1000, { use: 'positive' }, 'a positive number of milliseconds')

    //check
    if (!isestr(dirWork)) {
        return 0
    }

    if (!fsIsFolder(dirWork, { followLink: true })) { //工作夾本身可以是連結(如連到他磁碟)
        fs.mkdirSync(dirWork, { recursive: true })
        return 0
    }
    let n = 0
    let msNow = Date.now()
    for (let fn of fs.readdirSync(dirWork)) {
        let kind = kindOfWorkName(fn)
        if (kind === '') {
            continue
        }
        let fp = path.resolve(dirWork, fn)
        try {
            let st = fs.lstatSync(fp) //不跟進連結: 連結依自己之時間判定, 目標已不存在者亦可刪除
            let isOurs = st.isSymbolicLink() || (kind === 'job' ? st.isDirectory() : st.isFile())
            if (isOurs && msNow - msNewest(fp) > msAge) {
                fs.rmSync(fp, { recursive: true, force: true })
                n++
            }
        }
        catch (err) {
            //忽略無法處理者
        }
    }
    return n
}


/**
 * 轉譯資產缺漏之錯誤訊息
 *
 * 處理下列兩類，其餘訊息原樣回傳：
 *
 * 一、缺圖：w-md2html於md引用之圖片不存在時reject「N image file(s) do not exist:」後逐行列出缺圖之絕對路徑(含內部工作夾路徑)，此處改為可行動之提示並隱去工作路徑，缺1個或多個各依單複數。給了dirJob者只移除該作業夾之前綴，任一個不在該作業夾內(如md內寫絕對路徑)即整則訊息原樣回傳，含完整路徑，路徑內另有job_開頭之資料夾者亦同。未給dirJob者以路徑內之job_開頭資料夾為作業夾，任一個不含該段即原樣回傳。
 *
 * 二、Word解析不到之圖：w-html2docx每行列出之「unresolved linked picture: <來源>」逐行各自處理。給了dirJob而來源在該作業夾內者只移除該作業夾之前綴；Word回報之來源寫法可能與dirJob不同，故比對時不分大小寫。不在其內或未給dirJob者，本機路徑移除至其內之job_開頭資料夾為止，不含該段者與網址原樣。
 *
 * 兩類於給了dirJob而路徑在其內時，其上層或其下另有job_開頭之資料夾者皆不受影響。
 *
 * @param {String} msg 輸入原始錯誤訊息字串
 * @param {String} [dirJob=''] 輸入本次作業夾之絕對路徑字串，預設''
 * @returns {String} 回傳轉譯後錯誤訊息字串
 * @example
 *
 * console.log(transErrAsset('1 image file(s) do not exist:\nC:/tmp/job_1/pics/a.png'))
 * // => 'Failed to convert md to html: the referenced file (pics/a.png) does not exist, please make sure it is included in assets'
 *
 * console.log(transErrAsset('1 image file(s) do not exist:\nC:/job_app/w/job_1/pics/a.png', 'C:/job_app/w/job_1'))
 * // => 'Failed to convert md to html: the referenced file (pics/a.png) does not exist, please make sure it is included in assets'
 *
 */
function transErrAsset(msg, dirJob = '') {
    if (!isstr(msg)) {
        return toErrText(msg)
    }

    //pre: 作業夾之前綴(含其後之'/', 使名稱只有開頭相同之另一資料夾不算在內), 未給dirJob為空字串
    let pre = isestr(dirJob) ? `${dirJob.replace(/\\/g, '/')}/` : ''

    let mt = msg.match(/\d+ image file\(s\) do not exist:\r?\n([\s\S]*)$/)
    if (mt) {
        let rps = []
        for (let line of mt[1].split(/\r?\n/)) {
            if (line.trim() === '') {
                continue
            }
            let fp = line.replace(/\\/g, '/')
            if (pre !== '') {
                if (!fp.startsWith(pre)) {
                    return msg
                }
                rps.push(fp.slice(pre.length))
                continue
            }
            let m = fp.match(/job_[^/]+\/(.+)$/)
            if (!m) {
                return msg
            }
            rps.push(m[1])
        }
        if (rps.length === 1) {
            return `Failed to convert md to html: the referenced file (${rps[0]}) does not exist, please make sure it is included in assets`
        }
        if (rps.length > 1) {
            return `Failed to convert md to html: the referenced files (${rps.join(', ')}) do not exist, please make sure they are included in assets`
        }
    }
    return msg.replace(/(unresolved linked picture: )([^\r\n]+)/g, (all, label, src) => {
        let fp = src.replace(/\\/g, '/')
        if (pre !== '' && fp.slice(0, pre.length).toLowerCase() === pre.toLowerCase()) {
            return `${label}${fp.slice(pre.length)}`
        }
        let m = fp.match(/^[A-Za-z]:\/[\s\S]*?job_[^/]+\/([\s\S]+)$/) //src內沒有換行
        return m ? `${label}${m[1]}` : all
    })
}


/**
 * 整理服務端請求之開關或設定物件
 *
 * 值為true或字串'true'時回傳true；為物件時回傳移除omit所列鍵後之複本；其餘回傳false。供toc、keepCaption等「true或設定物件」型之請求參數共用。
 *
 * @param {*} v 輸入請求之值
 * @param {Array} [omit=[]] 輸入不由請求端決定而須移除之鍵陣列，預設[]
 * @returns {Boolean|Object} 回傳false、true或設定物件
 * @example
 *
 * console.log(normReqOpt('true'))
 * // => true
 *
 * console.log(normReqOpt({ a: 1, b: 2 }, ['b']))
 * // => { a: 1 }
 *
 */
function normReqOpt(v, omit = []) {
    if (v === true || v === 'true') {
        return true
    }
    if (isPlainObj(v)) {
        return getOptReader('w-md2docx normReqOpt', v).rest(isarr(omit) ? omit : [])
    }
    return false
}


/**
 * 整理服務端請求之目錄設定
 *
 * 同normReqOpt，另移除timeoutMs與queueTimeoutMs：Word更新之逾時與等候Word之時限屬服務端資源控管，由服務端決定；時限過短會中斷Word更新而留下WINWORD行程。
 *
 * @param {*} toc 輸入請求之toc
 * @returns {Boolean|Object} 回傳false、true或設定物件
 * @example
 *
 * console.log(normTocReq({ maxLevels: 2, timeoutMs: 1, queueTimeoutMs: 1 }))
 * // => { maxLevels: 2 }
 *
 */
function normTocReq(toc) {
    return normReqOpt(toc, ['timeoutMs', 'queueTimeoutMs'])
}


/**
 * 整理服務端請求之圖名表名同頁設定
 *
 * 同normReqOpt，回傳false、true或設定物件之複本。
 *
 * @param {*} keepCaption 輸入請求之keepCaption
 * @returns {Boolean|Object} 回傳false、true或設定物件
 * @example
 *
 * console.log(normKeepReq({ labels: { fig: 'Figure', tab: 'Table' } }))
 * // => { labels: { fig: 'Figure', tab: 'Table' } }
 *
 */
function normKeepReq(keepCaption) {
    return normReqOpt(keepCaption)
}


//pickReqKeys: 自一般物件 v 取 keys 所列之自有屬性成新物件(以 wsemi getOptReader 之 rd.read 讀取: 只讀自有屬性、每鍵一次, 讀取拋錯與值為 undefined 者略過, null 保留); 非一般物件回 {}; 不改動 v
function pickReqKeys(v, keys) {
    let o = {}
    let rd = getOptReader('w-md2docx request', v)
    if (rd.opt !== 'object') {
        return o
    }
    for (let k of keys) {
        let x = rd.read(k)
        if (x === undefined) {
            continue
        }
        o[k] = x
    }
    return o
}


/**
 * 整理服務端請求之optMd2html
 *
 * 只取排版類白名單鍵(見檔頭keysMd2htmlReq與各鍵理由)之自有屬性成新物件，其餘鍵(htmlTemp、imgConvertToBase64、函數類與未列之鍵)一律忽略而不拒收；非一般物件回傳{}；不改動輸入。
 *
 * @param {*} v 輸入請求之optMd2html
 * @returns {Object} 回傳只含白名單鍵之設定物件
 * @example
 *
 * console.log(normMd2htmlReq({ tableBorderColor: '#333', htmlTemp: '<html>…' }))
 * // => { tableBorderColor: '#333' }
 *
 */
function normMd2htmlReq(v) {
    return pickReqKeys(v, keysMd2htmlReq)
}


/**
 * 整理服務端請求之optHtml2docx
 *
 * 只取排版類白名單鍵(見檔頭keysHtml2docxReq與各鍵理由)之自有屬性成新物件，其餘鍵(fpInTemp、timeout、saveRetryCount、saveRetryInterval與未列之鍵)一律忽略而不拒收；非一般物件回傳{}；不改動輸入。
 *
 * @param {*} v 輸入請求之optHtml2docx
 * @returns {Object} 回傳只含白名單鍵之設定物件
 * @example
 *
 * console.log(normHtml2docxReq({ imgRatioWidthMax: 0.8, timeout: 1 }))
 * // => { imgRatioWidthMax: 0.8 }
 *
 */
function normHtml2docxReq(v) {
    return pickReqKeys(v, keysHtml2docxReq)
}


export {
    mimeHtml,
    mimeDocx,
    isImgFdLimit,
    descImgFdLimit,
    toErrText,
    snapOpt,
    snapDeep,
    readSwitchOpt,
    stripDataUri,
    chkOutsApart,
    stageOfFail,
    retryBusy,
    msgQueueTimeout,
    readQueueTimeoutMs,
    runExclusive,
    getQueueSize,
    checkDocxReady,
    assertReadable,
    assertB64Fit,
    fixPath,
    toSafeName,
    resolveAssetPaths,
    writeAssets,
    genJobName,
    genFpTmpl,
    kindOfWorkName,
    cleanWorkDir,
    transErrAsset,
    normReqOpt,
    normTocReq,
    normKeepReq,
    keysMd2htmlReq,
    keysHtml2docxReq,
    normMd2htmlReq,
    normHtml2docxReq
}
