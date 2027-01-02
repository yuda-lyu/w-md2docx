import fs from 'fs'
import os from 'os'
import path from 'path'
import { fileURLToPath } from 'url'
import { execFile } from 'child_process'
import get from 'lodash-es/get.js'
import isErr from 'wsemi/src/isErr.mjs'
import isstr from 'wsemi/src/isstr.mjs'
import isestr from 'wsemi/src/isestr.mjs'
import isbol from 'wsemi/src/isbol.mjs'
import isobj from 'wsemi/src/isobj.mjs'
import isb64 from 'wsemi/src/isb64.mjs'
import chkPath from 'wsemi/src/chkPath.mjs'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import getDiag from 'wsemi/src/getDiag.mjs'
import encodeRfc5987 from 'wsemi/src/encodeRfc5987.mjs'
import fsIsFile from 'wsemi/src/fsIsFile.mjs'
import fsIsFolder from 'wsemi/src/fsIsFolder.mjs'
import Hapi from '@hapi/hapi'
import createServGate from 'w-serv-gate/src/createServGate.mjs'
import { hasBannedFields } from 'w-html2docx/src/docxFields.mjs'
import cvMdTo from './cvMdTo.mjs'
import chkDocxRels from './docxExtRels.mjs'
import { toErrText, stageOfFail, msgQueueTimeout, checkDocxReady, getQueueSize, genFpTmpl, cleanWorkDir, stripDataUri, normTocReq, normKeepReq, normMd2htmlReq, normHtml2docxReq } from './utils.mjs'


//fdSelf (場景B: 內建模板隨模組所在資料夾, 不依啟動時之相對路徑漂移)
let fdSelf = path.dirname(fileURLToPath(import.meta.url))


//受理與等候上限、Word時限之預設(避免單一服務被大量請求占滿)
//  一件約6至13秒, 20件以每件15秒計為300秒; 請求不帶toc時至多等候一次, 300秒小於rmApiClient.cvMdTo之預設逾時600秒, 請求端看得到原因而不是自己先逾時
//  30分鐘與addDocxToc之timeoutMs預設相同, 720張圖之實測為417秒
let defMaxQueue = 20
let defQueueTimeoutMs = 300000
let defWordTimeoutMs = 1800000


//getWinwordCount: 取當前 WINWORD 行程數(診斷用), 查詢進行中者共用同一次, 不因同時之健檢各起一個 tasklist
//why: 殘留之 WINWORD 行程會鎖檔並使後續轉檔失敗, 健檢時一併呈現供判斷
let pmWinword = null
function getWinwordCount() {
    if (pmWinword === null) {
        pmWinword = queryWinwordCount().finally(() => {
            pmWinword = null
        })
    }
    return pmWinword
}


//queryWinwordCount: 以 tasklist 查詢一次 WINWORD 行程數, 非 Windows 或查詢失敗(含起子行程即拋錯)為 -1
function queryWinwordCount() {
    return new Promise((resolve) => {
        if (process.platform !== 'win32') {
            resolve(-1)
            return
        }
        try {
            execFile('tasklist', ['/FI', 'IMAGENAME eq WINWORD.EXE', '/NH'], { windowsHide: true, timeout: 8000 }, (err, stdout) => {
                if (err) {
                    resolve(-1)
                    return
                }
                let n = (String(stdout).match(/WINWORD\.EXE/gi) || []).length
                resolve(n)
            })
        }
        catch (err) {
            resolve(-1)
        }
    })
}


//toContentDisposition: 組附檔標頭(中文檔名以 RFC5987 之 filename* 提供)
function toContentDisposition(fileName) {
    let ascii = fileName.replace(/[^\x20-\x7E]/g, '_').replace(/"/g, '')
    return `attachment; filename="${ascii}"; filename*=UTF-8''${encodeRfc5987(fileName)}`
}


//isInputError: 判斷是否為輸入面錯誤(回 400, 訊息原樣回傳; 依 dspec V19、V20 訊息只含參數名與說明, 不含輸入值), 其餘視為轉檔或環境錯誤(回 500)
//note: 前綴須與 cvMdTo/utils/本檔之錯誤訊息一致
function isInputError(msg) {
    return /^(md is empty|invalid )/.test(msg)
}


//msgConvertFailed: 轉檔或環境錯誤之固定訊息(詳情只記於服務端日誌, 見opt.logDetail與opt.funLog)
let msgConvertFailed = 'Failed to convert: an error occurred on the conversion service, please see the service log for details'


//msgRefRefused: 請求之md引用工作夾外之資源時之固定訊息(不回顯引用值)
let msgRefRefused = 'invalid md: must not reference resources outside the working folder (images must be files given in assets or data URIs, other resources only data URIs)'


//msgAssetMissing: 資產缺漏之固定訊息, 缺少之檔名另置於回覆之missing
let msgAssetMissing = 'the referenced asset does not exist, please make sure it is included in assets'


//msgDownload: 直接下載只限單一格式
let msgDownload = 'download only supports out of html or docx (single format)'


//msgBusy: 受理已滿之固定訊息
let msgBusy = 'too many conversions are waiting'


//isQueueTimeout: 是否為等候Word逾時(轉docx或更新目錄), 以全文相等辨認, 因轉檔器自己之訊息亦可能含同一段文字
function isQueueTimeout(msg) {
    return msg === `Failed to convert html to docx: ${msgQueueTimeout}` || msg === `Failed to add the TOC: ${msgQueueTimeout}`
}


//getMissing: 由資產缺漏之訊息(見utils之transErrAsset)取各相對檔名, 不是該訊息者為null
//note: 多個時以', '相接, 檔名本身含', '者會被切成兩個
function getMissing(msg) {
    let m = msg.match(/^Failed to convert md to html: the referenced file(s?) \(([\s\S]+)\) do(?:es)? not exist, please make sure (?:it is|they are) included in assets$/)
    if (m === null) {
        return null
    }
    return m[1] === '' ? [m[2]] : m[2].split(', ')
}


//isRefRefused: 是否為w-md2html依imgFdLimit拒絕引用之錯誤(轉html與轉docx路徑之訊息相同, 皆經cvMdTo)
function isRefRefused(msg) {
    return /^Failed to convert md to html: \d+ resource reference\(s\) are not allowed by opt\.imgFdLimit$/.test(msg)
}


//classifyFail: 把轉檔失敗之訊息換成{ kind, status, msg, data }, 前面命中者為準; msg與data會送給請求端, 只放固定文字與可公開之資料
//  結果過大、圖片過大之訊息只含個數與大小, 原樣回傳; 不在其列者一律為固定訊息, kind依失敗之階段
function classifyFail(msg) {
    if (msg === msgBusy) {
        return { kind: 'busy', status: 503, msg: msgBusy }
    }
    if (isQueueTimeout(msg)) {
        return { kind: 'queueTimeout', status: 503, msg: msgQueueTimeout }
    }
    if (isRefRefused(msg)) {
        return { kind: 'refRefused', status: 400, msg: msgRefRefused }
    }
    if (isInputError(msg)) {
        return { kind: 'badInput', status: 400, msg }
    }
    let missing = getMissing(msg)
    if (missing !== null) {
        return { kind: 'assetMissing', status: 500, msg: msgAssetMissing, data: { missing } }
    }
    if (/^the result is too large to be returned as base64 in one JSON string: /.test(msg)) {
        return { kind: 'resultTooLarge', status: 500, msg }
    }
    if (/^Failed to convert md to html: images are too large to embed as base64 /.test(msg)) {
        return { kind: 'imagesTooLarge', status: 500, msg }
    }
    let stage = stageOfFail(msg)
    return { kind: `${stage === 'other' ? 'convert' : stage}Failed`, status: 500, msg: msgConvertFailed }
}


/**
 * 建立並啟動Markdown轉Html/Docx之API服務
 *
 * 以hapi提供三個端點：GET /api/health(健康檢查與環境狀態)、GET /api/selftest(實跑一次最小轉檔驗證本機Word可用)、POST /api/convert(轉檔主端點，JSON參數同cvMdTo，另可用templateName指定服務端模板或templateBase64夾帶模板；query帶download=1時單一格式直接回傳二進位檔)。
 *
 * 請求之keepCaption(true或{labels})轉傳cvMdTo使圖名表名與其圖表同頁；請求之toc(true或addDocxToc之設定物件)轉傳cvMdTo以添加目錄，其timeoutMs與queueTimeoutMs不採用(使用Word與等候Word之時限由服務端之opt.wordTimeoutMs與opt.queueTimeoutMs決定)；兩者之結果隨回應傳回。
 *
 * 回應之docx與html以base64置於單一JSON字串，受字串長度上限限制：兩者base64字元數合計超過上限(約401,866,734位元組之檔案)時回500與指出原因之訊息，服務不中止；圖片本身不受此限(docx階段以圖檔路徑引用，不內嵌base64)。請求大小上限opt.maxMb則限制夾帶之資產與模板。GET /api/health之exeFound與exePath為轉檔器是否已備妥於w-html2docx之快取(診斷用)；他行程正下載轉檔器(持有取得鎖)時不等候該下載，立即回應exeFound為false與exeDownloading為true(此時並非缺檔)。
 *
 * 請求之optMd2html與optHtml2docx只轉交排版類白名單鍵(見utils之keysMd2htmlReq、keysHtml2docxReq)，其餘鍵(如htmlTemp、fpInTemp、timeout、saveRetryCount、saveRetryInterval)一律忽略而不拒收。請求之mdBase64、templateBase64(或template.base64)、assets[i].base64給了而非base64字串(不容許空白與換行)時回400。assets[i].path為絕對路徑、跳出作業夾、含Windows保留之名稱或以點、空格結尾之名稱、名稱含冒號等Windows不許之字元、寫不成檔案者回400。請求之templateName須恰為GET /api/health之templates其中之一(同時夾帶模板者亦同)，否則回400，不改用預設模板；undefined、null與空字串視為未給而用opt.templateDef。請求之keepWork、keepTmp一律忽略，工作資料夾是否保留由服務端opt.keepWork決定。
 *
 * 請求夾帶之模板(templateBase64或template.base64)可帶data URI前綴(型別後可有參數，不分大小寫)；模板含超連結以外之外部關聯(如連結圖片、附加範本、連結物件)者，不寫檔、不啟動Word，回400與'invalid templateBase64: must not contain external relationships other than hyperlinks'(夾帶於template.base64者以該名稱開頭)；含匯入之文件(altChunk)者為'invalid templateBase64: must not contain imported documents (altChunk)'，含會讀別的檔案、連線、詢問或不認得之欄位者為'invalid templateBase64: must not contain fields that read files, connect or ask, or that are not recognized'，處置皆同。服務端自己之模板不檢查。
 *
 * 請求之md只能引用本次作業夾內之圖檔(即assets所給者)、data:與錨點(超連結不受限)：以絕對路徑、UNC、跳出作業夾之相對路徑、網址(含協定相對)或file:引用圖片，或含其他可載入之引用(srcset、影音、svg之href、background、style之url()等指向data:以外者)，回400固定訊息'invalid md: must not reference resources outside the working folder (images must be files given in assets or data URIs, other resources only data URIs)'，不讀該檔、不連線、不啟動Word(cvMdTo之opt.imgFdLimit=true，由w-md2html判定)。產docx而以data:網址給之svg其內容不能解析為svg者，回400與'invalid md: N SVG picture(s) given as data URIs can not be parsed as SVG'。
 *
 * 請求一律先經w-serv-gate之關卡，每條路由各自宣告誰能使用：GET /為公開；/api/health、/api/selftest、/api/convert於設有opt.token時須帶x-api-token標頭，於讀取本體之前以固定時間比對。瀏覽器可自任何來源呼叫，預檢不需權杖。回覆皆為完整內容，請求之Range標頭一律忽略。
 *
 * 請求進到服務後之失敗一律回覆{success:false,error}(GET /api/selftest另有ms與env，缺圖另有missing)，以狀態碼判斷：400為請求不合，error為'bad request'(本體不是合法JSON、壓縮本體損壞、Cookie標頭格式不合、請求目標不含路徑)，或為輸入錯誤之訊息(只含參數名與說明，不回顯輸入值)；401為'unauthorized'(未帶權杖或權杖不符)；403為'forbidden host'(請求目標為完整網址而其主機與Host標頭不同，或Host標頭重複、格式不合)，或為'forbidden'(啟動後未經關卡而加入之路由)；404為'not found'(未知路徑或方法不合，不論有無權杖)；413為'payload too large'(本體超過opt.maxMb)；415為'unsupported media type'(本體不是application/json)；500為轉檔或環境錯誤；503為'too many conversions are waiting'(受理已滿，見opt.maxQueue)，或為'the conversion did not start in time'(等候Word逾時，見opt.queueTimeoutMs)。HTTP語法不合、HTTP/1.1而沒有Host標頭、標頭過長、Expect標頭之值不認得者，由Node直接回覆400或417，沒有JSON本文，也沒有紀錄。
 *
 * 500之error為固定訊息'Failed to convert: an error occurred on the conversion service, please see the service log for details'，例外有三：md引用之圖檔不在assets內者為'the referenced asset does not exist, please make sure it is included in assets'，缺少之檔名(相對名)列於missing陣列；回傳內容或圖片超過base64上限者為指出原因之訊息；處理函數未預期之拋錯為'internal server error'。
 *
 * 整個請求須於約300秒內送完，否則回400，停住不送者與一直在送而較慢者皆同；要更久者調整回傳之server.listener.requestTimeout(單位毫秒)。例外為過大或型別不合者於60秒後、未知路徑者於10秒後仍未送完時，由服務中斷連線而沒有回覆；過大而以chunked送出之JSON直接中斷連線。未通過驗證者不讀本體即回401並斷線，請求端送大檔時可能只看到連線中斷，故大檔上傳而連線中斷時先檢查權杖，再檢查大小是否超過opt.maxMb。
 *
 * 詳情只記於服務端：每個5xx記一則，標籤為'[w-md2docx rmApiServer] request failed'，預設只輸出摘要{kind,reason,reasonCode,status,route,errType,errCode}(後二者有值才有；reason為固定之英文說明，reasonCode為供程式判斷之固定代碼)，不含原訊息；kind為busy、queueTimeout、assetMissing、resultTooLarge、imagesTooLarge、md2htmlFailed、html2docxFailed、keepCaptionFailed、tocFailed、convertFailed，或關卡自己之名稱(如handlerError)。4xx只交給opt.funLog，唯啟動後未經關卡而加入之路由被呼叫時(403)同5xx記一則，kind為undeclared。要原訊息或4xx者見opt.logDetail與opt.funLog。每小時之清理(見opt.dirWork)失敗時服務照常執行，下一小時再試，並記一則，標籤為'[w-md2docx rmApiServer] cleanup failed'，摘要為{kind:'cleanFailed',errType,errCode}(後者有值才有)。
 *
 * @param {Object} [opt={}] 輸入設定物件，須為一般物件，給了而非一般物件時reject Error('invalid opt: must be a readable object')，預設{}
 * @param {Integer} [opt.port=22000] 輸入服務埠號0至65535之整數(數字字串亦可)，給0則由系統自動配置(實際埠號見回傳之server.info.port)，給了而無效時reject Error('invalid opt.port: must be an integer from 0 to 65535')，預設22000
 * @param {String} [opt.host='0.0.0.0'] 輸入監聽位址非空字串(去除頭尾空白)，給了而無效(非字串、空字串、全空白)時reject Error('invalid opt.host: must be a non-empty string')，預設'0.0.0.0'
 * @param {String} [opt.token=''] 輸入權杖字串(去除頭尾空白)，非空時/api/health、/api/selftest、/api/convert須帶x-api-token標頭；未給(undefined、null)或空字串為不驗證，任何能連線者皆可使用，啟動時輸出一則提示。取自環境變數者須先檢查有值再傳入：未設之變數為undefined，視為未給而不驗證。給了而非字串或全空白時reject Error('invalid opt.token: must be an empty string or a string that is not only whitespace')，含空白、非可見ASCII字元或逾4096字者reject Error('createServGate: invalid opt.token: must be a string of 1 to 4096 visible ASCII characters without spaces')，皆不建立任何資料夾，預設''
 * @param {Number} [opt.maxMb=256] 輸入請求大小上限正數，單位MB，上限8589934591(換算之位元組數不超過安全整數)，非預期之輸入(0、負數、超過上限、Infinity、非數字等)採預設，預設256
 * @param {String} [opt.dirTemplates=''] 輸入docx模板資料夾位置字串，可以是目錄連結，其內以.docx結尾之檔案為模板(可以是指向檔案之連結，資料夾不列入)，未給或非預期之輸入則用本套件src/templates，預設''
 * @param {String} [opt.dirWork=''] 輸入工作資料夾位置字串，可以是目錄連結，未給或空字串則用系統暫存夾下之w-md2docx。啟動時與其後每小時清除其內逾6小時之作業資料夾與暫存模板，只刪名稱與種類皆符合本套件所寫出者，其餘不動(見utils之cleanWorkDir)。給了而無效(非字串、全空白、含NUL)時reject Error('invalid opt.dirWork: must be a non-blank path string without NUL (or an empty string for the default)')且不建立任何資料夾，預設''
 * @param {String} [opt.templateDef='temp.docx'] 輸入預設模板檔名字串，非預期之輸入採預設，預設'temp.docx'
 * @param {Boolean} [opt.autoStart=true] 輸入是否立即啟動服務布林值，非預期之輸入採預設，預設true
 * @param {Boolean} [opt.keepWork=false] 輸入是否保留每次作業之工作資料夾供除錯布林值，非預期之輸入採預設；請求端不能要求保留，預設false
 * @param {Integer} [opt.maxQueue=20] 輸入除處理中之一件外，可另受理而未完成之件數，0至4294967295之整數(數字字串亦可)，0為一次只收一件；轉html者與自我測試亦計入。超過者於請求內容收完後立即回503，不建立作業資料夾，請求端可稍後重試；GET /api/selftest須先取得環境狀態才回覆，可能再延後至多約8秒。受理中之每一件都保留其請求內容，至多1+maxQueue份，故調高opt.maxMb時應一併調低本值。正在上傳之請求不計入件數，其內容亦占用記憶體，故同時上傳者多時應調低opt.maxMb，或由前方之代理限制連線數。非預期之輸入採預設，不是不設限，預設20
 * @param {Integer} [opt.queueTimeoutMs=300000] 輸入每次等候Word之時限，單位毫秒，1至2147483647之整數(數字字串亦可)；Word一次只處理一件，等候逾時者回503且該件不再執行。請求帶toc時可能等候兩次(轉docx與更新目錄)，各自計時，故請求端之timeoutMs須大於兩次等候加轉檔時間，否則由請求端先逾時。本值與opt.wordTimeoutMs相加應小於3小時，否則仍在處理之作業資料夾可能被定期清理(刪除逾6小時者)刪除。非預期之輸入採預設，不是不設限，預設300000
 * @param {Integer} [opt.wordTimeoutMs=1800000] 輸入每次使用Word之時限，單位毫秒，1至2147483647之整數(數字字串亦可)，用於轉docx與更新目錄，請求端不能改變；逾時者回500，其後各件照常處理。逾時只結束轉檔器，由它啟動之Word可能留下，可由GET /api/health之winwordProcesses看出。非預期之輸入採預設，不是不設限，預設1800000
 * @param {Boolean} [opt.logDetail=false] 輸入失敗紀錄是否附原錯誤布林值，須恰為true：改為輸出標籤與{kind,reason,reasonCode,status,route,err}，err為Error物件(原訊息在其message，連同呼叫堆疊，可能含服務端路徑)，權杖遮罩，檔案系統錯誤之路徑遮為'***'，預設false
 * @param {Function} [opt.funLog=null] 輸入診斷輸出函數(label, safe, detail)，給了則不寫console而全部交其處理，含4xx之失敗，以及未設權杖之啟動提示(引數為提示文字與{reasonCode:'noVerification'})與每小時清理之失敗。safe為{kind,reason,reasonCode,status,route,errType,errCode}之摘要(後二者有值才有；清理之失敗沒有reason、reasonCode、status與route)，只要請求之服務端錯誤者看safe.status是否達500；detail為遮罩權杖後之Error(原訊息在其message)，沒有原始錯誤者為undefined，讀取時寫成detail?.message，預設null
 * @returns {Promise} 回傳Promise，resolve回傳{server,settings,getState,stop}，reject回傳Error(opt無效，訊息見各參數)。server為hapi實例，其server.app.gate為{route,table}：要在同一伺服器加路由者用server.app.gate.route，每條帶gate宣告('public'或'login')，啟動後亦可；自行以server.route加入者，啟動前加入使server.start()拋錯，啟動後加入者一律回403；table為列出實際註冊之全部路由之函數。以server.inject()測試時，回覆為物件者之res.result一律為JSON字串，不是物件。settings為採用之設定值(token有設定時以'***'呈現，不回傳權杖本身；nClean為啟動時所清除之逾時作業資料夾與暫存模板之合計數)。getState為取環境狀態之async函數，其pending為本服務未完成之件數，maxQueue為採用之受理上限，queue為整個行程之Word佇列長度。stop為停止服務之async函數
 * @example
 *
 * import rmApiServer from 'w-md2docx/src/rmApiServer.mjs'
 *
 * let { server, settings } = await rmApiServer({
 *     port: 22000,
 *     token: 'my-secret',
 * })
 * console.log(`listening on ${server.info.uri}`, settings)
 * // => listening on http://…:22000 { port: 22000, host: '0.0.0.0', token: '***', … }
 *
 */
async function rmApiServer(opt = {}) {

    //opt 一律於任何副作用(建資料夾、清除、起服務)前讀完
    //嚴格(給了而無效即拋錯, dspec K3 例外): port、host(服務位置)、token(安全)、dirWork(寫入與刪除之位置); 其餘為執行參數, 無效採預設
    let rd = getOptReader('w-md2docx rmApiServer', opt)

    //port (0 為由系統自動配置, 供測試等場景避免撞埠; 實際埠號由 server.info.port 取得)
    let port = rd.strictInt('port', 22000, { use: 'listenPort' }, 'an integer from 0 to 65535')

    //host
    let host = rd.strict('host', '0.0.0.0', (v) => isstr(v) && v.trim() !== '', 'a non-empty string').trim()

    //token (未給或空字串為不啟用)
    let token = rd.strict('token', '', (v) => isstr(v) && (v === '' || v.trim() !== ''), 'an empty string or a string that is not only whitespace').trim()

    //maxMb (上限 8589934591 MB, 使換算之位元組數不超過安全整數; 過大如 1e308 者 hapi 於建立服務時即拋錯, 改採預設)
    let maxMb = rd.num('maxMb', 256, { use: 'positive', max: 8589934591 }, 'a positive number up to 8589934591')
    let maxBytes = Math.round(maxMb * 1024 * 1024)

    //dirTemplates
    let dirTemplates = rd('dirTemplates', '', (v) => isestr(v), 'a non-empty string')
    if (dirTemplates === '') {
        dirTemplates = path.resolve(fdSelf, 'templates')
    }
    dirTemplates = path.resolve(dirTemplates)

    //dirWork (空字串視為未給)
    let dirWork = rd.strict('dirWork', '', (v) => v === '' || chkPath(v, 'opt.dirWork', { nonBlank: true }) === '', 'a non-blank path string without NUL (or an empty string for the default)')
    if (dirWork === '') {
        dirWork = path.join(os.tmpdir(), 'w-md2docx')
    }
    dirWork = path.resolve(dirWork)

    //templateDef
    let templateDef = rd('templateDef', 'temp.docx', (v) => isstr(v) && v.trim() !== '', 'a non-empty string').trim()

    //autoStart
    let autoStart = rd('autoStart', true, (v) => isbol(v), 'a boolean')

    //keepWork (除錯用, 保留工作資料夾; 只由服務端決定, 請求之keepWork、keepTmp一律忽略)
    let keepWork = rd('keepWork', false, (v) => isbol(v), 'a boolean')

    //maxQueue (除處理中之一件外, 可另受理而未完成之件數)
    let maxQueue = rd.int('maxQueue', defMaxQueue, { use: 'count' }, 'an integer from 0 to 4294967295')

    //queueTimeoutMs (每次等候Word之時限)
    let queueTimeoutMs = rd.int('queueTimeoutMs', defQueueTimeoutMs, { use: 'timer', min: 1 }, 'an integer of milliseconds from 1 to 2147483647')

    //wordTimeoutMs (每次使用Word之時限)
    let wordTimeoutMs = rd.int('wordTimeoutMs', defWordTimeoutMs, { use: 'timer', min: 1 }, 'an integer of milliseconds from 1 to 2147483647')

    //optDiag: 診斷輸出之設定, 關卡與diag共用
    let optDiag = { funLog: rd.read('funLog'), logDetail: rd.read('logDetail') }

    //gate: 請求之驗證與失敗回覆之單一出口(規則帳本 R-SEC-3、R-SEC-4、R-SEC-6); 先於任何副作用建立, 權杖格式不合者於此拋錯
    let gate = createServGate({
        tokenHeader: 'x-api-token',
        allowedOrigins: '*', //內網工具服務, 便於自瀏覽器或他機測試
        nameVerify: 'opt.token',
        ...(token === '' ? { usePublic: true } : { token }),
        toReply: ({ msg, data }) => ({ ...data, success: false, error: msg }),
        tag: 'w-md2docx rmApiServer',
        ...optDiag,
    })

    //diag: 不屬於任何請求之失敗(定期清理)之紀錄; 關卡只記請求, 故另以關卡所用之同一函數輸出, 遮罩與出口相同
    let diag = getDiag(optDiag, { secrets: token === '' ? [] : [token], safeKeys: ['kind'] })

    //toFail: 把轉檔失敗換成關卡之失敗; 原錯誤只放cause(只進服務端紀錄), 一律為Error物件, 使opt.funLog所收之型別固定
    let toFail = (err, data = {}) => {
        let f = classifyFail(toErrText(err))
        let cause = isErr(err) ? err : new Error(toErrText(err))
        return gate.genFail(f.kind, f.status, f.msg, { data: { ...f.data, ...data }, ...(f.status >= 500 ? { cause } : {}) })
    }

    //runJob: 執行一件轉檔, 未完成之件數達 1 + maxQueue 即拒收; 轉html者亦計入(每一件都占用其請求內容之記憶體)
    let nJob = 0
    let runJob = async (fun) => {
        if (nJob >= 1 + maxQueue) {
            return Promise.reject(msgBusy)
        }
        nJob += 1
        try {
            return await fun()
        }
        finally {
            nJob -= 1
        }
    }

    //isTemplateName: 是否為可用之 docx 模板檔名, 供列出(listTemplates), 指定(templateName)者須在所列之內
    //note: 排除 Word 開檔期間於同資料夾建立之擁有者檔(~$ 開頭), 如以 temp.docx 為模板轉檔時之 ~$mp.docx, 其非模板且轉檔結束即刪除
    let isTemplateName = (fn) => /\.docx$/i.test(fn) && !fn.startsWith('~$')

    //listTemplates: 列出可用之 docx 模板檔名, 只列檔案(含指向檔案之連結), 使列出者皆可指定
    let listTemplates = () => {
        if (!fsIsFolder(dirTemplates, { followLink: true })) { //模板夾本身可以是連結
            return []
        }
        return fs.readdirSync(dirTemplates).filter((fn) => isTemplateName(fn) && fsIsFile(path.resolve(dirTemplates, fn), { followLink: true }))
    }

    //getFpTemplateDef: 取預設模板位置(不存在則回空字串)
    let getFpTemplateDef = () => {
        let fp = path.resolve(dirTemplates, path.basename(templateDef))
        return fsIsFile(fp, { followLink: true }) ? fp : ''
    }

    //readTemplateB64: 取請求夾帶之模板 base64(容許 data URI 形式), 未給(undefined、null、空字串)回 ''; 給了而非 base64 字串(不容許空白與換行)則拋錯(訊息不帶輸入值)
    let readTemplateB64 = (inp, key) => {
        let v = get(inp, key, '')
        if (v === undefined || v === null || v === '') {
            return ''
        }
        v = stripDataUri(v)
        if (!isestr(v) || !isb64(v)) {
            throw new Error(`invalid ${key}: must be a base64 string`)
        }
        return v
    }

    //readTemplate: 取請求夾帶之模板內容(Buffer), 未給回 null; 含超連結以外之外部關聯、匯入之文件、會讀檔或連線或詢問之欄位者拋錯(不寫檔、不啟動Word; 規則帳本 R-SEC-8)
    //note: 不是可讀之docx者, 產docx時與Word開不了該模板之失敗同一處置; 只產html時不使用模板, 照常轉檔
    let readTemplate = async (inp) => {
        let key = 'templateBase64'
        let b64 = readTemplateB64(inp, key)
        if (b64 === '') {
            key = 'template.base64'
            b64 = readTemplateB64(inp, key)
        }
        if (b64 === '') {
            return null
        }
        let buf = Buffer.from(b64, 'base64')
        let msg = ''
        try {
            msg = await chkDocxRels(buf)
            if (msg === '' && hasBannedFields(buf)) {
                msg = 'must not contain fields that read files, connect or ask, or that are not recognized'
            }
        }
        catch (err) {
            if (get(inp, 'out') !== 'html') {
                throw new Error(`Failed to convert html to docx: can not read the template: ${toErrText(err)}`)
            }
        }
        if (msg !== '') {
            throw new Error(`invalid ${key}: ${msg}`)
        }
        return buf
    }

    //pickTemplate: 決定本次使用之模板
    //順序: 請求端夾帶(base64) > 請求指定之服務端模板名 > 服務端預設模板 > 空(交由底層自行決定)
    //回傳 { fpInTemp, from, fpTmpDel } ; fpTmpDel 為須於用畢刪除之暫存模板檔
    let pickTemplate = async (inp) => {

        //templateName: 未給(undefined、null、空字串)才用預設, 給了須恰為清單內之名稱(不去除空白、不取路徑之末段)
        //why: 靜默改用預設模板者, 請求端得到版面不同之成功結果而看不出原因; 同時夾帶模板者亦檢查
        let fn = get(inp, 'templateName', '')
        let hasName = fn !== undefined && fn !== null && fn !== ''
        let fpName = ''
        if (hasName) {
            let fns = listTemplates()
            if (isstr(fn) && fns.includes(fn)) {
                fpName = path.resolve(dirTemplates, fn)
            }
            if (fpName === '') {
                //訊息列出服務端可用之模板名(服務端資料), 不回顯請求之值
                throw new Error(`invalid templateName: must be one of the available templates (${fns.join(', ') || 'none'})`)
            }
        }

        //請求端夾帶
        let buf = await readTemplate(inp)
        if (buf !== null) {
            fs.mkdirSync(dirWork, { recursive: true })
            let fp = genFpTmpl(dirWork)
            fs.writeFileSync(fp, buf, { flag: 'wx' })
            return { fpInTemp: fp, from: 'request', fpTmpDel: fp }
        }

        //指定服務端模板名
        if (hasName) {
            return { fpInTemp: fpName, from: 'server', fpTmpDel: '' }
        }

        //服務端預設模板
        let fpDef = getFpTemplateDef()
        if (fpDef !== '') {
            return { fpInTemp: fpDef, from: 'default', fpTmpDel: '' }
        }

        return { fpInTemp: '', from: 'none', fpTmpDel: '' }
    }

    //getState: 取服務環境狀態
    let getState = async () => {
        let rd = await checkDocxReady()
        let nWinword = await getWinwordCount()
        return {
            platform: rd.platform,
            node: process.version,
            cwd: rd.cwd,
            exeFound: rd.exeFound, //轉檔器是否已備妥於 w-html2docx 之快取(診斷用, 只看快取不下載), false 時於首次轉檔由 w-html2docx 取得
            exePath: rd.exePath,
            exeDownloading: rd.exeDownloading, //他行程正取得(下載)轉檔器而持有取得鎖(診斷用): true 時 exeFound 為 false 並非缺檔, health 不等候該下載
            docxReady: rd.ready, //僅代表環境具備條件, 轉檔器可否下載與 Word 可用性須以 /api/selftest 實轉驗證
            templateDefault: getFpTemplateDef(),
            templates: listTemplates(),
            dirTemplates,
            dirWork,
            pending: nJob, //本服務未完成之件數(含轉html者)
            maxQueue,
            queue: getQueueSize(), //整個行程之Word佇列長度
            winwordProcesses: nWinword,
            maxBytes,
            tokenRequired: token !== '',
        }
    }

    //convertCore: 依請求內容轉檔(模板由服務端決定後交由核心處理)
    let convertCore = async (inp) => {
        let rTemp = await pickTemplate(inp)
        try {

            //toc (true或設定物件), 其Word時限由服務端決定
            let toc = normTocReq(get(inp, 'toc', false))
            if (toc !== false) {
                toc = { ...(toc === true ? {} : toc), timeoutMs: wordTimeoutMs }
            }

            //imgFdLimit: true, 請求之md只能引用本次作業夾內之圖檔(即assets所給者)、data:與錨點, 否則不讀檔、不連線、不啟動Word即reject
            let r = await cvMdTo({
                md: get(inp, 'md', ''),
                mdBase64: get(inp, 'mdBase64', ''),
                name: get(inp, 'name', ''),
                out: get(inp, 'out', ''),
                assets: get(inp, 'assets', []),
                dirWork,
                fpInTemp: rTemp.fpInTemp,
                optMd2html: normMd2htmlReq(get(inp, 'optMd2html')), //只轉交排版類白名單鍵
                optHtml2docx: { ...normHtml2docxReq(get(inp, 'optHtml2docx')), timeout: wordTimeoutMs }, //只轉交排版類白名單鍵, Word時限由服務端決定
                keepWork,
                imgFdLimit: true,
                keepCaption: normKeepReq(get(inp, 'keepCaption', false)), //圖名表名與其圖表同頁
                toc, //添加目錄
                queueTimeoutMs,
            })
            return {
                success: true,
                ...r,
                template: rTemp.from,
            }
        }
        finally {
            //刪除本次夾帶之暫存模板
            if (rTemp.fpTmpDel !== '' && fsIsFile(rTemp.fpTmpDel)) {
                try {
                    fs.unlinkSync(rTemp.fpTmpDel)
                }
                catch (err) {
                    //殘檔被鎖, 留待下次清理
                }
            }
        }
    }

    //runSelftest: 實跑一次最小 md -> docx; 同時到達者共用一次而只占一個名額, 完成後才到者重跑(其用途為確認此刻 Word 可用, 不快取結果)
    let pmSelf = null
    let runSelftest = () => {
        if (pmSelf === null) {
            pmSelf = runJob(() => convertCore({
                md: '# selftest\n\nThis file is generated by the self test of the conversion service.\n',
                name: 'selftest',
                out: 'both',
            })).finally(() => {
                pmSelf = null
            })
        }
        return pmSelf
    }

    //清除逾時殘留之作業資料夾與暫存模板
    let nClean = cleanWorkDir(dirWork)

    //server
    let server = Hapi.server({
        port,
        host,
        routes: {
            payload: {
                maxBytes,
            },
            response: {
                ranges: false, //不處理範圍請求: 回覆皆為完整之JSON或檔案; 否則hapi對GET回截斷之JSON, 或以自己之形狀回416而不經關卡
            },
        },
    })

    //掛上關卡, 並提供route(使用端要在同一伺服器加路由者用之, 每條帶gate宣告)與table(列出實際註冊之全部路由)
    gate.attach(server)
    server.app.gate = { route: gate.route, table: gate.table }

    //apis (每條路由以gate宣告誰能使用, 沒有宣告者伺服器不能啟動)
    gate.route([

        {
            //服務說明(供瀏覽器直接開啟確認服務存活)
            method: 'GET',
            path: '/',
            gate: 'public',
            handler: () => {
                return {
                    service: 'w-md2docx',
                    description: 'API service for converting Markdown to HTML/DOCX',
                    endpoints: {
                        'GET /api/health': 'health check and environment state',
                        'GET /api/selftest': 'run a minimal conversion to verify that Microsoft Word is available',
                        'POST /api/convert': 'main conversion endpoint (JSON)',
                    },
                }
            },
        },

        {
            method: 'GET',
            path: '/api/health',
            gate: 'login',
            handler: async () => {
                let st = await getState()
                return {
                    success: true,
                    ...st,
                }
            },
        },

        {
            //實跑一次最小 md -> docx, 驗證本機 Word 確實可用(健檢僅檢查靜態條件, 無法確認 Word 能否被調用)
            method: 'GET',
            path: '/api/selftest',
            gate: 'login',
            handler: async () => {
                let msStart = Date.now()
                try {
                    let r = await runSelftest()
                    return {
                        success: true,
                        ms: Date.now() - msStart,
                        htmlSize: get(r, 'html.size', 0),
                        docxSize: get(r, 'docx.size', 0),
                        template: r.template,
                    }
                }
                catch (err) {
                    let env = await getState().catch(() => null) //取不到環境狀態時仍須回覆與記錄轉檔之失敗
                    throw toFail(err, { ms: Date.now() - msStart, env })
                }
            },
        },

        {
            method: 'POST',
            path: '/api/convert',
            gate: 'login',
            options: {
                payload: {
                    maxBytes,
                    parse: true,
                    allow: 'application/json',
                    timeout: false, //不用hapi之本體時限(10秒); 整個請求仍須於server.listener.requestTimeout(Node預設約300秒)內送完, 否則為400
                },
                timeout: {
                    socket: false, //轉檔耗時較長, 不以 socket 逾時中斷
                },
            },
            handler: async (req, h) => {

                let inp = req.payload
                if (!isobj(inp)) {
                    throw gate.genFail('badInput', 400, 'parameters must be provided as a JSON object')
                }

                //download: 單一格式時可直接回傳二進位檔(便於 curl -o 與瀏覽器下載)
                //why: 不合法組合(out='both')於轉檔前即擋下, 避免先跑完耗時之 Word 轉檔才回 400
                let qd = get(req, 'query.download', '')
                let download = (qd === '1' || qd === 'true')
                if (download && get(inp, 'out', '') === 'both') {
                    throw gate.genFail('badInput', 400, msgDownload)
                }

                //try只包轉檔: 已是gate.genFail結果之錯誤不可再經toFail
                let r = null
                try {
                    r = await runJob(() => convertCore(inp))
                }
                catch (err) {
                    throw toFail(err)
                }
                if (!download) {
                    return r
                }

                let one = null
                if (r.out === 'docx' && isobj(r.docx)) {
                    one = r.docx
                }
                else if (r.out === 'html' && isobj(r.html)) {
                    one = r.html
                }
                if (one === null) {
                    throw gate.genFail('badInput', 400, msgDownload)
                }
                return h.response(Buffer.from(one.base64, 'base64'))
                    .type(one.mime)
                    .header('content-disposition', toContentDisposition(one.fileName))

            },
        },

    ])

    //autoStart
    if (autoStart) {
        await server.start()
    }

    //定期清除逾時殘留之作業資料夾與暫存模板; 失敗(如工作夾所在之磁碟暫時不在)只記錄, 下次再試, 不使行程結束
    let idInterval = setInterval(() => {
        try {
            cleanWorkDir(dirWork)
        }
        catch (err) {
            diag('[w-md2docx rmApiServer] cleanup failed', { kind: 'cleanFailed', ...diag.brief(err) }, () => err, 'error')
        }
    }, 3600 * 1000)
    idInterval.unref()

    //stop: 停止進行中與停止後再呼叫者皆得首次之Promise(hapi於停止進行中再呼叫會拋錯); 其後經server再次啟動者重新計
    //  關閉動作延至下一個微任務, 使其同步執行之事件處理函數內再呼叫stop者亦得同一個
    let pmStop = null
    server.events.on('start', () => {
        pmStop = null
    })
    let stop = () => {
        pmStop = pmStop ?? Promise.resolve().then(async () => {
            clearInterval(idInterval)
            await server.stop()
        })
        return pmStop
    }

    return {
        server,
        getState,
        stop,
        settings: { port, host, token: token === '' ? '' : '***', maxMb, maxBytes, dirTemplates, dirWork, templateDef, maxQueue, queueTimeoutMs, wordTimeoutMs, nClean }, //權杖不外傳(呼叫端常把settings寫入日誌)
    }

}


export default rmApiServer
