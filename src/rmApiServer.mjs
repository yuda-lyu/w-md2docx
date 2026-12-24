import fs from 'fs'
import os from 'os'
import path from 'path'
import { fileURLToPath } from 'url'
import { execFile } from 'child_process'
import get from 'lodash-es/get.js'
import isstr from 'wsemi/src/isstr.mjs'
import isestr from 'wsemi/src/isestr.mjs'
import isbol from 'wsemi/src/isbol.mjs'
import isobj from 'wsemi/src/isobj.mjs'
import isb64 from 'wsemi/src/isb64.mjs'
import chkPath from 'wsemi/src/chkPath.mjs'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import getDiag from 'wsemi/src/getDiag.mjs'
import genTmpFilePath from 'wsemi/src/genTmpFilePath.mjs'
import fsIsFile from 'wsemi/src/fsIsFile.mjs'
import fsIsFolder from 'wsemi/src/fsIsFolder.mjs'
import Hapi from '@hapi/hapi'
import cvMdTo from './cvMdTo.mjs'
import { toErrText, stageOfFail, checkDocxReady, getQueueSize, cleanWorkDir, normTocReq, normKeepReq, normMd2htmlReq, normHtml2docxReq, isTokenEqual } from './utils.mjs'


//fdSelf (場景B: 內建模板隨模組所在資料夾, 不依啟動時之相對路徑漂移)
let fdSelf = path.dirname(fileURLToPath(import.meta.url))


//getWinwordCount: 取當前 WINWORD 行程數(診斷用)
//why: 殘留之 WINWORD 行程會鎖檔並使後續轉檔失敗, 健檢時一併呈現供判斷
function getWinwordCount() {
    return new Promise((resolve) => {
        if (process.platform !== 'win32') {
            resolve(-1)
            return
        }
        execFile('tasklist', ['/FI', 'IMAGENAME eq WINWORD.EXE', '/NH'], { windowsHide: true, timeout: 8000 }, (err, stdout) => {
            if (err) {
                resolve(-1)
                return
            }
            let n = (String(stdout).match(/WINWORD\.EXE/gi) || []).length
            resolve(n)
        })
    })
}


//toContentDisposition: 組附檔標頭(中文檔名以 RFC5987 之 filename* 提供)
function toContentDisposition(fileName) {
    let ascii = fileName.replace(/[^\x20-\x7E]/g, '_').replace(/"/g, '')
    return `attachment; filename="${ascii}"; filename*=UTF-8''${encodeURIComponent(fileName)}`
}


//isInputError: 判斷是否為輸入面錯誤(回 400, 訊息原樣回傳; 依 dspec V19、V20 訊息只含參數名與說明, 不含輸入值), 其餘視為轉檔或環境錯誤(回 500)
//note: 前綴須與 cvMdTo/utils/本檔之錯誤訊息一致
function isInputError(msg) {
    return /^(md is empty|invalid )/.test(msg)
}


//isPassMsg: 回 500 時可原樣回傳之訊息(只含請求所給之相對資產名或數字, 不含服務端路徑與內部錯誤), 其餘改為固定訊息 msgConvertFailed
//  資產缺漏(經 transErrAsset 隱去工作夾路徑, 列出 md 所引用之相對路徑供請求端補齊)
//  回傳內容超過可置於 JSON 字串之 base64 上限(只含位元組數與字元數)
//  圖片 base64 總量超過 w-md2html 上限(只含個數與大小)
function isPassMsg(msg) {
    return /^Failed to convert md to html: the referenced files? \(/.test(msg) ||
        /^the result is too large to be returned as base64 in one JSON string: /.test(msg) ||
        /^Failed to convert md to html: images are too large to embed as base64 /.test(msg)
}


//msgConvertFailed: 轉檔或環境錯誤之固定訊息(詳情只記於服務端日誌, 見opt.logDetail與opt.funLog)
let msgConvertFailed = 'Failed to convert: an error occurred on the conversion service, please see the service log for details'


//msgRefRefused: 請求之md引用工作夾外之資源時之固定訊息(不回顯引用值)
let msgRefRefused = 'invalid md: must not reference resources outside the working folder (images must be files given in assets or data URIs, other resources only data URIs)'


//msgNoReqPath: 請求目標不含路徑時之固定訊息(不回顯請求目標)
let msgNoReqPath = 'invalid request target: must contain a path'


//isRefRefused: 是否為w-md2html依imgFdLimit拒絕引用之錯誤(轉html與轉docx路徑之訊息相同, 皆經cvMdTo)
function isRefRefused(msg) {
    return /^Failed to convert md to html: \d+ resource reference\(s\) are not allowed by opt\.imgFdLimit$/.test(msg)
}


/**
 * 建立並啟動Markdown轉Html/Docx之API服務
 *
 * 以hapi提供三個端點：GET /api/health(健康檢查與環境狀態)、GET /api/selftest(實跑一次最小轉檔驗證本機Word可用)、POST /api/convert(轉檔主端點，JSON參數同cvMdTo，另可用templateName指定服務端模板或templateBase64夾帶模板；query帶download=1時單一格式直接回傳二進位檔)。
 *
 * 請求之keepCaption(true或{labels})轉傳cvMdTo使圖名表名與其圖表同頁；請求之toc(true或addDocxToc之設定物件)轉傳cvMdTo以添加目錄，其timeoutMs不採用(Word更新之逾時由服務端決定)；兩者之結果隨回應傳回。
 *
 * 回應之docx與html以base64置於單一JSON字串，受字串長度上限限制：兩者base64字元數合計超過上限(約401,866,734位元組之檔案)時回500與指出原因之訊息，服務不中止；圖片本身不受此限(docx階段以圖檔路徑引用，不內嵌base64)。請求大小上限opt.maxMb則限制夾帶之資產與模板。GET /api/health之exeFound與exePath為轉檔器是否已備妥於w-html2docx之快取(診斷用)；他行程正下載轉檔器(持有取得鎖)時不等候該下載，立即回應exeFound為false與exeDownloading為true(此時並非缺檔)。
 *
 * 請求之optMd2html與optHtml2docx只轉交排版類白名單鍵(見utils之keysMd2htmlReq、keysHtml2docxReq)，其餘鍵(如htmlTemp、fpInTemp、timeout、saveRetryCount、saveRetryInterval)一律忽略而不拒收。請求之mdBase64、templateBase64(或template.base64)、assets[i].base64給了而非base64字串(不容許空白與換行)時回400。請求之keepWork、keepTmp一律忽略，工作資料夾是否保留由服務端opt.keepWork決定。
 *
 * 請求之md只能引用本次作業夾內之圖檔(即assets所給者)、data:與錨點(超連結不受限)：以絕對路徑、UNC、跳出作業夾之相對路徑、網址(含協定相對)或file:引用圖片，或含其他可載入之引用(srcset、影音、svg之href、background、style之url()等指向data:以外者)，回400固定訊息'invalid md: must not reference resources outside the working folder (images must be files given in assets or data URIs, other resources only data URIs)'，不讀該檔、不連線、不啟動Word(cvMdTo之opt.imgFdLimit=true，由w-md2html判定)。
 *
 * 請求目標為不含路徑之網址者(有無設定權杖皆同)回400固定訊息'invalid request target: must contain a path'，含路徑者不受影響。
 *
 * 錯誤回應：輸入錯誤回400，訊息只含參數名與說明(不回顯輸入值)；轉檔或環境錯誤回500，除資產缺漏、回傳內容或圖片超過base64上限等不含服務端路徑之訊息外，一律回固定訊息'Failed to convert: an error occurred on the conversion service, please see the service log for details'(GET /api/selftest之失敗亦同)。詳情只記於服務端日誌：預設只輸出固定詞彙(轉檔階段與錯誤類型)，opt.logDetail為true才附原訊息(含服務端路徑)，給opt.funLog則改交其處理。權杖以兩邊之SHA-256摘要經crypto.timingSafeEqual比對。
 *
 * @param {Object} [opt={}] 輸入設定物件，須為一般物件，給了而非一般物件時reject Error('invalid opt: must be a readable object')，預設{}
 * @param {Integer} [opt.port=22000] 輸入服務埠號0至65535之整數(數字字串亦可)，給0則由系統自動配置(實際埠號見回傳之server.info.port)，給了而無效時reject Error('invalid opt.port: must be an integer from 0 to 65535')，預設22000
 * @param {String} [opt.host='0.0.0.0'] 輸入監聽位址非空字串(去除頭尾空白)，給了而無效(非字串、空字串、全空白)時reject Error('invalid opt.host: must be a non-empty string')，預設'0.0.0.0'
 * @param {String} [opt.token=''] 輸入權杖字串(去除頭尾空白)，非空時所有/api/*須帶x-api-token標頭；未給(undefined、null)或空字串為不啟用，給了而非字串或全空白時reject Error('invalid opt.token: must be an empty string or a string that is not only whitespace')，預設''
 * @param {Number} [opt.maxMb=256] 輸入請求大小上限正數，單位MB，上限8589934591(換算之位元組數不超過安全整數)，非預期之輸入(0、負數、超過上限、Infinity、非數字等)採預設，預設256
 * @param {String} [opt.dirTemplates=''] 輸入docx模板資料夾位置字串，未給或非預期之輸入則用本套件src/templates，預設''
 * @param {String} [opt.dirWork=''] 輸入工作資料夾位置字串，未給或空字串則用系統暫存夾下之w-md2docx，給了而無效(非字串、全空白、含NUL)時reject Error('invalid opt.dirWork: must be a non-blank path string without NUL (or an empty string for the default)')且不建立任何資料夾，預設''
 * @param {String} [opt.templateDef='temp.docx'] 輸入預設模板檔名字串，非預期之輸入採預設，預設'temp.docx'
 * @param {Boolean} [opt.autoStart=true] 輸入是否立即啟動服務布林值，非預期之輸入採預設，預設true
 * @param {Boolean} [opt.keepWork=false] 輸入是否保留每次作業之工作資料夾供除錯布林值，非預期之輸入採預設；請求端不能要求保留，預設false
 * @param {Boolean} [opt.logDetail=false] 輸入轉檔失敗時日誌是否附原訊息布林值(含服務端路徑，權杖遮罩)，須恰為true，預設false
 * @param {Function} [opt.funLog=null] 輸入診斷輸出函數(label, safe, detail)，給了則不寫console而改交其處理，safe為{stage,errType,...}之摘要，detail為遮罩權杖後之原訊息，預設null
 * @returns {Promise} 回傳Promise，resolve回傳{server,settings,getState,stop}，其中server為hapi實例，settings為採用之設定值(token有設定時以'***'呈現，不回傳權杖本身)，getState為取環境狀態之async函數，stop為停止服務之async函數，reject回傳Error(opt無效，訊息見各參數)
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

    //diag: 診斷輸出(dspec D2), 預設只記固定詞彙, opt.logDetail為true或給opt.funLog才有原文(遮罩權杖)
    let diag = getDiag(opt, { secrets: token === '' ? [] : [token], safeKeys: ['stage'] })
    let logFail = (label, err) => {
        let msg = toErrText(err)
        diag(`[w-md2docx rmApiServer] ${label}`, { stage: stageOfFail(msg), ...diag.brief(err) }, () => msg, 'error')
    }

    //isTemplateName: 是否為可用之 docx 模板檔名, 列出(listTemplates)與指定(templateName)共用此規則
    //note: 排除 Word 開檔期間於同資料夾建立之擁有者檔(~$ 開頭), 如以 temp.docx 為模板轉檔時之 ~$mp.docx, 其非模板且轉檔結束即刪除
    let isTemplateName = (fn) => /\.docx$/i.test(fn) && !fn.startsWith('~$')

    //listTemplates: 列出可用之 docx 模板檔名
    let listTemplates = () => {
        if (!fsIsFolder(dirTemplates)) {
            return []
        }
        return fs.readdirSync(dirTemplates).filter(isTemplateName)
    }

    //getFpTemplateDef: 取預設模板位置(不存在則回空字串)
    let getFpTemplateDef = () => {
        let fp = path.resolve(dirTemplates, path.basename(templateDef))
        return fsIsFile(fp) ? fp : ''
    }

    //readTemplateB64: 取請求夾帶之模板 base64(容許 data URI 形式), 未給(undefined、null、空字串)回 ''; 給了而非 base64 字串(不容許空白與換行)則拋錯(訊息不帶輸入值)
    let readTemplateB64 = (inp, key) => {
        let v = get(inp, key, '')
        if (v === undefined || v === null || v === '') {
            return ''
        }
        if (isstr(v)) {
            v = v.replace(/^data:[^;]+;base64,/, '')
        }
        if (!isestr(v) || !isb64(v)) {
            throw new Error(`invalid ${key}: must be a base64 string`)
        }
        return v
    }

    //pickTemplate: 決定本次使用之模板
    //順序: 請求端夾帶(base64) > 請求指定之服務端模板名 > 服務端預設模板 > 空(交由底層自行決定)
    //回傳 { fpInTemp, from, fpTmpDel } ; fpTmpDel 為須於用畢刪除之暫存模板檔
    let pickTemplate = (inp) => {

        //請求端夾帶
        let b64 = readTemplateB64(inp, 'templateBase64')
        if (b64 === '') {
            b64 = readTemplateB64(inp, 'template.base64')
        }
        if (b64 !== '') {
            fs.mkdirSync(dirWork, { recursive: true })
            let fp = genTmpFilePath('docx', { prefix: 'tmpl_', fd: dirWork })
            fs.writeFileSync(fp, Buffer.from(b64, 'base64'), { flag: 'wx' })
            return { fpInTemp: fp, from: 'request', fpTmpDel: fp }
        }

        //指定服務端模板名
        let fn = get(inp, 'templateName', '')
        if (isestr(fn)) {
            fn = fn.trim()
        }
        else {
            fn = ''
        }
        if (fn !== '') {
            let fp = path.resolve(dirTemplates, path.basename(fn)) //basename 化, 限定取用 templates 內之檔案
            if (!isTemplateName(path.basename(fn)) || !fsIsFile(fp)) {
                //訊息列出服務端可用之模板名(服務端資料), 不回顯請求之值
                throw new Error(`invalid templateName: must be one of the available templates (${listTemplates().join(', ') || 'none'})`)
            }
            return { fpInTemp: fp, from: 'server', fpTmpDel: '' }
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
            queue: getQueueSize(),
            winwordProcesses: nWinword,
            maxBytes,
            tokenRequired: token !== '',
        }
    }

    //convertCore: 依請求內容轉檔(模板由服務端決定後交由核心處理)
    let convertCore = async (inp) => {
        let rTemp = pickTemplate(inp)
        try {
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
                optHtml2docx: normHtml2docxReq(get(inp, 'optHtml2docx')), //只轉交排版類白名單鍵
                keepWork,
                imgFdLimit: true,
                keepCaption: normKeepReq(get(inp, 'keepCaption', false)), //圖名表名與其圖表同頁
                toc: normTocReq(get(inp, 'toc', false)), //添加目錄(請求端之 timeoutMs 不採用)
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

    //清除逾時殘留之作業資料夾
    let nClean = cleanWorkDir(dirWork)

    //server
    let server = Hapi.server({
        port,
        host,
        routes: {
            cors: true, //內網工具服務, 便於自瀏覽器或他機測試
            payload: {
                maxBytes,
            },
        },
    })

    //請求目標不含路徑者(req.path 為空字串)回 400; 恆啟用且先於 token 驗證, 其餘一律放行(規則帳本 R-SEC-7)
    server.ext('onRequest', (req, h) => {
        if (!isestr(req.path)) {
            return h.response({ success: false, error: msgNoReqPath }).code(400).takeover()
        }
        return h.continue
    })

    //token 驗證(未設定時不啟用)
    server.ext('onRequest', (req, h) => {
        if (token === '') {
            return h.continue
        }
        if (!req.path.startsWith('/api/')) {
            return h.continue
        }
        let t = get(req, 'headers.x-api-token', '')
        if (!isTokenEqual(t, token)) { //固定時間比對(兩邊之等長摘要)
            return h.response({ success: false, error: 'unauthorized: a valid x-api-token header is required' }).code(401).takeover()
        }
        return h.continue
    })

    //apis
    server.route([

        {
            //服務說明(供瀏覽器直接開啟確認服務存活)
            method: 'GET',
            path: '/',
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
            handler: async (req, h) => {
                let msStart = Date.now()
                try {
                    let r = await convertCore({
                        md: '# selftest\n\nThis file is generated by the self test of the conversion service.\n',
                        name: 'selftest',
                        out: 'both',
                    })
                    return {
                        success: true,
                        ms: Date.now() - msStart,
                        htmlSize: get(r, 'html.size', 0),
                        docxSize: get(r, 'docx.size', 0),
                        template: r.template,
                    }
                }
                catch (err) {
                    logFail('failed to run the self test', err)
                    let st = await getState()
                    return h.response({
                        success: false,
                        error: msgConvertFailed,
                        ms: Date.now() - msStart,
                        env: st,
                    }).code(500)
                }
            },
        },

        {
            method: 'POST',
            path: '/api/convert',
            options: {
                payload: {
                    maxBytes,
                    parse: true,
                    allow: 'application/json',
                    timeout: false, //允許大檔慢速上傳
                },
                timeout: {
                    socket: false, //轉檔耗時較長, 不以 socket 逾時中斷
                },
            },
            handler: async (req, h) => {

                let inp = req.payload
                if (!isobj(inp)) {
                    return h.response({ success: false, error: 'parameters must be provided as a JSON object' }).code(400)
                }

                //download: 單一格式時可直接回傳二進位檔(便於 curl -o 與瀏覽器下載)
                //why: 不合法組合(out='both')於轉檔前即擋下, 避免先跑完耗時之 Word 轉檔才回 400
                let qd = get(req, 'query.download', '')
                let download = (qd === '1' || qd === 'true')
                if (download && get(inp, 'out', '') === 'both') {
                    return h.response({ success: false, error: 'download only supports out of html or docx (single format)' }).code(400)
                }

                try {

                    let r = await convertCore(inp)

                    if (download) {
                        let one = null
                        if (r.out === 'docx' && isobj(r.docx)) {
                            one = r.docx
                        }
                        else if (r.out === 'html' && isobj(r.html)) {
                            one = r.html
                        }
                        if (one === null) {
                            return h.response({ success: false, error: 'download only supports out of html or docx (single format)' }).code(400)
                        }
                        return h.response(Buffer.from(one.base64, 'base64'))
                            .type(one.mime)
                            .header('content-disposition', toContentDisposition(one.fileName))
                    }

                    return r

                }
                catch (err) {
                    let msg = toErrText(err)
                    if (isRefRefused(msg)) {
                        return h.response({ success: false, error: msgRefRefused }).code(400)
                    }
                    if (isInputError(msg)) {
                        return h.response({ success: false, error: msg }).code(400)
                    }
                    if (isPassMsg(msg)) {
                        return h.response({ success: false, error: msg }).code(500)
                    }
                    logFail('failed to convert', err) //詳情只記於服務端, 不回傳請求端
                    return h.response({ success: false, error: msgConvertFailed }).code(500)
                }

            },
        },

    ])

    //autoStart
    if (autoStart) {
        await server.start()
    }

    //定期清除逾時殘留之作業資料夾
    let idInterval = setInterval(() => {
        cleanWorkDir(dirWork)
    }, 3600 * 1000)
    idInterval.unref()

    //stop
    let stop = async () => {
        clearInterval(idInterval)
        await server.stop()
    }

    return {
        server,
        getState,
        stop,
        settings: { port, host, token: token === '' ? '' : '***', maxMb, maxBytes, dirTemplates, dirWork, templateDef, nClean }, //權杖不外傳(呼叫端常把settings寫入日誌)
    }

}


export default rmApiServer
