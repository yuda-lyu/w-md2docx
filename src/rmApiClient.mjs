import fs from 'fs'
import path from 'path'
import get from 'lodash-es/get.js'
import isstr from 'wsemi/src/isstr.mjs'
import isestr from 'wsemi/src/isestr.mjs'
import isobj from 'wsemi/src/isobj.mjs'
import isarr from 'wsemi/src/isarr.mjs'
import iseint from 'wsemi/src/iseint.mjs'
import isHttpUrl from 'wsemi/src/isHttpUrl.mjs'
import chkPath from 'wsemi/src/chkPath.mjs'
import getEnvValue from 'wsemi/src/getEnvValue.mjs'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import maskDiagUrl from 'wsemi/src/maskDiagUrl.mjs'
import maskDiagText from 'wsemi/src/maskDiagText.mjs'
import strOneline from 'wsemi/src/strOneline.mjs'
import pmRetry from 'wsemi/src/pmRetry.mjs'
import fsIsFile from 'wsemi/src/fsIsFile.mjs'
import fsWriteBufferAtomic from 'wsemi/src/fsWriteBufferAtomic.mjs'
import { toErrText } from './utils.mjs'


//hostDef, portDef: 服務位置預設值(與 rmApiServer 預設埠一致)
let hostDef = '127.0.0.1'
let portDef = 22000


//msWaits: 連線層失敗後第n次重試前之等待毫秒(n由1起算, 超出者取15000)
let msWaits = [0, 3000, 8000, 15000]


//isNonBlank: 非全空白之字串
let isNonBlank = (v) => isstr(v) && v.trim() !== ''


//readEnv: 取環境變數(Windows不分大小寫)去除前後空白之值, 未設或非字串為''
function readEnv(key) {
    let v = get(getEnvValue(process.env, key), 'value', '')
    return isstr(v) ? v.trim() : ''
}


//isTimeoutErr: fetch之逾時或中止
function isTimeoutErr(err) {
    let name = get(err, 'name', '')
    return name === 'TimeoutError' || name === 'AbortError'
}


//readConn: 讀服務位置、權杖與逾時(cvMdTo、health共用), 給了而無效之url、port與環境變數WMD2DOCX_PORT即拋錯(訊息不含傳入之值)
//優先序: opt.url(完整位址, 含協定與可能之路徑前綴) > opt.host + opt.port(可各自獨立給, 缺者依序取環境變數 WMD2DOCX_HOST / WMD2DOCX_PORT 再取預設值)
//回傳{ url, token, timeoutMs, maskedUrl, errText }, maskedUrl為供訊息與console.log用之遮罩網址, errText(err)取錯誤訊息並遮罩其中之服務位址與權杖
function readConn(rd, timeoutDef) {

    //url, ''視為未給
    let url = rd.strict('url', '', (v) => v === '' || (isstr(v) && isHttpUrl(v.trim())), 'an http or https URL')
    url = url.trim().replace(/\/+$/, '')

    //port, 給了而無效即拋錯(url給予時亦檢查)
    let port = rd.strictInt('port', null, { use: 'port' }, 'an integer from 1 to 65535')

    //urlFrom, url之來源參數名(程式常數, 供訊息指出)
    let urlFrom = 'opt.url'

    if (url === '') {

        //host, 非全空白字串才採用
        let host = rd('host', '', isNonBlank)
        urlFrom = 'opt.host'
        if (host === '') {
            host = readEnv('WMD2DOCX_HOST')
            urlFrom = 'WMD2DOCX_HOST'
        }
        if (host === '') {
            host = hostDef
        }
        host = host.trim()

        //port, 未給則取環境變數WMD2DOCX_PORT(空字串視為未設, 非空而無效即拋錯)
        if (port === null) {
            let pe = readEnv('WMD2DOCX_PORT')
            if (pe !== '') {
                if (!iseint(pe, { use: 'port' })) {
                    throw new Error('invalid WMD2DOCX_PORT: must be an integer from 1 to 65535')
                }
                port = Number(pe)
            }
        }
        if (port === null) {
            port = portDef
        }

        url = `http://${host}:${port}`
    }

    //帶帳密之網址即拋錯: fetch不接受(每次皆失敗而重試無益), 且錯誤訊息與重試提示可能夾帶帳密; 認證一律用opt.token(訊息不含值)
    //note: 只在確為http網址而noAuth不通過時拒收, 不合法之host(如含空白)仍由fetch回報, 行為同前
    if (isHttpUrl(url) && !isHttpUrl(url, { noAuth: true })) {
        throw new Error(`invalid ${urlFrom}: must not contain a username or password`)
    }

    //token, 去除前後空白; 全空白視為未給而取環境變數WMD2DOCX_TOKEN, 再無則為''
    let token = rd('token', '', isNonBlank)
    if (token === '') {
        token = readEnv('WMD2DOCX_TOKEN')
    }
    token = token.trim()

    //timeoutMs, 1至2147483647之整數(計時器上限), 非預期之值採預設
    let timeoutMs = rd.int('timeoutMs', timeoutDef, { use: 'timer', min: 1 }, 'an integer of milliseconds from 1 to 2147483647')

    //maskedUrl, errText
    //why: 網址可含內部主機位址與路徑, 錯誤訊息與重試提示一律以遮罩後之網址呈現(MD-D15); fetch之錯誤訊息可能夾帶完整請求網址, 以已知秘密取代為遮罩網址
    let maskedUrl = maskDiagUrl(url, { schemes: ['http', 'https'] })
    let secrets = [{ value: url, label: maskedUrl }]
    if (token !== '') {
        secrets.push(token)
    }
    let errText = (err) => maskDiagText(toErrText(err), secrets)

    return { url, token, timeoutMs, maskedUrl, errText }
}


//readFpOut: 讀寫出位置fpOutDocx、fpOutHtml, 未給(undefined、null)與''為'', 給了而無效(非字串、全空白、含NUL)即拋錯(訊息不含傳入之值)
//why: 寫入目標不可改用預設: 視為未給者會改寫到md旁同名之docx, 使用者既有之檔即被覆寫而沒有提示
function readFpOut(rd, key) {
    return rd.strict(key, '', (v) => v === '' || chkPath(v, `opt.${key}`, { nonBlank: true }) === '', 'a non-blank path string without NUL (or an empty string for the default)')
}


//isShowable: 含空白、控制字元與雙向控制字元以外之字元者, 即經cleanServText處理後仍有文字
let isShowable = (v) => isstr(v) && /[^\s\p{Cc}\p{Bidi_Control}]/u.test(v)


//cleanServText: 服務端回覆之文字(error、missing之檔名)組入reject訊息前之處理: 遮罩服務網址與權杖, 控制字元與雙向控制字元換為空白, 壓成單行並以maxLen字元為限(超過者接'...')
//why: 服務可能是別人的, 而訊息常直接印到終端機: ESC序列可清除畫面或偽造輸出, 雙向控制字元可使檔名看起來不同
//note: 先遮罩再截斷, 跨越截斷處之權杖才不會留下前段
function cleanServText(v, errText, maxLen) {
    return strOneline(errText(v).replace(/[\p{Cc}\p{Bidi_Control}]/gu, ' '), maxLen)
}


//textMissing: 服務端回覆之missing(缺圖之相對檔名陣列)組成接在訊息後之文字, 沒有可列者為''(舊版服務沒有missing)
//  只取有可顯示文字之字串, 至多列10個, 每個經cleanServText並以200字元為限
function textMissing(missing, errText) {
    let names = isarr(missing) ? missing.filter(isShowable) : []
    if (names.length === 0) {
        return ''
    }
    let texts = names.slice(0, 10).map((v) => cleanServText(v, errText, 200))
    if (names.length > 10) {
        texts.push(`... (${names.length} in total)`)
    }
    return ` (${texts.join(', ')})`
}


/**
 * 掃描Markdown內引用之本機相對路徑資產(圖片等)
 *
 * 涵蓋html之&lt;img src="…"&gt;與markdown之![](…)；排除網路位址、data協定、mailto、錨點與絕對路徑，並去除錨點與查詢字串。
 *
 * @param {String} md 輸入Markdown內容字串
 * @returns {Array} 回傳相對路徑字串陣列(已去重)
 * @example
 *
 * console.log(scanAssetPaths('![a](pics/a.png)\n<img src="pics/b.png" />\n![c](https://x.com/c.png)'))
 * // => [ 'pics/a.png', 'pics/b.png' ]
 *
 */
function scanAssetPaths(md) {
    let ps = new Set()

    if (!isstr(md)) {
        return []
    }

    let add = (v) => {
        if (!isstr(v)) {
            return
        }
        let p = v.trim().replace(/^<|>$/g, '')
        if (p === '') {
            return
        }
        if (/^(https?:)?\/\//i.test(p) || /^data:/i.test(p) || /^mailto:/i.test(p) || /^#/.test(p)) {
            return //網路位址、內嵌資料與錨點不需夾帶
        }
        if (/^[a-zA-Z]:/.test(p) || p.startsWith('/')) {
            return //絕對路徑不夾帶(服務端一律拒收)
        }
        p = p.split('#')[0].split('?')[0] //去除錨點與查詢字串
        if (p === '') {
            return
        }
        ps.add(p)
    }

    for (let m of md.matchAll(/<img[^>]*?\ssrc\s*=\s*["']([^"']+)["']/gi)) {
        add(m[1])
    }
    for (let m of md.matchAll(/!\[[^\]]*\]\(\s*([^)\s]+)/g)) {
        add(m[1])
    }

    return [...ps]
}


/**
 * 讀取Markdown引用之資產檔並轉base64
 *
 * path一律回傳md內之原字串(服務端據以還原相對路徑)；實體檔則原字串與URL解碼後字串皆嘗試。
 *
 * @param {String} md 輸入Markdown內容字串
 * @param {String} dirMd 輸入Markdown所在資料夾位置字串，相對路徑以此為基準
 * @returns {Object} 回傳{assets,missing}，assets為[{path,base64}]，missing為找不到之相對路徑陣列
 * @example
 *
 * let { assets, missing } = readAssets('![a](pics/a.png)', './report')
 * // => { assets: [ { path: 'pics/a.png', base64: '…' } ], missing: [] }
 *
 */
function readAssets(md, dirMd) {
    let assets = []
    let missing = []

    if (!isestr(dirMd)) {
        dirMd = '.'
    }

    for (let p of scanAssetPaths(md)) {

        //候選實體路徑(md 內可能為 URL 編碼之中文檔名)
        let cands = [p]
        try {
            let dec = decodeURIComponent(p)
            if (dec !== p) {
                cands.push(dec)
            }
        }
        catch (err) {
            //非法 percent 序列, 略過解碼候選
        }

        let fpHit = ''
        for (let c of cands) {
            let fp = path.resolve(dirMd, c)
            if (fsIsFile(fp)) {
                fpHit = fp
                break
            }
        }

        if (fpHit === '') {
            missing.push(p)
            continue
        }

        assets.push({
            path: p,
            base64: fs.readFileSync(fpHit).toString('base64'),
        })

    }
    return { assets, missing }
}


/**
 * 將本機Markdown檔送至轉檔服務，取回並寫出Html與(或)Docx
 *
 * 供無Microsoft Word之機器產製docx：讀取本機md與其引用之圖片，送至rmApiServer轉檔後寫回本機。連線層失敗會自動重試；逾時與HTTP錯誤不重試。
 * 服務端只接受md引用所夾帶之本機相對路徑圖檔、data:與錨點：以網址或絕對路徑引用之圖片(本函數不夾帶)、以..跳出md所在資料夾之相對路徑，服務端回400而reject。
 * opt須為一般物件(只讀其自有屬性)，給了而非一般物件即reject'invalid opt: must be a readable object'；fpOutDocx、fpOutHtml給了而無效(非字串、全空白、含NUL)即reject，不送出請求也不寫檔，不改用預設位置；url、port與環境變數WMD2DOCX_PORT給了而無效即reject且不連線(訊息不含傳入之值)；服務網址帶帳密(user:password@)者同樣reject且不連線(認證請用opt.token)；reject訊息與重試提示(console.log)中之服務網址一律經遮罩(如'http://***')。
 *
 * @param {Object} [opt={}] 輸入設定物件，預設{}
 * @param {String} [opt.host='127.0.0.1'] 輸入服務主機位址(ip或網域)字串，全空白視為未給，未給則取環境變數WMD2DOCX_HOST，再無則用'127.0.0.1'，帶帳密(user@)即reject'invalid opt.host: must not contain a username or password'(環境變數所給者訊息指名WMD2DOCX_HOST)，預設'127.0.0.1'
 * @param {Integer} [opt.port=22000] 輸入服務埠號，1至65535之整數(可為數字字串)，給了而無效即reject'invalid opt.port: must be an integer from 1 to 65535'；未給則取環境變數WMD2DOCX_PORT(空字串視為未設，非空而無效即reject'invalid WMD2DOCX_PORT: must be an integer from 1 to 65535')，再無則用22000，預設22000
 * @param {String} [opt.url=''] 輸入服務完整位址字串(如'https://host/prefix')，須為http或https網址，給予時覆寫host與port，給了而無效即reject'invalid opt.url: must be an http or https URL'，帶帳密即reject'invalid opt.url: must not contain a username or password'，''視為未給，預設''
 * @param {String} opt.fpInMd 輸入來源Markdown檔位置字串
 * @param {String} [opt.fpOutDocx=''] 輸入轉出Docx檔位置字串，未給(含undefined、null)或''且fpOutHtml亦同時，於md旁產出同名docx(既有之同名檔會被取代)，給了而無效即reject'invalid opt.fpOutDocx: must be a non-blank path string without NUL (or an empty string for the default)'，預設''
 * @param {String} [opt.fpOutHtml=''] 輸入轉出Html檔位置字串，未給(含undefined、null)或''為不產出html，給了而無效即reject'invalid opt.fpOutHtml: must be a non-blank path string without NUL (or an empty string for the default)'，預設''
 * @param {String} [opt.fpInTemp=''] 輸入本機Docx模板檔位置字串，給予時以base64夾帶至服務端，預設''
 * @param {String} [opt.templateName=''] 輸入服務端模板檔名字串，預設''
 * @param {String} [opt.name=''] 輸入輸出檔名主體字串，未給則取md檔名，預設''
 * @param {String} [opt.token=''] 輸入x-api-token字串，去除前後空白後送出，全空白視為未給，未給則取環境變數WMD2DOCX_TOKEN(同樣去除前後空白)，預設''
 * @param {Object} [opt.optMd2html] 輸入傳予w-md2html之設定物件
 * @param {Object} [opt.optHtml2docx] 輸入傳予w-html2docx之設定物件，其imgHeightReserveLines未給時由服務端預設4(行格線模板之圖片下方預留格數，給null停用，見cvMdToDocx)
 * @param {Boolean|Object} [opt.keepCaption=false] 輸入是否於服務端使圖名、表名與其圖、表同頁(true或{labels})；有產出docx而服務端回應未帶其結果時(服務端版本不支援)reject且不寫檔，預設false
 * @param {Boolean|Object} [opt.toc=false] 輸入是否於服務端添加章節目錄、圖目錄、表目錄並重編頁碼(true或addDocxToc之設定物件，其timeoutMs由服務端決定而不採用)；有產出docx而服務端回應未帶目錄結果時(服務端版本不支援)reject且不寫檔，預設false
 * @param {Integer} [opt.timeoutMs=600000] 輸入逾時毫秒數，1至2147483647之整數，非預期之值(0、小數、超過計時器上限、非數字)採預設，轉檔含Word啟動故預設10分鐘，預設600000
 * @param {Integer} [opt.retries=3] 輸入連線層失敗之重試次數，0至4294967295之整數，非預期之值採預設3；重試前依序等待3、8、15秒(其後皆15秒)，逾時不重試，預設3
 * @returns {Promise} 回傳Promise，resolve回傳結果物件{ms,nAssets,template,[html],[docx],[keepCaption],[toc]}，其中html與docx為{fp,size}，keepCaption與toc為服務端之同名結果，reject回傳錯誤訊息字串(本機檔不存在之訊息不含路徑；服務端回報缺圖者於末尾以括號列出缺少之檔名，至多10個，須兩端皆為有此功能之版本；取自服務端之文字皆遮罩服務網址與權杖、控制字元與雙向控制字元換為空白並壓成單行，錯誤說明以2000字元、各檔名以200字元為限，超過者接'...')
 * @example
 *
 * import { cvMdTo } from 'w-md2docx/src/rmApiClient.mjs'
 *
 * let r = await cvMdTo({
 *     host: '127.0.0.1',
 *     port: 22000,
 *     fpInMd: './test/report.md',
 *     fpOutDocx: './test/report.docx',
 * })
 * console.log(r)
 * // => { ms: 8342, nAssets: 1, template: 'default', docx: { fp: '…', size: 39856 } }
 *
 */
async function cvMdTo(opt = {}) {

    //rd, url, token, timeoutMs, fpOutDocx, fpOutHtml (給了而無效之opt、url、port、fpOutDocx、fpOutHtml即reject, 不連線、不寫檔)
    let rd = getOptReader('w-md2docx rmApiClient cvMdTo', opt)
    let conn = null
    let fpOutDocx = ''
    let fpOutHtml = ''
    try {
        conn = readConn(rd, 600000)
        fpOutDocx = readFpOut(rd, 'fpOutDocx')
        fpOutHtml = readFpOut(rd, 'fpOutHtml')
    }
    catch (err) {
        return Promise.reject(toErrText(err))
    }
    let { url, token, timeoutMs, maskedUrl, errText } = conn

    //retries (連線層失敗之重試次數)
    let retries = rd.int('retries', 3, { use: 'count' }, 'a non-negative integer')

    //fpInMd
    let fpInMd = rd('fpInMd', '', isestr)
    if (fpInMd === '') {
        return Promise.reject('fpInMd must be a non-empty string')
    }
    fpInMd = path.resolve(fpInMd)
    if (!fsIsFile(fpInMd)) {
        return Promise.reject('fpInMd does not exist') //why: 不回顯本機路徑(MD-D6, V20)
    }

    //fpOutDocx, fpOutHtml
    fpOutDocx = fpOutDocx !== '' ? path.resolve(fpOutDocx) : ''
    fpOutHtml = fpOutHtml !== '' ? path.resolve(fpOutHtml) : ''
    if (fpOutDocx === '' && fpOutHtml === '') {
        //未指定輸出時, 預設於 md 旁產出同名 docx
        fpOutDocx = path.resolve(path.dirname(fpInMd), `${path.basename(fpInMd).replace(/\.md$/i, '')}.docx`)
    }

    //out (依欲寫出之檔案決定)
    let out = 'docx'
    if (fpOutDocx !== '' && fpOutHtml !== '') {
        out = 'both'
    }
    else if (fpOutHtml !== '') {
        out = 'html'
    }

    //md 與資產
    let md = fs.readFileSync(fpInMd, 'utf8')
    let dirMd = path.dirname(fpInMd)
    let { assets, missing } = readAssets(md, dirMd)
    if (missing.length > 0) {
        //why: 轉檔端(w-md2html)對缺圖一律 reject, 本機先擋下可省去夾帶其餘資產之上傳
        return Promise.reject(`${missing.length} asset file(s) referenced in md do not exist: ${missing.join(', ')}`)
    }

    //name (輸出檔名主體, 未指定則取 md 檔名)
    let name = rd('name', '', isestr)
    if (name === '') {
        name = path.basename(fpInMd).replace(/\.md$/i, '')
    }

    //body
    let body = {
        md,
        name,
        out,
        assets,
    }
    let optMd2html = rd('optMd2html', null, isobj)
    if (optMd2html !== null) {
        body.optMd2html = optMd2html
    }
    let optHtml2docx = rd('optHtml2docx', null, isobj)
    if (optHtml2docx !== null) {
        body.optHtml2docx = optHtml2docx
    }
    let templateName = rd('templateName', '', isestr)
    if (templateName !== '') {
        body.templateName = templateName.trim()
    }
    let keepCaption = rd.read('keepCaption')
    let needKeep = (keepCaption === true || isobj(keepCaption))
    if (needKeep) {
        body.keepCaption = keepCaption
    }
    let toc = rd.read('toc')
    let needToc = (toc === true || isobj(toc))
    if (needToc) {
        body.toc = toc
    }
    let fpInTemp = rd('fpInTemp', '', isestr)
    if (fpInTemp !== '') {
        fpInTemp = path.resolve(fpInTemp)
        if (!fsIsFile(fpInTemp)) {
            return Promise.reject('fpInTemp does not exist') //why: 不回顯本機路徑(MD-D6, V20)
        }
        body.templateBase64 = fs.readFileSync(fpInTemp).toString('base64')
    }

    //headers
    let headers = { 'content-type': 'application/json' }
    if (token !== '') {
        headers['x-api-token'] = token
    }

    //post
    //why: 連線層失敗(網路瞬斷、服務端重啟、TCP 佇列滿)屬暫時性, 須重試;
    //     逾時與業務錯誤(HTTP 4xx/5xx)則不重試——前者重試只會更久, 後者重試結果相同(HTTP回應為fulfilled, 不重試)
    let cBody = JSON.stringify(body)
    let res = null
    try {
        res = await pmRetry(() => fetch(`${url}/api/convert`, {
            method: 'POST',
            headers,
            body: cBody,
            signal: AbortSignal.timeout(timeoutMs),
        }), {
            maxAttempts: retries + 1,
            delayMs: (n) => msWaits[n] || 15000,
            shouldRetry: (r) => r.status === 'rejected' && !isTimeoutErr(r.reason),
            onRetry: (r, n, ms) => {
                console.log(`connection failed, retrying in ${ms / 1000}s (${n}/${retries}): ${errText(r.reason) || 'unknown error'}`)
            },
        })
    }
    catch (err) {
        if (isTimeoutErr(err)) {
            return Promise.reject(`Conversion timed out (no response within ${timeoutMs} ms): ${maskedUrl}`)
        }
        return Promise.reject(`Unable to connect to the conversion service ${maskedUrl} (retried ${retries} times): ${errText(err) || 'unknown error'}`)
    }

    //rt
    let rt = await res.json().catch(() => null)
    if (!res.ok || !isobj(rt) || rt.success !== true) {
        let msg = get(rt, 'error', '')
        msg = isShowable(msg) ? cleanServText(msg, errText, 2000) : `HTTP ${res.status}`
        return Promise.reject(`Conversion failed: ${msg}${textMissing(get(rt, 'missing'), errText)}`)
    }

    //圖名表名同頁與目錄之結果: 有要求且有產出 docx 時回應須帶該結果, 未帶代表服務端版本不支援而略過, 不寫出缺此處理之 docx
    if (needKeep && fpOutDocx !== '' && !isobj(get(rt, 'keepCaption'))) {
        return Promise.reject(`The conversion service did not report the keepCaption result, it may not support keepCaption, please update w-md2docx on the service: ${maskedUrl}`)
    }
    if (needToc && fpOutDocx !== '' && !isobj(get(rt, 'toc'))) {
        return Promise.reject(`The conversion service did not report the TOC result, it may not support toc, please update w-md2docx on the service: ${maskedUrl}`)
    }

    //寫出並驗證產物(以實體檔大小為準)
    let rw = { ms: rt.ms, nAssets: rt.nAssets, template: rt.template }
    if (isobj(get(rt, 'keepCaption'))) {
        rw.keepCaption = rt.keepCaption
    }
    if (isobj(get(rt, 'toc'))) {
        rw.toc = rt.toc
    }

    let writeOne = (fpOut, one, tag) => {
        if (fpOut === '') {
            return ''
        }
        let b64 = get(one, 'base64', '')
        if (!isestr(b64)) {
            return `the service did not return ${tag}`
        }
        //why: 原子寫入(上層資料夾自動建立), 中途中止不留半份檔; 失敗訊息不含路徑(MD-D6)
        let rw1 = fsWriteBufferAtomic(fpOut, Buffer.from(b64, 'base64'))
        if (get(rw1, 'error') !== undefined) {
            return `Failed to write ${tag}: ${toErrText(rw1.error)}`
        }
        let size = fs.statSync(fpOut).size
        if (size === 0) {
            return `${tag} is empty after being written`
        }
        rw[tag] = { fp: fpOut, size }
        return ''
    }

    let errWrite = writeOne(fpOutHtml, rt.html, 'html')
    if (errWrite !== '') {
        return Promise.reject(errWrite)
    }
    errWrite = writeOne(fpOutDocx, rt.docx, 'docx')
    if (errWrite !== '') {
        return Promise.reject(errWrite)
    }

    return rw
}


/**
 * 查詢轉檔服務之健康狀態
 *
 * opt之讀取與檢查同cvMdTo(非一般物件、url、port、環境變數WMD2DOCX_PORT給了而無效即reject且不連線)；reject訊息中之服務網址經遮罩(如'http://***')。
 *
 * @param {Object} [opt={}] 輸入設定物件，預設{}
 * @param {String} [opt.host='127.0.0.1'] 輸入服務主機位址(ip或網域)字串，全空白視為未給，未給則取環境變數WMD2DOCX_HOST，再無則用'127.0.0.1'，預設'127.0.0.1'
 * @param {Integer} [opt.port=22000] 輸入服務埠號，1至65535之整數，給了而無效即reject；未給則取環境變數WMD2DOCX_PORT(空字串視為未設，非空而無效即reject)，再無則用22000，預設22000
 * @param {String} [opt.url=''] 輸入服務完整位址字串，須為http或https網址，給予時覆寫host與port，給了而無效或帶帳密即reject，''視為未給，預設''
 * @param {String} [opt.token=''] 輸入x-api-token字串，去除前後空白後送出，全空白視為未給，未給則取環境變數WMD2DOCX_TOKEN，預設''
 * @param {Integer} [opt.timeoutMs=20000] 輸入逾時毫秒數，1至2147483647之整數，非預期之值採預設，預設20000
 * @returns {Promise} 回傳Promise，resolve回傳服務端回傳之狀態物件，reject回傳錯誤訊息字串
 * @example
 *
 * import { health } from 'w-md2docx/src/rmApiClient.mjs'
 *
 * let r = await health({ host: '127.0.0.1', port: 22000 })
 * console.log(r)
 * // => { success: true, platform: 'win32', docxReady: true, … }
 *
 */
async function health(opt = {}) {

    //rd, url, token, timeoutMs (給了而無效之opt、url、port即reject, 不連線)
    let rd = getOptReader('w-md2docx rmApiClient health', opt)
    let conn = null
    try {
        conn = readConn(rd, 20000)
    }
    catch (err) {
        return Promise.reject(toErrText(err))
    }
    let { url, token, timeoutMs, maskedUrl, errText } = conn

    //headers
    let headers = {}
    if (token !== '') {
        headers['x-api-token'] = token
    }

    //fetch
    let res = null
    try {
        res = await fetch(`${url}/api/health`, { headers, signal: AbortSignal.timeout(timeoutMs) })
    }
    catch (err) {
        return Promise.reject(`Unable to connect to the conversion service ${maskedUrl}: ${errText(err)}`)
    }

    //rt
    let rt = await res.json().catch(() => null)
    if (!isobj(rt)) {
        return Promise.reject(`Invalid response from the conversion service ${maskedUrl}: HTTP ${res.status}`)
    }

    return rt
}


let rmApiClient = {
    cvMdTo,
    health,
    scanAssetPaths,
    readAssets,
}


export { cvMdTo, health, scanAssetPaths, readAssets }
export default rmApiClient
