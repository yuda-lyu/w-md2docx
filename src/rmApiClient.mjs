import fs from 'fs'
import net from 'net'
import path from 'path'
import get from 'lodash-es/get.js'
import isstr from 'wsemi/src/isstr.mjs'
import isestr from 'wsemi/src/isestr.mjs'
import isobj from 'wsemi/src/isobj.mjs'
import isPlainObj from 'wsemi/src/isPlainObj.mjs'
import isarr from 'wsemi/src/isarr.mjs'
import iseint from 'wsemi/src/iseint.mjs'
import isHttpUrl from 'wsemi/src/isHttpUrl.mjs'
import chkPath from 'wsemi/src/chkPath.mjs'
import getEnvValue from 'wsemi/src/getEnvValue.mjs'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import maskDiagUrl from 'wsemi/src/maskDiagUrl.mjs'
import maskDiagText from 'wsemi/src/maskDiagText.mjs'
import strOneline from 'wsemi/src/strOneline.mjs'
import replace from 'wsemi/src/replace.mjs'
import pmRetry from 'wsemi/src/pmRetry.mjs'
import fsIsFile from 'wsemi/src/fsIsFile.mjs'
import fsWriteBufferAtomic from 'wsemi/src/fsWriteBufferAtomic.mjs'
import getImgRefs from 'w-md2html/src/getImgRefs.mjs' //不匯入整個w-md2html, 使用戶端只載入判讀所需者
import { toErrText, toSafeName, snapOpt, readSwitchOpt, chkOutsApart } from './utils.mjs'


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


//toOrigin: 由主機位址與埠組服務網址, IPv6位址須加中括號(已帶者照用)
let toOrigin = (host, port) => `http://${net.isIPv6(host) ? `[${host}]` : host}:${port}`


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

        url = toOrigin(host, port)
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
    return strOneline(errText(v), maxLen, { useCleanCtl: true })
}


//fetchText: 送出請求並讀完回應本體, 回傳{ ok, status, text }; 讀取本體期間之斷線、逾時與連線階段者同樣以reject回報
async function fetchText(url, o) {
    let res = await fetch(url, o)
    let text = await res.text()
    return { ok: res.ok, status: res.status, text }
}


//parseReply: 判讀服務回應(cvMdTo、health共用), 回傳{ rt, msg }: rt為回應之JSON物件(不是者為null), msg為''代表成功, 否則為失敗原因
//  依序取服務端之error(經cleanServText); HTTP狀態非成功者為'HTTP <狀態碼>'; 狀態為成功而內容不合者指明內容不合, 不以'HTTP 200'當失敗原因
function parseReply(res, errText) {
    let rt = null
    try {
        rt = JSON.parse(res.text)
    }
    catch (err) {
        //不是JSON, 如前方代理之錯誤頁
    }
    rt = isobj(rt) ? rt : null
    if (res.ok && get(rt, 'success') === true) {
        return { rt, msg: '' }
    }
    let msg = get(rt, 'error', '')
    if (isShowable(msg)) {
        return { rt, msg: cleanServText(msg, errText, 2000) }
    }
    return { rt, msg: res.ok ? 'the response is not the expected JSON' : `HTTP ${res.status}` }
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


//candsOf: 引用可能對應之路徑, 即原字串與URL解碼後字串(md內可能為URL編碼之中文檔名), 相同或無法解碼者只有原字串
function candsOf(ref) {
    try {
        return [...new Set([ref, decodeURIComponent(ref)])]
    }
    catch (err) {
        return [ref] //非法percent序列
    }
}


//isAbsPath: 任一平台上算絕對路徑者(含以反斜線開頭、磁碟相對如'C:a.png')
//why: 只以本機平台判定時, 其他平台寫法之絕對路徑會被當成相對路徑而讀取並送出; 須先於任何檔案系統呼叫判定
let isAbsPath = (p) => path.win32.isAbsolute(p) || path.posix.isAbsolute(p) || /^[A-Za-z]:/.test(p)


/**
 * 掃描Markdown內引用之本機相對路徑圖片
 *
 * 以w-md2html之getImgRefs判讀，即轉檔時所用之同一段程式，故與轉檔時實際引用之圖片一致：涵蓋md圖片語法(行內、角括號、參照式)與html之img標籤(src可無引號)，圖表編號為取代後者，程式碼、註解與數學式內之同形文字不算；排除網路位址、data等協定、錨點與絕對路徑。引用原樣回傳，不解碼、不去除查詢字串與錨點、不取代'{title}'。
 *
 * @param {String} md 輸入Markdown內容字串，非字串者視為沒有引用
 * @returns {Promise} 回傳Promise，resolve回傳相對路徑字串陣列(已去重)，依輸出文件之出現順序
 * @example
 *
 * console.log(await scanAssetPaths('![a](pics/a.png)\n<img src="pics/b.png" />\n![c](https://x.com/c.png)'))
 * // => [ 'pics/a.png', 'pics/b.png' ]
 *
 */
async function scanAssetPaths(md) {
    if (!isstr(md)) {
        return []
    }
    let refs = (await getImgRefs(md)).map((v) => v.ref)
    //網路位址等協定(至少2字元)、協定相對與錨點不需夾帶, 判定同轉檔端
    return refs.filter((ref) => !/^(?:[A-Za-z][A-Za-z0-9+.-]+:|\/\/|#)/.test(ref) && !candsOf(ref).some(isAbsPath))
}


//fillTitle: 取將引用內之'{title}'換成title之函數
let fillTitle = (title) => (ref) => replace(ref, '{title}', title)


//readInput: 讀入檔案, 失敗時以固定說明與錯誤碼拋出(Node之訊息含完整路徑)
function readInput(fp, name) {
    try {
        return fs.readFileSync(fp)
    }
    catch (err) {
        throw new Error(`can not read ${name}: ${get(err, 'code', 'unknown error')}`)
    }
}


//readAssetsCore: 同readAssets; fillLocal、fillSent將引用內之'{title}'換成本機、服務端之來源檔名(轉檔端於解析圖片路徑前亦如此取代)
async function readAssetsCore(md, dirMd, fillLocal, fillSent) {
    let assets = []
    let missing = []
    for (let ref of await scanAssetPaths(md)) {

        //實體檔, 原字串與解碼後字串皆嘗試, 跟進連結(指向一般檔案者)
        let fpHit = candsOf(fillLocal(ref))
            .map((c) => path.resolve(dirMd, c))
            .find((fp) => fsIsFile(fp, { followLink: true }))
        if (fpHit === undefined) {
            missing.push(fillLocal(ref))
            continue
        }

        assets.push({
            path: fillSent(ref),
            base64: readInput(fpHit, `the asset file referenced in md (${fillLocal(ref)})`).toString('base64'),
        })

    }
    return { assets, missing }
}


/**
 * 讀取Markdown引用之資產檔並轉base64
 *
 * path一律回傳md內之原字串(服務端據以還原相對路徑)；實體檔則原字串與URL解碼後字串皆嘗試，為連結者讀其所指之檔。絕對路徑(含以反斜線開頭者)不讀取、不夾帶。各項次序同scanAssetPaths。引用內之'{title}'(轉檔時為來源檔名)須給opt.title才取代。
 *
 * @param {String} md 輸入Markdown內容字串，非字串者視為沒有引用
 * @param {String} [dirMd='.'] 輸入Markdown所在資料夾位置字串，相對路徑以此為基準，未給或非有效字串則用工作目錄，預設'.'
 * @param {Object} [opt={}] 輸入設定物件，須為一般物件，給了而非一般物件時reject 'invalid opt: must be a readable object'，預設{}
 * @param {String} [opt.title=''] 輸入取代引用內'{title}'之來源檔名字串(不含副檔名)，讀檔時用此名稱，回傳之path則用經utils之toSafeName處理者，即以此名稱為name送往服務端時轉檔端所用者；未給則不取代，預設''
 * @returns {Promise} 回傳Promise，resolve回傳{assets,missing}，assets為[{path,base64}]，missing為找不到之相對路徑陣列
 * @example
 *
 * let { assets, missing } = await readAssets('![a](pics/a.png)', './report')
 * // => { assets: [ { path: 'pics/a.png', base64: '…' } ], missing: [] }
 *
 */
async function readAssets(md, dirMd, opt = {}) {
    dirMd = path.resolve(isestr(dirMd) ? dirMd : '.')
    let title = ''
    try {
        title = getOptReader('w-md2docx rmApiClient readAssets', opt).strict('title', '', isstr, 'a string')
    }
    catch (err) {
        return Promise.reject(toErrText(err))
    }
    return title === '' ? readAssetsCore(md, dirMd, (v) => v, (v) => v) : readAssetsCore(md, dirMd, fillTitle(title), fillTitle(toSafeName(title)))
}


/**
 * 將本機Markdown檔送至轉檔服務，取回並寫出Html與(或)Docx
 *
 * 供無Microsoft Word之機器產製docx：讀取本機md與其引用之圖片，送至rmApiServer轉檔後寫回本機。連線層失敗會自動重試，讀取回應時斷線者亦同；逾時與HTTP錯誤不重試。重試不會在服務端留下未取走之結果，惟服務端已受理之轉檔仍會做完。
 * md引用之圖片以轉檔端所用之同一段程式判讀(見scanAssetPaths)；絕對路徑(含以反斜線開頭者)不讀取、不夾帶。
 * 設定物件(optMd2html、optHtml2docx、keepCaption、toc)須為一般物件(原型為Object.prototype或null)，類別實例與自訂原型之物件視為無效而不送出，opt.debug為true時警告；其內容於呼叫當下取快照，其後之改動不影響本次轉檔。
 * 輸出位置(含未給時推得者)不得與fpInMd、fpInTemp或彼此為同一檔(依實際位置判定，含大小寫、上層路徑、短檔名、連結與硬連結)，違者reject，如'invalid opt.fpOutDocx: must not be the same file as opt.fpInMd'，不送出請求也不寫檔。各產物皆有內容才開始寫檔，缺其一者既有之檔皆不變。
 * 服務端只接受md引用所夾帶之本機相對路徑圖檔、data:與錨點：以網址或絕對路徑引用之圖片(本函數不夾帶)、以..跳出md所在資料夾之相對路徑，服務端回400而reject。
 * opt須為一般物件(只讀其自有屬性)，給了而非一般物件即reject'invalid opt: must be a readable object'；fpOutDocx、fpOutHtml給了而無效(非字串、全空白、含NUL)即reject，不送出請求也不寫檔，不改用預設位置；url、port與環境變數WMD2DOCX_PORT給了而無效即reject且不連線(訊息不含傳入之值)；服務網址帶帳密(user:password@)者同樣reject且不連線(認證請用opt.token)；reject訊息與重試提示(console.log)中之服務網址一律經遮罩(如'http://***')。
 *
 * @param {Object} [opt={}] 輸入設定物件，預設{}
 * @param {String} [opt.host='127.0.0.1'] 輸入服務主機位址(ip或網域)字串，IPv6位址可不帶中括號，全空白視為未給，未給則取環境變數WMD2DOCX_HOST，再無則用'127.0.0.1'，帶帳密(user@)即reject'invalid opt.host: must not contain a username or password'(環境變數所給者訊息指名WMD2DOCX_HOST)，預設'127.0.0.1'
 * @param {Integer} [opt.port=22000] 輸入服務埠號，1至65535之整數(可為數字字串)，給了而無效即reject'invalid opt.port: must be an integer from 1 to 65535'；未給則取環境變數WMD2DOCX_PORT(空字串視為未設，非空而無效即reject'invalid WMD2DOCX_PORT: must be an integer from 1 to 65535')，再無則用22000，預設22000
 * @param {String} [opt.url=''] 輸入服務完整位址字串(如'https://host/prefix')，須為http或https網址，給予時覆寫host與port，給了而無效即reject'invalid opt.url: must be an http or https URL'，帶帳密即reject'invalid opt.url: must not contain a username or password'，''視為未給，預設''
 * @param {String} opt.fpInMd 輸入來源Markdown檔位置字串，可以是指向檔案之連結
 * @param {String} [opt.fpOutDocx=''] 輸入轉出Docx檔位置字串，未給(含undefined、null)或''且fpOutHtml亦同時，於md旁產出docx(既有之同名檔會被取代)，檔名主體為opt.name經utils之toSafeName處理者，未給opt.name則與md同名，給了而無效即reject'invalid opt.fpOutDocx: must be a non-blank path string without NUL (or an empty string for the default)'，預設''
 * @param {String} [opt.fpOutHtml=''] 輸入轉出Html檔位置字串，未給(含undefined、null)或''為不產出html，給了而無效即reject'invalid opt.fpOutHtml: must be a non-blank path string without NUL (or an empty string for the default)'，預設''
 * @param {String} [opt.fpInTemp=''] 輸入本機Docx模板檔位置字串，可以是指向檔案之連結，給予時以base64夾帶至服務端，預設''
 * @param {String} [opt.templateName=''] 輸入服務端模板檔名字串，須恰為health回傳之templates其中之一，否則服務端回400而reject；給了而非字串即reject'invalid opt.templateName: must be a string'且不連線；''為服務端之預設模板，預設''
 * @param {String} [opt.name=''] 輸入輸出檔名主體字串，送往服務端供其命名與取代md內之'{title}'，fpOutDocx與fpOutHtml皆未給時亦為寫出之檔名(見fpOutDocx)，未給則取md檔名，預設''
 * @param {String} [opt.token=''] 輸入x-api-token字串，去除前後空白後送出，全空白視為未給，未給則取環境變數WMD2DOCX_TOKEN(同樣去除前後空白)，預設''
 * @param {Object} [opt.optMd2html] 輸入傳予w-md2html之設定物件，須為一般物件
 * @param {Object} [opt.optHtml2docx] 輸入傳予w-html2docx之設定物件，須為一般物件，其imgHeightReserveLines未給時由服務端預設4(行格線模板之圖片下方預留格數，給null停用，見cvMdToDocx)
 * @param {Boolean|Object} [opt.keepCaption=false] 輸入是否於服務端使圖名、表名與其圖、表同頁(true或{labels})；有產出docx而服務端回應未帶其結果時(服務端版本不支援)reject且不寫檔，預設false
 * @param {Boolean|Object} [opt.toc=false] 輸入是否於服務端添加章節目錄、圖目錄、表目錄並重編頁碼(true或addDocxToc之設定物件，其timeoutMs由服務端決定而不採用)；有產出docx而服務端回應未帶目錄結果時(服務端版本不支援)reject且不寫檔，預設false
 * @param {Integer} [opt.timeoutMs=600000] 輸入逾時毫秒數，1至2147483647之整數，非預期之值(0、小數、超過計時器上限、非數字)採預設，轉檔含Word啟動故預設10分鐘，預設600000
 * @param {Integer} [opt.retries=3] 輸入連線層失敗之重試次數，0至4294967295之整數，非預期之值採預設3；重試前依序等待3、8、15秒(其後皆15秒)，逾時不重試，預設3
 * @returns {Promise} 回傳Promise，resolve回傳結果物件{ms,nAssets,template,[html],[docx],[keepCaption],[toc]}，其中html與docx為{fp,size}，keepCaption與toc為服務端之同名結果，reject回傳錯誤訊息字串(本機檔不存在之訊息不含路徑；服務端回報缺圖者於末尾以括號列出缺少之檔名，至多10個，須兩端皆為有此功能之版本；取自服務端之文字皆遮罩服務網址與權杖、控制字元與雙向控制字元換為空白並壓成單行，錯誤說明以2000字元、各檔名以200字元為限，超過者接'...'；回應狀態為成功而內容不合者為'Conversion failed: the response is not the expected JSON')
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

    //rd, url, token, timeoutMs, fpOutDocx, fpOutHtml, templateName (給了而無效之opt、url、port、fpOutDocx、fpOutHtml、templateName即reject, 不連線、不寫檔)
    let rd = getOptReader('w-md2docx rmApiClient cvMdTo', opt)
    let conn = null
    let fpOutDocx = ''
    let fpOutHtml = ''
    let templateName = ''
    try {
        conn = readConn(rd, 600000)
        fpOutDocx = readFpOut(rd, 'fpOutDocx')
        fpOutHtml = readFpOut(rd, 'fpOutHtml')
        templateName = rd.strict('templateName', '', isstr, 'a string')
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
    if (!fsIsFile(fpInMd, { followLink: true })) {
        return Promise.reject('fpInMd does not exist') //why: 不回顯本機路徑(MD-D6, V20)
    }

    //fpInTemp
    let fpInTemp = rd('fpInTemp', '', isestr)
    if (fpInTemp !== '') {
        fpInTemp = path.resolve(fpInTemp)
    }

    //name (輸出檔名主體, 未指定則取 md 檔名)
    let nameMd = path.basename(fpInMd).replace(/\.md$/i, '')
    let name = rd('name', '', isestr)

    //fpOutDocx, fpOutHtml
    fpOutDocx = fpOutDocx !== '' ? path.resolve(fpOutDocx) : ''
    fpOutHtml = fpOutHtml !== '' ? path.resolve(fpOutHtml) : ''
    if (fpOutDocx === '' && fpOutHtml === '') {
        //未指定輸出時, 預設於 md 旁產出 docx: 有給name者以服務端所用之檔名主體命名, 未給者與md同名
        fpOutDocx = path.resolve(path.dirname(fpInMd), `${name !== '' ? toSafeName(name) : nameMd}.docx`)
    }
    if (name === '') {
        name = nameMd
    }

    //輸出位置(含上列推得者)不得與來源md、模板、彼此為同一檔, 先於連線與寫檔檢查
    let errOut = chkOutsApart(
        [{ name: 'opt.fpOutDocx', fp: fpOutDocx }, { name: 'opt.fpOutHtml', fp: fpOutHtml }],
        [{ name: 'opt.fpInMd', fp: fpInMd }, { name: 'opt.fpInTemp', fp: fpInTemp }]
    )
    if (errOut !== '') {
        return Promise.reject(errOut)
    }

    //out (依欲寫出之檔案決定)
    let out = 'docx'
    if (fpOutDocx !== '' && fpOutHtml !== '') {
        out = 'both'
    }
    else if (fpOutHtml !== '') {
        out = 'html'
    }

    //cOpt (各設定物件, 於首個await之前轉為JSON即取得快照, 呼叫端其後之改動不影響本次轉檔; 轉不成者為'', 於缺圖等檢查之後組cBody時回報)
    //  設定物件內層之值讀取拋錯、循環引用等即轉不成
    let optMd2html = rd('optMd2html', null, isPlainObj, 'a plain object')
    let optHtml2docx = rd('optHtml2docx', null, isPlainObj, 'a plain object')
    let keepCaption = readSwitchOpt(rd, 'keepCaption')
    let toc = readSwitchOpt(rd, 'toc')
    let needKeep = keepCaption !== false
    let needToc = toc !== false
    let cOpt = ''
    try {
        cOpt = JSON.stringify({
            ...(optMd2html !== null ? { optMd2html: snapOpt(optMd2html) } : {}),
            ...(optHtml2docx !== null ? { optHtml2docx: snapOpt(optHtml2docx) } : {}),
            ...(templateName !== '' ? { templateName } : {}),
            ...(needKeep ? { keepCaption } : {}),
            ...(needToc ? { toc } : {}),
        })
    }
    catch (err) {
        //見下方cBody
    }

    //md 與資產
    let md = ''
    let assets = []
    let missing = []
    try {
        md = readInput(fpInMd, 'opt.fpInMd').toString('utf8')
        let r = await readAssetsCore(md, path.dirname(fpInMd), fillTitle(path.parse(fpInMd).name), fillTitle(toSafeName(name)))
        assets = r.assets
        missing = r.missing
    }
    catch (err) {
        return Promise.reject(toErrText(err))
    }
    if (missing.length > 0) {
        //why: 轉檔端(w-md2html)對缺圖一律 reject, 本機先擋下可省去夾帶其餘資產之上傳
        return Promise.reject(`${missing.length} asset file(s) referenced in md do not exist: ${missing.join(', ')}`)
    }

    //body
    let body = {
        md,
        name,
        out,
        assets,
    }
    if (fpInTemp !== '') {
        if (!fsIsFile(fpInTemp, { followLink: true })) {
            return Promise.reject('fpInTemp does not exist') //why: 不回顯本機路徑(MD-D6, V20)
        }
        try {
            body.templateBase64 = readInput(fpInTemp, 'opt.fpInTemp').toString('base64')
        }
        catch (err) {
            return Promise.reject(toErrText(err))
        }
    }

    //headers
    let headers = { 'content-type': 'application/json' }
    if (token !== '') {
        headers['x-api-token'] = token
    }

    //post
    //why: 連線層失敗(網路瞬斷、服務端重啟、TCP 佇列滿)屬暫時性, 須重試;
    //     逾時與業務錯誤(HTTP 4xx/5xx)則不重試——前者重試只會更久, 後者重試結果相同(HTTP回應為fulfilled, 不重試)
    //     讀完回應本體才算一次嘗試成功: 本體讀到一半斷線者同樣重試, 讀取期間逾時者同樣以逾時回報
    //     重試不會在服務端留下未取走之結果: 服務端於同一請求內回覆結果, 回覆前即刪除該次之作業夾, 沒有另行保存待領之結果(見cvMdTo.mjs)
    let cBody = ''
    try {
        cBody = JSON.stringify({ ...body, ...JSON.parse(cOpt) })
    }
    catch (err) {
        return Promise.reject('invalid opt: must be serializable as JSON') //上列cOpt轉不成(為''), 或整份內容過大; 原錯誤可能含使用端內容故不傳出
    }
    let res = null
    try {
        res = await pmRetry(() => fetchText(`${url}/api/convert`, {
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
    let { rt, msg } = parseReply(res, errText)
    if (msg !== '') {
        return Promise.reject(`Conversion failed: ${msg}${textMissing(get(rt, 'missing'), errText)}`)
    }

    //圖名表名同頁與目錄之結果: 有要求且有產出 docx 時回應須帶該結果, 未帶代表服務端版本不支援而略過, 不寫出缺此處理之 docx
    if (needKeep && fpOutDocx !== '' && !isobj(get(rt, 'keepCaption'))) {
        return Promise.reject(`The conversion service did not report the keepCaption result, it may not support keepCaption, please update w-md2docx on the service: ${maskedUrl}`)
    }
    if (needToc && fpOutDocx !== '' && !isobj(get(rt, 'toc'))) {
        return Promise.reject(`The conversion service did not report the TOC result, it may not support toc, please update w-md2docx on the service: ${maskedUrl}`)
    }

    //rw
    let rw = { ms: rt.ms, nAssets: rt.nAssets, template: rt.template }
    if (isobj(get(rt, 'keepCaption'))) {
        rw.keepCaption = rt.keepCaption
    }
    if (isobj(get(rt, 'toc'))) {
        rw.toc = rt.toc
    }

    //items, 先確認各產物皆有內容才開始寫檔, 缺其一者不動任何既有之檔
    let items = [{ fp: fpOutHtml, tag: 'html' }, { fp: fpOutDocx, tag: 'docx' }].filter((v) => v.fp !== '')
    for (let v of items) {
        let b64 = get(rt, [v.tag, 'base64'], '')
        if (!isestr(b64)) {
            return Promise.reject(`the service did not return ${v.tag}`)
        }
        v.buf = Buffer.from(b64, 'base64')
        if (v.buf.length === 0) {
            return Promise.reject(`the service returned an empty ${v.tag}`)
        }
    }

    //why: 原子寫入(上層資料夾自動建立), 中途中止不留半份檔; 失敗訊息不含路徑(MD-D6)
    for (let { fp, tag, buf } of items) {
        let r = fsWriteBufferAtomic(fp, buf)
        if (get(r, 'error') !== undefined) {
            return Promise.reject(`Failed to write ${tag}: ${toErrText(r.error)}`)
        }
        rw[tag] = { fp, size: buf.length }
    }

    return rw
}


/**
 * 查詢轉檔服務之健康狀態
 *
 * opt之讀取與檢查同cvMdTo(非一般物件、url、port、環境變數WMD2DOCX_PORT給了而無效即reject且不連線)；回應不是成功者一律reject，訊息為'Health check failed: '接服務端之錯誤說明(處理同cvMdTo)，沒有者為HTTP狀態碼；reject訊息中之服務網址經遮罩(如'http://***')。
 *
 * @param {Object} [opt={}] 輸入設定物件，預設{}
 * @param {String} [opt.host='127.0.0.1'] 輸入服務主機位址(ip或網域)字串，IPv6位址可不帶中括號，全空白視為未給，未給則取環境變數WMD2DOCX_HOST，再無則用'127.0.0.1'，預設'127.0.0.1'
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
        res = await fetchText(`${url}/api/health`, { headers, signal: AbortSignal.timeout(timeoutMs) })
    }
    catch (err) {
        return Promise.reject(`Unable to connect to the conversion service ${maskedUrl}: ${errText(err)}`)
    }

    //rt
    let { rt, msg } = parseReply(res, errText)
    if (msg !== '') {
        return Promise.reject(`Health check failed: ${msg}`)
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
