import fs from 'fs'
import os from 'os'
import path from 'path'
import get from 'lodash-es/get.js'
import isstr from 'wsemi/src/isstr.mjs'
import isestr from 'wsemi/src/isestr.mjs'
import isbol from 'wsemi/src/isbol.mjs'
import isobj from 'wsemi/src/isobj.mjs'
import isPlainObj from 'wsemi/src/isPlainObj.mjs'
import isarr from 'wsemi/src/isarr.mjs'
import isb64 from 'wsemi/src/isb64.mjs'
import chkPath from 'wsemi/src/chkPath.mjs'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import fsIsFile from 'wsemi/src/fsIsFile.mjs'
import WMd2html from 'w-md2html/src/WMd2html.mjs'
import cvMdToDocx from './cvMdToDocx.mjs'
import { mimeHtml, mimeDocx, toErrText, snapDeep, fixPath, readSwitchOpt, retryBusy, readQueueTimeoutMs, toSafeName, writeAssets, genJobName, transErrAsset, assertB64Fit, isImgFdLimit, descImgFdLimit } from './utils.mjs'


/**
 * Markdown內容轉Html與Docx內容
 *
 * 與cvMdToDocx之差異：本函數接收Markdown「內容」與其引用之資產(圖片等)，於獨立工作資料夾內還原後轉檔，完成後回傳產物之base64內容並清除工作資料夾。適用於服務端等無實體來源檔之情境；有實體md檔者請直接用cvMdToDocx。
 *
 * 回傳之html恆為自足(圖片以base64內嵌，不論optMd2html之imgConvertToBase64為何)，與轉docx用之中介html(以工作夾內圖檔之絕對路徑引用圖片，見cvMdToDocx)分開產製；out含html時先於轉docx前產製，圖片base64總量超過w-md2html之上限或圖片缺漏時，不啟動Word即reject。
 *
 * 設定物件(optMd2html、optHtml2docx、keepCaption、toc)須為一般物件(原型為Object.prototype或null)，類別實例與自訂原型之物件視為無效而用預設，opt.debug為true時警告；其內容於呼叫當下取快照(含內層之物件與陣列)，其後之改動不影響本次轉檔。
 *
 * docx與html以base64置於同一回傳物件(服務端更置於單一JSON字串)，受字串長度上限限制：各檔base64字元數合計超過上限(約401,866,734位元組之檔案)時，於讀檔與轉base64前以指出原因之訊息reject；要取得更大之docx請用cvMdToDocx直接寫檔。
 *
 * @param {Object} [opt={}] 輸入設定物件，須為一般物件，給了而非一般物件時reject 'invalid opt: must be a readable object'，預設{}
 * @param {String} [opt.md=''] 輸入Markdown內容字串，與mdBase64二擇一(兩者皆給時用md)
 * @param {String} [opt.mdBase64=''] 輸入Markdown內容之base64字串(wsemi之isb64，不容許空白與換行)，與md二擇一；未給或空字串視為未給，給了而非base64字串時(不論md是否另給)reject 'invalid opt.mdBase64: must be a base64 string'
 * @param {String} [opt.name='output'] 輸入輸出檔名主體字串(不含副檔名)，將自動移除路徑成分並轉為Windows可用之檔名(見utils之toSafeName)，實際採用者見回傳之name與fileName，預設'output'
 * @param {String} [opt.out='docx'] 輸入產出類型字串，可為'html'、'docx'、'both'，預設'docx'
 * @param {Array} [opt.assets=[]] 輸入md內引用之相對路徑資產陣列，格式[{path,base64}]，路徑(含Windows保留之名稱、以點或空格結尾之名稱、寫不成檔案者)或base64無效時reject以'invalid assets[i].'開頭之訊息(見utils之writeAssets)，預設[]
 * @param {String} [opt.dirWork=''] 輸入工作資料夾根位置字串，未給或空字串則用系統暫存夾下之w-md2docx，給了而無效(非字串、全空白、含NUL)時reject 'invalid opt.dirWork: must be a non-blank path string without NUL (or an empty string for the default)'且不建立任何資料夾，預設''
 * @param {String} [opt.fpInTemp=''] 輸入Docx模板檔位置字串，未給則由w-html2docx使用其內建模板，預設''
 * @param {Boolean|String} [opt.imgFdLimit=false] 輸入限定資源來源之資料夾，true為本次作業夾(只准assets所給之圖檔)，非全空白字串為該資料夾(相對路徑以cwd解析；md與assets一律寫於本次作業夾，故指向他處時引用assets所給之圖亦被拒，一般應給true)，轉html與轉docx皆套用；限定時md內可載入之資源(圖片、影音、svg與style之url()等)只准該資料夾內之本機圖檔、data:與錨點，否則reject 'Failed to convert md to html: N resource reference(s) are not allowed by opt.imgFdLimit'(不啟動Word)，optMd2html之imgFdLimit不得放寬；轉出之docx亦不留下會讀檔、連線、詢問與不認得之欄位(見cvMdToDocx)；未給、null或false不限定(md可引用本機任何圖檔與網址)，給了而非true、false或合於路徑規則之字串(全空白或含NUL者不合)時reject 'invalid opt.imgFdLimit: must be true, false or a non-blank path string without NUL'且不建立任何資料夾。md內容來自不受信任來源時應給true，預設false
 * @param {Object} [opt.optMd2html={}] 輸入傳予w-md2html之設定物件，須為一般物件，讀取拋錯之鍵視為未給，預設{}
 * @param {Object} [opt.optHtml2docx={}] 輸入傳予w-html2docx之設定物件，須為一般物件，其imgHeightReserveLines未給時由cvMdToDocx預設4(行格線模板之圖片下方預留格數，給null停用)，讀取拋錯之鍵視為未給，預設{}
 * @param {Boolean} [opt.keepWork=false] 輸入是否保留工作資料夾供除錯布林值，預設false
 * @param {Boolean|Object} [opt.keepCaption=false] 輸入是否使圖名、表名與其圖、表同頁(true或{labels})，傳予cvMdToDocx，僅於產出docx時有效，預設false
 * @param {Boolean|Object} [opt.toc=false] 輸入是否添加章節目錄、圖目錄、表目錄並重編頁碼(true或addDocxToc之設定物件)，傳予cvMdToDocx，僅於產出docx時有效，預設false
 * @param {Integer} [opt.queueTimeoutMs=null] 輸入每次等候Word之時限毫秒數，1至2147483647之整數(數字字串亦可)，傳予cvMdToDocx(逾時之訊息與計時見該函數)，僅於產出docx時有效；未給或非預期之輸入為不限等候，預設null
 * @returns {Promise} 回傳Promise，resolve回傳結果物件{name,out,ms,nAssets,[msDocx],[html],[docx],[keepCaption],[toc]}，其中html與docx為{fileName,mime,size,base64}，keepCaption與toc為cvMdToDocx之同名結果(有要求且產出docx時才有)，reject回傳錯誤訊息
 * @example
 *
 * import cvMdTo from 'w-md2docx/src/cvMdTo.mjs'
 *
 * let r = await cvMdTo({
 *     md: '# 標題\n\n<img src="pics/圖.png" />',
 *     name: '報告R00.01',
 *     out: 'docx',
 *     assets: [{ path: 'pics/圖.png', base64: '…' }],
 * })
 * console.log(r)
 * // => { name: '報告R00.01', out: 'docx', ms: 8342, nAssets: 1, msDocx: 8300, docx: { fileName: '報告R00.01.docx', mime: '…', size: 39856, base64: '…' } }
 *
 */
async function cvMdTo(opt = {}) {

    let msStart = Date.now()

    //opt 一律於建立作業夾前讀完; 嚴格(給了而無效即 reject, dspec K3 例外): mdBase64(決定轉換之內容)、dirWork(寫入與刪除之位置)、imgFdLimit(安全); 其餘無效採預設
    let rd = null
    let mdBase64 = ''
    let dirWork = ''
    let imgFdLimit = false
    try {
        rd = getOptReader('w-md2docx cvMdTo', opt)
        mdBase64 = rd.strict('mdBase64', '', (v) => v === '' || (isstr(v) && isb64(v)), 'a base64 string')
        dirWork = rd.strict('dirWork', '', (v) => v === '' || chkPath(v, 'opt.dirWork', { nonBlank: true }) === '', 'a non-blank path string without NUL (or an empty string for the default)')
        imgFdLimit = rd.strict('imgFdLimit', false, isImgFdLimit, descImgFdLimit)
    }
    catch (err) {
        return Promise.reject(toErrText(err))
    }

    //out
    let out = rd.enum('out', 'docx', ['html', 'docx', 'both'])
    let needHtml = (out === 'html' || out === 'both')
    let needDocx = (out === 'docx' || out === 'both')

    //md
    let md = ''
    let mdIn = rd.read('md')
    if (isestr(mdIn)) {
        md = mdIn
    }
    else if (mdBase64 !== '') {
        md = Buffer.from(mdBase64, 'base64').toString('utf8')
    }
    if (md.trim() === '') {
        return Promise.reject('md is empty: md (string) or mdBase64 is required')
    }

    //name
    let name = toSafeName(rd.read('name'))

    //assets
    let assets = rd('assets', [], (v) => isarr(v), 'an array')

    //dirWork (未指定則用系統暫存夾)
    if (dirWork === '') {
        dirWork = path.join(os.tmpdir(), 'w-md2docx')
    }
    dirWork = path.resolve(dirWork)

    //fpInTemp (存在性由 cvMdToDocx 檢查)
    let fpInTemp = rd('fpInTemp', '', (v) => isestr(v), 'a non-empty string')
    if (fpInTemp !== '') {
        fpInTemp = path.resolve(fpInTemp)
    }

    //optMd2html
    let optMd2html = fixPath(snapDeep(rd('optMd2html', {}, isPlainObj, 'a plain object')), 'imgFdLimit')

    //optHtml2docx
    let optHtml2docx = fixPath(snapDeep(rd('optHtml2docx', {}, isPlainObj, 'a plain object')), 'fpInTemp')

    //keepWork (除錯用, 保留工作資料夾)
    let keepWork = rd('keepWork', false, (v) => isbol(v), 'a boolean')

    //keepCaption, toc (false、true或設定物件); 與上列設定物件皆於首個await之前取快照, 呼叫端其後之改動不影響本次轉檔
    let keepCaption = readSwitchOpt(rd, 'keepCaption')
    let toc = readSwitchOpt(rd, 'toc')

    //queueTimeoutMs (每次等候Word之時限, null為不限)
    let queueTimeoutMs = readQueueTimeoutMs(rd)

    //dirJob (每次作業獨立資料夾, 使同名檔案與資產互不干擾)
    let dirJob = path.resolve(dirWork, genJobName())
    fs.mkdirSync(dirJob, { recursive: true })

    //imgFdLimit之限定資料夾(true為本次作業夾); 置於optMd2html展開之後, 其不得放寬; 轉docx時一併傳予cvMdToDocx
    let optLimit = {}
    if (imgFdLimit !== false) {
        optLimit.imgFdLimit = imgFdLimit === true ? dirJob : path.resolve(imgFdLimit)
    }

    let rt = {
        name,
        out,
        ms: 0,
        nAssets: 0,
    }

    try {

        //寫入 md (資產以 md 所在資料夾為基準解析, 故兩者同置於 dirJob)
        let fpMd = path.resolve(dirJob, `${name}.md`)
        fs.writeFileSync(fpMd, md, 'utf8')

        //寫入資產
        try {
            rt.nAssets = writeAssets(dirJob, assets)
        }
        catch (err) {
            return Promise.reject(toErrText(err))
        }

        //fpHtml: 回傳用之自足 html(圖片 base64 內嵌); fpDocx: 回傳用之 docx
        let fpHtml = path.resolve(dirJob, `${name}.html`)
        let fpDocx = path.resolve(dirJob, `${name}.docx`)

        if (needHtml) {

            //md -> html (先於 docx 產製: 圖片缺漏或 base64 總量超過 w-md2html 之上限時, 不啟動 Word 即 reject)
            //why: 回傳內容須可獨立使用, 故不論 optMd2html 如何一律內嵌(置於展開之後, 呼叫端不得覆寫); 與轉 docx 用之中介 html 分開產製,
            //     後者以工作夾內圖檔之絕對路徑引用圖片, 工作夾於回傳後即刪除
            let errHtml = null
            await retryBusy(() => WMd2html(fpMd, fpHtml, { ...optMd2html, ...optLimit, imgConvertToBase64: true }))
                .catch((err) => {
                    errHtml = toErrText(err)
                })
            if (errHtml !== null) {
                return Promise.reject(transErrAsset(`Failed to convert md to html: ${errHtml}`, dirJob))
            }
            if (!fsIsFile(fpHtml) || fs.statSync(fpHtml).size === 0) {
                return Promise.reject('Failed to convert md to html: html was not generated or is empty')
            }

        }

        if (needDocx) {

            //md -> html -> docx (中介 html 另置於作業夾, 除錯模式保留時可查看交予 Word 之內容)
            let errDocx = null
            let r = await cvMdToDocx(fpMd, fpDocx, {
                fpInTemp,
                fpOutHtml: path.resolve(dirJob, `${name}.word.html`),
                optMd2html,
                optHtml2docx,
                keepCaption,
                toc,
                queueTimeoutMs,
                ...optLimit,
            })
                .catch((err) => {
                    errDocx = transErrAsset(toErrText(err), dirJob)
                })
            if (errDocx !== null) {
                return Promise.reject(errDocx)
            }

            rt.msDocx = get(r, 'ms', 0)

            //圖名表名同頁與目錄之結果(與 cvMdToDocx 一致帶出, 供服務端回應與用戶端得知是否已處理或略過)
            if (isobj(get(r, 'keepCaption'))) {
                rt.keepCaption = r.keepCaption
            }
            if (isobj(get(r, 'toc'))) {
                rt.toc = r.toc
            }

        }

        //回傳內容以 base64 置於單一(服務端為 JSON)字串, 受字串長度上限限制: 讀檔與轉 base64 前先以檔案大小確認, 超過則以明確訊息 reject
        let sizes = {}
        if (needDocx) {
            sizes.docx = fs.statSync(fpDocx).size
        }
        if (needHtml) {
            sizes.html = fs.statSync(fpHtml).size
        }
        try {
            assertB64Fit(sizes)
        }
        catch (err) {
            return Promise.reject(toErrText(err))
        }

        if (needDocx) {
            let buf = fs.readFileSync(fpDocx)
            rt.docx = {
                fileName: `${name}.docx`,
                mime: mimeDocx,
                size: buf.length,
                base64: buf.toString('base64'),
            }
        }

        if (needHtml) {
            let buf = fs.readFileSync(fpHtml)
            rt.html = {
                fileName: `${name}.html`,
                mime: mimeHtml,
                size: buf.length,
                base64: buf.toString('base64'),
            }
        }

        rt.ms = Date.now() - msStart
        return rt

    }
    finally {

        //清除作業資料夾(除錯模式保留)
        if (!keepWork) {
            try {
                fs.rmSync(dirJob, { recursive: true, force: true })
            }
            catch (err) {
                //殘檔被鎖, 留待下次清理
            }
        }

    }

}


export default cvMdTo
