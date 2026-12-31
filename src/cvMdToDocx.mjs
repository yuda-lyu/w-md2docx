import fs from 'fs'
import path from 'path'
import get from 'lodash-es/get.js'
import isestr from 'wsemi/src/isestr.mjs'
import isPlainObj from 'wsemi/src/isPlainObj.mjs'
import chkPath from 'wsemi/src/chkPath.mjs'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import genID from 'wsemi/src/genID.mjs'
import genTmpFilePath from 'wsemi/src/genTmpFilePath.mjs'
import fsWriteBufferAtomic from 'wsemi/src/fsWriteBufferAtomic.mjs'
import fsRenameFileSafe from 'wsemi/src/fsRenameFileSafe.mjs'
import fsDeleteFileSafe from 'wsemi/src/fsDeleteFileSafe.mjs'
import fsChkFileTarget from 'wsemi/src/fsChkFileTarget.mjs'
import fsGetEntryKind from 'wsemi/src/fsGetEntryKind.mjs'
import fsRealPath from 'wsemi/src/fsRealPath.mjs'
import fsIsFile from 'wsemi/src/fsIsFile.mjs'
import WMd2html from 'w-md2html/src/WMd2html.mjs'
import WHtml2docx from 'w-html2docx/src/WHtml2docx.mjs'
import addDocxToc from './addDocxToc.mjs'
import { prepDocxKeep } from './docxKeep.mjs'
import { genMark, lockFields, unlockFields, dropFields } from './docxFields.mjs'
import markHtmlFields from './htmlFields.mjs'
import takeDataSvgs, { isSvgBuf } from './htmlDataSvg.mjs'
import { toErrText, snapDeep, fixPath, readSwitchOpt, chkOutsApart, retryBusy, readQueueTimeoutMs, runExclusive, assertReadable, isImgFdLimit, descImgFdLimit } from './utils.mjs'


//getFpTempDef: 取未給模板時 w-html2docx 所用之模板位置(以載入當下之 cwd 依序查找, 取第一個存在者), 查無為'', 供檢查輸出位置不得為模板; 只用於檢查, 模板仍由 w-html2docx 自行查找
let fpsTempDef = ['src/tmp.docx', 'node_modules/w-html2docx/src/tmp.docx'].map((v) => path.resolve(v))
let getFpTempDef = () => fpsTempDef.find((fp) => fsIsFile(fp, { followLink: true })) || ''


/**
 * Markdown檔轉Docx檔
 *
 * 內部流程為md -> html -> docx。docx階段係調用本機Microsoft Word(win32com)，故僅能於已安裝Word之Windows執行，且同時間僅一份轉檔作業(內部佇列自動排隊)。
 *
 * 中介html一律以本機絕對路徑引用圖片(w-md2html之imgConvertToBase64: false，optMd2html不得覆寫)，不將圖片內嵌為base64，故圖片數量與總量不受字串長度及堆積上限限制；Word讀取圖檔後由w-html2docx斷開連結並內嵌於docx，docx不依賴原圖。png、jpg維持原格式與位元組，svg以向量(svg)加點陣預覽(png)內嵌。md引用之圖檔不存在時於md轉html階段reject並列出全部缺圖之絕對路徑；Word解析不到之圖(如網址取不到)則於html轉docx階段reject，訊息每行列出一個無法解析之來源(`unresolved linked picture: <來源>`)。以data:網址給之svg先寫成系統暫存夾之svg檔再供Word讀取，轉檔後刪除；其內容不能解析為svg者，於啟動Word前reject 'invalid md: N SVG picture(s) given as data URIs can not be parsed as SVG'。Word處理每張圖約需0.6秒。
 *
 * 全部步驟(轉檔、同頁處理、添加目錄)皆於fpOutDocx同資料夾之暫存檔進行，全部成功才以改名取代fpOutDocx；任一步失敗則reject，fpOutDocx維持原狀(原有之檔不變，原本沒有者仍沒有)，暫存檔刪除。fpOutDocx為指向檔案之連結者，取代其所指之檔，連結維持。最後取代不成者(如被其他程式開著)至多重試9次(同步等待，合計至多2250毫秒)，仍失敗則reject 'Failed to convert html to docx: can not write fpOutDocx'。取代後之檔採所在資料夾之權限；行程中止者會留下wmd-開頭之docx暫存檔。
 *
 * 輸出位置不得與輸入檔或彼此為同一檔(依實際位置判定，含大小寫、上層路徑、短檔名、連結與硬連結)，違者於任何寫入之前reject，如'invalid fpOutDocx: must not be the same file as fpInMd'；輸入檔含fpInMd與所用之模板(未給模板時為w-html2docx之內建模板)。
 *
 * 轉檔器htmlToDocx.exe之取得與校驗由w-html2docx負責：其不含於npm包，首次轉檔時下載並校驗後存入快取(位置與cwd無關，見w-html2docx README〈外部執行檔〉)；取不到時reject字串帶[E_OFFLINE_MISSING]等錯誤碼，本函數於其後附指引。預設模板則由w-html2docx以cwd查找，故未給fpInTemp時須於含node_modules/w-html2docx之專案根執行。
 *
 * w-html2docx(≥1.0.29)於轉檔器失敗(Word未安裝、模板無法開啟、另存失敗等)時以離開碼1 reject並帶轉檔器回報之原因，resolve前亦自行確認docx已產生；本函數將其訊息加上前綴原樣傳出，並再以產物實體檔之存在與大小把關一次，不會回報假成功。
 *
 * 模板與md(以html之style宣告)所帶之欄位，Word只更新只用文件自身內容者(目錄與交互參照、編號、頁碼與節、日期、統計、標題等文件摘要、運算與條件等，見docxFields.mjs之namesFree)；其餘保有原文字：會讀別的檔案、連線或詢問者(如INCLUDEPICTURE、INCLUDETEXT、LINK、DATABASE、FILLIN)、會帶出執行主機或暫存檔之資料者(如FILENAME、AUTHOR、USERNAME、TEMPLATE)、合併列印與表單等欄位，以及不認得者。此類欄位轉檔後仍為欄位，日後於Word內可照常更新；opt.imgFdLimit(或optMd2html.imgFdLimit)有給者，則移除會讀檔、連線、詢問與不認得之欄位而保留其文字。模板內有此類欄位者以處理後之暫存副本轉檔，模板檔不變。
 *
 * 以相對路徑給之輸入(含optMd2html.imgFdLimit、optHtml2docx.fpInTemp)於呼叫當時依工作目錄定案，其後改變工作目錄不影響本次轉檔。
 *
 * 設定物件(optMd2html、optHtml2docx、keepCaption、toc)須為一般物件(原型為Object.prototype或null)，類別實例與自訂原型之物件視為無效而用預設，opt.debug為true時警告；其內容於呼叫當下取快照(含內層之物件與陣列)，其後之改動不影響本次轉檔。
 *
 * keepCaption、toc、opt.imgFdLimit，以及模板或md含不可更新之欄位者，須將docx整份讀入記憶體，單檔上限為2 GiB-1位元組(fs.readFileSync)，超過時於讀檔前以指出原因之訊息reject，fpOutDocx維持原狀。
 *
 * @param {String} fpInMd 輸入來源Markdown檔位置字串，可以是指向檔案之連結，不存在時reject 'fpInMd does not exist'(訊息不帶路徑)
 * @param {String} fpOutDocx 輸入轉出Docx檔位置字串，須可寫成檔案，且不得與fpInMd、所用之模板為同一檔，所在資料夾不存在者自動建立
 * @param {Object} [opt={}] 輸入設定物件，須為一般物件(給了而非一般物件時reject 'invalid opt: must be a readable object')，只讀其自有屬性，預設{}
 * @param {Boolean|String} [opt.imgFdLimit=false] 輸入限定資源來源之資料夾，true為fpInMd所在資料夾，非全空白字串為該資料夾(相對路徑以cwd解析)；限定時md內可載入之資源(圖片、影音、svg與style之url()等)只准該資料夾內之本機圖檔、data:與錨點，否則於md轉html階段reject 'Failed to convert md to html: N resource reference(s) are not allowed by opt.imgFdLimit'(不啟動Word)，optMd2html之imgFdLimit不得放寬；轉出之docx亦不留下會讀檔、連線、詢問與不認得之欄位；未給、null或false不限定(md可引用本機任何圖檔與網址)，給了而非true、false或合於路徑規則之字串(全空白或含NUL者不合)時reject 'invalid opt.imgFdLimit: must be true, false or a non-blank path string without NUL'。md內容來自不受信任來源時應給true，預設false
 * @param {String} [opt.fpInTemp=''] 輸入Docx模板檔位置字串，可以是指向檔案之連結，未給則由w-html2docx使用其內建模板，不存在時reject 'fpInTemp does not exist'(訊息不帶路徑)，預設''
 * @param {String} [opt.fpOutHtml=''] 輸入另存中介Html檔位置字串，此檔為供Word轉檔之中介檔，以本機絕對路徑引用圖片而不自足(圖檔移走即無法顯示)，要自足之Html請改用w-md2html或cvMdTo之out為'html'；md轉html成功後即寫出，其後之步驟失敗時亦保留；不得與fpInMd、所用之模板、fpOutDocx為同一檔；未給或空字串則中介檔產於系統暫存夾並於轉檔後刪除，給了而無效(非字串、全空白、含NUL)時reject 'invalid opt.fpOutHtml: must be a non-blank path string without NUL (or an empty string for the default)'，預設''
 * @param {Object} [opt.optMd2html={}] 輸入傳予w-md2html之設定物件，須為一般物件(如imgWidthMax、fontSizeScale等)，其imgConvertToBase64恆為false，不採用給定值；讀取拋錯之鍵視為未給，預設{}
 * @param {Object} [opt.optHtml2docx={}] 輸入傳予w-html2docx之設定物件，須為一般物件(如imgRatioWidthMax、fontFamilies等)，其imgHeightReserveLines未給時預設4：行格線模板之圖片下方預留4格，供圖區塊間之空段落與至多2行之圖名使用，使整頁高之圖片與其圖名可同頁，無行格線之模板不生效，給null停用(見w-html2docx)；讀取拋錯之鍵視為未給，預設{}
 * @param {Boolean|Object} [opt.keepCaption=false] 輸入是否使圖名、表名與其圖、表同頁(不依附目錄)：轉檔後圖名表名設段落內不分頁，並與其下之表格或圖片、或其上之圖片設為同頁(可越過空段落；上下皆有圖表時依同類圖名表名之多數位置，平手時圖名取上方、表名取下方，見docxKeep.mjs之planKeepNext)，於添加目錄之前執行；true用預設，物件可給{labels}(見docxKeep.mjs之prepDocxKeep，與toc之labels各自獨立)；處理失敗時reject，fpOutDocx維持原狀，預設false
 * @param {Boolean|Object} [opt.toc=false] 輸入是否添加章節目錄、圖目錄、表目錄並重編頁碼(封面無頁碼、目錄為大寫羅馬數字、正文自1起)，true用預設，物件為addDocxToc之設定(見addDocxToc.mjs)；添加失敗時reject，fpOutDocx維持原狀，預設false
 * @param {Integer} [opt.queueTimeoutMs=null] 輸入每次等候Word之時限毫秒數，1至2147483647之整數(數字字串亦可)；同一行程內之轉檔與目錄更新共用一條佇列，逾時未輪到者不使用Word，reject 'Failed to convert html to docx: the conversion did not start in time'，於添加目錄時逾時者為'Failed to add the TOC: the conversion did not start in time'；一次轉檔於轉docx與更新目錄各等候一次，各自計時；有給時亦用於目錄(取代toc.queueTimeoutMs)，未給或非預期之輸入為不限等候(toc.queueTimeoutMs仍有效)，預設null
 * @returns {Promise} 回傳Promise，resolve回傳結果物件{fpOutDocx,sizeDocx,sizeHtml,ms,[fpOutHtml],[keepCaption],[toc]}，keepCaption為{figs,tabs,keepNext,keepLines,changed,warns,ms}(圖名數、表名數、新增與下段同頁及段落內不分頁之段落數、是否改寫、提示、耗時)，toc為addDocxToc之結果(文件無標題時僅含skip與ms)，reject回傳錯誤訊息
 * @example
 *
 * import cvMdToDocx from 'w-md2docx/src/cvMdToDocx.mjs'
 *
 * let r = await cvMdToDocx('./test/report.md', './test/report.docx', {
 *     fpInTemp: './src/templates/temp.docx',
 *     optMd2html: {
 *         imgWidthMax: '500px',
 *     },
 *     toc: true,
 * })
 * console.log(r)
 * // => { fpOutDocx: '…', sizeDocx: 41210, sizeHtml: 12345, ms: 12342, toc: { skip: '', cover: true, levels: [2, 4], lists: ['toc'], toc: 26, … } }
 *
 */
async function cvMdToDocx(fpInMd, fpOutDocx, opt = {}) {

    let msStart = Date.now()

    //check fpInMd
    if (!isestr(fpInMd)) {
        return Promise.reject('fpInMd must be a non-empty string')
    }
    fpInMd = path.resolve(fpInMd)
    if (!fsIsFile(fpInMd, { followLink: true })) {
        return Promise.reject('fpInMd does not exist') //不回顯路徑(dspec V20)
    }

    //check fpOutDocx
    if (!isestr(fpOutDocx)) {
        return Promise.reject('fpOutDocx must be a non-empty string')
    }
    fpOutDocx = path.resolve(fpOutDocx)

    //opt 一律於寫檔前讀完, 只讀自有屬性(dspec V4); 嚴格(給了而無效即reject, K3例外): fpOutHtml(寫入目標)、imgFdLimit(安全); 其餘無效採預設
    let rd = null
    let fpOutHtml = ''
    let imgFdLimit = false
    try {
        rd = getOptReader('w-md2docx cvMdToDocx', opt)
        fpOutHtml = rd.strict('fpOutHtml', '', (v) => v === '' || chkPath(v, 'opt.fpOutHtml', { nonBlank: true }) === '', 'a non-blank path string without NUL (or an empty string for the default)')
        imgFdLimit = rd.strict('imgFdLimit', false, isImgFdLimit, descImgFdLimit)
    }
    catch (err) {
        return Promise.reject(toErrText(err))
    }

    //fpOutHtml (未指定則產於系統暫存夾, 轉檔後刪除)
    let bKeepHtml = isestr(fpOutHtml)
    if (bKeepHtml) {
        fpOutHtml = path.resolve(fpOutHtml)
    }
    else {
        //檔名唯一(wsemi genTmpFilePath: 前綴+pid+亂數), 避免與被鎖定之同名殘檔衝突造成 EBUSY
        fpOutHtml = genTmpFilePath('html', { prefix: 'wmd2docx_' })
    }

    //optMd2html
    let optMd2html = fixPath(snapDeep(rd('optMd2html', {}, isPlainObj, 'a plain object')), 'imgFdLimit')

    //imgFdLimit之限定資料夾(true為md所在資料夾); 置於optMd2html展開之後, 其不得放寬
    let optLimit = {}
    if (imgFdLimit !== false) {
        optLimit.imgFdLimit = imgFdLimit === true ? path.dirname(fpInMd) : path.resolve(imgFdLimit)
    }
    let isLimited = get(Object.assign(Object.create(null), optMd2html, optLimit), 'imgFdLimit', null) !== null //只以optMd2html給者亦為限定; 不採用原型上之同名鍵

    //optHtml2docx (取快照, 避免改動呼叫端物件)
    let optHtml2docx = fixPath(snapDeep(rd('optHtml2docx', {}, isPlainObj, 'a plain object')), 'fpInTemp')

    //imgHeightReserveLines (未給時預設 4; 給 null 停用, 給其他值原樣交 w-html2docx 判斷, 其視無效值為不啟用)
    //why: 行格線模板(如 temp.docx)下 Word 將段落高進位為行距之整數倍, 原圖高上限(版心高之 0.937 倍)進位後擠掉其下之圖名,
    //     2026-10-10 Word 16 實測整頁高長圖 4 張與圖名皆不同頁, 預留 4 格後皆同頁; 4 = 圖區塊間之空段落 1 格 + 圖名至多 2 行(12pt 各 1 格) + 餘裕 1 格
    //     (段前段後距離、頁首頁尾高於邊界時每頁實際格數少於推算), 無行格線之模板不生效
    if (!Object.hasOwn(optHtml2docx, 'imgHeightReserveLines') || optHtml2docx.imgHeightReserveLines === undefined) {
        optHtml2docx.imgHeightReserveLines = 4
    }

    //fpInTemp (未給則交由 w-html2docx 使用內建模板)
    let fpInTemp = rd('fpInTemp', '', (v) => isestr(v), 'a non-empty string')

    //keepCaption, toc (false、true或設定物件); 與上列設定物件皆於首個await之前取快照, 呼叫端其後之改動不影響本次轉檔
    let keepCaption = readSwitchOpt(rd, 'keepCaption')
    let toc = readSwitchOpt(rd, 'toc')

    //queueTimeoutMs (每次等候Word之時限, null為不限)
    let queueTimeoutMs = readQueueTimeoutMs(rd)

    if (fpInTemp !== '') {
        fpInTemp = path.resolve(fpInTemp)
        if (!fsIsFile(fpInTemp, { followLink: true })) {
            return Promise.reject('fpInTemp does not exist') //不回顯路徑(dspec V20)
        }
        optHtml2docx.fpInTemp = fpInTemp
    }

    //輸出位置之檢查, 先於建資料夾與任何寫入: 須可寫成檔案, 且不得與來源md、所用之模板、彼此為同一檔
    let temp = { name: 'the default template of w-html2docx', fp: '' }
    if (Object.hasOwn(optHtml2docx, 'fpInTemp') && isestr(optHtml2docx.fpInTemp)) {
        temp = { name: fpInTemp !== '' ? 'opt.fpInTemp' : 'opt.optHtml2docx.fpInTemp', fp: path.resolve(optHtml2docx.fpInTemp) }
    }
    else {
        temp.fp = getFpTempDef()
    }
    let errOut = fsChkFileTarget(fpOutDocx, 'fpOutDocx') || chkOutsApart(
        [{ name: 'fpOutDocx', fp: fpOutDocx }, { name: 'opt.fpOutHtml', fp: bKeepHtml ? fpOutHtml : '' }],
        [{ name: 'fpInMd', fp: fpInMd }, temp]
    )
    if (errOut !== '') {
        return Promise.reject(errOut)
    }

    //fpFinal, 就位處: 輸出位置為檔案連結者為其所指之檔(連結維持), 其餘即輸出位置
    let fpFinal = fpOutDocx
    if (get(fsGetEntryKind(fpOutDocx), 'success') === 'link') {
        fpFinal = fsRealPath(fpOutDocx) || fpOutDocx
    }

    //fpTmp, 各步驟所處理之暫存檔, 全部成功才改名取代輸出檔, 故任一步失敗時輸出位置維持原狀(原有之檔不變, 原本沒有者仍沒有)
    //  與就位處同資料夾, 改名才能一次完成; 名稱取短(18字元), 因Word之完整路徑至多255字元
    let fpTmp = path.join(path.dirname(fpFinal), `wmd-${genID(9)}.docx`)

    //fpsTmpWord, 供Word讀取之系統暫存檔(改寫後之html、由data:取出之svg、處理欄位後之模板)
    let fpsTmpWord = []
    let genFpWord = (ext) => {
        let fp = genTmpFilePath(ext, { prefix: 'wmd2docx_' })
        fpsTmpWord.push(fp)
        return fp
    }

    try {

        //md -> html
        //note: w-md2html 係以 md 所在資料夾解析其內引用之相對路徑圖片; imgConvertToBase64 恆為 false(置於展開之後, 呼叫端不得覆寫),
        //      中介 html 以本機絕對路徑引用圖片, 由 Word 讀檔後經 w-html2docx 斷開連結內嵌, 故圖片量不受字串長度與堆積上限限制,
        //      但中介 html 不自足(圖檔移走即無法顯示), 且缺圖於此階段 reject
        fs.mkdirSync(path.dirname(fpOutHtml), { recursive: true })
        let errHtml = null
        await retryBusy(() => WMd2html(fpInMd, fpOutHtml, { ...optMd2html, ...optLimit, imgConvertToBase64: false }))
            .catch((err) => {
                errHtml = toErrText(err)
            })
        if (errHtml !== null) {
            return Promise.reject(`Failed to convert md to html: ${errHtml}`)
        }

        //驗證 html(產物實體檔為準, 不憑回傳值)
        if (!fsIsFile(fpOutHtml) || fs.statSync(fpOutHtml).size === 0) {
            return Promise.reject('Failed to convert md to html: html was not generated or is empty')
        }
        let sizeHtml = fs.statSync(fpOutHtml).size

        //模板內不可更新之欄位(如讀檔、連線、詢問), 於轉檔期間鎖定而保有原文字(規則帳本 R-FIELD-1); Word開啟模板時即可能更新, 故於此之前處理
        let keepFields = null
        if (temp.fp !== '') {
            let r = null
            try {
                r = lockFields(new Uint8Array(fs.readFileSync(temp.fp)))
            }
            catch (err) {
                //讀不出者照原模板交由Word判定
            }
            keepFields = get(r, 'keep', null)
            if (keepFields !== null) {
                optHtml2docx.fpInTemp = genFpWord('docx')
                fs.writeFileSync(optHtml2docx.fpInTemp, r.u8)
            }
        }

        //data:之SVG改為引用檔案, 欄位宣告加記號, 有改寫者另寫一份html供Word讀取(另存之fpOutHtml與sizeHtml不受影響), 沒有者照用原中介html
        //why: Word解析不到data:之SVG, 而內容不是SVG之檔則不報錯而成為破圖, 故先判斷內容再啟動Word(規則帳本 R-IMG-5)
        let fpHtmlWord = fpOutHtml
        let htmlOri = await retryBusy(async () => fs.readFileSync(fpOutHtml, 'utf8'))
        let rSvg = takeDataSvgs(htmlOri, () => genFpWord('svg'))
        if (rSvg.svgs.length > 0) {
            let nBad = 0
            for (let v of rSvg.svgs) {
                nBad += await isSvgBuf(v.buf) ? 0 : 1
            }
            if (nBad > 0) {
                return Promise.reject(`invalid md: ${nBad} SVG picture(s) given as data URIs can not be parsed as SVG`)
            }
            for (let v of rSvg.svgs) {
                fs.writeFileSync(v.fp, v.buf)
            }
        }
        let mark = get(keepFields, 'mark', genMark())
        let htmlWord = markHtmlFields(rSvg.html, mark)
        if (htmlWord !== rSvg.html) {
            keepFields = keepFields ?? { mark, keys: null }
        }
        if (htmlWord !== htmlOri) {
            fpHtmlWord = genFpWord('html')
            fs.writeFileSync(fpHtmlWord, htmlWord, 'utf8')
        }

        //html -> docx(排隊逐一執行, 避免同時調用本機 Word)
        //note: 轉檔器之取得與校驗由 WHtml2docx 內部的 ensureBins 負責, 此處不得事前檢查,
        //      否則下層之取得機制永遠不會被執行
        fs.mkdirSync(path.dirname(fpTmp), { recursive: true })
        let errDocx = null
        await runExclusive(() => retryBusy(() => WHtml2docx(fpHtmlWord, fpTmp, optHtml2docx)), { queueTimeoutMs })
            .catch((err) => {
                errDocx = toErrText(err)
            })
        if (errDocx !== null) {
            //預設模板以 cwd 查找, 查找失敗之訊息為 can not find folder for tmp.docx, 保留原文並補上 cwd 與執行位置提示
            if (errDocx.indexOf('can not find folder for tmp.docx') >= 0) {
                errDocx = `${errDocx} (cwd=${path.resolve()}, w-html2docx resolves its default template from cwd, please run from the project root that contains node_modules/w-html2docx or give fpInTemp)`
            }
            //轉檔器取不到(離線缺檔、校驗不符、下載失敗等)之訊息以 [E_xxx] 錯誤碼開頭, 保留原文並附說明檔指引
            if (/^\[E_[A-Z0-9_]+\] /.test(errDocx)) {
                errDocx = `${errDocx} (the external executable htmlToDocx.exe of w-html2docx is not available, see the section "外部執行檔" of the README of w-html2docx for W_BIN_CACHE, W_BIN_MIRROR, W_BIN_OFFLINE and WHtml2docx.ensureBins())`
            }
            return Promise.reject(`Failed to convert html to docx: ${errDocx}`)
        }

        //驗證 docx(第二道防線)
        //note: w-html2docx ≥1.0.29 於轉檔器失敗時已自行 reject(離開碼1, 帶轉檔器原因), resolve 前亦確認 docx 已產生且非空,
        //      此處再以產物實體檔為準把關一次, 涵蓋其 resolve 後檔案又消失等非預期情形, 不憑回傳值
        if (!fsIsFile(fpTmp) || fs.statSync(fpTmp).size === 0) {
            return Promise.reject('docx was not generated: please make sure Microsoft Word is installed and no stale WINWORD process is locking the files')
        }

        //解除欄位之鎖定與記號; 限定資源來源者另移除會讀檔、連線、詢問與不認得之欄位(md與模板皆可能帶入), 保留其結果文字
        if (keepFields !== null || isLimited) {
            try {
                assertReadable(fpTmp, 'docx')
                let b = fs.readFileSync(fpTmp)
                let u8Ori = new Uint8Array(b.buffer, b.byteOffset, b.length) //共用同一份記憶體, docx可達數百MB
                let u8 = keepFields !== null ? unlockFields(u8Ori, keepFields) : u8Ori
                u8 = (isLimited ? dropFields(u8) : null) ?? u8
                if (u8 !== u8Ori) {
                    fs.writeFileSync(fpTmp, u8)
                }
            }
            catch (err) {
                return Promise.reject(`Failed to convert html to docx: can not restore the fields: ${toErrText(err)}`)
            }
        }

        //圖名表名與其圖表同頁(不依附目錄)
        //note: 於添加目錄之前獨立執行, 使目錄略過(文件無標題)或目錄之 keepWithObject 為 false 時仍套用; 兩者同開時目錄之同一處理遇已有之設定即原樣回傳
        let rKeep = null
        if (keepCaption !== false) {
            let msKeep = Date.now()
            let errKeep = null
            try {
                assertReadable(fpTmp, 'docx') //整份讀入記憶體, 超過 fs.readFileSync 上限時於讀檔前以明確訊息拋出
                let r = prepDocxKeep(new Uint8Array(fs.readFileSync(fpTmp)), keepCaption)
                if (r.info.changed) {
                    //以 wsemi fsWriteBufferAtomic 原子寫入(同夾暫存檔再改名, 占用類錯誤重試), 寫入中斷時不留半份 docx
                    let rw = fsWriteBufferAtomic(fpTmp, r.u8)
                    if (get(rw, 'error') !== undefined) {
                        throw new Error(`can not write docx: ${toErrText(rw.error)}`)
                    }
                }
                rKeep = { ...r.info, ms: Date.now() - msKeep }
            }
            catch (err) {
                errKeep = toErrText(err)
            }
            if (errKeep !== null) {
                return Promise.reject(`Failed to keep the captions with their figures and tables: ${errKeep}`)
            }
        }

        //添加目錄並重編頁碼
        //note: 須於轉檔佇列之外呼叫, addDocxToc 內部之 Word 更新另行排隊; 若於佇列內呼叫, 兩者互等而永不完成
        let rToc = null
        if (toc !== false) {
            let errToc = null
            let optToc = { ...toc } //true展開為{}, 即用預設
            if (queueTimeoutMs !== null) {
                optToc.queueTimeoutMs = queueTimeoutMs //外層有給才取代toc內自給者
            }
            rToc = await addDocxToc(fpTmp, optToc)
                .catch((err) => {
                    errToc = toErrText(err)
                })
            if (errToc !== null) {
                return Promise.reject(`Failed to add the TOC: ${errToc}`)
            }
        }

        //就位: 以改名取代輸出檔; 目標被其他程式開著者於其內重試(9次, 合計至多2250毫秒, 同addDocxToc), 仍不成者輸出檔不變
        let sizeDocx = fs.statSync(fpTmp).size
        if (get(fsRenameFileSafe(fpTmp, fpFinal, { overwrite: true, retries: 9 }), 'error') !== undefined) {
            return Promise.reject('Failed to convert html to docx: can not write fpOutDocx')
        }

        let rt = {
            fpOutDocx,
            sizeDocx,
            sizeHtml,
            ms: Date.now() - msStart,
        }
        if (bKeepHtml) {
            rt.fpOutHtml = fpOutHtml
        }
        if (rKeep !== null) {
            rt.keepCaption = rKeep
        }
        if (rToc !== null) {
            rt.toc = rToc
        }

        return rt

    }
    finally {

        //刪除暫存 docx(成功時已改名就位而不存在, 視為已刪除; 被鎖就略過)
        fsDeleteFileSafe(fpTmp)

        //刪除供Word讀取之暫存檔(被鎖就略過)
        for (let fp of fpsTmpWord) {
            fsDeleteFileSafe(fp)
        }

        //刪除中介 html(使用者指定保留者不刪; 被鎖就略過, 留待系統暫存清理)
        if (!bKeepHtml && fsIsFile(fpOutHtml)) {
            try {
                fs.unlinkSync(fpOutHtml)
            }
            catch (err) {
                //殘檔被鎖, 略過
            }
        }

    }

}


export default cvMdToDocx
