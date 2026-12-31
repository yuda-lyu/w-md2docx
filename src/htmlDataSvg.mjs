//htmlDataSvg: 轉docx之中介html內, 以data:網址給之SVG圖改為引用檔案(規則帳本 R-IMG-5)
//why: Word匯入html時認得data:之PNG、JPG與本機之SVG檔, 但解析不到data:之SVG, 整份轉檔因而失敗; 改為檔案後與以檔案給之SVG同一處理


//refs, unescAttr, escAttr: 屬性值之字元參照, 只有DOM序列化會寫出之五種
let refs = { '&lt;': '<', '&gt;': '>', '&quot;': '"', '&nbsp;': String.fromCharCode(160), '&amp;': '&' }
let unescAttr = (s) => s.replace(/&(?:lt|gt|quot|nbsp|amp);/g, (m) => refs[m])
let escAttr = (s) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;')


//findSrc: 自i(標籤名之後)起找該img標籤之src屬性值, 回傳[起, 迄), 沒有者為null; 該html由w-md2html經DOM序列化, 屬性值一律以雙引號包住
//note: 逐屬性以indexOf前進, 不以單一正規式比對整個標籤: 屬性值可為數十MB之data:網址, 正規式之回溯堆疊會不足而拋錯
function findSrc(html, i) {
    for (;;) {
        let q = html.indexOf('"', i)
        let g = html.indexOf('>', i)
        let e = q < 0 ? -1 : html.indexOf('"', q + 1)
        if (e < 0 || g < q) {
            return null //沒有下一個屬性值、標籤已結束, 或沒有結尾(g為-1)
        }
        if (/\ssrc=$/i.test(html.slice(i, q))) {
            return [q + 1, e]
        }
        i = e + 1
    }
}


//decodeUri: 取data:網址之內容Buffer; 先還原百分比編碼(不合法者照留), 再依有無;base64解碼; 沒有逗號者為空內容
function decodeUri(uri) {
    let i = uri.indexOf(',')
    if (i < 0) {
        return Buffer.alloc(0)
    }
    let bytes = Buffer.from(uri.slice(i + 1)).toString('latin1').replace(/%([0-9A-Fa-f]{2})/g, (m, h) => String.fromCharCode(parseInt(h, 16)))
    return Buffer.from(bytes, /;\s*base64\s*$/i.test(uri.slice(0, i)) ? 'base64' : 'latin1')
}


/**
 * 將html內以data:網址給之SVG圖改為引用檔案
 *
 * 只處理img標籤之src為data:image/svg+xml者，其餘內容(含data:之PNG、JPG)原樣；不讀寫檔案，由呼叫端依回傳之svgs寫檔。相同之網址只列一次。
 *
 * @param {String} html 輸入w-md2html產出之html字串
 * @param {Function} genFp 輸入產生svg檔絕對路徑之函數，每個不同之圖呼叫一次
 * @returns {Object} 回傳物件{html,svgs}，html為改寫後之內容，svgs為須寫出之檔陣列[{fp,buf}]，沒有此類圖者為原字串與空陣列
 * @example
 *
 * let r = takeDataSvgs('<img src="data:image/svg+xml;base64,PHN2Zy8+">', () => 'C:\\tmp\\a.svg')
 * console.log(r.html, r.svgs[0].buf.toString())
 * // => '<img src="C:\tmp\a.svg">' '<svg/>'
 *
 */
function takeDataSvgs(html, genFp) {
    let svgs = new Map()
    let segs = []
    let iDone = 0 //已輸出至此
    for (let m of html.matchAll(/<img(?=\s)/gi)) {
        let r = findSrc(html, m.index + m[0].length)
        if (r === null || !/^data:image\/svg\+xml[;,]/i.test(html.slice(r[0], r[0] + 20))) {
            continue
        }
        let src = html.slice(r[0], r[1])
        if (!svgs.has(src)) {
            svgs.set(src, { fp: genFp(), buf: decodeUri(unescAttr(src)) })
        }
        segs.push(html.slice(iDone, r[0]), escAttr(svgs.get(src).fp))
        iDone = r[1]
    }
    segs.push(html.slice(iDone))
    return { html: segs.join(''), svgs: [...svgs.values()] }
}


/**
 * 判斷內容是否為可解析之SVG
 *
 * Word對內容損壞、空白或非SVG之檔不回報錯誤，產出之docx內為破圖，故須於交給Word之前判斷。
 *
 * 每次判斷後即釋放解析所用之記憶體，並於resolve前讓出一次事件循環，連續判斷多張時記憶體不隨張數累積。
 *
 * @param {Buffer} buf 輸入內容Buffer
 * @returns {Promise} 回傳Promise，resolve回傳是否為格式正確之XML且根元素為svg之布林值，內容不能解析者為false而不reject；解析器本身載入失敗者照樣reject
 */
async function isSvgBuf(buf) {
    let { JSDOM } = await import('jsdom')
    let b = false
    try {
        let { window } = new JSDOM(buf, { contentType: 'image/svg+xml' })
        let el = window.document.documentElement
        b = el.localName === 'svg' && el.namespaceURI === 'http://www.w3.org/2000/svg'
        window.close()
    }
    catch (err) {
        //不能解析
    }
    await new Promise((resolve) => setTimeout(resolve, 0)) //why: 已關閉之視窗須待下一個巨任務才能回收, 只以微任務相接者逐張累積
    return b
}


export default takeDataSvgs
export { isSvgBuf }
