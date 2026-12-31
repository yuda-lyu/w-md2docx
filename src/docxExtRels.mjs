import { unzipSync } from 'fflate'
import { decodeXml } from './docxXml.mjs'


//上限: 關聯檔之個數與解開後之合計位元組數; 逾者視為損壞(一般模板為數十個、合計數十KB)
let maxFiles = 1000
let maxSize = 4 * 1024 * 1024


//typesLink: 超連結之關聯型別(過渡與嚴格兩種命名), 須完全相同; 點選才開啟, Word開檔時不讀取
let typesLink = [
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
    'http://purl.oclc.org/ooxml/officeDocument/relationships/hyperlink',
]


//nameOf: 取檔案於docx內之名稱供比對(反斜線視為斜線, 還原百分號編碼, 不分大小寫)
function nameOf(name) {
    try {
        name = decodeURIComponent(name)
    }
    catch (err) {
        //不是百分號編碼, 照用原名
    }
    return name.replace(/\\/g, '/').toLowerCase()
}


//readRels: 解出全部關聯檔, 回傳各檔內容之陣列; 個數、大小、重名者拋錯(於解壓縮之前判斷)
//note: 以宣告之大小為準; 實際較大者fflate只取到宣告之大小, 其後之內容不影響判定(根元素已結束者其後不得再有元素, 未結束者不是合法XML)
function readRels(u8) {
    let names = new Set()
    let size = 0
    let z = unzipSync(u8, {
        filter: (f) => {
            let name = nameOf(f.name)
            if (!/\.rels/.test(name)) { //不限於結尾, 分段存放者(.rels/[0].piece)亦取出, 其單一分段不是合法XML而視為損壞
                return false
            }
            if (names.has(name)) {
                throw new Error('duplicate relationships part')
            }
            names.add(name)
            size += Math.max(f.size, f.originalSize) //未壓縮存放者以size取內容
            if (names.size > maxFiles || size > maxSize) {
                throw new Error('relationships parts are too many or too large')
            }
            return true
        },
    })
    if (names.size === 0) {
        throw new Error('no relationships part')
    }
    return Object.values(z)
}


//msgsBad: 各種不收之關聯之說明
let msgsBad = {
    ext: 'must not contain external relationships other than hyperlinks',
    chunk: 'must not contain imported documents (altChunk)',
}


//findBad: 取關聯檔內不收之關聯之說明, 沒有為''; 逐一看全部元素而不限名稱, 屬性不看前綴與大小寫
function findBad(doc) {
    for (let el of doc.getElementsByTagName('*')) {
        for (let a of el.attributes) {
            let name = a.localName.toLowerCase()
            let value = a.value.trim().toLowerCase()
            if (name === 'targetmode' && value === 'external' && !typesLink.includes(el.getAttribute('Type'))) {
                return msgsBad.ext
            }
            if (name === 'type' && value.endsWith('/afchunk')) {
                return msgsBad.chunk
            }
        }
    }
    return ''
}


/**
 * 檢查docx之關聯：不得含超連結以外之外部關聯與夾帶之匯入內容
 *
 * 外部關聯為docx內指向檔案以外資源之關聯(如連結圖片、附加範本、連結物件)，Word開檔時可能讀取。讀取docx內全部關聯檔，凡TargetMode為External(不分大小寫，去除頭尾空白，實體編碼者先還原)而關聯型別不是超連結者不收。夾帶之匯入內容(altChunk，關聯型別結尾為/aFChunk，不論TargetMode)為Word開檔時才併入之另一份文件，其內容不在檢查範圍，故亦不收。
 *
 * 內容不是docx、關聯檔不是合法XML、編碼不是UTF-8或UTF-16、含DTD、名稱重複、個數逾1000或解開後合計逾4 MiB者無法判定而reject，由呼叫端視為損壞之docx。
 *
 * @param {Uint8Array} u8 輸入docx檔之內容
 * @returns {Promise} 回傳Promise，resolve回傳不收之說明字串(如'must not contain external relationships other than hyperlinks')，可收者為''，reject回傳Error(無法判定)
 */
async function chkDocxRels(u8) {
    let parts = readRels(u8)
    let { JSDOM } = await import('jsdom') //jsdom載入約半秒, 用到才載入
    for (let part of parts) {
        let { window } = new JSDOM(decodeXml(part, 'a relationships part'), { contentType: 'application/xml' }) //不是合法XML者拋錯
        let msg = findBad(window.document)
        window.close()
        if (msg !== '') {
            return msg
        }
        await new Promise((resolve) => setImmediate(resolve)) //讓出事件循環, 並使已關閉之視窗得以回收; setTimeout於Windows每次約15毫秒, 檔數多時累積過久
    }
    return ''
}


export { nameOf }
export default chkDocxRels
