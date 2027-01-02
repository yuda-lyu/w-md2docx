import { unesc } from 'w-html2docx/src/docxXml.mjs'


//docxXml: docx 之段落 XML 字串處理共用工具(添加目錄 docxToc.mjs 與圖名表名同頁 docxKeep.mjs 共用); 部件之讀寫與實體還原見 w-html2docx/src/docxXml.mjs
//  段落以正則切分, 不解析為 DOM; 文字方塊內之段落為巢狀段落, 呼叫端須自行排除或拒絕


/**
 * 跳脫XML文字與屬性值之特殊字元
 *
 * @param {*} s 輸入資料，轉字串後跳脫
 * @returns {String} 回傳跳脫後字串
 */
function esc(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}


/**
 * 取XML片段之文字(依序串接各w:t之內容)
 *
 * @param {String} x 輸入XML片段字串
 * @returns {String} 回傳文字字串
 */
function textOf(x) {
    return unesc((x.match(/<w:t(?: [^>]*)?>[^<]*<\/w:t>/g) || []).map((t) => t.replace(/<[^>]+>/g, '')).join(''))
}


/**
 * 產生w:t元素(前後有空白時加xml:space="preserve")
 *
 * @param {String} s 輸入文字字串
 * @returns {String} 回傳w:t元素字串
 */
function tElem(s) {
    return `<w:t${/^\s|\s$/.test(s) ? ' xml:space="preserve"' : ''}>${esc(s)}</w:t>`
}


/**
 * 取段落之段落屬性w:pPr(須為段落之第1個子元素)
 *
 * @param {String} p 輸入段落XML字串
 * @returns {String} 回傳w:pPr元素字串，無則回傳空字串
 */
function pPrOf(p) {
    return (p.match(/^<w:p\b[^>]*>\s*(<w:pPr>[\s\S]*?<\/w:pPr>)/) || [])[1] || ''
}


/**
 * 改寫段落之段落屬性w:pPr之內容
 *
 * 自閉合之段落(如Word寫出之空段落`<w:p w:rsidR="…"/>`)與自閉合之w:pPr先展開，沒有w:pPr者補上，其餘內容不動。
 *
 * @param {String} p 輸入段落XML字串
 * @param {Function} fn 輸入改寫函數，傳入w:pPr之內容(沒有為空字串)，回傳新內容
 * @returns {String} 回傳段落XML字串，內容未變者原樣回傳
 */
function editPPr(p, fn) {
    let m = p.match(/^(<w:p\b[^>]*?)(\/>$|>)(?:(\s*)(?:<w:pPr\s*\/>|<w:pPr>([\s\S]*?)<\/w:pPr>))?/)
    if (m === null) {
        return p
    }
    let inner = m[4] || ''
    let innerNew = fn(inner)
    if (innerNew === inner) {
        return p
    }
    let rest = m[2] === '/>' ? '</w:p>' : p.slice(m[0].length)
    return `${m[1]}>${m[3] || ''}<w:pPr>${innerNew}</w:pPr>${rest}`
}


/**
 * 依序列出document.xml之段落與其是否位於表格內
 *
 * @param {String} doc 輸入document.xml字串
 * @returns {Array} 回傳段落陣列，元素為{start,end,xml,inTbl}，start與end為段落於doc之起訖位置
 */
function scanParas(doc) {
    let out = []
    let depth = 0
    let re = /<w:tbl\b[^>]*>|<\/w:tbl>|<w:p\b[^>]*\/>|<w:p\b[^>]*>[\s\S]*?<\/w:p>/g
    let m
    while ((m = re.exec(doc)) !== null) {
        let s = m[0]
        if (s.startsWith('<w:tbl')) {
            depth++
            continue
        }
        if (s === '</w:tbl>') {
            depth--
            continue
        }
        out.push({ start: m.index, end: m.index + s.length, xml: s, inTbl: depth > 0 })
    }
    return out
}


/**
 * 建立段落改寫之登錄表
 *
 * 以段落起點為鍵登錄改寫函數(依登錄順序套用)與插於段落前之內容，apply時由前往後取各段落與其間之片段，最後一次接成結果(逐段落重組整份文字者，耗時隨文件大小成平方)。
 *
 * @returns {Object} 回傳{addEdit(p,fn),addPre(p,s),apply(doc)}，apply回傳改寫後之doc
 */
function createEdits() {
    let edits = new Map()
    let editOf = (p) => {
        if (!edits.has(p.start)) {
            edits.set(p.start, { p, fns: [], pre: [] })
        }
        return edits.get(p.start)
    }
    let addEdit = (p, fn) => {
        editOf(p).fns.push(fn)
    }
    let addPre = (p, s) => {
        editOf(p).pre.push(s)
    }
    let apply = (doc) => {
        let out = []
        let pos = 0
        for (let { p, fns, pre } of [...edits.values()].sort((a, b) => a.p.start - b.p.start)) {
            out.push(doc.slice(pos, p.start), ...pre, fns.reduce((x, fn) => fn(x), p.xml))
            pos = p.end
        }
        out.push(doc.slice(pos))
        return out.join('')
    }
    return { addEdit, addPre, apply }
}


export { esc, textOf, tElem, pPrOf, editPPr, scanParas, createEdits }
