import { unzipSync } from 'fflate'
import genID from 'wsemi/src/genID.mjs'
import { unesc, decodeXml, writeDocx } from './docxXml.mjs'
import { nameOf } from './docxExtRels.mjs'


//docxFields: docx內欄位之判讀, 與交給Word前後之處理(純結構處理, 不需Word; 規則帳本 R-FIELD-1)
//why: Word更新欄位時, 有些欄位會讀別的檔案、連線、詢問使用者, 或把主機與暫存檔之資料寫進文件; 故只讓只用文件自身內容者更新, 其餘於更新期間鎖定而保有原文字
//  以允許清單判定: 不在清單內、不認得、或讀不出是哪一種者一律不更新


//namesFree: 更新時只用文件自身之內容、日期或計算者, 可更新(名稱依 ECMA-376 Part 1 §17.16.5 與 Word 之欄位清單)
let namesFree = new Set([
    'TOC', 'TC', 'TOA', 'TA', 'INDEX', 'XE', //目錄、引文目錄、索引與其項目
    'REF', 'PAGEREF', 'NOTEREF', 'FTNREF', 'STYLEREF', 'SEQ', 'HYPERLINK', //交互參照、編號、超連結(點選才開啟)
    'PAGE', 'NUMPAGES', 'SECTION', 'SECTIONPAGES', 'NUMWORDS', 'NUMCHARS', 'REVNUM', //頁碼、節與統計
    'DATE', 'TIME', 'CREATEDATE', 'SAVEDATE', 'PRINTDATE', 'EDITTIME', //日期與時間
    'TITLE', 'SUBJECT', 'KEYWORDS', 'COMMENTS', 'DOCVARIABLE', //文件摘要內由作者填寫者、文件變數
    '=', 'IF', 'COMPARE', 'QUOTE', 'SET', //運算、條件與書籤之設定
    'SYMBOL', 'EQ', 'ADVANCE', 'LISTNUM', 'AUTONUM', 'AUTONUMLGL', 'AUTONUMOUT', 'BIDIOUTLINE', //符號、排版與編號
])


//propsFree: INFO與DOCPROPERTY之參數中可更新者, 其餘(作者、範本、檔名、公司、自訂屬性等)不更新
let propsFree = new Set([
    'TITLE', 'SUBJECT', 'KEYWORDS', 'COMMENTS', 'CATEGORY',
    'NUMPAGES', 'NUMWORDS', 'NUMCHARS', 'PAGES', 'PARAGRAPHS', 'LINES', 'WORDS', 'CHARACTERS',
    'CREATEDATE', 'SAVEDATE', 'PRINTDATE', 'EDITTIME', 'REVNUM', 'CREATETIME', 'LASTSAVEDTIME', 'LASTPRINTED', 'TOTALEDITINGTIME', 'REVISIONNUMBER',
])


//namesKeep: 不更新但不必拒收者: 不讀別的檔案、不連線、不詢問; 更新時會帶出主機或暫存檔之資料, 或須有合併列印、表單、增益集等才有內容
let namesKeep = new Set([
    'FILENAME', 'FILESIZE', 'AUTHOR', 'LASTSAVEDBY', 'USERNAME', 'USERINITIALS', 'USERADDRESS', 'TEMPLATE', 'INFO', 'DOCPROPERTY',
    'AUTOTEXT', 'AUTOTEXTLIST', 'GLOSSARY', //取自主機之範本
    'FORMTEXT', 'FORMCHECKBOX', 'FORMDROPDOWN', 'MACROBUTTON', 'GOTOBUTTON', 'ADDIN', 'CONTROL', 'HTMLCONTROL', 'EMBED', 'SHAPE', 'PRINT', 'PRIVATE',
    'MERGEFIELD', 'MERGEREC', 'MERGESEQ', 'NEXT', 'NEXTIF', 'SKIPIF', 'ADDRESSBLOCK', 'GREETINGLINE',
    'BARCODE', 'DISPLAYBARCODE', 'MERGEBARCODE', 'BIBLIOGRAPHY', 'CITATION',
])


//namesLoad: 讀別的檔案、連線或詢問者
//why: 只鎖定不足以使Word不執行其中數種, 故與不認得者同樣另於代碼前加記號, 使Word不當成該欄位
let namesLoad = new Set(['INCLUDEPICTURE', 'INCLUDETEXT', 'INCLUDE', 'IMPORT', 'LINK', 'DDE', 'DDEAUTO', 'DATABASE', 'ASK', 'FILLIN', 'RD'])


//tagsInCode: 代碼區內不影響代碼文字之元素, 自其餘元素起視為讀不出
let tagsInCode = new Set(['r', 'rPr', 'instrText', 'p', 'pPr', 'ins', 'proofErr', 'bookmarkStart', 'bookmarkEnd'])


//tagsDel: 修訂中已刪除者, Word不當成代碼
let tagsDel = new Set(['del', 'moveFrom', 'delInstrText', 'delText'])


//tagsHide: 使文字隱藏之設定, Word不把隱藏之文字當成代碼; 字元樣式只於樣式內有此類設定時才須考慮
let tagsHide = new Set(['vanish', 'specVanish', 'webHidden', 'rStyle'])


//tagsStory: 自成一區之內容, 欄位不跨越其邊界
let tagsStory = new Set(['txbxContent', 'footnote', 'endnote', 'comment', 'hdr', 'ftr', 'body'])


//nssW: WordprocessingML之命名空間(過渡與嚴格兩種命名); 不屬於此者Word不當成欄位, 不可只看名稱
let nssW = new Set(['http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'http://purl.oclc.org/ooxml/wordprocessingml/main'])


//reTok: XML之一個記號, 依序為註解、CDATA、處理指示、標籤(結尾斜線、名稱、屬性、自閉合斜線)、文字
let reTok = /<!--[\s\S]*?-->|<!\[CDATA\[([\s\S]*?)\]\]>|<\?[\s\S]*?\?>|<(\/?)([^\s<>/=!?"']+)((?:\s+[^\s<>/="']+\s*=\s*(?:"[^"<]*"|'[^'<]*'))*)\s*(\/?)>|([^<]+)/y
let reAttr = /\s([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g


//walkXml: 由前往後讀取XML之記號, 標籤不成對、含DTD等不合格式者拋錯; 各記號之位置為{ i, j }
//  onOpen(el, isW): 開始標籤, el為{ name, pre, local, tag, open, up }(pre為前綴, open為其位置, up為上層元素); 不屬於nssW者local為空字串; isW為判定前綴是否屬於nssW之函數
//  onClose(el, pos): 元素結束, pos為結束標籤之位置, 自閉合者同open
//  onText(s, i, up, raw): 文字, i為其起點, up為所在之元素, raw為未還原實體之原文
function walkXml(xml, { onOpen, onClose, onText }) {
    let up = null
    let nRoot = 0
    let nss = new Map() //各前綴所宣告之命名空間, 內層者在後
    let isW = (pre) => nssW.has(nss.get(pre)?.at(-1))
    let close = (el, pos) => {
        onClose(el, pos)
        for (let pre of el.pres) {
            nss.get(pre).pop()
        }
    }
    reTok.lastIndex = 0
    for (let i = 0; i < xml.length; i = reTok.lastIndex) {
        let m = reTok.exec(xml)
        if (m === null) {
            throw new Error('invalid XML')
        }
        let pos = { i, j: reTok.lastIndex }
        let [tag, cdata, slash, name, , selfEnd, text] = m
        if (cdata !== undefined || text !== undefined) {
            if (up !== null) {
                onText(cdata ?? decodeText(text), cdata === undefined ? i : i + 9, up, cdata ?? text)
            }
            else if (cdata !== undefined || text.trim() !== '') {
                throw new Error('invalid XML')
            }
        }
        else if (slash === '/') {
            if (up === null || up.name !== name) {
                throw new Error('invalid XML')
            }
            let el = up
            up = el.up
            close(el, pos)
        }
        else if (name !== undefined) {
            nRoot += up === null ? 1 : 0
            let pres = tag.includes('xmlns') ? pushNss(tag, nss) : []
            let k = name.lastIndexOf(':')
            let pre = name.slice(0, Math.max(k, 0))
            let el = { name, pre, local: isW(pre) ? name.slice(k + 1) : '', tag, open: pos, up, pres }
            onOpen(el, isW)
            if (selfEnd === '/') {
                close(el, pos)
            }
            else {
                up = el
            }
        }
    }
    if (up !== null || nRoot !== 1) {
        throw new Error('invalid XML')
    }
}


//decodeText: 還原XML文字之實體, 含數值字元參照
function decodeText(s) {
    if (!s.includes('&')) {
        return s
    }
    return unesc(s.replace(/&#(?:x([0-9A-Fa-f]+)|([0-9]+));/g, (m, h, d) => {
        let n = h !== undefined ? parseInt(h, 16) : Number(d)
        return n <= 0x10FFFF ? String.fromCodePoint(n).replace('&', '&amp;') : m
    }))
}


//pushNss: 將標籤所宣告之命名空間加入nss, 回傳所宣告之前綴, 預設命名空間之前綴為空字串
function pushNss(tag, nss) {
    let pres = []
    for (let m of tag.matchAll(reAttr)) {
        if (/^xmlns(?::|$)/.test(m[1])) {
            let pre = m[1].slice(6)
            if (!nss.has(pre)) {
                nss.set(pre, [])
            }
            nss.get(pre).push(decodeText(m[2] ?? m[3]))
            pres.push(pre)
        }
    }
    return pres
}


//attrOf: 取標籤內屬於nssW之屬性{ value, pre, i, j, iv }, 沒有為null, 不只一個者拋錯; i至j為屬性與其前之空白, iv為值之起點, 皆為於全文之位置
//note: 沒有前綴之屬性不屬於任何命名空間
function attrOf({ tag, open }, local, isW) {
    let ms = [...tag.matchAll(reAttr)].filter((m) => m[1].endsWith(`:${local}`) && isW(m[1].slice(0, -local.length - 1)))
    if (ms.length > 1) {
        throw new Error('invalid XML')
    }
    if (ms.length === 0) {
        return null
    }
    let [m] = ms
    let raw = m[2] ?? m[3]
    let j = open.i + m.index + m[0].length
    return { value: decodeText(raw), pre: m[1].slice(0, -local.length - 1), i: open.i + m.index, j, iv: j - 1 - raw.length }
}


/**
 * 列出部件內之欄位
 *
 * 元素與屬性以命名空間辨認，前綴不拘，不屬於Word之命名空間者不是欄位；註解不誤判。不是合法XML、含DTD、欄位標籤之類型不明者拋錯。
 *
 * @param {String} xml 輸入部件內容字串
 * @returns {Array} 回傳依起點排序之各欄位{open,at,pre,lock,parts,sep,end,text,del}陣列，含其他欄位之內者；open、sep、end為標籤之位置，沒有分隔或結束者sep、end為null；at為標籤名稱之後之位置，pre為其屬性可用之前綴，lock為鎖定屬性，沒有者為null；parts為代碼區之各段，沒有s者為代碼文字以外之內容；text為結果文字；del為代碼區是否含已刪除之修訂
 */
function scanFields(xml) {
    let fields = []
    let stories = [[]]
    let nPara = 0
    let topOf = () => stories.at(-1).at(-1)
    let addPart = (p) => {
        let f = topOf()
        if (f !== undefined && f.sep === null) {
            f.parts.push(p)
            return true
        }
        return false
    }
    let begin = (f) => {
        addPart({}) //其他欄位之代碼內
        fields.push(f)
        stories.at(-1).push(f)
    }
    let onOpen = (el, isW) => {
        let { local, open } = el
        let attr = (name) => attrOf(el, name, isW)
        let genField = (a, f) => ({ open, at: open.i + 1 + el.name.length, pre: a?.pre ?? el.pre, lock: attr('fldLock'), text: '', del: false, ...f })
        let par = el.up?.local
        el.isPr = local === 'rPr' || local === 'pPr' || el.up?.isPr === true
        if (tagsHide.has(local) && par === 'rPr' && el.up.up?.local === 'r') {
            let run = el.up.up
            run.hides = { ...run.hides, [local]: attr('val')?.value ?? '' }
        }
        if (local === 'p') {
            nPara++
        }
        if (tagsStory.has(local)) {
            addPart({})
            stories.push([])
        }
        else if (local === 'fldChar') {
            let a = attr('fldCharType')
            let type = a?.value
            let top = topOf()
            if (type === 'begin') {
                begin(genField(a, { parts: [], sep: null, end: null }))
            }
            else if (type !== 'separate' && type !== 'end') {
                throw new Error('invalid type of a field character')
            }
            else if (top !== undefined && !top.isSimple) {
                if (type === 'end') {
                    top.end = open
                    stories.at(-1).pop()
                }
                else {
                    top.sep = top.sep ?? open
                }
            }
        }
        else if (local === 'fldSimple') {
            let a = attr('instr')
            let parts = a === null ? [] : [{ s: a.value, i: a.iv, isCode: true }]
            el.field = genField(a, { parts, sep: open, end: null, isSimple: true })
            begin(el.field)
        }
        else if (!el.isPr && !tagsInCode.has(local) && addPart({}) && tagsDel.has(local)) {
            topOf().del = true
        }
    }
    let onClose = (el, pos) => {
        if (el.local === 'fldChar') {
            el.open.j = pos.j //另有內容(如表單欄位之設定)者至其結束標籤
        }
        if (el.local === 'fldSimple') {
            let fs = stories.at(-1)
            fs.splice(fs.indexOf(el.field)) //其內未結束者一併移出, 維持沒有結束
            el.field.end = pos
        }
        if (tagsStory.has(el.local)) {
            stories.pop()
        }
    }
    let onText = (s, i, up) => {
        if (up.local !== 'instrText' && up.local !== 't') {
            return
        }
        if (!addPart({ s, i, isCode: up.local === 'instrText', hides: up.up?.hides, nPara }) && up.local === 't' && topOf() !== undefined) {
            topOf().text += s
        }
    }
    walkXml(xml, { onOpen, onClose, onText })
    return fields
}


/**
 * 判定欄位之種類
 *
 * 代碼之開頭須為清單內之名稱，不分大小寫，其後須為空白、引號、反斜線或結尾。名稱由其他欄位組成、其前或其中有文字以外之內容、含已刪除之修訂、各段文字之隱藏設定不一致，或欄位沒有結束者，皆為讀不出。
 *
 * @param {Object} f 輸入scanFields所得之欄位
 * @param {Boolean} [hide=false] 輸入樣式內是否有使文字隱藏之設定布林值，預設false
 * @returns {String} 回傳種類字串，'free'為可更新，'keep'為不更新但不必拒收，'load'為讀檔、連線或詢問，'odd'為讀不出或不認得
 */
function kindOf(f, hide = false) {
    let k = f.parts.findIndex((p) => p.isCode !== true)
    let looks = f.parts.filter((p) => p.isCode === true).map(({ hides = {}, nPara }) => JSON.stringify([hides.vanish, hides.specVanish, hides.webHidden, ...(hide ? [hides.rStyle, nPara] : [])]))
    if (f.end === null || f.del || new Set(looks).size > 1) {
        return 'odd'
    }
    let code = f.parts.slice(0, k < 0 ? undefined : k).map((p) => p.s).join('')
    let end = k < 0 ? '|$' : '' //其後另有讀不出之內容者, 名稱須已結束
    let m = code.match(new RegExp(`^[ \\t\\r\\n]*(?:=|[A-Za-z]+(?=[ \\t\\r\\n"\\\\]${end}))`))
    if (m === null) {
        return 'odd'
    }
    let name = m[0].trim().toUpperCase()
    if (name === 'INFO' || name === 'DOCPROPERTY') {
        let p = code.slice(m[0].length).match(new RegExp(`^[ \\t\\r\\n]*(?:"([A-Za-z]+)"|([A-Za-z]+)(?=[ \\t\\r\\n\\\\]${end}))`))
        return p !== null && propsFree.has((p[1] ?? p[2]).toUpperCase()) ? 'free' : 'keep'
    }
    return namesFree.has(name) ? 'free' : namesKeep.has(name) ? 'keep' : namesLoad.has(name) ? 'load' : 'odd'
}


//isBanned: 是否為讀檔、連線、詢問與讀不出之欄位; isHeld: 是否為不可更新之欄位; hasField: markFields所得之各部件是否有合於fun之欄位
let isBanned = (f) => f.kind === 'load' || f.kind === 'odd'
let isHeld = (f) => f.kind !== 'free'
let hasField = (parts, fun) => Object.values(parts).some((p) => p.fields.some(fun))


//hidesIn: 是否為樣式之部件而其內有使文字隱藏之設定
let hidesIn = (xml) => /<(?:[^\s<>/:]+:)?styles[\s>]/.test(xml) && /<(?:[^\s<>/:]+:)?(?:specVanish|vanish|webHidden)[\s/>]/.test(xml)


//markFields: 由各部件之文字{ 名稱: 文字 }, 取含欄位者之{ 名稱: { xml, fields } }, 各欄位標示種類kind
function markFields(xmls) {
    let parts = {}
    let hide = Object.values(xmls).some(hidesIn)
    for (let [name, xml] of Object.entries(xmls)) {
        if (/fldChar|fldSimple/.test(xml)) { //元素之名稱不能以實體編碼
            parts[name] = { xml, fields: scanFields(xml) }
            for (let f of parts[name].fields) {
                f.kind = kindOf(f, hide)
            }
        }
    }
    return parts
}


//readXmls: 解出副檔名為xml之部件, 回傳{ 名稱: 文字 }
function readXmls(u8) {
    let z = unzipSync(u8, { filter: (f) => /\.xml$/i.test(f.name) })
    return Object.fromEntries(Object.entries(z).map(([name, v]) => [name, decodeXml(v, 'an XML part')]))
}


//editXml: 依各段{ i, j, s }改寫, i至j換成s(未給為移除); 沒有改寫者為原字串
function editXml(xml, edits) {
    let out = ''
    let p = 0
    for (let { i, j, s = '' } of edits.sort((a, b) => a.i - b.i || a.j - b.j)) {
        out += xml.slice(p, i) + s
        p = j
    }
    return out + xml.slice(p)
}


//editParts: 依funEdits(部件)所回傳之各段改寫各部件; 皆無改寫者回傳null
let editParts = (u8, parts, funEdits) => writeXmls(u8, Object.fromEntries(Object.entries(parts).map(([name, part]) => [name, { ori: part.xml, xml: editXml(part.xml, funEdits(part)) }])))


//writeXmls: 以改寫後之文字取代各部件{ 名稱: { ori, xml } }中有變動者, 一律以UTF-8寫出; 皆無變動者回傳null
function writeXmls(u8, xmls) {
    let reps = Object.fromEntries(Object.entries(xmls).filter(([, v]) => v.xml !== v.ori).map(([name, v]) => [name, v.xml]))
    if (Object.keys(reps).length === 0) {
        return null
    }
    for (let k of Object.keys(reps)) {
        reps[k] = reps[k].replace(/^(<\?xml[^>]*?\sencoding\s*=\s*["'])utf-16(?=["'])/i, '$1UTF-8')
    }
    return writeDocx(unzipSync(u8), reps)
}


//isLocked: 欄位是否已鎖定; keyOf: 辨認欄位用之代碼與結果文字
let isLocked = (f) => !/^(?:0|false|off|)$/i.test((f.lock?.value ?? '').trim())
let keyOf = (f) => `${f.parts.map((p) => p.s ?? '').join('').trim()}\n${f.text}`


//dropLock: 移除鎖定屬性之改寫, 沒有該屬性者為空陣列
let dropLock = ({ lock }) => (lock === null ? [] : [{ i: lock.i, j: lock.j }])


//genMark: 產生加於欄位代碼前之記號, 只含英文字母與數字
let genMark = () => `W${genID(12)}`


//unmarkEdits: 移除記號與其後一個空白之改寫; Word存檔時可能把一段文字拆成數段, 故於各段相接後查找
function unmarkEdits(xml, mark) {
    if (!/fldSimple|[<:](?:instrText|t)[\s>]/.test(xml)) {
        return []
    }
    let edits = []
    let texts = []
    let n = 0
    walkXml(xml, {
        onOpen: ({ local, tag, open }) => {
            let k = local === 'fldSimple' ? tag.indexOf(mark) : -1
            if (k >= 0) {
                edits.push({ i: open.i + k, j: open.i + k + mark.length + (tag[k + mark.length] === ' ' ? 1 : 0) })
            }
        },
        onClose: () => {},
        onText: (s, i, up, raw) => {
            if (up.local === 'instrText' || up.local === 't') {
                texts.push({ i, up, raw, n })
                n += raw.length
            }
        },
    })
    let ms = [...texts.map((t) => t.raw).join('').matchAll(new RegExp(`${mark} ?`, 'g'))].map((m) => [m.index, m.index + m[0].length])
    let k = 0
    for (let t of texts) {
        let n0 = edits.length
        while (k < ms.length && ms[k][0] < t.n + t.raw.length) {
            let [a, b] = ms[k]
            edits.push({ i: t.i + Math.max(a - t.n, 0), j: t.i + Math.min(b - t.n, t.raw.length) })
            if (b > t.n + t.raw.length) {
                break //其餘位於下一段
            }
            k++
        }
        if (edits.length > n0 && !/\sxml:space\s*=/.test(t.up.tag)) { //移除後開頭可為空白
            let at = t.up.open.i + t.up.name.length + 1
            edits.push({ i: at, j: at, s: ' xml:space="preserve"' })
        }
    }
    return edits
}


/**
 * 使Word更新欄位時只更新可更新之欄位，其餘鎖定而保有原文字
 *
 * 讀檔、連線、詢問、讀不出或不認得之欄位另於代碼前加記號，使Word不當成任何一種欄位。
 *
 * @param {Uint8Array} u8 輸入docx檔之內容
 * @returns {Object} 回傳{u8,keep}，u8為處理後之docx內容，keep為解除時所需之資料(交予unlockFields)，沒有須鎖定之欄位者為原內容與null
 */
function lockFields(u8) {
    let parts = markFields(readXmls(u8))
    if (!hasField(parts, isHeld)) {
        return { u8, keep: null }
    }
    let keep = { mark: genMark(), keys: new Set() }
    let r = editParts(u8, parts, ({ fields }) => {
        let edits = []
        for (let f of fields) {
            if (isLocked(f)) {
                keep.keys.add(keyOf(f))
            }
            else if (isHeld(f) && f.pre !== '') { //沒有可用之前綴者亦沒有代碼, 不須鎖定
                edits.push(...dropLock(f), { i: f.at, j: f.at, s: ` ${f.pre}:fldLock="true"` })
            }
            if (isBanned(f)) {
                edits.push(...f.parts.filter((p) => p.isCode || (p.s !== undefined && f.end !== null)).map(({ i }) => ({ i, j: i, s: `${keep.mark} ` }))) //隱藏者Word略過, 故每一段皆加
            }
        }
        return edits
    })
    return { u8: r ?? u8, keep }
}


/**
 * 解除lockFields所鎖定之欄位並移除其記號，日後於Word內可照常更新
 *
 * @param {Uint8Array} u8 輸入docx檔之內容
 * @param {Object} keep 輸入{mark,keys}，即lockFields所回傳之keep；keys為原已鎖定之欄位，代碼與文字皆相同者維持鎖定，為null者不解除鎖定而只移除記號
 * @returns {Uint8Array} 回傳解除後之docx內容
 */
function unlockFields(u8, keep) {
    let xmls = readXmls(u8)
    let news = Object.fromEntries(Object.entries(xmls).map(([name, xml]) => [name, editXml(xml, unmarkEdits(xml, keep.mark))]))
    for (let [name, { xml, fields }] of Object.entries(keep.keys === null ? {} : markFields(news))) {
        news[name] = editXml(xml, fields.filter((f) => isLocked(f) && !keep.keys.has(keyOf(f))).flatMap(dropLock))
    }
    return writeXmls(u8, Object.fromEntries(Object.entries(news).map(([name, xml]) => [name, { ori: xmls[name], xml }]))) ?? u8
}


/**
 * 移除docx內會讀檔、連線、詢問與讀不出之欄位，保留其結果文字
 *
 * @param {Uint8Array} u8 輸入docx檔之內容
 * @returns {Uint8Array|null} 回傳處理後之內容，沒有此類欄位者為null
 */
function dropFields(u8) {
    return editParts(u8, markFields(readXmls(u8)), ({ xml, fields }) => {
        let edits = []
        let last = -1
        for (let f of fields.filter(isBanned)) {
            if (f.open.i < last) {
                continue //位於已移除之代碼區內
            }
            let code = f.isSimple ? f.open : f.sep ?? f.end ?? f.open
            last = code.j
            edits.push(...(f.isSimple ? [f.open] : codeEdits(xml, f.open.i, code.j)))
            if (f.end !== null && f.end.i >= last) {
                edits.push(f.end)
            }
        }
        return edits
    })
}


//codeEdits: 移除欄位代碼區(xml之i至j, 起訖為該欄位之標籤)內各段文字之內容, 其格式、段落與書籤保留
function codeEdits(xml, i, j) {
    let edits = []
    let head = '<r>' //起點位於一段文字內
    let s = xml.slice(i, j)
    let opens = []
    let k = 0
    let re = new RegExp(reTok.source, 'g')
    for (let m of `${head}${s}`.matchAll(re)) {
        let name = m[3]
        if (name === undefined) {
            continue
        }
        let local = name.slice(name.lastIndexOf(':') + 1)
        let at = i + m.index - head.length
        if (m[2] === '/') {
            let el = opens.pop()
            if (el?.drop) {
                k--
                if (k === 0) {
                    edits.push({ i: el.at, j: at + m[0].length })
                }
            }
            continue
        }
        let drop = local === 'fldSimple' || (opens.at(-1)?.local === 'r' && local !== 'rPr')
        if (m[5] === '/') {
            if (drop && k === 0) {
                edits.push({ i: at, j: at + m[0].length })
            }
            continue
        }
        k += drop ? 1 : 0
        opens.push({ local, at, drop })
    }
    if (k > 0) {
        throw new Error('can not remove a field')
    }
    return edits
}


//上限: 模板各檔解開後之合計位元組數, 與其中XML之合計位元組數; 逾者視為損壞
let maxSize = 256 * 1024 * 1024
let maxSizeXml = 64 * 1024 * 1024


//isSvg: XML之根元素是否為svg(圖片, Word不當成文件之部件; 其編碼與DTD不拘), 只看前64 KB
function isSvg(v) {
    let s = Buffer.from(v.subarray(0, 65536)).toString('latin1').replace(/^\xEF\xBB\xBF/, '')
    let re = /\s+|<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<!DOCTYPE[^>[]*(?:\[[^\]]*\]\s*)?>/y
    let i = 0
    while (re.test(s)) {
        i = re.lastIndex
    }
    return /^<(?:[\w.-]+:)?svg[\s/>]/.test(s.slice(i, i + 100))
}


//isXml: 內容是否為XML(不看名稱): 去除開頭之BOM、空白與多位元組編碼之0後為'<', 或為EBCDIC編碼之XML宣告
function isXml(v) {
    let k = 0
    while (k < v.length && [0, 9, 10, 13, 32, 0xEF, 0xBB, 0xBF, 0xFE, 0xFF].includes(v[k])) {
        k++
    }
    return v[k] === 0x3C || (v[0] === 0x4C && v[1] === 0x6F && v[2] === 0xA7 && v[3] === 0x94)
}


/**
 * 檢查docx是否含會讀檔、連線、詢問或讀不出之欄位
 *
 * 檢查docx內全部檔案，不看名稱，內容為XML者一律解讀(圖片之svg除外)。內容不是docx、XML不合格式、編碼不是UTF-8或UTF-16、含DTD、有同名之檔、解開後合計逾256 MiB或其中XML合計逾64 MiB者無法判定而拋錯，由呼叫端視為損壞之docx。
 *
 * @param {Uint8Array} u8 輸入docx檔之內容
 * @returns {Boolean} 回傳是否含此類欄位布林值
 */
function hasBannedFields(u8) {
    let names = new Set()
    let size = 0
    let z = unzipSync(u8, {
        filter: (f) => {
            let name = nameOf(f.name)
            if (names.has(name)) {
                throw new Error('duplicate part') //只解得其中一份, Word所讀者可能是另一份
            }
            names.add(name)
            size += Math.max(f.size, f.originalSize)
            if (size > maxSize) {
                throw new Error('the docx is too large')
            }
            return true
        },
    })
    let vs = Object.entries(z).filter(([, v]) => isXml(v) && !isSvg(v))
    if (vs.reduce((n, [, v]) => n + v.length, 0) > maxSizeXml) {
        throw new Error('the XML parts are too large')
    }
    let parts = markFields(Object.fromEntries(vs.map(([name, v]) => [name, decodeXml(v, 'an XML part')])))
    return hasField(parts, isBanned)
}


export { scanFields, kindOf, genMark, lockFields, unlockFields, dropFields, hasBannedFields }
