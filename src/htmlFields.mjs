import { kindOf } from './docxFields.mjs'


//htmlFields: 轉docx之中介html內, 於不可更新之欄位(docxFields之kindOf)之代碼前加記號, 使Word匯入時不當成任何一種欄位(規則帳本 R-FIELD-1)
//why: md可經html之style宣告欄位(mso-element、mso-field-code), 其中有些於匯入時即更新, 待產出docx後才處理已來不及
//  記號由docxFields之unlockFields自docx移除, 欄位仍在


//refs, unescHtml, escAttr: 文字與屬性值之字元參照, 只有DOM序列化會寫出之五種
let nbsp = String.fromCharCode(160)
let refs = { '&lt;': '<', '&gt;': '>', '&quot;': '"', '&nbsp;': nbsp, '&amp;': '&' }
let unescHtml = (s) => s.replace(/&(?:lt|gt|quot|nbsp|amp);/g, (m) => refs[m])
let escAttr = (s) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replaceAll(nbsp, '&nbsp;')


//plain: 去除註解、還原跳脫後之小寫CSS, 並去除空白與控制字元, 供比對屬性名稱
let plain = (css) => css.replace(/\/\*[\s\S]*?(?:\*\/|$)/g, '')
    .replace(/\\([0-9A-Fa-f]{1,6})\s?/g, (m, h) => String.fromCharCode(parseInt(h, 16)))
    .replace(/[\s\\\p{Cc}\p{Cf}]/gu, '')
    .toLowerCase()


//reField: 是否提及欄位宣告(經plain處理者)
let reField = /mso-element.*field|mso-field-code/


//reQuoted: CSS之字串與註解, 其內之分號不分隔宣告
let reQuoted = /"(?:[^"\\]|\\[\s\S])*"|'(?:[^'\\]|\\[\s\S])*'|\/\*[\s\S]*?\*\//


//splitDecls: 將CSS依分號分成各宣告; 引號或註解沒有結尾者無法確定而回傳null
function splitDecls(css) {
    if (/["']|\/\*/.test(css.replace(new RegExp(reQuoted, 'g'), ''))) {
        return null
    }
    return css.match(new RegExp(`(?:${reQuoted.source}|[^;])+`, 'g')) ?? []
}


//readCss: 判讀一個style屬性內之欄位宣告, 回傳{ type, css }: type為'begin'、'separator'、'end'或''(無標記), css為移除該標記並於mso-field-code之代碼前加記號者
//  寫法無法確定者(如引號沒有結尾、值內另有欄位宣告之字樣、多個標記)捨棄整個屬性值, 即type與css皆為''
function readCss(css, mark) {
    let bad = { type: '', css: '' }
    let type = ''
    let outs = []
    let decls = splitDecls(css)
    if (decls === null) {
        return bad
    }
    for (let decl of decls) {
        let s = plain(decl)
        let m = s.match(/^mso-element:field-(begin|separator|end)$/)
        if (m !== null) {
            if (type !== '') {
                return bad
            }
            type = m[1]
            continue
        }
        let c = decl.match(/^(\s*mso-field-code\s*:\s*["']?)([\s\S]*)$/i)
        if (reField.test(c === null ? s : plain(c[2]))) {
            return bad
        }
        let isFree = c === null || kindOf({ parts: [{ s: c[2].replaceAll('\\', nbsp), isCode: true }], end: 0 }) === 'free' //跳脫字元視為讀不出
        outs.push(isFree ? decl : `${c[1]}${mark} ${c[2]}`)
    }
    return { type, css: outs.join(';') }
}


//rawTags: 內容不解讀為標籤之元素
let rawTags = new Set(['style', 'script', 'title', 'textarea', 'xmp', 'iframe', 'noembed', 'noframes', 'noscript', 'plaintext'])


//findStyles: 依序取各開始標籤之style屬性{ at, i, j, end }: at至end為標籤(緊接其結束標籤者含之, 此時isEmpty為true), i至j為屬性值
//  該html由w-md2html經DOM序列化, 屬性值一律以雙引號包住, 文字內之'<'已編碼
function findStyles(html) {
    let out = []
    let i = 0
    let g = -1 //下一個'>'之位置, 已越過才重找, 屬性多時不重複掃描
    for (;;) {
        let at = html.indexOf('<', i)
        if (at < 0) {
            return out
        }
        if (html.startsWith('<!--', at)) {
            let e = html.indexOf('-->', at + 4)
            i = e < 0 ? html.length : e + 3
            continue
        }
        let name = html.slice(at + 1, at + 40).match(/^[a-z][^\s/>]*/i)?.[0]
        i = at + 1 + (name ?? '').length
        if (name === undefined) {
            continue
        }
        let style = null
        for (;;) { //逐屬性以indexOf前進, 屬性值可為數十MB之data:網址
            let q = html.indexOf('"', i)
            g = g < i ? html.indexOf('>', i) : g
            if (g < 0) {
                return out //標籤沒有結尾
            }
            let e = q < 0 || g < q ? -1 : html.indexOf('"', q + 1)
            if (e < 0) {
                i = g + 1
                break
            }
            if (/\sstyle=$/i.test(html.slice(i, q))) {
                style = { at, i: q + 1, j: e }
            }
            i = e + 1
        }
        if (style !== null) {
            let isEmpty = html.startsWith(`</${name}>`, i)
            out.push({ ...style, isEmpty, end: i + (isEmpty ? name.length + 3 : 0) })
        }
        if (rawTags.has(name.toLowerCase())) {
            let m = html.slice(i).match(new RegExp(`</${name}`, 'i'))
            i = m === null ? html.length : i + m.index
        }
    }
}


//judge: 依各標記組成欄位, 於不可更新者之起始標記標示isHeld; 起始至分隔(或結束)之間有標記以外之標籤者, 其文字是否隱藏無法確定而視為讀不出
function judge(html, tags) {
    let opens = []
    let iDone = 0
    let nOdd = 0 //至今標記以外之標籤與非空之標記之處數, 欄位之起始與分隔兩處之值不同者即其代碼區內有之
    for (let t of tags) {
        let text = html.slice(iDone, t.at)
        nOdd += text.includes('<') || !t.isEmpty || t.type === '' ? 1 : 0
        let top = opens.at(-1)
        if (top?.inCode) {
            top.parts.push({ s: unescHtml(text), isCode: true })
        }
        if (t.type === 'begin') {
            top?.parts.push({}) //其他欄位之代碼內
            opens.push({ tag: t, parts: [], inCode: true, end: null, nOdd: t.isEmpty ? nOdd : -1 })
            t.isHeld = true //沒有結束者亦為讀不出
        }
        else if (t.type !== '' && top !== undefined) {
            top.isOdd = top.inCode ? top.nOdd !== nOdd : top.isOdd
            top.inCode = false
            if (t.type === 'end') {
                opens.pop()
                top.end = t.at
                top.tag.isHeld = top.isOdd || kindOf(top) !== 'free'
            }
        }
        iDone = t.end
    }
}


/**
 * 於html內不可更新之欄位之代碼前加記號
 *
 * 辨認style屬性之mso-element(field-begin、field-separator、field-end)與mso-field-code，不分大小寫，含註解與跳脫字元之寫法亦辨認；寫法無法確定者移除該屬性值。可更新之欄位與其餘內容不變。
 *
 * @param {String} html 輸入w-md2html產出之html字串
 * @param {String} mark 輸入記號字串，須為英文字母與數字
 * @returns {String} 回傳改寫後之html字串，沒有不可更新之欄位者為原字串
 * @example
 *
 * let f = (code) => `<span style="mso-element:field-begin"></span> ${code} <span style="mso-element:field-end"></span>`
 * console.log(markHtmlFields(f('PAGE'), 'W1') === f('PAGE'))
 * // => true
 *
 * console.log(markHtmlFields(f('AUTHOR'), 'W1'))
 * // => '<span style="mso-element:field-begin"></span>W1 <span style=""></span> AUTHOR <span style="mso-element:field-end"></span>'
 *
 */
function markHtmlFields(html, mark) {
    let has = false
    for (let m of html.matchAll(/\sstyle="/gi)) { //一般文件沒有欄位宣告, 先以此判斷而不必逐標籤讀取
        let i = m.index + m[0].length
        has = has || reField.test(plain(unescHtml(html.slice(i, html.indexOf('"', i)))))
    }
    if (!has) {
        return html
    }
    let tags = []
    for (let t of findStyles(html)) {
        let css = unescHtml(html.slice(t.i, t.j))
        if (reField.test(plain(css))) {
            tags.push({ ...t, ori: css, ...readCss(css, mark) })
        }
    }
    judge(html, tags)
    let segs = []
    let iDone = 0
    for (let { at, i, j, type, ori, css, isHeld } of tags) {
        if (type === 'begin' && isHeld) {
            segs.push(html.slice(iDone, at), `<span style="mso-element:field-begin"></span>${mark} `, html.slice(at, i), escAttr(css))
        }
        else if (type !== '') {
            continue
        }
        else {
            segs.push(html.slice(iDone, i), css === ori ? html.slice(i, j) : escAttr(css))
        }
        iDone = j
    }
    segs.push(html.slice(iDone))
    return segs.join('')
}


export default markHtmlFields
