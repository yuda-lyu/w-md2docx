import { Marked } from 'marked'
import markedKatex from 'marked-katex-extension'
import markedFootnote from 'marked-footnote'
import isstr from 'wsemi/src/isstr.mjs'
import genID from 'wsemi/src/genID.mjs'


//mdImgRefs: 取Markdown內會成為圖片之引用, 供遠端轉檔之用戶端決定要夾帶之圖檔(規則帳本 R-IMG-4)
//  why: 轉檔端(w-md2html)以marked解析, 圖片語法有角括號、括號成對、參照式、跳脫等多種寫法, 而程式碼、註解與數學式內之同形文字不是圖片; 以正規表示式自行判讀必有出入, 故用同一解析器與相同之擴充
//  與 w-md2html 之 WMd2html 相同者: 解析器與擴充(數學式、註腳)之設定、<img>標籤與其src之判讀、只計實際輸出者; 解析結果只用來取引用, 不產生html
//  w-md2html 沒有公開「列出md引用之圖」之函數, 其提供後改用之(回饋 #37)


//tagsDrop: 內容不會進入輸出之元素(w-md2html清洗時連同內容移除), 其內之<img>不是圖片
let tagsDrop = new Set(['script', 'style', 'title', 'iframe', 'noscript', 'noembed', 'noframes', 'xmp', 'template'])


let isSpace = (c) => c === ' ' || c === '\t' || c === '\n' || c === '\f' || c === '\r'
let isLetter = (c) => c !== undefined && /^[A-Za-z]$/.test(c)


//getTagEnds: 各位置(視為在標籤內而不在引號內)所屬標籤之'>'之後一位置, 沒有者為-1; 引號成對, 其內之'>'不算. 由後往前一次算完, 標籤未閉合之長文字亦為線性時間
function getTagEnds(s) {
    let n = s.length
    let ends = new Int32Array(n + 1).fill(-1)
    let next = { '"': -1, '\'': -1 }
    for (let i = n - 1; i >= 0; i--) {
        let c = s[i]
        if (c === '>') {
            ends[i] = i + 1
        }
        else if (c === '"' || c === '\'') {
            ends[i] = next[c] < 0 ? -1 : ends[next[c] + 1]
            next[c] = i
        }
        else {
            ends[i] = ends[i + 1]
        }
    }
    return ends
}


//scanTags: 由前往後列出html字串之開始標籤{ name, attrs, start, end }(name為小寫), 註解整段略過(未閉合者至結尾), 引號內之標籤字樣不算
function scanTags(s) {
    let out = []
    let ends = getTagEnds(s)
    let iNo = 0 //此前起首之標籤皆不成立
    let i = s.indexOf('<')
    while (i >= 0) {
        let to = i + 1
        if (s.startsWith('<!--', i)) {
            let k = s.indexOf('-->', i + 4)
            to = k < 0 ? s.length : k + 3
        }
        else if (i >= iNo && isLetter(s[i + 1])) {
            let e = i + 2
            while (e < s.length && !isSpace(s[e]) && s[e] !== '/' && s[e] !== '>') {
                e++
            }
            let k = e
            while (k >= i + 2 && ends[k] < 0) {
                k-- //名稱內有不成對之引號者, 名稱縮短至其前
            }
            if (k >= i + 2) {
                to = ends[k]
                out.push({ name: s.slice(i + 1, k).toLowerCase(), attrs: s.slice(k, to - 1), start: i, end: to })
            }
            else {
                iNo = e //同一段名稱內起首者, 所試之位置皆已試過
            }
        }
        i = s.indexOf('<', to)
    }
    return out
}


//findSrc: 取屬性字串內第一個名稱為src者之{ value, index, length }, 值可為雙引號、單引號或無引號, 沒有者為null
function findSrc(attrs) {
    for (let m of attrs.matchAll(/([^ \t\n\f\r"'<>/=]+)(?:[ \t\n\f\r]*=[ \t\n\f\r]*(?:"([^"]*)"|'([^']*)'|([^ \t\n\f\r>]+)))?/g)) {
        if (m[1].toLowerCase() === 'src') {
            return { value: m[2] ?? m[3] ?? m[4] ?? '', index: m.index, length: m[0].length }
        }
    }
    return null
}


//dropRaw: 移除tagsDrop各元素(未閉合者至結尾)
function dropRaw(h) {
    let low = h.toLowerCase()
    let r = ''
    let done = 0
    for (let t of scanTags(h)) {
        if (t.start < done || !tagsDrop.has(t.name)) {
            continue
        }
        r += h.slice(done, t.start)
        let k = low.indexOf(`</${t.name}`, t.end)
        done = k < 0 ? h.length : k
    }
    return r + h.slice(done)
}


//genMarked: 與w-md2html相同之解析器與擴充; 數學式只需辨認而不排版
function genMarked() {
    let ext = markedKatex({ throwOnError: false, nonStandard: true, strict: 'ignore' })
    let marked = new Marked()
    marked.use({ extensions: ext.extensions.map((v) => ({ ...v, renderer: () => '' })) })
    marked.use(markedFootnote())
    return marked
}


/**
 * 取Markdown內會成為圖片之引用
 *
 * 含md圖片語法(行內、角括號、參照式)與html之img標籤；程式碼、註解、數學式、未被引用之註腳與圖片說明文字內之同形文字不算。引用為md內之原文字，不解碼、不去除查詢字串與錨點。
 *
 * @param {String} md 輸入Markdown內容字串
 * @returns {Array} 回傳引用字串陣列(已去重)，html之img標籤所引用者在前，其餘依文件順序，非字串之輸入回傳空陣列
 * @example
 *
 * console.log(scanImgRefs('![a](<pics/a b.png>)\n\n<img src=pics/c.png>'))
 * // => [ 'pics/c.png', 'pics/a b.png' ]
 *
 */
function scanImgRefs(md) {
    if (!isstr(md)) {
        return []
    }

    //開頭之BOM(U+FEFF)去除一個, 同w-md2html
    if (md.charCodeAt(0) === 0xFEFF) {
        md = md.slice(1)
    }

    //各圖片之引用先換成不會與內容重複之記號, 只有記號出現於輸出之img標籤者才是圖片
    let mark = `wmdimg${genID()}`
    while (md.includes(mark)) {
        mark += 'x'
    }
    let refs = []
    let reg = (ref, raw) => {
        refs.push({ ref, raw })
        return `${mark}${refs.length - 1}`
    }

    let marked = genMarked()
    marked.use({
        walkTokens: (token) => {
            if (token.type === 'image') {
                token.href = reg(token.href, false)
            }
            else if (token.type === 'html') {
                let r = ''
                let done = 0
                for (let t of scanTags(token.text)) {
                    let a = t.name === 'img' ? findSrc(t.attrs) : null
                    if (a !== null) {
                        let s = t.start + 1 + t.name.length + a.index
                        r += `${token.text.slice(done, s)}src="${reg(a.value, true)}"`
                        done = s + a.length
                    }
                }
                token.text = r + token.text.slice(done)
            }
        },
        renderer: {
            image: ({ href }) => `<img src="${href}">`,
        },
    })
    let h = dropRaw(marked.parse(md))

    let used = new Set()
    for (let m of h.matchAll(new RegExp(`src="${mark}(\\d+)"`, 'g'))) {
        used.add(Number(m[1]))
    }
    let hits = refs.filter((v, i) => used.has(i))
    return [...new Set([...hits.filter((v) => v.raw), ...hits.filter((v) => !v.raw)].map((v) => v.ref))]
}


export default scanImgRefs
export { getTagEnds, scanTags, findSrc, dropRaw }
