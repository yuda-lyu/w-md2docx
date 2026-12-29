import { parts } from './docxFixture.mjs'


//docxRandom: 以固定種子產生段落之隨機組合, 供驗證改寫 docx 之函數「只多了應加之設定、其餘不變」


let { run, para, heading, body, pic, capFig, capTab, capTabPlain, table } = parts


//rndOf: 固定種子之亂數(mulberry32), 回傳值介於 0 與 1 之函數; 同一種子之序列相同, 失敗時可由種子重現
function rndOf(seed) {
    let a = seed >>> 0
    return () => {
        a = (a + 0x6D2B79F5) >>> 0
        let t = a
        t = Math.imul(t ^ (t >>> 15), t | 1)
        t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
        return ((t ^ (t >>> 14)) >>> 0) / 4294967296
    }
}


//空段落之各種形式: 自閉合、帶屬性之自閉合、只含自閉合之 w:pPr、有設定而無文字
let blanks = ['<w:p/>', '<w:p w:rsidR="00A1B2C3"/>', '<w:p><w:pPr/></w:p>', '<w:p w:rsidR="00A1B2C3"><w:pPr/></w:p>', '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>', '<w:p></w:p>']


/**
 * 產生隨機之正文
 *
 * 含空段落各形式、一般段落、圖片、圖名、表名、表格、段落間之書籤與文字方塊；圖名與表名各自自1連續編號。
 *
 * @param {Function} rnd 輸入亂數函數
 * @param {Object} [opt={}] 輸入設定物件
 * @param {Boolean} [opt.heading=false] 輸入是否含標題布林值，為true時至少有一個標題且不含文字方塊(添加目錄不支援文字方塊)
 * @returns {String} 回傳正文XML字串
 */
function rndBody(rnd, opt = {}) {
    let withHead = opt.heading === true
    let pick = (vs) => vs[Math.floor(rnd() * vs.length)]
    let nFig = 0
    let nTab = 0
    let nHead = 0
    let nBm = 100
    let gens = [
        () => pick(blanks),
        () => pick(blanks),
        () => body(`段落${Math.floor(rnd() * 100)}。`),
        () => pic(),
        () => pic(),
        () => capFig(`圖${++nFig} 圖名`),
        () => capFig(`圖${++nFig} 圖名`),
        () => pick([capTab, capTabPlain])(`表${++nTab} 表名`),
        () => table(pick(['格內', '表1 格內之文字'])),
        () => {
            nBm++
            return `<w:bookmarkStart w:id="${nBm}" w:name="bm${nBm}"/><w:bookmarkEnd w:id="${nBm}"/>`
        },
        () => (withHead ? heading(`第${++nHead}章 標題`, Math.floor(rnd() * 3), { pb: rnd() < 0.5 }) : para(`<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${pick(blanks)}${para(run('圖1 框內說明'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`)),
    ]
    let xs = []
    let n = 3 + Math.floor(rnd() * 12)
    for (let i = 0; i < n; i++) {
        xs.push(pick(gens)())
    }
    if (withHead && nHead === 0) {
        xs.push(heading('第1章 標題', 0))
    }
    return xs.join('')
}


export { rndOf, rndBody }
