import fs from 'fs'
import path from 'path'
import zlib from 'zlib'
import { execFileSync } from 'child_process'
import { execPs } from '../../src/addDocxToc.mjs'


//wordPdf: 以 Word 把 docx 匯出為 pdf, 再取各頁文字與紅色繪圖次數, 供以實際版面驗證頁首頁尾與頁碼(文件內之設定正確不代表版面正確)


//匯出腳本: 另起隱藏之 Word, 唯讀開啟, 只關自己開的文件, 無他人文件才 Quit
let script = [
    '$ErrorActionPreference = \'Stop\'',
    '$word = New-Object -ComObject Word.Application',
    '$doc = $null',
    'try {',
    '    $word.Visible = $false',
    '    $word.DisplayAlerts = 0',
    '    $doc = $word.Documents.Open($env:W_PDF_SRC, $false, $true, $false)',
    '    $doc.ExportAsFixedFormat($env:W_PDF_DST, 17)',
    '} finally {',
    '    if ($doc) { $doc.Close([ref]0) }',
    '    if ($word.Documents.Count -eq 0) { $word.Quit([ref]0) }',
    '}',
].join('\n')


//fpsPdftotext: Git for Windows 附帶之 pdftotext 優先, 其次 PATH 上者
let fpsPdftotext = ['C:/Program Files/Git/mingw64/bin/pdftotext.exe', 'pdftotext']


//findPdftotext: 可執行之 pdftotext, 無則回傳空字串
function findPdftotext() {
    for (let fp of fpsPdftotext) {
        try {
            execFileSync(fp, ['-v'], { stdio: 'ignore', windowsHide: true })
            return fp
        }
        catch (err) {
            if (err.code !== 'ENOENT') {
                return fp //-v 之離開碼非 0 但可執行
            }
        }
    }
    return ''
}


//exportPdf: docx -> pdf
async function exportPdf(fpDocx, fpPdf) {
    await execPs(script, { W_PDF_SRC: path.resolve(fpDocx), W_PDF_DST: path.resolve(fpPdf) }, 600000)
}


//pdfPages: 各頁之非空行(去頭尾空白)
function pdfPages(fp) {
    let t = execFileSync(findPdftotext(), ['-enc', 'UTF-8', '-layout', path.resolve(fp), '-'], { encoding: 'utf8', windowsHide: true })
    let pages = t.split('\f')
    if (pages.length && pages[pages.length - 1].trim() === '') {
        pages.pop()
    }
    return pages.map((p) => p.split(/\r?\n/).map((s) => s.trim()).filter((s) => s !== ''))
}


//pageNumberOf: 頁面最末非空行若為阿拉伯數字或大寫羅馬數字即視為該頁頁碼, 否則空字串
function pageNumberOf(lines) {
    let s = lines.length ? lines[lines.length - 1] : ''
    return /^(?:\d+|[IVXL]+)$/.test(s) ? s : ''
}


//pdfRedOps: 各頁內容串流中設定紅色(1 0 0)之繪圖運算子次數(供驗證頁首頁尾之紅色框線有無出現於該頁)
function pdfRedOps(fp) {
    let b = fs.readFileSync(fp)
    let s = b.toString('latin1')
    let objs = {}
    for (let m of s.matchAll(/(?:^|[\r\n])(\d+) 0 obj\b([\s\S]*?)endobj/g)) {
        objs[m[1]] = { body: m[2], at: m.index + m[0].indexOf(m[2]) }
    }
    //Word 匯出之 pdf 依頁序編號頁物件, 物件之整數鍵即依頁序列舉
    let pages = Object.keys(objs).filter((k) => /\/Type\s*\/Page\b/.test(objs[k].body))
    return pages.map((k) => {
        let cm = objs[k].body.match(/\/Contents\s*(?:(\d+) 0 R|\[([^\]]*)\])/)
        let ids = cm ? (cm[1] ? [cm[1]] : [...cm[2].matchAll(/(\d+) 0 R/g)].map((x) => x[1])) : []
        let n = 0
        for (let id of ids) {
            let o = objs[id]
            let start = o.at + o.body.indexOf('stream') + 6
            while (s[start] === '\r' || s[start] === '\n') {
                start++
            }
            let data = b.subarray(start, o.at + o.body.lastIndexOf('endstream'))
            let text = ''
            try {
                text = zlib.inflateSync(data).toString('latin1')
            }
            catch (err) {
                text = data.toString('latin1')
            }
            n += (text.match(/(?:^|\s)1 0 0 (?:RG|rg|SC|sc)\b/g) || []).length
        }
        return n
    })
}


export { findPdftotext, exportPdf, pdfPages, pageNumberOf, pdfRedOps }
