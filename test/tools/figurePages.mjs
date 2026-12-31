import path from 'path'
import { fileURLToPath } from 'url'
import { execPs } from '../../src/addDocxToc.mjs'


//figurePages: 以Word開啟docx(唯讀、不顯示), 每個含行內圖片之段落得一列 `<圖片之頁>,<圖名首行之頁>,<圖名末行之頁>`
//  圖名為其後第1個去除段落標記、U+200B與空格後非空之段落, 沒有者兩頁皆為0
//  用法(命令列): node test/tools/figurePages.mjs <docx>; 失敗時於stderr印 `error: <原因>` 而離開碼1
//  腳本經powershell.exe之-EncodedCommand執行, 不寫成檔案(規則帳本 R-AV-1); 另起隱藏之Word, 只關自己開的文件, 無他人文件才Quit


let script = [
    `$ProgressPreference = 'SilentlyContinue'`,
    `$ErrorActionPreference = 'Stop'`,
    `[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)`,
    `$word = $null`,
    `$doc = $null`,
    `$code = 0`,
    `function PageOf($pos) { $r = $doc.Content; $r.SetRange($pos, $pos); $r.Information(3) }`, //wdActiveEndPageNumber
    `try {`,
    `    $word = New-Object -ComObject Word.Application`,
    `    $word.Visible = $false`,
    `    $word.DisplayAlerts = 0`,
    `    $doc = $word.Documents.Open($env:W_FP_SRC, $false, $true, $false)`,
    `    $doc.Repaginate()`,
    `    $n = $doc.Paragraphs.Count`,
    `    for ($i = 1; $i -le $n; $i++) {`,
    `        $p = $doc.Paragraphs.Item($i).Range`,
    `        if ($p.InlineShapes.Count -eq 0) { continue }`,
    `        $pg = PageOf $p.Start`,
    `        $cs = 0`,
    `        $ce = 0`,
    `        for ($j = $i + 1; $j -le $n; $j++) {`,
    `            $q = $doc.Paragraphs.Item($j).Range`,
    `            if (($q.Text -replace "[\\r \\u200B]", '') -ne '') {`,
    `                $cs = PageOf $q.Start`,
    `                $ce = PageOf ($q.End - 1)`,
    `                break`,
    `            }`,
    `        }`,
    `        [Console]::Out.WriteLine("$pg,$cs,$ce")`,
    `    }`,
    `}`,
    `catch { [Console]::Out.WriteLine('error: ' + ($_.Exception.Message -replace '\\s+', ' ').Trim()); $code = 1 }`,
    `if ($doc) { try { $doc.Close([ref]0) } catch {} }`,
    `if ($word) { try { if ($word.Documents.Count -eq 0) { $word.Quit([ref]0) } } catch {} }`,
    `exit $code`,
].join('\n')


//listFigurePages: 回傳各列文字之陣列, 失敗時reject為 `error: <原因>`
async function listFigurePages(fp) {
    let out = ''
    try {
        out = await execPs(script, { W_FP_SRC: path.resolve(fp) }, 180000)
    }
    catch (err) {
        let m = String(err).match(/^error: .*$/m)
        return Promise.reject(m === null ? `error: ${err}` : m[0].trim())
    }
    return out.split(/\r?\n/).map((v) => v.trim()).filter((v) => v !== '')
}


//命令列
if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
    let pm = process.argv[2] ? listFigurePages(process.argv[2]) : Promise.reject('error: usage: node figurePages.mjs <docx>')
    await pm
        .then((ls) => {
            for (let l of ls) {
                console.log(l)
            }
        })
        .catch((err) => {
            console.error(String(err))
            process.exitCode = 1
        })
}


export default listFigurePages
