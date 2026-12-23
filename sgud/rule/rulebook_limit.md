# 規則帳本:破壞性變更與已知限制

## 三、破壞性變更紀錄

見 `README.md`〈Breaking changes〉(前輪:中介 html 不自足、內嵌圖之格式與尺寸、缺圖一律 reject 與 `allowMissingAssets` 移除、解析不到之圖 reject、`cvMdTo` 回傳自足 html、`checkDocxReady` 改 async 與 `getFpExe` 移除、硬上限之明確錯誤;md96:`toc.titleStyle` 預設改為中性之 `報告目錄標題`、原模板移除並改附中性 `temp.docx`,見 R-TPL-1;md1069:README 第 10~16 項,服務端與用戶端給了而無效之 opt 改拒、請求白名單、base64 嚴格、訊息不含值與 500 固定訊息、暫存檔與工作夾命名,見 R-SEC-1~4;md1080:README 第 17~21 項,服務端拒夾外資源引用、請求之 `keepWork` 忽略、selftest 固定訊息、日誌只含固定詞彙、settings 之權杖遮罩、用戶端拒帶帳密之網址、`cvMdToDocx` 之 opt 檢查、w-md2html 1.1.80,見 R-SEC-2、3、5、6).

## 四、已知限制(不修,留待另案)

- `cvMdTo`/服務回傳 docx 以 base64 置於 JSON,合計 ≤ 約 401,866,734 位元組;改串流/檔案回傳為另案.
- `rmApiClient` 夾帶資產/模板之請求端 JSON 受字串上限限制;資產單檔 > 2 GiB 時為通用錯誤.
- 內容非圖片但副檔名為 `.png` 之檔,Word 不報錯(w-html2docx 不偵測).
- (已解除)舊註記「w-md2html:同一行多個 `<img src="">` 擲 `size(s)!==2`;單引號/無引號 `src` 不處理」於 w-md2html 1.1.80 不再成立:2026-12-12 以 `cvMdTo` out=html 實測,同一行兩個 `<img>`(雙引號、單引號與無引號混用)與單引號、無引號 `src` 皆轉換成功,`imgFdLimit` 給 `true` 與否結果相同.
- 不帶 `pHYs` 且小於版心之 PNG 依 96 dpi 顯示(每像素 0.75 點),過去為 1 點(待主控裁示是否需補償,見報告).
- (2026-12-22 原載 → 改為)原載「w-html2docx 內建模板(未給 `fpInTemp`)有封面時 `toc: true` 被拒(`the cover section should have no footer`),範圍外未修」→ 改為已解除(R-TPL-2);原載之成因「內建模板含 even/default/first 之頁首頁尾」不成立:內建模板檔只有一個 default 頁尾,是轉出之 docx 帶 6 個參照、Word 存檔時替封面節補參照.
- (mt354,2026-12-22 實測,w-html2docx 1.0.109)`toc` 對下列模板形狀之行為,屬 Word 或模板本身之限制:①開啟奇偶頁不同者,Word 於重編頁碼之節前插入空白頁(印出之頁碼仍依序);無偶數頁頁尾者偶數頁不顯示頁碼;②模板無頁尾者各頁不顯示頁碼(`toc.warns` 有提示,目錄內之頁碼仍正確),本套件不自行加頁尾;③只有首頁專用(`first`)而無 `default` 頁首頁尾且設首頁不同者保留 `titlePg`,正文第 2 頁起無頁碼;④`partDraws` 只認直接格式之底線(定位字元、空白),由字元樣式或段落樣式帶入之底線不判定(Word 補上之封面部件無文字串,實測未見).
- 跨行程同時驅動 Word(兩個 node 行程各自呼叫 `cvMdToDocx`/`addDocxToc`,或其他程式同時以 COM 驅動 Word)不受本套件之佇列保護:`runExclusive` 只排同一行程;w-html2docx 之轉檔器(`srcPython/htmlToDocx.py` 之 `wc.Dispatch`)連上執行中之 Word 並於轉畢 `Quit`,使對方之文件被關、轉換失敗(md407 實測,1.0.50 與 1.0.51 相同).建議 w-html2docx 改 `DispatchEx`(每次獨立實例),待主控裁示是否立案;本套件 README 僅寫「conversions and TOC updates share one queue」,未述明限於同一行程.
- (md1080)函式庫入口 `cvMdTo`、`cvMdToDocx` 預設不限定資源來源(相容修前;不受信任之 md 須給 `imgFdLimit`),見 R-SEC-5.
- (md1080)SVG 圖本身所含之外部引用不另檢(w-md2html 之 `imgFdLimit` 只判 md／html 之引用).2026-12-12 以真 Word 與本機記錄伺服器(哨兵檔為紅色 PNG)實測,`imgFdLimit` 為 `true`:①作業夾內之 SVG 檔(`![](a.svg)`)內之 `href`、`xlink:href`、檔案網址、相對跳出與 CSS `url()`,html 與 docx 兩路徑皆 0 次請求、未讀入哨兵;②md 內之 `data:image/svg+xml` SVG(內含 http 與 file 引用):作 `<img>` 於 out=html 原樣保留(`data:`)、0 次請求,於 out=docx 因 Word 無法解析 `data:` 之 SVG 而以 `unresolved linked picture` 轉換失敗(不限定時相同,屬既有行為,服務端回 500 固定訊息;範圍外,未修);作 style 背景於 html 與 docx 皆 0 次請求;③`<style>` 元素與使用端之 `<link>` 由清理移除,style 屬性內之 `@import`、`image-set()` 等一律被 `imgFdLimit` 拒絕,故 `data:text/css` 無可載入之入口(此項為依 w-md2html 行為之推論,未以 `data:text/css` 逐一實測).探測腳本為一次性,未入專案.
- 請求上傳之模板(`templateBase64`／`template.base64`)所含之外部關聯(如連結圖)不檢查;是否使服務端之 Word 連線或跳出安全性詢問未實測,是否拒收待主控裁示(外審亦列為中度,已寫入 README〈安全〉).
- (md1080)w-md2html 1.1.80 於圖表編號對不上時以 `console.log` 印出 `warning: N reference(s) match no figure/table name: {…}`(含 md 內之 `{…}` 文字),轉換失敗時另 `console.log(err)`(`node_modules/w-md2html/src/WMd2html.mjs` 之 `getUnresolvedRefs` 呼叫處);不受 `logDetail`／`funLog` 控制,服務端日誌可能含請求之 md 片段.R-SEC-6 之範圍為本套件自身之輸出,不攔截 console;建議 w-md2html 提供靜音或回調選項,已記入 `sgud/feedback/feedback.md`,待主控裁示是否發 issue.
- (md1069)`docxXml.mjs` 之 `escRe`(盤查 MD29:改用 lodash-es `escapeRegExp`)本輪未做:lodash-es 不在 `package.json` 之 dependencies,依任務書不改相依,已回報主控.
- `test/tools/figurePages.vbs`(測試資產:以 Word 量圖與圖名之頁碼,`test/tools/imgFixture.mjs` 以 cscript 執行)仍是獨立 .vbs;因 `package.json` 無 `files` 且無 `.npmignore`,`test/` 隨 npm 包發布,該檔因而仍在發布內容中.R-AV-1 只處理 `src/` 驅動 Word 之腳本,此檔待主控裁示(改為 `execPs` 之 PowerShell 腳本,或自發布內容排除 `test/`).
