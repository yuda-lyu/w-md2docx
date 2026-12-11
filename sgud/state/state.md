# 狀態

本檔記載當前已開發功能之最新狀態(各功能做到哪裡、對應之規則帳本條目與測試檔、已知缺口與待辦、最近一次驗證或發布之版本),只記現況、不寫過程(過程見 `sgud/exp/experience.md`).規則帳本(`sgud/rule/rulebook.md`)為藍圖,與本檔比對即知尚未做到者.

- 套件版本:`package.json` 1.0.90(本輪未改版本、未發布,由主控發布);依賴 `w-md2html` `^1.1.79`、`w-html2docx` `^1.0.101`、`wsemi` `^1.9.112`(實裝同;`wsemi` 1.9.75 起 `fsEnsureBins` 帶跨程序鎖、1.9.76 起匯出取得預算 `fsEnsureBinsBudget`,R-TEST-2;md1069 所用之 `getOptReader` 嚴格讀取、`isHttpUrl`、`getEnvValue`、`maskDiagUrl`、`maskDiagText`、`pmRetry`、`fsWriteBufferAtomic`、`genTmpFilePath`、`genID`、`isb64`、`isPathInside`、`chkPath` 皆以 1.9.112 實測).
- 最近一次驗證:2026-12-11(md1069:服務端與用戶端之輸入檢查、請求白名單、訊息不回顯、權杖比對,R-SEC-1~4;改 `src/` 7 檔與測試 7 檔、`test/tools/` 2 檔、README)——全套(`mocha --parallel`,真 Word 16、經 `quiet-run --lock`)315 passing、1 pending(既有:有 Word 時略過「無Word時…」)、0 failing(基準 279 passing;案名比對:13 名改名、無案被刪除或改為 pending);`eslint` 0;`node --check` `src/` 10 檔;L0e 自有套件界線掃描 18 檔必修 0、待判讀 0;mutcheck(改動行之機械變異)首輪存活 73、逾時 2,補案後重驗皆殺,餘等價 5 項(各附出處,見經驗 md1069 一節);`src/cvMdToDocx.mjs` 之改動行未經變異驗證(該組只能整檔跑真 Word,成本超出該輪).未於發布包解開之目錄另跑.
- 前一次驗證:2026-11-28(md685:`GET /api/health` 不等候他程序之轉檔器取得鎖,R-DIAG-2)——全套(真 Word 16、經 `quiet-run --lock-word`)279 passing、1 pending、0 failing;變異 9 項皆轉紅;`unit-utils`＋`api-rmApiServer` 連跑 20 次;`eslint` 0 新增.更早之驗證見經驗檔.

## 功能

| 功能 | 狀態 | 規則帳本 | 測試 | 缺口/待辦 |
|---|---|---|---|---|
| `cvMdToDocx` md → html → docx | 完成.中介 html 恆以本機絕對路徑引用圖(不內嵌 base64),Word 讀檔後內嵌;圖量不受字串/堆積上限限制 | R-IMG-1 | `unit-cvMdToDocxImg`、`unit-cvMdToDocx`〈圖片內嵌於docx〉 | 不帶 `pHYs` 且小於版心之 PNG 依 96 dpi 顯示(過去 1 點/像素),待主控裁示是否補償 |
| `cvMdToDocx` 錯誤訊息 | 完成.缺圖(md 階段)、解析不到之圖(Word 階段)、轉檔器取不到 `[E_…]`(附 README 指引)、預設模板查找失敗(附 cwd 提示) | R-IMG-3、R-HINT-1 | `unit-cvMdToDocxImg`、`unit-cvMdToDocx` | — |
| `keepCaption`、`toc` 後處理 | 完成.docx > 2 GiB-1 位元組時讀檔前明確 reject(刪除本次產出之 docx) | R-LIM-1 | `unit-cvMdToDocx`、`unit-addDocxToc` | `addDocxToc` 中 Word 更新後之輸出 docx 檢查未測(需 Word 產 > 2 GiB 之 docx) |
| `cvMdTo` md 內容 → html/docx(base64) | 完成.回傳 html 恆自足(含 `both`),先於 docx 產製;base64 合計 > 約 401,866,734 位元組時明確 reject | R-IMG-2、R-IMG-3、R-LIM-2 | `unit-cvMdTo`、`unit-utils`、`unit-cvMdToDocx` | 更大之 docx 須改串流/檔案回傳(另案) |
| `rmApiServer` | 完成.`GET /api/health` 之 `exeFound`/`exePath` 為 w-html2docx 快取之診斷(只看快取);他程序正下載轉檔器(持有取得鎖)時不等候,立即回 `exeFound: false`、`exeDownloading: true`(md685,以 `ensureBins` 之 `onProgress` 之 `wait` 事件判定、行程內單一探測);超限回 500 + 明確訊息、服務不中止 | R-DIAG-1、R-DIAG-2、R-LIM-2 | `api-rmApiServer`、`unit-utils`〈checkDocxReady〉〈他行程持有取得鎖〉 | 背景等候仍輪詢鎖資料夾至多一個取得預算(殘餘,待 wsemi 提供不等鎖之查詢,見回饋) |
| `rmApiClient` | 完成.缺圖於送出前 reject;`allowMissingAssets` 已移除 | R-IMG-3 | `api-rmApiClient` | 夾帶資產/模板之請求 JSON 受字串上限限制,超限為通用錯誤(已知不修) |
| 服務端與用戶端之輸入檢查、白名單與不回顯(md1069) | 完成.服務端:`port`/`host`/`token`/`dirWork`/opt 非物件給了而無效即拒(啟動前)、`maxMb` 為正數且至多 8589934591(否則取 256)、權杖以 SHA-256 摘要 `timingSafeEqual` 比對、請求 `optMd2html`/`optHtml2docx` 只轉交排版類白名單鍵、base64 以 `isb64` 檢查(400;`templateBase64`/資產可帶 `data:` 前綴,`mdBase64` 不可)、資產先全檢後寫、500 除三類外回固定訊息並 `console.error`.用戶端:`url`/`port`/`WMD2DOCX_PORT` 給了而無效即拒且不連線、`token`/`host` trim 且全空白為未給、`timeoutMs`/`retries` 無效取預設、`pmRetry` 重試、網址遮罩、原子寫出.函式庫:本機檔不存在之訊息不含路徑、暫存檔與工作夾改經 `genTmpFilePath`/`genID`、`retryBusy` 經 `pmRetry`、`cleanWorkDir` 之 `msAge` 嚴格、`maxLevels`/`retryBusy.tries` 經 `rd.int`(`{ min: 1 }`,不用 `use: 'count'` 以免大於 4294967295 者改採預設)、`addDocxToc.timeoutMs` 經 `readTimeoutMs`;README〈Security and input checks〉與〈Breaking changes〉10~16 | R-SEC-1~4 | `api-rmApiServer`、`api-rmApiClient`、`unit-utils`、`unit-cvMdTo`、`unit-cvMdToDocx`〈輸入檢查〉、`unit-addDocxToc`、`unit-docxToc` | 見待辦:白名單值不另檢、`GET /api/selftest` 之 `error`/`env`、`keepWork`/`keepTmp` 請求鍵、含帳密之 `url`、`get(opt, …)` 餘站(`cvMdToDocx`、`docxToc`、`docxKeep`)、MD10/MD25/MD29 未做 |
| `addDocxToc` 驅動 Word 之方式 | 完成(Gitea #53 建議 3).以 Windows PowerShell 5.1 經 COM 驅動 Word,腳本以 `-EncodedCommand` 帶於命令列、不落地(無 .ps1/.vbs);路徑經環境變數 `W_MD2DOCX_SRC`/`W_MD2DOCX_DST`;輸出格式、離開碼、錯誤字頭同舊 vbs;`src/updateDocxToc.vbs` 與 `getFpVbs`、隔離訊息已移除;目錄/頁碼/核對/覆寫之行為不變(11 樣本與更換前逐項相同) | R-AV-1 | `unit-addDocxToc`、`unit-cvMdToDocx`〈addDocxToc Word更新〉〈Word更新腳本(PowerShell)〉〈powershell.exe無法啟動〉〈README之TOC節〉 | 受限語言模式(AppLocker/WDAC)下無法驅動 Word;逾時時 COM 啟動之 WINWORD 可能殘留(同舊作法);`test/tools/figurePages.vbs`(測試資產,量測頁碼)仍為獨立 .vbs,待主控裁示是否改為 PowerShell |
| 隨套件附帶之模板與目錄標題樣式名稱(Gitea #96) | 完成.只附中性模板 `src/templates/temp.docx`(樣式名稱中性、id 前綴 `Rpt`、文件屬性與附加模板連結皆空;排版與原模板相同);原模板已移除,`rmApiServer` 之 `templateDef` 預設 `temp.docx`;`toc.titleStyle` 預設 `報告目錄標題`(不用「目錄標題」:繁體中文版 Word 視之為內建 TOC Heading 之本地化名稱而更名);無舊名相容,README〈Breaking changes〉8、9 | R-TPL-1 | `unit-docxToc`〈temp.docx(本套件所附之中性模板)〉等、`unit-cvMdToDocx`(真 Word)、`api-rmApiServer`、`api-rmApiClient` | w-html2docx 內建模板 + `toc: true` 於真 Word 被拒(`the cover section should have no footer`,修改前即存在,與本項無關,範圍外未修,見規則帳本〈已知限制〉) |
| `addDocxToc`、`docxKeep`、`docxToc` 之其餘部分 | 未動 | — | `unit-addDocxToc`、`unit-docxKeep`、`unit-docxToc` | — |
| 測試端轉檔器 `htmlToDocx.exe` 之集中取得(R-TEST-2) | 完成.唯一取得點 `test/tools/binEnsure.mjs`(經 w-html2docx 之公開入口 `WHtml2docx.ensureBins`,其 src 引用本套件之 wsemi ≥ 1.9.76,帶跨程序鎖,只下載一次);需要轉檔器之測試於 `before` 呼叫,時限 `BIN_ENSURE_TIMEOUT_MS` = 2 ×(wsemi 之 `fsEnsureBinsBudget` 求得之取得預算,預設無鏡像 660000)+ 60000 毫秒 = 1380000,測試端不自寫算式(`binBudgetMs(opt)` 為其薄包裝,與 `getBin` 同一組選項);`unit-utils`〈checkDocxReady〉之 2 個快取案改於 `before` 取得後判定,不再隨他檔之取得時序略過 | R-TEST-2 | `unit-binEnsure`(7 案:隱式取得命中快取、時限取自 fsEnsureBinsBudget 且含並行倍數、版本與同一份 wsemi、鎖逾時〔無鏡像與有鏡像〕、3 行程只取得 1 次〔並以鎖之 `limitMs` 對照預算〕、失敗不記憶)、`unit-utils`、`unit-cvMdToDocx` | 取得預算於 `binEnsure.mjs` 載入時求得:環境變數 `W_BIN_MIRROR` 為無效值(如非 http(s) 網址)時 wsemi 拋 `E_ARG`,工具載入即失敗(改前於 `before` 取得時才失敗);並行時等候者最壞 N 個持有者依序失敗接手則逾約兩倍(極端情形,規格建議取約兩倍,不另加長);wsemi ≥ 1.9.75 起 `checkDocxReady` 於他方正下載時會等候(產品面,見 R-TEST-2〈相依影響〉;已於 R-DIAG-2 處理) |
| 測試之 Word 隔離(md407) | 完成.實際啟動 Word 之測試只在 `unit-cvMdToDocx.test.mjs`(原 `unit-addDocxToc`〈Word更新〉已移入,斷言不變);`addDocxToc` 測試夾具集中於 `test/tools/tocFixture.mjs` | R-TEST-1 | 全套 `npm test`(`--parallel`) | 跨行程同時驅動 Word 不受佇列保護(產品面已知限制,根在 w-html2docx 之 `Dispatch`+`Quit`,見規則帳本〈已知限制〉) |

## 大量圖片實測(2026-10-29,不入測試套件)

720 張(393 MB)雜訊 PNG、預設堆積:成功,417 s,docx 392,757,546 B,720 圖皆內嵌且位元組等於來源,node 峰值 RSS 約 1.3 GB、WINWORD 534 MB;詳見 `sgud/exp/experience.md`〈大量圖片實測〉.

## 待辦/待裁示

- 不帶 `pHYs` 之小 PNG 之顯示尺寸(0.75 點/像素 vs 過去 1 點/像素)是否補償(w-md2html 寫入 `width`/`height` 或轉檔後調整).
- 服務/`cvMdTo` 回傳 > 約 401 MB 之 docx:改串流/檔案回傳(破壞 API,另案).
- 內建模板(未給 `fpInTemp`)+ `toc: true` + 真 Word 被拒(封面節核對:`the cover section should have no footer`)是否另案處理(範圍外,見規則帳本〈已知限制〉).
- `titleStyle` 預設為 `報告目錄標題` 而非主控原定之 `目錄標題` 的裁示(實測依據見 R-TPL-1、經驗〈模板與樣式名稱〉).
- (md1069)服務端白名單鍵之值是否另檢(字串流入樣式);`GET /api/selftest` 之 `error`/`env` 是否比照 500 不外洩;請求之 `keepWork`/`keepTmp` 可使服務端保留工作夾,是否限制;`rmApiClient` 之 `url` 含帳密(Node `fetch` 必拒)是否於讀 opt 時即拒;`cvMdToDocx`/`docxToc`/`docxKeep` 餘下之 `get(opt, …)` 是否改 `getOptReader`.
- (md1069 外審 F2,既有)請求之 `md` 以絕對路徑或 UNC 引用圖片時,服務端照讀本機(或網路分享)之圖檔並以 base64 回傳(w-md2html 對絕對路徑照用;權杖預設不啟用):是否於服務端限制 md 內之圖片路徑(只收作業夾內之相對路徑),待裁示.
- (md1069)未做:MD10(`toSafeName` 改 `sanitizeFileName`,屬主控排程第 1005 項)、MD25(`execProcess` 之 `opt.env`,屬第 287 項)、MD29(`escRe` 改 lodash-es `escapeRegExp`,lodash-es 不在 dependencies).
- `sgud/rule/rulebook.md` 已逾 30 KB,宜依類型拆為 `rulebook_<類型>.md`、本檔只留索引(本輪未做).
- w-html2docx 之轉檔器以 `wc.Dispatch` 連上他行程(或使用者)已開啟之 Word 並於轉畢 `Quit`(md407 實測他行程之自動化 Word 被關;使用者互動 Word 未實測):是否由主控對 w-html2docx 立案改 `DispatchEx`;本套件 README 是否補述「佇列限同一行程」.
