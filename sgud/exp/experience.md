# 累積經驗

本檔為執行工作時特有之累積經驗,留給後續之嘗試、執行與判斷,由agent自行編列、擴充與維護.過長時抽出舊者為`experience_<年月日>.md`,並於本檔註明何時抽出.

## Word 與測試(2026-10-29)

- **Word 為單一實例,不可由 mocha `--parallel` 之不同檔同時調用**:兩個檔同時轉檔時,後到者得 `com_error -2147418111 接收者已拒絕這個呼叫`.失敗後遺留 WINWORD(視窗標題為 `wmd2docx_<pid>_<ts>_<亂數>.html - Word`,持有 4 份文件、COM 一律回 -2147418111,graceful 關閉失敗)、`src/templates/~$mp.docx` 擁有者檔、系統暫存夾之中介 html、`test/_tmp/...` 鎖死(`EPERM`/`EBUSY`),之後所有 Word 測試連鎖失敗.處置:以視窗標題確認為自己之殘留(標題含自己 worker 之 pid 與時間戳)後 `taskkill /F /PID <pid> /T`,回驗 WINWORD/htmlToDocx/cscript 皆消失,再刪 `~$mp.docx`、暫存 html、`test/_tmp` 殘夾.預防:新增之 Word 長測試併入 `unit-cvMdToDocx.test.mjs` 同檔依序,不另開檔(R-TEST-1).
- `quiet-run --lock` 等鎖時完全沒有 log 檔(要等取得鎖才建檔);他套件長時間持鎖時一次等候可達 6 分鐘以上,故 Word 實驗應合併成單次取鎖,不要拆小.
- **稀疏檔測大小上限**:`fs.openSync` + `fs.ftruncateSync(h, n)` 產 2.2 GB 檔瞬間完成(0 ms)、不佔磁碟(`df` 不變),`fs.statSync().size` 即為 n,`fs.readFileSync` 即擲 `ERR_FS_FILE_TOO_LARGE`;`unlink` 亦瞬間.`test/tools/fakeHtml2docx.mjs` 之 `size` 選項(環境變數 `FAKE_HTML2DOCX_SIZE`)即以此產出假 docx,測 2 GiB 與 base64 字串上限皆不實寫.
- 假轉檔器(`runWithFakeHtml2docx`)另記錄所收之中介 html(`globalThis.fakeHtml2docxHtml`),可 `reject` 指定字串;假的 `WHtml2docx` 無 `ensureBins` 屬性,故用假轉檔器之子程序不可呼叫 `checkDocxReady`(health).
- `process.env` 為 fsEnsureBins 於呼叫時讀取(`W_BIN_CACHE`、`W_BIN_MIRROR`、`W_BIN_OFFLINE`),單元測試可暫改後還原;快取位置 `<W_BIN_CACHE>/w-html2docx/<sha256>/htmlToDocx.exe`,預設為 `node_modules/w-html2docx/bin-cache/<sha256>/htmlToDocx.exe`(無 pkg 層).`ensureBins({ offline: true, mirror: '' })` 不連網、不用 `W_BIN_MIRROR`,快取內校驗不符之檔會被刪除.

## 跨行程同時驅動 Word(2026-11-10,md407)

- 症狀(全庫連動跟跑,3/3 輪紅):`unit-cvMdToDocx`〈實轉〉before hook 得 `Failed to convert html to docx: code[1]:\nerror: AttributeError: Open.Range`(或逾時 180 s);`unit-addDocxToc`〈Word更新〉於 `assert.strict.equal(nTmpToc(), n0)` 失敗(實際比預期多 1,不是 `res.toc`/`res.tab`——斷言訊息 `3 !== 2` 為 actual/expected,易誤讀),系統暫存夾留下 `wmd2docx_toc_<pid>_…_in.docx`(其 pid 段可認出是哪個行程留的).
- **機轉(實測)**:w-html2docx 之 `htmlToDocx.exe` 以 win32com `Dispatch('Word.Application')` 取得 Word——先連執行中之實例;PowerShell 先開一個隱藏 Word(命令列 `/Automation -Embedding`)並開一份文件,再轉檔:轉檔期間全機只有該 WINWORD、其文件數 1→3→0,轉畢該 WINWORD 結束.兩行程同時起跑而 `addDocxToc` 晚約 1.5 s 時兩邊皆失敗(`update failed: 不可在值為 Null 的運算式上呼叫方法` 與 `Open.Range`),晚 0 s(轉檔尚在 md→html)或 3 s 時皆過,依序皆過;時間窗窄,全套中是否撞上取決於各檔起跑時序與負載.
- **分辨依賴升版之最小步驟**:`npm pack <pkg>@<舊>`、`@<新>` 解到暫存夾,`diff -rq` 比 `src/`、`srcPython/`、`bin/manifest.json`(exe 之 sha256)與 dist(只差版本橫幅即等價);再查本套件 import 的是 `src/` 還是 main(dist).本輪四個升版之自有套件 `src/` 皆逐檔相同;以副本(`git ls-files` 複製、`npm ci --min-release-age=0`、`npm i <pkg>@<舊> --no-save`)重跑同一並行實驗,新舊版失敗率相同,即與升版無關.
- 收尾 WINWORD 時以命令列含 `/Automation` 或 `-Embedding` 判定為自動化啟動者才結束(`Get-CimInstance Win32_Process` 之 `CommandLine`),不動使用者手動開啟之 Word.

## 防毒軟體與 Word 驅動腳本(2026-11-02,Gitea #53 建議 3:vbs 改 PowerShell,腳本不落地)

- 緣由:Microsoft Defender 即時保護以機器學習把獨立之 `updateDocxToc.vbs` 判為 `Trojan:Script/ObfusScript.A!ml`(誤報;推測成因為「腳本驅動 Word 開檔另存＋`On Error Resume Next`」近似巨集型惡意程式),任何程式一讀取即隔離,使用端只見 `updateDocxToc.vbs is not found`.處置:改以 Windows 內建 PowerShell 5.1 經 COM 驅動 Word,腳本以 `-EncodedCommand` 帶於命令列、不寫成檔案,並刪除該 vbs(規則 R-AV-1).實測本機(Defender 即時保護與行為監控開啟、無 ASR 規則)跑 PowerShell 版數十次,`Get-MpThreatDetection` 恆為 0,新增/改動之原始碼檔 `MpCmdRun -Scan -ScanType 3 -File` 皆 `found no threats`.**此為本機實測,不保證企業端點(EDR、ASR 規則「阻擋可能經過模糊處理的指令碼」、AppLocker/WDAC 受限語言模式)亦放行**;受限語言模式下 `New-Object -ComObject` 被禁(模擬實測),無解.
- **PowerShell 5.1 + COM 實測要點**:
  - `-EncodedCommand <b64>` 之後**不可再接任何引數**(`無法處理命令,因為已經以 -Command 或 -EncodedCommand 指定了命令`,離開碼 0xFFFD0000),`$args` 不可用,故路徑只能走環境變數;`execProcess` 無 `env` 選項,於呼叫期間暫設 `process.env`、**落定後**才還原(`codeCmd: 'auto'` 時子程序要等系統字碼頁查詢完才啟動,呼叫一返回即還原會讓子程序讀不到).含空白、中文、`"&^%!;,='`$` 之路徑經環境變數原樣到達.
  - `-ExecutionPolicy` 不影響 `-EncodedCommand`(執行原則只管腳本檔),不需也不要加 `-ExecutionPolicy Bypass`(是攻擊腳本之典型旗標,徒增風險);`-NoProfile -NonInteractive` 足矣;視窗已由 `execProcess` 的 `windowsHide` 隱藏.
  - **stderr 被導向時 `-EncodedCommand` 會先輸出 CLIXML**(`#< CLIXML` 加「正在準備模組以便第一次使用」之進度物件),使離開碼 0 之輸出也被污染;腳本**第一行**設 `$ProgressPreference = 'SilentlyContinue'` 即消失.未捕捉之例外仍以 CLIXML 的 `<S S="Error">` 出現,`fromClixml` 還原為文字.
  - 輸出編碼:腳本設 `[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)`(無 BOM),stdout 為 UTF-8,**stderr 仍為系統字碼頁(cp950)**;`execProcess` 的 `codeCmd: 'auto'` 對兩串流各自判定,中文原因皆不亂碼.錯誤原因取最內層例外之 `Message`(Word 的 COMException 說明,與 vbs 的 `Err.Description` 同文),換行折為空格.
  - `exit N` 於 `-EncodedCommand` 即行程離開碼;`exit` 於 try 內仍會執行 finally.收尾用 `do { … break … } while ($false)` 單趟迴圈,`break` 可自 catch 跳出.
  - **`$word.Quit(0)` 在 Word 16 + PS 5.1 擲「引數應該是 PSReference。請使用 [ref]。」**(`$doc.Close(0)` 卻可),被收尾之 `catch {}` 吞掉 → **每次 WINWORD 殘留一個(約 130 MB)**;改 `Quit([ref]0)`、`Close([ref]0)` 後零殘留.教訓:吞錯之收尾必須有「執行後無殘留行程」之測試(`test/tools/wordProcs.mjs` 的 `waitWordGone`),不能只看輸出與離開碼.
  - 受保護(唯讀)文件使 `Repaginate` 擲「該文件已編輯鎖定狀態中」,PS 與 vbs 皆為 `error: update failed:`,可作階段字頭測試之夾具(settings.xml 加 `<w:documentProtection w:edit="readOnly" w:enforcement="1"/>`).
  - 逾時:`execProcess` 結束 `powershell.exe` 之樹,COM 啟動之 WINWORD 不在其中而殘留(700 ms 逾時實測 1 個殘留),與 cscript 作法相同;須人工結束.
  - 耗時:Word 更新同一份文件各 5 次(交錯)中位數兩輪方向相反——cscript 2523 ms 對 PowerShell 1852 ms、cscript 2335 ms 對 PowerShell 2814 ms,無一致差異;PowerShell 第一次(冷啟動)較慢可達 4~5 s;不連 Word 的用法錯誤路徑 55 ms 對 265 ms.
- 舊 vbs 之作業守則(不讀、不複製、不雜湊該檔,Grep 加 `!**/*.vbs`)隨該檔刪除而不再適用;`test/tools/figurePages.vbs`(量測圖名頁碼)是另一個獨立 .vbs,仍以 cscript 執行,未動,見規則帳本〈已知限制〉.

## 圖片與 Word 行為(2026-10-29,Word 16 實測)

- w-md2html 1.1.12 路徑模式:md 語法圖之路徑含空白須用 `![x](<圖 資料夾/a.png>)`(CommonMark 角括號寫法),否則整段當文字;`%XX` 不解碼(資產路徑 `pics/%E5%9C%96.png` 以原字串在工作夾建檔,Word 以字面 `%` 之反斜線絕對路徑可解析);`&`、`%23` 亦可;缺圖訊息為 `N image file(s) do not exist:` + 逐行絕對路徑(順序不為契約,去重).
- w-html2docx 1.0.40:`<img src="http://127.0.0.1:1/x.png">`(不可達網址)約 19 秒後 reject `unresolved linked picture: http://127.0.0.1:1/x.png`;內容非圖片但副檔名為 `.png` 之檔 Word 不報錯(docx 照產出).
- **顯示尺寸(小於版心者)**:帶 96 dpi `pHYs` 之 PNG 與過去之 base64 方案相同;不帶 `pHYs` 之 PNG(例 `genTallPng` 產者)路徑方案依 96 dpi(40 px → 30 pt),過去之 base64 方案經 sharp 重編碼後為每像素 1 點(40 px → 39.75 pt);大於版心者兩方案皆縮至版心寬.帶 72/150 dpi 之 PNG 兩方案相同(差 ≤ 0.25 pt).
- 舊的 `transErrAsset` 解析 `fp[…] does not exist`,w-md2html 1.1.12 起不再產出該格式(缺圖改為 `N image file(s) do not exist:`),升版後相關測試立即紅(rmApiClient 之 `allowMissingAssets=true` 放行亦不再可能).

## 大量圖片實測(2026-10-29,不入測試套件)

- 720 張 1600×900 雜訊 PNG(上方 112 列隨機位元組,每張 545,189 B,合計 392,535,821 B),`cvMdToDocx(md, docx, { fpInTemp, keepCaption: true })`,**預設堆積**(4288 MB):成功,417.1 s(含 keepCaption 4.2 s;md→html 未單獨量測,審計 E3a 為 1.4 s;扣除後 Word 階段約 412 s,每張約 0.57 s);中介 html 169,283 B;docx 392,757,546 B;720 個 drawing 皆 `r:embed`、`word/media` 720、`r:link` 0、External 0,依序之媒體位元組皆等於來源圖;顯示尺寸皆 5274310×2966799 EMU;node 峰值 RSS 約 1307 MB(取樣)、`resourceUsage().maxRSS` 1681 MB(含 keepCaption 之 `unzipSync`/`zipSync`),WINWORD 峰值 534 MB.修前(審計):409 MB 直接 `Invalid string length`、154 MB 預設堆積 OOM 中止(離開碼 134).
- 腳本在 `EV/scripts/`(`gen-imgs.mjs`、`mk-md.mjs`、`bulk-run.mjs`、`bulk-verify.mjs`),實測用完即刪大圖與 docx;實測時以 `src/` 快照執行,實測期間另跑變異測試於複本.
- 改前改後(同輪,`cmp-report.mjs`:改前=git HEAD 之 src 配升級後依賴,改後=現 src):`test/report.md`(含 `cocktail.svg`)圖數 1/1、顯示 415.30×415.30 pt 相同,docx 100,916 → 200,787 B(svg + Word 產 2500 px 預覽 png,取代 1067 px png,**檔案變大**);混合圖 5/5,除不帶 pHYs 之小 PNG(39.75 → 30.00 pt)外顯示尺寸差 ≤ 0.5 pt.

## 模板與樣式名稱(2026-11-07,Gitea #96,規則 R-TPL-1)

- **繁體中文版 Word 會更名與內建樣式本地化名稱同名之自訂樣式**:「目錄標題」是內建樣式 `TOC Heading` 之本地化名稱.模板內自訂樣式取此名,經 w-html2docx(Word 開檔轉檔)後即成「目錄標題1」,故 `idOf('目錄標題')` 找不到、模板自有之樣式不被沿用,而套件另建之同名樣式於 `addDocxToc` 之 Word 另存時再被更名為「目錄標題2」.檔案內(`styles.xml`)的名稱不會預先出現衝突,**只有經 Word 轉檔後才看得到**,故預設樣式名稱須以真 Word 驗證.偵測法:比對模板全部樣式名稱與 Word 產出 docx 之樣式名稱,模板有而產出無者即被更名(`names-survive` 式比對,已併入 `unit-cvMdToDocx` 之真 Word 案);本模板 137 個樣式(86 個自訂)中僅「目錄標題」被更名,其餘 27 個報告樣式名皆保留.
- **更名樣式名稱的做法**:`styles.xml` 的 `<w:name w:val>` 先依對照表換名(字元連結樣式為「<名稱> 字元」),再把 `styles.xml`、`numbering.xml`、`document.xml` 內剩餘之舊前綴(皆為 id 與其參照:`styleId`、`basedOn`、`next`、`link`、`pStyle`)整批換為 `Rpt`;驗證是把對照表與前綴反向套回後與原檔逐字相同,其他部件逐位元組相同.經此作法不動任何排版屬性.
- **舊模板含業主與個人資訊之處**:不只樣式名稱,`word/_rels/settings.xml.rels` 有 `attachedTemplate` 外部連結(含本機路徑與計畫名)並由 `settings.xml` 以 `<w:attachedTemplate r:id>` 參照,`docProps/core.xml` 有作者與最後修改者,`docProps/app.xml` 有套用範本名稱.去識別時須整批清,只改樣式名稱不夠;驗收以「全部部件掃描業主字樣、個人名、本機路徑、外部連結」為準.
- (2026-12-22 原載 → 改為)原載「內建模板 + `toc: true` + 真 Word 會被拒,屬修改前即有之限制,真 Word 之 toc 案故用 `temp.docx`」→ 改為已修(R-TPL-2);原載之成因不成立:內建模板檔只有一個 default 頁尾,是 w-html2docx 轉出之 docx 帶 header/footer × even/default/first 共 6 個參照(詳〈封面節與頁首頁尾 mt354〉).
- **衍生「舊名樣式」模板的測法**:不附任何帶舊名之模板檔,測試內以 fflate 取 `temp.docx`、把 `styles.xml` 的 `<w:name w:val="報告目錄標題"/>` 換為其他名稱再寫到 `test/_tmp/<案名>/`,即得「只有舊名樣式」之模板;`prep` 層與真 Word 層皆可用.
- **以 git HEAD 之 src 複本做「修改前」對照**:`git archive HEAD src | tar -x -C ./tmp/<夾>`,複本內之 `import` 由 `./tmp/<夾>` 往上找到 repo 根之 `node_modules`,探測腳本以環境變數指定 `SRC`;不用 `git stash`/`checkout`.

## 轉檔器 htmlToDocx.exe 之集中取得與跨程序只取得一次(2026-11-25,R-TEST-2)

- **盤查所列之站點須逐檔核實**:外部盤查稱 `unit-cvMdTo`、`unit-cvMdToDocxImg`、`api-rmApiServer` 真轉檔時隱式取得轉檔器,實查三者皆經 `runWithFakeHtml2docx`(子行程換假轉檔器)或 `out=html`,不取得.真隱式取得者只有 `unit-cvMdToDocx`(〈實轉〉、〈圖片內嵌於docx〉、〈轉檔器取得失敗…〉第2案之子行程);`unit-utils`〈checkDocxReady〉於載入時判斷預設快取有無轉檔器,故隨他檔之取得時序,2 個案略過(264 passing、3 pending)或執行(266 passing、1 pending).
- **修前實測**(wsemi 1.9.74,清空 `node_modules/w-html2docx/bin-cache`,平行全套,以 `NODE_OPTIONS=--import` 預載包裝 `globalThis.fetch` 計對 `raw.githubusercontent.com` 之取檔次數):原佈局只下載 1 次(單一 worker),但 `unit-utils` 之 2 案略過.把新佈局(三個檔各於 `before` 取得)配舊 wsemi,同法實測下載 2 次(兩個 worker 相隔約 1.3 秒),即無鎖時多個消費檔同時冷啟動必重複下載;3 行程同取本機鏡像之案,舊 wsemi 鏡像被取 3 次,1.9.75 取 1 次且其餘 2 行程各有等候事件.
- **w-html2docx 之 dist 不帶鎖(1.0.72;1.0.73 起已帶,本套件仍經 src)**:1.0.72 之 `dist/w-html2docx.umd.js` 內嵌建置時之 wsemi,搜尋 `.lock-`、`lock-wait`、`E_LOCK_TIMEOUT` 皆 0 處(1.0.73 之 dist 已含:壓縮檔中 `lock-wait` 出現 3 次、`E_LOCK_TIMEOUT` 出現 1 次,2026-11-25 實查);其 `src/ensureBins.mjs` 引用 `wsemi/src/fsEnsureBins.mjs`,由使用端 `node_modules/wsemi` 解析(w-html2docx 無巢狀 `node_modules`),故經 `src` 取得者隨使用端升級 wsemi 而帶鎖.產品碼 `src/cvMdToDocx.mjs` 與 `binEnsure.mjs` 皆引 `w-html2docx/src/WHtml2docx.mjs`;`unit-binEnsure` 以版本、同一份 wsemi(realpath)、import 陳述(行首錨定)、鎖逾時、多行程計數五處守住,工具改引 dist 之變異使 3 案轉紅.獨立複審發現:若鎖案與多行程案不經工具自身匯出之 `getBin`(測試檔與子行程各自 import `WHtml2docx`),改引 dist 之變異五案全綠——故測試與子行程皆經 `getBin`.
- **取得單位之預算**:wsemi 之 `lockBudget`(`fsEnsureBinsCore.mjs`)= `n × totalMs + min(totalMs, 60000)`,單一檔無鏡像 n=1(預設 totalMs 600000 → 660000 毫秒),有鏡像 n=2;鎖之持有上限與等候上限同值,等候者每換一個持有者重新起算.此算式原未匯出,測試端曾依原始碼複寫;wsemi 1.9.76 起匯出 `fsEnsureBinsBudget`,已改呼叫之、複寫已移除(見下條).等候案以 `totalMs=1000`(預算 2000 毫秒,實測 2.0~3.3 秒:另含輪詢間隔至多約 1.5 秒)與有鏡像之 `totalMs=2000`(預算 6000 毫秒,無鏡像為 4000,故下限 5900 可分辨)對齊.等候者之 `totalMs` 不得小於持鎖者(w-html2docx 隱式取得用預設 600000).
- **改呼叫 `fsEnsureBinsBudget` 與並行取兩倍(2026-11-25,t633e)**:`binBudgetMs(opt)` 以 w-html2docx 之 `bin/manifest.json`(相對 `pkgRoot`)、`names`、`pkgRoot`(`require.resolve('w-html2docx/package.json')` 之夾)呼叫 wsemi,選項與 `getBin` 同一組;`pkgRoot` 為必填(清單給物件時亦然).`BIN_ENSURE_TIMEOUT_MS` = 2 ×預算+60000(並行時等候者最壞先等他方一個預算、他方失敗才自行取得再一個預算,規格 E5-3).實測變異:並行倍數改 1、`totalMs` 被忽略、`mirror` 被忽略、時限不隨 `W_BIN_MIRROR`、複寫算式含 `Math.min(` 皆使新測試轉紅(依序 1、3、2、1、1 案);**忠實複寫算式(無 `Math.min`)而留著不用之匯入**行為層測試抓不到——單一檔清單下複寫與 wsemi 輸出逐位相同,等價於行為層;「移除 `fsEnsureBinsBudget` 之 import」由〈工具不自寫算式〉之 import 行首錨定攔,「import 留著不用」只由 eslint `no-unused-vars` 攔(實測 1 錯誤),「import 留著並以 `void` 等帶過」兩者皆攔不到(殘餘風險,屬審查);`names`、`offline` 對此清單(單一檔、`pinned`)之預算無影響,屬等價變異.以舊測試(改前之斷言 `binBudgetMs(true)`=1260000、時限=預算+60000)對新工具必紅,屬行為有意之改變.
- **不連外網之鎖案作法**:①他方之鎖:在空快取夾內建 `.lock-<鍵>/owner.json`(鍵為 `'f/<sha256>/<name>'`〔Windows 轉小寫〕之 SHA-256 前 32 碼;持有者為本行程、持有上限 1 小時),`offline:true` 且無鏡像時 wsemi 只等候不建鎖,逾預算得 `E_LOCK_TIMEOUT`(帶 `holderPid`);②多行程:本機 `http` 鏡像(`listen(0)`;路徑 `/<pkg>/<sha256>/<name>`,內容為已取得之轉檔器)計次,第 1 個請求之回應扣住,至子行程回報 2 個已進入等候(`onProgress` 之 `wait` 事件,經 stdout 一行 JSON)或出現第 2 個請求才放行,以事件同步不以延時;子行程輸出須等 `stdout.write` 之 callback 再 `exit`.
- **證明新測試有鑑別力之副本根**:`./tmp/<夾>/` 下自建 `node_modules/{w-html2docx,wsemi@舊版}` 與 `test/` 副本,在該夾為工作目錄跑(最近之 `node_modules` 優先,故巢狀舊 wsemi 勝出;`unit-binEnsure` 之版本案可印證解析結果);變異用 Edit 改副本,不動 repo.
- **離線空快取找隱式取得者**:`W_BIN_CACHE=<空夾>`、`W_BIN_OFFLINE=1` 跑全套(R-TEST-2 之盤點;2026-11-25 實測 1 分鐘):不容忍之 `before` 因 `E_OFFLINE_MISSING` 失敗(3 處)、容忍型 `before` 印出 `could not be obtained`(2 行)、起子程序之案以 `[E_OFFLINE_MISSING]` 略過(1 案),三種訊號合計即隱式需要轉檔器者,與站點全集一致.
- **產品面之連帶**:wsemi ≥ 1.9.75 起,離線且無鏡像之取得遇他方持鎖會等候(`checkDocxReady` 之 `exeFound` 診斷在他方下載期間會多等,至多一個預算),等候結束後讀快取.2026-11-28(md685)已處理:見下節與 R-DIAG-2.

## health 不等候他程序之轉檔器取得鎖(2026-11-28,md685,R-DIAG-2)

- **起因與重現**:全庫連動跟跑時,他測試正下載新版轉檔器(持有取得鎖),並行之 `api-rmApiClient` health 4 案各逾時 20 秒(單檔重跑全過).以替身持鎖(測試自建快取夾內放 `.lock-<鍵>/owner.json`,持有者為本行程、上限一小時,不下載)重現:現行 `checkDocxReady` 5 秒內不回應,直到移除替身鎖才結束(約 0.6~1.3 秒後落定,輪詢間隔所致);探測腳本於 `./tmp/md685/`(結案清除).
- **公開通知已足夠,不必改上游**:wsemi 1.9.83 之 `fsEnsureBins` 無「不等鎖」選項,但 `onProgress` 之 `step: 'wait'`(JSDoc 載明「開始等候他程序持有之鎖,含 pid」)於進入等候當下(實測 5 毫秒內)即通知;w-html2docx 之 `ensureBins` 以 `...o` 透傳選項.故產品碼只用公開之 `onProgress`,不讀鎖檔、不推算位置(L0e;R-DIAG-1 之「上層不得重寫下層偵測規則」亦同).
- **陷阱:同程序併發呼叫共用同一次取得,`onProgress` 只通知最先呼叫者**(wsemi 〈併發〉:來源設定相同之併發呼叫共用同一次取得).實測先呼叫現行 `checkDocxReady` 再另呼叫帶回調之 `ensureBins`,後者之事件只有 `manifest`、`job`,收不到 `wait`.故「是否已進入等候」須由本層以單一進行中之探測(`binProbe`)保存、供所有呼叫共用;每次呼叫各自帶回調而不共用狀態者,第二次起即被卡住,且每次另起等候者會累積.
- **為何不用計時器上限**(如 2 秒):快取命中亦校驗 SHA-256(約 9 MB),CPU 高負載時可逾上限而把已備妥誤報為「下載中/未知」;事件判定只在 wsemi 自述「正在等他程序持有之鎖」時才回 `exeDownloading: true`.且無論計時器與否,背景之探測都須單一化才不累積.
- **測試作法**:替身持鎖與記錄用轉呼叫包覆 `WHtml2docx.ensureBins`(轉呼叫真實函式,不換替身;產品碼與測試引用同一模組,故包覆即見效)集中於 `test/tools/foreignBinLock.mjs`;防懸置上限由工具持有:逾時移除替身鎖使「不該等候而等候」之被測物落定,並令 `guarded` 為 true 供測試斷言——使修前碼之紅燈為斷言失敗(約 8 秒)而非整檔懸置、行程不退出(輪詢之計時器會使 mocha 不結束).釋放後之同步點:`Promise.allSettled(記錄之 pm)` 後再等一個 `setImmediate`(巨任務邊界,微任務佇列已清空,產品碼清除探測之接續已完成);此邊界為防禦性:依微任務次序推演,產品碼清除探測之接續比測試之 `allSettled` 續行多數個微任務,測試續行可能早於它;但實測拿掉 `setImmediate` 邊界(變異)連跑 10 次皆全過(Node v24),即此環境下單靠 `allSettled` 亦穩,未能以實測證明其必要,保留以不依賴微任務之次序.
- **修前紅與變異**(先紅後綠):新測試對未改之 `src/` 跑,10 failing(5 案為防懸置上限轉紅:持鎖 4 案與 api 1 案;5 案僅因新欄位缺);修後 80 passing(`unit-utils` + `api-rmApiServer`);變異 9 項(取消單一探測 → 僅「不累積」案紅;事件名改錯、`wait` 時回 false、欄位恆 false → 持鎖各案紅;落定後不清除 → 9 案紅;落定時回 true、`offline` 改 false;`getState` 欄位恆 false 或不帶)皆轉紅,腳本 `./tmp/md685/mutate.mjs` 錨點須恰出現 1 次且逐項還原後以位元組核對.
- **穩定度**:`unit-utils`＋`api-rmApiServer` 連跑 20 次皆 80 passing、0 failing、0 pending(每次約 12.3~12.8 秒);全套 `npm test`(經 `quiet-run --lock-word`)279 passing、1 pending、0 failing.未做:另一種配置(發布包解開之目錄)之全套(本輪只改健康診斷之路徑,未改發布內容).
- **殘餘**:背景等候仍以 50 毫秒起漸增至 1 秒之間隔輪詢鎖資料夾,至多一個取得預算(預設 660000 毫秒);wsemi 若提供「不等鎖」之查詢可免此輪詢(已記回饋).

## 服務端與用戶端之輸入檢查、白名單與不回顯(2026-12-11,md1069,R-SEC-1~4)

- **修前紅以鏡像根,不動工作檔**:`git archive HEAD src test package.json` 解到 `./tmp/md1069/mirror`,再把新測試複製進去;鏡像無 `node_modules`,讀 `./node_modules/...` 之案(`unit-docxToc` 之 `prepDocxToc` 讀 w-html2docx 之 `tmp.docx`、`unit-utils` 於 describe 讀 manifest)在鏡像內必紅,屬鏡像所致——改自 repo 根以鏡像之測試路徑起 mocha(鏡像測試之相對 import 指向鏡像之 `src`,裸名套件解析到 repo 之 `node_modules`),即得真正之修前紅.修前紅須分列「紅/鏡像所致/行為保持/對舊碼無鑑別力」.
- **wsemi `getOptReader` 之用法要點**(1.9.112):`rd.strict*` 遇 opt 非一般物件才拋 `invalid opt: must be a readable object`,寬鬆讀取不拋——故要讓「opt 非物件即拒」生效,入口須有嚴格讀取且位於任何副作用(連線、建夾、啟動)之前(`rmApiClient` 之 `url`、`rmApiServer` 之 `port`);`rd.int`/`rd.num` 對數字字串去頭尾空白後取值(`' 4 '` 得 4,`'0x10'` 無效);`use: 'port'` 為 1~65535 且不能以 `min: 0` 放寬,須收 0 者於 1.9.112 以前只得寫 `{ use: 'safe', min: 0, max: 65535 }`,1.9.113 起改用 `{ use: 'listenPort' }`(見 md1081 一節);`use: 'timer'` 上限 2147483647(超過時 Node 以 1 毫秒觸發).
- **網址遮罩用 `maskDiagText` 帶標籤之秘密**:`maskDiagUrl(url, { schemes: ['http', 'https'] })` 得 `http://***`;fetch 之錯誤訊息可能夾帶完整請求網址(含帳密),以 `maskDiagText(text, [{ value: url, label: maskedUrl }, token])` 取代,內建之網址帳密樣式與之重疊時仍採標籤(實測 `fetch failed for http://***/api/convert`).只用 `split(url).join(...)` 會漏百分比編碼與 JSON 跳脫形.
- **Node `fetch` 拒絕含帳密之網址**(`TypeError: Request cannot be constructed from a URL that includes credentials: <完整網址>`,訊息含帳密),故遮罩不可省;此錯誤被當成連線層失敗而重試(已知限制).
- **`isb64('')` 為 true、不收空白與換行**:非空須另判(`isestr`);MIME 76 字元換行之 base64 會被拒(破壞性變更 12).
- **`pmRetry` 之 `delayMs(n)` 與 `onRetry(r, n, ms)` 之 n 為已嘗試次數(由 1 起算)**,與舊迴圈之 `i`(第 i 次重試)同值,故 `[0, 3000, 8000, 15000][n]` 與提示 `(n/retries)` 不變;HTTP 回應為 fulfilled,`shouldRetry` 只看 rejected 且非逾時.
- **以 `rd.read` 取 `keepCaption`／`toc`**:兩鍵為「true 或設定物件」之複合型,`rd` 之 check 只回 true/false 不便表達,改 `rd.read` 取原值後自行判定(未給為 undefined → 不處理).
- **`use: 'count'` 有上限 4294967295**:把 `ispint` 換成 `rd.int(…, { use: 'count', min: 1 })` 時,大於 4294967295 之正整數由「照用」變成「採預設」(`maxLevels: 4294967296` 由 9 變 3、`retryBusy` 之 `tries` 同理),屬未裁示之行為變更;只要「正整數」者寫 `{ min: 1 }`(預設 use 為 safe,安全整數範圍內皆收).換 `use` 前先比對舊判定函數之範圍.
- **寬鬆讀取之標籤與說明不是等價變異**:`rd.int`/`rd.num`/`rd` 於 `opt.debug === true` 時警告 `[<tag>] invalid opt.<key>: must be <desc>, using default <defDesc>`(每程序每 (tag, key) 一次);改標籤、說明、鍵名之變異只能由「debug 警告之逐字斷言」殺掉,不能記為等價.
- **mutcheck 跑期間讀 src 會讀到變異版**:mutcheck 就地改寫 src,跑期間要看原碼一律讀 `<out>/orig/`;曾於跑期間讀 `src/addDocxToc.mjs` 而把變異中之 `{ min: 1 }` 當成原碼.
- **`hapi` 之 `routes.payload.maxBytes` 不收 `Infinity`**:`maxMb: 1e308` 使 `Math.round(maxMb*1024*1024)` 為 `Infinity`,建立服務時拋 `Invalid server options`;故 `maxMb` 上限 8589934591(換算之位元組數 2^53−2^20 仍為安全整數).
- **測「秘密清單之接線」不可用 `token=…` 形式之字串**:wsemi `maskDiagText` 之內建樣式本即遮 `token=…`、`x-api-token: …`(秘密清單為空亦遮),以之斷言「權杖已遮」時,刪掉 `secrets.push(token)` 之變異照樣存活(mutcheck client M032/M033);改用不帶鍵名之形式(如 `fetch failed (<權杖>)`),並加「權杖未給時同字串原樣保留」之對照.
- **md1069 之 5 項等價變異(各附出處,日後同類變異可直接援用)**:①用戶端 `msWaits[0]` 改值——`pmRetry` 只以 n≥1 呼叫 `delayMs(n)`(`wsemi/src/pmRetry.mjs` 之 `n++` 在每次嘗試前),第 0 格永不被讀(2 項);②`cvMdTo` 之 `fpInTemp` 預設 `''` 改 `undefined`——下游 `cvMdToDocx` 以 `get(opt, 'fpInTemp', '')` 讀,兩者同映為 `''`;③服務端暫存模板寫檔刪 `flag: 'wx'`——檔名由 `genTmpFilePath` 以 pid＋8 碼 `crypto.randomBytes` 產生,不改 src 無法誘發同名,屬防禦性;④`retryBusy` 之 `get(r, 'reason.code', '')` 預設改 `'x'`——`'x'` 與 `''` 皆非 `EBUSY`/`EPERM`,同走不重試.其餘存活者皆補案殺掉;Word 接線(`addDocxToc` 之 `readTimeoutMs(opt)` 與暫存檔前綴)只有整檔跑 `unit-cvMdToDocx`(真 Word)才殺得到,每項約 3.5 分.
- **`mdBase64` 不收 `data:` 前綴,`templateBase64`、資產之 base64 收**:前兩者經 `cvMdTo` 之 `isb64` 直接判原字串,後兩者先去前綴;修前 `Buffer.from(<帶前綴字串>, 'base64')` 會把前綴解成雜訊位元組接在 md 前,故前綴從未可用.文件須逐鍵寫,不可三鍵並列一句.

## 服務端限定圖檔來源、診斷輸出固定詞彙與餘下之讀取統一(2026-12-12,md1080,R-SEC-5~6)

- **`imgFdLimit` 之作法**:w-md2html 1.1.80 起有 `opt.imgFdLimit`(`true`＝限定於 md 所在夾,字串＝限定於該夾);本套件函式庫預設不限定,服務端固定帶本請求之工作夾.限定下,絕對路徑、UNC、`..` 跳出、網址、`file:`、`ftp:`、`srcset`/`poster`/`background`/`xlink:href`/CSS 之 `url()`/`image-set()` 等載入類引用一律被拒(統一回 400 固定訊息、不含值);`<style>`、使用者之 `<link>`、`<iframe>`、`<object>`、`<embed>`、`<meta>`、`<svg>` 內之 `<use>` 於 sanitize 階段即被移除,不構成請求(修前亦然,屬依賴行為,測試以「照常轉換且 0 次請求」特徵斷言).`data:` 圖照常通過.
- **請求之 `optMd2html.imgFdLimit` 不得放寬**:白名單不含此鍵,且函式庫端之 `imgFdLimit` 於 `optMd2html` 展開之後才套用;`optMd2html: { imgFdLimit: false }` 之請求仍回 400(有測).
- **探測須量「有無被讀、有無被連」而非只看轉檔成敗**:以哨兵圖(含特定顏色)、本機 http 計數器與假分享量測各類引用,修前皆 200(UNC 者 500 且觸及分享),修後 0 次讀取、0 次存取;`data:` 之 SVG 作 `<img>` 於 docx 路徑失敗(Word 無法解析),限定與否皆同,屬既有行為、範圍外.
- **w-md2html 於引用名稱不符時以 `console.log` 印警告**(`WMd2html.mjs` 之 `getUnresolvedRefs` 一帶,含 md 內 `{…}` 之原文),不受 `funLog`/本套件之診斷詞彙控制;本套件不攔截 console、不改他套件,README 與規則帳本註明,列需裁示(是否向 w-md2html 立案).
- **修前紅之鏡像**:`git archive HEAD` 取 `src`,再把新測試複製進鏡像;鏡像無 `node_modules`,須自本套件根以鏡像之測試路徑起 mocha,並讓鏡像可見 w-html2docx 之副本(與 md1069 同).鏡像之 `test/tools` 與 `test/_tmp` 亦須齊備.
- **殘留夾之成因與守門**:套件根目錄曾出現名稱為三個空白之空資料夾——成因為「給了全空白之 `dirWork` 應被拒」之案,在檢查被拿掉(變異或修前碼)時,相對路徑被當成有效而建在 cwd(套件根)下,測試又未清.處置:此類拒收案一律以夾具資料夾為 cwd(`process.chdir` 於 `try/finally`),並斷言該資料夾於測後仍為空(`api-rmApiServer`、`unit-cvMdTo` 各一案).
- **`opt.logDetail`**:服務端失敗時預設只 `console.error` 固定詞彙(轉檔階段與錯誤類型),`logDetail: true` 才附原訊息(含服務端路徑),權杖一律遮罩;給 `opt.funLog` 則改交其處理(dspec D2).`GET /api/selftest` 失敗與 `POST /api/convert` 之 500 同回固定訊息(環境資訊 `env` 仍保留).測試以 4 次連跑(預設/旗標組合)比對日誌,其中 `logDetail + token` 之一次斷言原文在而權杖不在.
- **`settings` 之權杖遮罩**:`rmApiServer` 回傳之 `settings.token` 於有權杖時為 `'***'`、無則 `''`,不回原值(呼叫端常把 `settings` 寫入日誌).
- **請求之 `keepWork`/`keepTmp` 一律忽略**:是否保留工作夾只由服務端 `opt.keepWork`(預設 false)決定.
- **`isImgFdLimit` 之值域**:`true`、`false` 與非空(trim 後)字串;其餘(`''`、空白、數字、陣列、物件)皆拒,訊息 `invalid opt.imgFdLimit: must be true, false or a non-empty string`.字串形需先 `trim` 判定而不改寫其值.
- **餘下之 `get(opt, …)` 改 `getOptReader`**:`cvMdToDocx`、`docxToc`、`docxKeep` 三處已統一;寬鬆讀取無效值取預設,僅於 `opt.debug === true` 時警告.**標籤與說明字串不是等價變異**(見 md1069 一節):`docxKeep.normLabels`、`docxToc.normTocOpt` 各補一案以 debug 警告逐字斷言,殺掉 15 個標籤/說明變異;其餘 2 項(`rd.read` 之說明引數與標籤之冗餘重複)證明為等價(重現腳本見報告附件).
- **mutcheck 之分組與耗時**:預設測試指令為整套 `npm test`,逐變異跑不可行;改以 `--files <單一 src 檔>`＋`--test-files <對應測試檔>` 分組,每組先 `--dry` 檢查 `dry testCmd`.`src/cvMdToDocx.mjs` 之全檔測試含真 Word(約 6.5 分/變異),改以 `--test-cmd` 帶 mocha `--grep` 只跑不需 Word 之 describe(輸入檢查、轉檔器取得失敗、轉檔後處理〔假轉檔器〕),存活者再逐項判定補案或等價.
- **mutcheck 跑期間禁改被選之 src 與測試檔**(同 md1069),結束後以雜湊核對還原(工具自驗).
- **`--rerun` 不保證沿用前次之 `--test-cmd`**:前次以 `--test-files`＋`--test-cmd`(`--grep` 只跑不需 Word 之案)併用,重跑只沿用 `--test-files`,實際改跑整檔真 Word(每變異約 5 分);重跑一律明給 `--test-cmd`.中途 `TaskStop` 後 `src/` 留有變異,須 `mutcheck <repo> --restore <該次 out>` 還原並以 `cmp` 對 `<out>/orig/` 回驗.
- **`cvMdToDocx` 不需 Word 組之補案(md1080 G4:74 變異殺 60,存活 14 → 補案殺 10、等價 4)**:說明/標籤字串變異(7 項)以 `debug: true`＋`funLog` 逐字斷言警告殺掉;「有效之非空 `fpOutHtml` 通過檢查」原只測無效與空值,補一案(`chkPath` 引數變異);`imgHeightReserveLines` 補「鍵存在而值為 `undefined`」案(`||`→`&&`);`imgConvertToBase64` 之恆為 false 以假轉檔器所收之中介 html 無 `data:` 驗證(不需 Word).等價 4 項:`fpOutHtml` 預設值 `''`→`undefined`(唯一消費者 `isestr`)、`chkPath` 之標籤(只比回傳是否為 `''`)、`optMd2html`/`optHtml2docx` 預設值 `{}`→`undefined`(其唯一消費者為展開);證據為 `{...undefined}` 與 `{...{}}` 相同及 `chkPath` 判定表.

## 跟上 wsemi 1.9.113(2026-12-13,md1081,R-SEC-2)

- **連動後跟跑 5 failing 皆為逐字釘住舊警告**:`getOptReader` 未給 `defDesc` 時之警告,1.9.112 以前結尾為 `using default` 後再接 `the default`(誤植),1.9.113 起為 `, using the default`;釘住之 19 行分布於 `unit-docxToc`(9)、`unit-cvMdTo`(4)、`unit-cvMdToDocx`(3)、`unit-docxKeep`(2)、`api-rmApiServer`(1).只改測試期望字樣,`src/` 不含該字樣、不加相容.修前紅:以 HEAD 版之 5 個測試檔放鏡像根對 1.9.113 跑,5 個失敗案 5 failing.
- **`use: 'listenPort'` 為等價改寫,無修前紅**:`{ use: 'listenPort' }`(0~65535,收 0)與 `{ use: 'safe', min: 0, max: 65535 }` 以 `rd.strictInt` 對 27 個值(含數字字串、-0、NaN、Infinity、2**53、`null`、陣列、物件)逐值比對 0 差異.**數字字串收**(`'80'`、`' 80 '`、`'0'`、`'65535'` 轉為數值;`'65536'`、`'-1'`、`'1.5'`、`'0x10'`、`''` 拒),與 JSDoc 與跨套件規格之例一致——派工書曾預期 `'80'` 拒,以實測為準.邊界值以 `api-rmApiServer`〈port邊界…〉逐值斷言.
- **邊界案之鑑別力以鏡像根驗**:鏡像根只含 `src`、`test`、`package.json`(不建目錄連結),以 repo 之 mocha 於鏡像根為 cwd 起測,裸名套件向上解析到 repo 之 `node_modules`;原版綠,`use: 'port'`(不收 0)、`min: 1`、`max: 65534`、`max: 65536`、`min: -1`、無範圍六個變異皆紅.mutcheck 對該行(7 變異,`--files src/rmApiServer.mjs --test-files test/api-rmApiServer.test.mjs`,基準 19 秒)7/7 殺.

## 其他

- `package.json` 經 `npm i` 後檔尾多一個換行(原無),版本欄位不變.
- git 工作副本為 `autocrlf`,`git diff` 提示 `LF will be replaced by CRLF` 屬常態;收尾以 `git ls-files --eol` 確認行尾未被改動.
- **`git stash push/pop` 會把還原之檔由 LF 改成 CRLF**(2026-10-10 做「新測試在舊碼會紅」驗證時,`src/rmApiServer.mjs` 還原後 `git ls-files --eol` 由 `w/lf` 變 `w/crlf`,其餘檔不變;`git diff --stat` 因行尾正規化看不出,易夾帶進 commit).故先紅後綠一律用 `git show HEAD:<檔>` 或 `git archive`(見〈模板與樣式名稱〉末條)輸出到 `./tmp/` 另行載入,不動工作檔;已動到者以 node 把 `\r\n` 轉回 `\n`,收尾以 `git ls-files --eol <檔>` 確認 `w/lf`.
- **Word 相依之期望值須以真 Word 實跑核對**(2026-10-10):本機有 Word 16 之前(2026-09-01～10-10)寫下之 Word 相依測試期望值與 README/JSDoc 範例輸出皆未實跑過;補實跑即發現錯誤,例如 toc 測試曾寫死 `\o "1-2"`,實際 Word 匯入 html 時 h1/h2 為段落直設之大綱階層 2/3(非 1、2),改為自 docx 讀大綱階層(`test/unit-cvMdToDocx.test.mjs` 該案註解).Word 相依之主張(版面、目錄、頁碼、欄位 XML)直接以真 Word 實測,不只靠讀碼推論;不需 Word 之接線/失敗路徑用 `test/tools/fakeHtml2docx.mjs` 與 `test/tools/docxFixture.mjs`.

## 封面節與頁首頁尾(2026-12-22,mt354,w-html2docx 1.0.109、Word 16)

- **分節設定正確不代表版面正確**:`checkDocxToc` 全過而頁面仍錯之兩種——①模板有「首頁不同」(`titlePg`):正文節沿用該設定,正文首頁改用首頁專用頁首頁尾而沒有頁碼 1(舊碼靜默產出);②`header`/`footer` 樣式帶框線:Word 自行替封面節補的空部件套用該樣式,封面出現橫線.兩者只有 PDF 逐頁取字/數紅色繪圖運算子看得出.版面主張一律以 Word 匯出 PDF 驗(`test/tools/wordPdf.mjs`).
- **Word 替封面節補參照之觸發**:只在內建模板轉出之 docx(分節帶 6 個參照)觀察到;以 `temp.docx` 衍生之模板即使 6 個參照亦不觸發(Word 反而刪去空部件).確切觸發條件未查明;故核對依部件內容,不依有無參照.
- **直接格式不被帶到封面,樣式框線會**:Word 補上之封面部件是「header/footer 樣式+空段落」,原頁首之直接格式框線/文字不在其中.明確給封面節空白部件(段落不套樣式、明示 nil 框線)者,Word 保留其內容(另存時改部件名、拆成各自部件).
- **奇偶頁不同**:重編頁碼之節前 Word 插入空白頁(雙面列印之奇偶對齊),印出之頁碼仍依序;不是本套件可改者.
- **修前紅之作法**:`git show HEAD:<src 檔>` 寫到 `./tmp/<案>/red/src/`,把現行 `test/` 複製到 `red/test/`,以套件根為 cwd 跑 `red/test/…`(裸名套件仍向上解析到 repo 之 `node_modules`);真 Word 案亦同法,經 `quiet-run --lock-word`.
- **測試工具自身之警告會混入被測日誌**:Node 26 之 `module.register()` 發 DEP0205 棄用警告,`runWithFakeHtml2docx` 之子程序內該警告經 `console.error` 印出而時點落在 script 攔截之後,斷言「失敗只記一則摘要」之案即得 2 則(單獨跑 15 次全紅、改前原始碼亦紅).子程序加 `--disable-warning=DEP0205` 後 10/10 綠.攔截 `console` 之測試,先以 `NODE_OPTIONS=--trace-deprecation` 查多出之訊息來自產品或工具.
