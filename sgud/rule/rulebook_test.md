# 規則帳本:測試之限制與改動範圍對照

## 一、規則(以規則為單位,非以缺陷站點為單位)

### R-TEST-1 實際啟動 Word 之測試只在 `unit-cvMdToDocx.test.mjs`(同檔依序),無例外

- 規則:mocha `--parallel` 之不同檔不得同時驅動 Word.凡實際啟動 Word 之測試(經 w-html2docx 轉檔、經 `addDocxToc` 或 `execPs(psScript)` 更新欄位、`getFigurePages`〔`test/tools/figurePages.mjs`〕量頁碼)一律置於 `test/unit-cvMdToDocx.test.mjs`,同檔依序;其他測試檔以假轉檔器(`runWithFakeHtml2docx`)、`simulateWordToc`、未註冊之 COM 類別或「於啟動 Word 前即 reject 之輸入」代之.新增之 Word 測試不論長短皆併入該檔.
- why:本套件之 `runExclusive` 只在同一行程內排隊.不同行程同時驅動 Word 會互相破壞:w-html2docx 之轉檔器以 win32com `Dispatch` 連上他行程已啟動之 Word,轉畢 `Quit` 而關閉對方之文件(2026-11-10 md407 實測:轉檔期間無新 WINWORD、轉畢對方 WINWORD 消失).實測兩行程(`addDocxToc` 與 `cvMdToDocx`)同時起跑、`addDocxToc` 晚 1.5 s 者主 repo(w-html2docx 1.0.51)與副本(1.0.50)各 2/2 兩邊皆失敗(`addDocxToc`:`update failed: 不可在值為 Null 的運算式上呼叫方法` 且 `wmd2docx_toc_*_in.docx` 被鎖而殘留於系統暫存夾;轉檔:`AttributeError: Open.Range`),依序各 0/2.過去另見 `com_error -2147418111 接收者已拒絕這個呼叫`、`-2147023174 RPC 伺服器無法使用`,失敗後可遺留 WINWORD 與開啟中之文件(鎖住 `test/_tmp` 與 `src/templates/~$mp.docx`).原 `unit-addDocxToc`〈Word更新〉為「短時間、維持現狀」之例外,2026-11-10 全庫連動跟跑時實際發生(3/3 輪紅),md407 移入本檔.
- 盤點:Grep `hasWord\(\)|addDocxToc\(|execPs\(psScript|cvMdToDocx\(|WHtml2docx\(|getFigurePages\(|cvMdTo\(` `test/*.test.mjs`,逐處判是否實際啟動 Word(假轉檔器之子行程內者、於 Word 前 reject 者〔輸入檢查、2 GiB、無標題 skip、前提不符〕、`psScript` 換為未註冊類別者、打假服務者不算).
- 站點全集(2026-11-10):實際啟動 Word 者皆在 `test/unit-cvMdToDocx.test.mjs`——〈實轉〉、〈addDocxToc Word更新〉、〈圖片內嵌於docx〉、〈轉檔器取得失敗與預設模板查找失敗之訊息〉之「給fpInTemp時…有Word則轉檔成功」、〈封面無頁首頁尾與頁碼〉(mt354).不啟動 Word 者:`unit-addDocxToc`(輸入檢查、2 GiB、無標題、前提不符;Word 無法啟動案用 `Md2docxNoSuchApp.Application`)、`unit-cvMdTo`/`unit-cvMdToDocxImg`/`api-rmApiServer`(假轉檔器,toc 案皆無標題 skip)、`api-rmApiClient`(docx 請求皆打假服務)、`unit-docxToc`(`simulateWordToc`)、`unit-docxKeep`、`unit-utils`.
- 判準:上列 Grep 之每一處,實際啟動 Word 者所在檔為 `unit-cvMdToDocx.test.mjs`;否則為違規.
- 共用夾具:`addDocxToc` 之測試夾具與檢查函數(`bodyWord`、`sha`、`nTmpToc`、`snapPs1`)只定義於 `test/tools/tocFixture.mjs`,`unit-addDocxToc` 與 `unit-cvMdToDocx` 共用.
- 可能因對話框而停住之真 Word 案另起看門狗 `test/tools/wordWatch.mjs`(只看該案開始之後才出現、命令列含 `/Automation` 之 WINWORD;可見視窗連續 3 秒即結束該行程),並斷言沒有這類視窗.
- 測試分層:`unit-` 前綴含真 Word 者沿用既有慣例(`hasWord()` 守門).
- 服務端走到轉 docx 之測試一律以 `test/tools/serverFake.mjs` 於子程序內執行(占住佇列後釋放、時限未生效等情形亦不會啟動 Word);更新目錄須走到者另給 `fakeToc: true`,把 `./addDocxToc.mjs` 換成只記錄設定之函數(`FAKE_TOC_REJECT` 可使其失敗),未給時不替換.直接測 `addDocxToc` 之等候時限者占住佇列而不釋放,由子程序結束收尾.
- 要走到 `addDocxToc` 核對通過後之覆寫者,以 `runWithFakeHtml2docx` 之 `opt.fpWordDocx` 把 `addDocxToc` 所用之 `execProcess` 換成假函數,將該檔(由 `simulateWordToc` 產生)當作 Word 另存之結果;不起 `powershell.exe`.假的寫檔失敗、占用與行程中止一律於該子程序內改寫 `fs`,不影響 mocha 行程.

### R-TEST-2 轉檔器 htmlToDocx.exe 於測試端集中取得:帶跨程序鎖只下載一次,`before` 時限取自 wsemi 之 `fsEnsureBinsBudget`(2026-11-25;2026-12-30 改以 `concurrent: true` 求得)

- 規則:需要 `htmlToDocx.exe`(約 9 MB)之測試——經 w-html2docx 真轉檔者(含起子程序真轉檔者)、讀其預設快取斷言者——一律於 `before` 呼叫 `test/tools/binEnsure.mjs` 之 `ensureHtmlToDocxBin()`,且該 `before` 自給 `this.timeout(BIN_ENSURE_TIMEOUT_MS)`(預設 `--timeout 180000` 短於下載預算);不於 `it` 內、不於載入時、不經他路徑取得,不另寫下載、快取、鏡像、校驗(全交 w-html2docx 之 `ensureBins`,即 wsemi 之 `fsEnsureBins`).不需轉檔器者(假轉檔器 `runWithFakeHtml2docx`、`out=html`、於轉檔器前即 reject)不接線,免被迫下載.
- 取得函式(實際執行者):`WHtml2docx.ensureBins`(`w-html2docx/src/WHtml2docx.mjs`,與產品碼 `src/cvMdToDocx.mjs` 同一模組),其 `src/ensureBins.mjs` 引用 `wsemi/src/fsEnsureBins.mjs`,由本套件 `node_modules/wsemi` 解析;wsemi ≥ 1.9.75 帶跨程序鎖(wsemi `fsEnsureBins` 之〈併發〉,規則 R-BIN-ENSURE-01;制式規格〈外部執行檔之存放下載校驗與離線〉§6),≥ 1.9.76 另有取得預算函式 `fsEnsureBinsBudget`,`package.json` 宣告 `wsemi` `^1.9.76`.**w-html2docx 之 `dist`(UMD)內嵌其建置時之 wsemi(1.0.72 之 dist 不含鎖,搜尋 `.lock-`、`lock-wait`、`E_LOCK_TIMEOUT` 皆 0 處;1.0.73 起之 dist 已含:壓縮檔中 `lock-wait` 出現 3 次、`E_LOCK_TIMEOUT` 出現 1 次),其內嵌之 wsemi 不隨本套件升級**;本套件之產品碼與 `binEnsure.mjs` 仍皆引用 `w-html2docx/src/WHtml2docx.mjs`(取得所用之 wsemi 即本套件所裝者),不改引 `w-html2docx`(dist).測試全綠不證明只下載一次,由 `unit-binEnsure` 守門.
- 時限與預算:`BIN_TOTAL_MS` = 600000(交 `opt.totalMs`;wsemi 預設,與 w-html2docx 隱式取得同值——持鎖者之持有上限依其 totalMs 推得,等候者之 totalMs 不得小於持鎖者;亦不短於 wsemi 預設).**取得預算不自寫算式**(2026-11-25 t633e 起;原複寫 wsemi `lockBudget` 之 `n × totalMs + min(totalMs, 60000)` 已移除):`binBudgetMs(opt)` 呼叫 wsemi 之 `fsEnsureBinsBudget('bin/manifest.json', { totalMs: BIN_TOTAL_MS, ...opt, names: BIN_NAME, pkgRoot: <w-html2docx 之套件根> })`(清單為 w-html2docx 之 `bin/manifest.json`,選項之意義同 `getBin`,與 `getBin` 給同一組選項者即該次取得之預算;與鎖之持有與等候上限同一算式,規格 E5-3),未給 `mirror`/`offline` 時由 wsemi 讀環境變數 `W_BIN_MIRROR`/`W_BIN_OFFLINE`.`BIN_ENSURE_TIMEOUT_MS` = `binBudgetMs({ concurrent: true })` + 60000:並行時等候者最壞先等他方、他方失敗才自行取得,此加長由 wsemi 之 `concurrent: true` 計入,測試端不自取倍數(2026-12-30 起;原之 `BIN_PARALLEL_FACTOR` 已移除),60000 為 `before` 本身之餘裕;有 `W_BIN_MIRROR` 時隨之加大;預設 mocha `--timeout 180000` 短於此,故 `before` 須自給.以 `unit-binEnsure` 守門:時限取自 `fsEnsureBinsBudget` 之案(`binBudgetMs` 與測試端直接呼叫 `fsEnsureBinsBudget`〔清單給物件〕逐項相同〔有/無鏡像、`offline`、`concurrent`、`totalMs` 1000/2000/5000/預設〕、舊簽章〔非物件〕之呼叫拋 `TypeError`、`BIN_ENSURE_TIMEOUT_MS` = 並行之預算+60000、重載工具於有/無 `W_BIN_MIRROR` 之值各等於獨立求得者且有者較大、工具以行首錨定之 import 引用 `fsEnsureBinsBudget` 且無 `Math.min(`)、3 行程案(第 1 個請求到達時讀鎖之 `owner.json` 之 `limitMs`,須等於 `binBudgetMs` 對同一組選項之值,並同時守住 `getBin` 預設之 `totalMs` 與 `BIN_TOTAL_MS` 同步)、無鏡像等候案(`totalMs=1000`,等候約 2000 毫秒)與有鏡像等候案(`totalMs=2000`,等候約 6000 毫秒,無鏡像者為 4000)——兩等候案之預算皆取自 `binBudgetMs(opt)`(與取得同一組選項),實測等候時間與預算不一致即轉紅(wsemi 預算與鎖之上限須同一算式).
- 取得失敗之處置:〈實轉〉、〈圖片內嵌於docx〉之 `before` 不容忍失敗(Word 機器上取不到即紅);〈轉檔器取得失敗與預設模板查找失敗之訊息〉與 `unit-utils`〈checkDocxReady〉之 `before` 容忍失敗(印出原因後維持原行為:該 describe 之不需轉檔器案照跑,需要者依既有判定略過),使離線之機器維持原有結果;`unit-binEnsure` 自身之 `before` 不容忍(其各案皆以已取得之轉檔器為前提,離線空快取時其全部案皆因 `before` 紅,含本不需轉檔器者).
- 盤點:Grep `ensureHtmlToDocxBin` `test/*.test.mjs`;另以離線空快取實跑全套(`W_BIN_CACHE=<空夾>`、`W_BIN_OFFLINE=1`),隱式需要轉檔器者有三種訊號:不容忍之 `before` 因 `E_OFFLINE_MISSING` 失敗、容忍型 `before` 印出 `could not be obtained`、起子程序之案以 `[E_OFFLINE_MISSING]` 略過(pending);三者合計即站點全集(2026-11-25 實測:3 個 `before` 失敗、2 行印出、1 案略過,與下列站點全集一致,無他檔).
- 站點全集(2026-11-25):`unit-cvMdToDocx.test.mjs`〈實轉〉、〈圖片內嵌於docx〉、〈轉檔器取得失敗與預設模板查找失敗之訊息〉(第2案之子程序真轉檔);`unit-utils.test.mjs`〈checkDocxReady〉(2 個快取案,原於載入時判定快取、隨他檔之取得時序略過,現於 `before` 取得後判定);`unit-binEnsure.test.mjs`(自身).不需接線者:`unit-cvMdTo`、`unit-cvMdToDocxImg`、`api-rmApiServer`(假轉檔器;`GET /api/health` 之 `exeFound` 為診斷,只看快取)、`api-rmApiClient`(假服務)、`unit-addDocxToc`、`unit-docxToc`、`unit-docxKeep`.
- 判準:上列站點皆經 `ensureHtmlToDocxBin()`;`unit-binEnsure` 全綠(版本≥1.9.76 且與本套件同一份 wsemi、產品碼與工具皆引 src、時限取自 `fsEnsureBinsBudget` 之並行預算、他方持鎖時等候並以 `E_LOCK_TIMEOUT` 逾時〔無鏡像、有鏡像各一案〕、3 行程同取經本機鏡像只取 1 次且有等候事件、失敗不記憶;共 7 案);清空 `node_modules/w-html2docx/bin-cache` 後平行全套 `htmlToDocx.exe` 只下載 1 次.
- 測試:`test/unit-binEnsure.test.mjs`(不連外網:鎖與多行程案用自建空快取夾與本機 http 鏡像,內容為已取得之轉檔器;子行程 `test/tools/binEnsureChild.mjs` 經 `binEnsure.mjs` 之 `getBin`,即 `before` 實際使用之綁定).此檔不驅動 Word,符合 R-TEST-1.
- 相依影響(產品面,非本規則所改):wsemi ≥ 1.9.75 起,離線且無鏡像之取得(`checkDocxReady` 即 `GET /api/health` 之 `exeFound`)遇他方正持鎖下載同一檔時會等候(至多一個預算),不再立即回缺檔;2026-11-27 全庫連動跟跑時 `api-rmApiClient` 之 health 4 案因此各逾時 20 秒.已於 R-DIAG-2 處理:health 不等候,改回 `exeDownloading: true`.

### R-TEST-3 對同一測試檔共用之伺服器送請求者,用畢即關閉連線(2026-12-30,md1813)

- 規則:測試檔於 `before` 起一個伺服器供各案共用,而兩次請求之間可能有同步子行程(`spawnSync`、`execFileSync`)或長時間同步運算者,請求一律帶 `connection: close`(`api-rmApiServer.test.mjs` 之 `fetchClose`),不直接用 `fetch`.
- why:Node 之伺服器於連線閒置約 5 秒後關閉;同步子行程擋住事件迴圈期間,用戶端收不到關閉通知,恢復後即以已關閉之連線送出下一個請求,偶發 `ECONNRESET`.以注入延遲重現:同一行程擋住 5900～6000 毫秒者 36 次中 3 次,另一行程對照 36 次中 8 次;改為用畢關閉連線後 36 次中 0 次(每次皆為新連線).
- 盤點:Grep `fetch\(` `test/api-*.test.mjs`,對共用伺服器者須為 `fetchClose`;伺服器於該案內才起、送一次即關者不受限.
- 站點全集(2026-12-30):`api-rmApiServer.test.mjs` 之 `base` 與模板共用伺服器.其餘 `api-*` 測試檔兩次請求之間沒有同步子行程,未套.
- 產品端不改:`rmApiClient` 之連線層失敗本即重試(R-NET-1).

## 二、改動範圍 → 測試檔對照

| 改動 | 必跑 |
|---|---|
| `src/utils.mjs` | `unit-utils`、`unit-cvMdTo`、`unit-cvMdToDocx`、`unit-addDocxToc`、`api-rmApiServer`、`api-rmApiClient` |
| `src/cvMdToDocx.mjs` | `unit-cvMdToDocx`、`unit-cvMdToDocxOut`(輸出位置與失敗時維持原狀)、`unit-cvMdToDocxImg`、`unit-cvMdTo`、`api-rmApiServer` |
| `src/docxExtRels.mjs`、`src/rmApiServer.mjs` 之 `readTemplate`、`listTemplates`(R-SEC-8) | `unit-docxExtRels`、`api-rmApiServerTemplate`、`api-rmApiServer` |
| 升 `w-html2docx` 而其 `docxFields`、`htmlFields`、`docxAuthors`、`docxXml` 有改(R-FIELD-1、R-AUTHOR-1、R-SEC-8) | `unit-htmlFields`、`unit-cvMdToDocxFields`、`unit-docxAuthors`、`unit-addDocxToc`、`unit-docxKeep`、`unit-docxToc`、`unit-docxExtRels`、`api-rmApiServerTemplate`、`unit-cvMdToDocx`(真 Word) |
| 任一對外函數之路徑引數與選項、`src/utils.mjs` 之 `fixPath`(R-CWD-1) | `unit-relPath`、`unit-utils`、`api-rmApiClient` |
| `src/utils.mjs` 之 `snapDeep`、`readSwitchOpt`,四個設定物件之讀取(R-SEC-2) | `unit-optSnapshot`、`unit-cvMdToDocxOut`、`unit-cvMdTo`、`api-rmApiClient` |
| `src/htmlDataSvg.mjs`(R-IMG-5) | `unit-htmlDataSvg`、`unit-cvMdToDocxImg`、`unit-cvMdToDocx`〈圖片內嵌於docx〉 |
| `src/rmApiClient.mjs` 之 `scanAssetPaths`、`readAssets`,升 `w-md2html`(R-IMG-4) | `unit-mdImgRefs`、`unit-mdImgRefsSame`、`api-rmApiClient` |
| `test/tools/docxRandom.mjs`、`xmlTree.mjs`(隨機段落與 XML 解析比對,R-XML-1) | `unit-docxKeep`、`unit-docxToc` |
| `src/cvMdTo.mjs` | `unit-cvMdTo`、`unit-cvMdToDocx`、`api-rmApiServer`、`api-rmApiClient` |
| `src/addDocxToc.mjs`、`docxToc.mjs` | `unit-addDocxToc`、`unit-docxToc`、`unit-cvMdToDocx`(含 R-AV-1 之 PowerShell 腳本案、R-TPL-1 與 R-TPL-2 之真 Word 案) |
| `test/tools/hfFixture.mjs`、`wordPdf.mjs` | `unit-cvMdToDocx`〈封面無頁首頁尾與頁碼〉 |
| `src/templates/*`(模板)、`src/rmApiServer.mjs` 之 `templateDef` | `unit-docxToc`、`unit-cvMdToDocx`(真 Word,R-TPL-1)、`api-rmApiServer`、`api-rmApiClient`,以及凡以模板為 fixture 者(`test/tools/docxFixture.mjs`、圖高/行格線案) |
| `src/docxKeep.mjs`、`docxXml.mjs` | `unit-docxKeep`、`unit-docxToc`、`unit-cvMdToDocx` |
| `src/rmApiServer.mjs`、`rmApiClient.mjs` | `api-rmApiServer`、`api-rmApiServerGate`、`api-rmApiServerLimit`、`api-rmApiClient` |
| 升 w-serv-gate(R-SEC-3、4、6、7) | `api-rmApiServerGate`、`api-rmApiServerLimit`、`api-rmApiServer`、`api-rmApiClient` |
| `runExclusive`、`queueTimeoutMs` 之接線、`maxQueue`、`wordTimeoutMs`(R-LIM-3~5) | `unit-utils`、`api-rmApiServerLimit`、`unit-addDocxToc`、`unit-cvMdToDocx` |
| 作業夾與暫存模板之命名、`cleanWorkDir`、升 wsemi 而 `genID` 或 `genTmpFilePath` 之格式改變(R-LIM-6) | `unit-utils`〈cleanWorkDir〉、`api-rmApiServerLimit`〈殘留之清理〉、`unit-cvMdTo`、`api-rmApiServer` |
| `test/tools/fakeHtml2docx.mjs`、`serverFake.mjs`(於子程序內以假轉檔器執行服務) | 用到者:`api-rmApiServer`、`api-rmApiServerGate`、`api-rmApiServerLimit`、`api-rmApiClient`、`unit-cvMdTo`、`unit-cvMdToDocx`、`unit-cvMdToDocxImg`、`unit-cvMdToDocxOut`、`unit-addDocxToc` |
| `test/tools/serverChild.mjs`、`rmApiServerChild.mjs`(以子行程啟動服務、以原始 socket 送請求,R-SEC-7) | `api-rmApiServer`〈請求目標之檢查〉 |
| `src/utils.mjs` 之白名單常數、`normMd2htmlReq`／`normHtml2docxReq`(R-SEC-1) | `unit-utils`、`api-rmApiServer`,並同步 README〈Security and input checks〉之表 |
| 升 w-md2html / w-html2docx | 全套 `npm test`(真 Word,經 `quiet-run --lock`) |
| `src/utils.mjs` 之 `checkDocxReady`、`src/rmApiServer.mjs` 之 `getState`、`test/tools/foreignBinLock.mjs`(R-DIAG-2) | `unit-utils`〈checkDocxReady〉、`api-rmApiServer`、`unit-binEnsure`(同用 `mkForeignLock`)、`api-rmApiClient`(health) |
| 升 wsemi、`test/tools/binEnsure.mjs`、`binEnsureChild.mjs`、任一測試檔之 `ensureHtmlToDocxBin` 接線(R-TEST-2) | `unit-binEnsure`、`unit-utils`、`unit-cvMdToDocx`;收尾清空 `node_modules/w-html2docx/bin-cache`(先確認無目錄連結)後平行全套,以 fetch 計數或事件確認只下載 1 次 |
| 新增或搬移啟動 Word 之測試、`test/tools/tocFixture.mjs` | `unit-cvMdToDocx`、`unit-addDocxToc`,並依 R-TEST-1 之盤點確認他檔不啟動 Word;收尾跑全套(`--parallel` 之跨檔交錯只在全套出現) |
