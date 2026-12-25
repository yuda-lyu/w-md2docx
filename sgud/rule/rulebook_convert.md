# 規則帳本:轉檔、大小上限與診斷

## 一、規則(以規則為單位,非以缺陷站點為單位)

### R-IMG-1 轉 docx 之中介 html 恆以本機絕對路徑引用圖,不內嵌 base64

- 規則:`cvMdToDocx` 傳予 `WMd2html` 之 `imgConvertToBase64` 恆為 `false`,置於展開 `optMd2html` 之後,呼叫端不得覆寫;圖由 Word 讀檔,經 w-html2docx 斷開連結內嵌於 docx.`fpOutHtml` 為供 Word 之中介檔,不自足.
- 盤點:Grep `imgConvertToBase64` `src/`.
- 站點全集:`src/cvMdToDocx.mjs:142`(false,已套)、`src/cvMdTo.mjs:164`(true,回傳用,見 R-IMG-2,刻意相反).
- 判準:`WMd2html(` 之呼叫處恆明寫 `imgConvertToBase64`,且其值依該 html 之用途(供 Word → false;回傳給呼叫端 → true).
- 測試:`test/unit-cvMdToDocxImg.test.mjs`(中介 html 無 `data:`、`optMd2html` 給 true 不得覆寫、`fpOutHtml` 與交予轉檔器者相同)、`test/unit-cvMdToDocx.test.mjs`〈圖片內嵌於docx〉(真 Word:`word/media` 圖數、`r:embed`、無 `TargetMode="External"`、原檔位元組與順序、與 base64 方案同輪雙產之顯示尺寸).

### R-IMG-2 `cvMdTo` 回傳之 html 恆自足

- 規則:`out` 含 html 時以 `WMd2html`(`imgConvertToBase64: true`,不論 `optMd2html`)另行產製於轉 docx 之前;轉 docx 之中介 html 另存 `<name>.word.html`(除錯模式 `keepWork` 時保留).`both` 之 html 與 `html` 逐字相同.
- 站點:`src/cvMdTo.mjs:164`(html)、`src/cvMdTo.mjs` 之 `cvMdToDocx(...fpOutHtml: <name>.word.html)`.
- 測試:`test/unit-cvMdTo.test.mjs`(`out=html` 與 `both` 自足、與 html 同輸入逐字相同、Word 階段之中介 html 為絕對路徑、`both` 圖片過大不呼叫轉檔器).

### R-IMG-3 缺圖訊息單一出口

- 規則:w-md2html 缺圖 reject 之 `N image file(s) do not exist:` + 逐行絕對路徑,於 `cvMdTo`(內容 API,有工作夾)一律經 `transErrAsset` 轉為不含工作夾路徑之可行動訊息(單數 `the referenced file (x) does not exist, please make sure it is included in assets`、複數 `the referenced files (x, y) do not exist, please make sure they are included in assets`);缺圖路徑不全在工作夾內或非缺圖訊息則原樣;`cvMdToDocx`(檔案 API)原樣傳出絕對路徑.
- 站點:`src/cvMdTo.mjs` 之 html 分支與 docx 分支(皆 `transErrAsset`);`src/utils.mjs` `transErrAsset`.
- 測試:`test/unit-utils.test.mjs`〈transErrAsset〉、`test/unit-cvMdTo.test.mjs`(單/複數、docx/both/html 皆不呼叫轉檔器)、`test/unit-cvMdToDocxImg.test.mjs`(原樣絕對路徑)、`test/api-rmApiServer.test.mjs`(500 + 訊息).
- `rmApiClient.cvMdTo` 之 `allowMissingAssets` 已於本輪移除(轉檔端對缺圖一律 reject,放行無意義).

### R-OUT-1 寫到使用者所給位置之成品以同夾暫存檔加改名取代,不就地覆寫(2026-12-25)

- 規則:內容在記憶體者用 wsemi `fsWriteBufferAtomic`,內容為檔案者用 wsemi `fsCopyFileSafe`;寫到一半失敗或中斷時,原有之檔不變.兩函數不拋錯而回傳 `{ error }`,呼叫端一律檢查並轉為 reject,訊息不含路徑.不自寫暫存檔與改名,不以 `fs.promises.copyFile` 或 `fs.writeFile` 直接寫到使用者之檔.
- 站點全集(2026-12-25):`src/cvMdToDocx.mjs` 之 `keepCaption` 寫回(`fsWriteBufferAtomic`)、`src/rmApiClient.mjs` 之 `writeOne`(`fsWriteBufferAtomic`)、`src/addDocxToc.mjs` 覆寫原檔(`fsCopyFileSafe`,原為 `retryBusy` 加 `fs.promises.copyFile`),皆已套.
- 刻意不套:w-md2html、w-html2docx 直接產出之 html 與 docx(寫檔在下層套件);本套件自己之暫存檔(`addDocxToc` 交給 Word 之輸入檔、作業夾內之 md 與資產、服務端之暫存模板),名稱含亂數或在新建之作業夾內,不會取代既有之檔.
- `addDocxToc` 給 `retries: 9`:等候為 50×n 毫秒,合計 2250,與改前(每次 400 毫秒、共 5 次)相近.預設之 3 次只等 300 毫秒,防毒或索引器之短暫占用即會使 Word 已算好之目錄作廢.等候為同步,其間同一行程不處理其他事.
- 改用取代後之差異(寫於 JSDoc 與 README〈Breaking changes〉45):原檔被他程式開著者(含只讀)不能取代;須能在該資料夾建立檔案;行程中止者會留下 `.tmp` 檔;原檔自身之權限不保留,改採所在資料夾之權限(`fsWriteBufferAtomic` 亦同);硬連結之其他名稱維持舊內容;處理期間所在資料夾被刪除者會重建並寫入(改前為 reject `ENOENT`);`fpDocx` 本身為連結者於入口即 reject `fpDocx does not exist`(`fsIsFile` 不跟進連結),處理期間才被換成連結或資料夾者 reject 而不經其寫入.
- 盤點:Grep `copyFile|CopyFile|writeFile|WriteBuffer` `src/`,逐處判寫入位置是否為使用者所給.
- 寫出位置之 opt 給了而無效者一律拒絕,見 R-SEC-2.
- 測試:`unit-addDocxToc`〈addDocxToc 覆寫原檔(以替身代替Word)〉5 案(成功、寫到一半而行程中止、寫到一半而失敗、暫時無法取代、處理期間被換成連結)與〈fpDocx本身為連結時視為不存在…〉;真 Word 為 `unit-cvMdToDocx`〈Word更新: 有Word時…〉;`api-rmApiClient`〈服務回應缺產物或寫檔失敗時指出項目…〉.

### R-LIM-1 整份讀入記憶體之 docx 於讀檔前先檢查 `assertReadable`

- 規則:`fs.readFileSync` 單檔上限 2 GiB-1 位元組(`ERR_FS_FILE_TOO_LARGE`,訊息不指出是哪個檔);須整份讀入之 docx 於讀檔前呼叫 `assertReadable(fp, what)`,超過時以指出原因之訊息 reject,行程不中止.
- 盤點:Grep `readFileSync(` `src/`.
- 站點全集與判準:
  - `src/cvMdToDocx.mjs:192`(keepCaption,已套)
  - `src/addDocxToc.mjs:221`(toc 輸入 docx,已套)、`:241`(Word 更新後之輸出 docx,已套;**未測**——需 Word 產出 > 2 GiB 之 docx)
  - `src/cvMdTo.mjs:225/235`(回傳用 docx/html):由 R-LIM-2 管(合計上限遠小於 2 GiB),不另套
  - `src/rmApiClient.mjs:225`(資產)、`:367`(模板)、`:318`(md 文字):用戶端請求端,資產合計受服務端 `maxMb`(預設 256 MB)限制;單檔 > 2 GiB 或請求 JSON > 字串上限仍為通用錯誤(**已知不修**,範圍外)
  - `docxKeep.mjs`、`docxToc.mjs`、`docxXml.mjs`:記憶體內處理,不讀檔(不適用)
- 測試:`test/unit-utils.test.mjs`〈assertReadable〉(邊界 2^31-1 通過、2^31 拋錯,稀疏檔)、`test/unit-cvMdToDocx.test.mjs`(keepCaption、toc 經假轉檔器產 2^31 稀疏檔)、`test/unit-addDocxToc.test.mjs`.

### R-LIM-2 回傳 base64 之合計於讀檔與轉 base64 前先檢查 `assertB64Fit`

- 規則:`cvMdTo`(及其上之 `POST /api/convert`)將 docx 與 html 以 base64 置於同一物件(服務端為單一 JSON 字串),受 V8 字串長度上限(`buffer.constants.MAX_STRING_LENGTH` = 536,870,888)限制;各檔 base64 字元數(每 3 位元組 4 字元,含進位)合計 > 上限 - 1 MiB(預留給 JSON 外殼與其他欄位)時,於讀檔前以指出原因之訊息 reject(約 401,866,734 位元組之檔案合計).
- 站點:`src/cvMdTo.mjs:218`;`src/utils.mjs` `assertB64Fit`.服務端不另檢查(由 cvMdTo reject → `500 {success:false,error}`).
- 測試:`test/unit-utils.test.mjs`〈assertB64Fit〉(邊界、合計)、`test/unit-cvMdTo.test.mjs`(docx 410,000,000 B 稀疏檔;docx 401,866,000 B + html 合計)、`test/api-rmApiServer.test.mjs`(500 + 服務存活 + 之後的請求照常).
- 更大之 docx:改串流/檔案回傳為另案(主控 2026-10-29 裁定本輪只給明確錯誤).

### R-DIAG-1 `exeFound`/`exePath` 僅為診斷,不得作守門

- 規則:`checkDocxReady()`(async)以 `WHtml2docx.ensureBins({ offline: true, mirror: '' })` 判斷轉檔器是否已備妥於 w-html2docx 之快取(只看快取、不連網、不用鏡像、命中亦校驗);任何失敗皆視為未備妥;`ready` 僅以作業系統為 Windows 判定.不得以此事前攔截轉檔(否則下層取得機制永遠不被執行).
- 上層不得重寫下層之偵測規則(使用者裁示,2026-09-13;2026-11-22 自自動記憶提取,取代原「見記憶 no-upper-layer-precheck」之指向):包裝自有套件(w-*)時,資源(執行檔、模板等)之定位、缺檔補齊與可用性判斷一律交給擁有該資源之下層套件;上層不得複製其查找規則做事前檢查、狀態守門或測試守門.起因:曾以自寫之 `getFpExe()`(與 w-html2docx 同規則、只查不補)在呼叫 `WHtml2docx` 前攔截,使 w-html2docx 1.0.28 新增之「缺 htmlToDocx.exe 時自動取得」永遠不執行,消費端升版後第一次產 docx 必失敗而兩度中斷報告產製(`getFpExe` 已移除,見〈三、破壞性變更紀錄〉).使用者原話:「該不會這邊自己自作主張偵測並報錯中斷,導致原本可以自動下載的機制反而被這邊搞砸」.作法:讀到上層碼含「與下層同規則」「事前檢查」字樣即視為補丁,直接呼叫下層、失敗時補充訊息(可附 cwd 等脈絡),不預判;狀態回報欄位(`exeFound`/`exePath`)只作診斷,不得讓「目前缺檔」推導出「不可用」;驗收一律模擬消費端 `npm i` 後之自然狀態(缺檔、快取空)而非手動補齊環境(不手動下載或搬移執行檔);訊息脈絡不足屬下層問題,建議於下層收斂,不在上層比對文字補救.
- 站點:`src/utils.mjs` `checkDocxReady`;使用處 `src/rmApiServer.mjs` `getState`(`GET /api/health`).
- 測試:`test/unit-utils.test.mjs`〈checkDocxReady〉(快取空、校驗不符、命中、鏡像不取用)、`test/api-rmApiServer.test.mjs`(health 欄位).他程序持鎖之情境見 R-DIAG-2.

### R-DIAG-2 `checkDocxReady`(`GET /api/health`)不等候他程序之轉檔器取得鎖,改回 `exeDownloading: true`(2026-11-28,md685)

- 規則:他程序正取得(下載)轉檔器而持有 wsemi `fsEnsureBins` 之跨程序取得鎖(規則 R-BIN-ENSURE-01 規則 19)時,`ensureBins({ offline: true, mirror: '' })` 於快取未命中會等候該鎖(至多一個取得預算,預設無鏡像 660000 毫秒);診斷用之 health 不得因此無回應.作法:`checkDocxReady` 於 `ensureBins` 之公開選項 `onProgress` 收到 `step: 'wait'`(wsemi JSDoc 載明:開始等候他程序持有之鎖)時,立即回傳 `exeFound: false`、`exePath: ''`、`exeDownloading: true`,其餘欄位(`platform`、`isWindows`、`cwd`、`ready`)照給;此時 `exeFound` 為 false 並非缺檔,待他程序取得完成後再呼叫即反映快取現況.`GET /api/health` 與 `getState` 帶同名欄位 `exeDownloading`.
- 單一探測:行程內同一時間只有一個進行中之探測(`binProbe`,所有呼叫共用其狀態),不因每次呼叫另起一個等候者.why:wsemi 對來源設定相同之併發呼叫共用同一次取得,其 `onProgress` 只通知最先呼叫者,後來者收不到 `wait`,故「是否已進入等候」須由本層保存;背景等候於他程序釋放鎖或逾 wsemi 之預算後由 `ensureBins` 自行結束,結果丟棄,落定時同步清除探測(其後之呼叫另起新探測);任何失敗(含同步拋錯)皆視為未備妥.
- 禁止:①讀鎖檔、推算快取或鎖之位置(違 L0e:自有套件之內部格式屬其主責;`test/tools/foreignBinLock.mjs` 只用於測試自建之快取夾);②以計時器上限(如 2 秒)判定「下載中」——高負載時快取命中之 SHA-256 校驗可逾上限,把已備妥誤報為未備妥,且仍須另設單一探測才不累積;③以 `exeDownloading` 或 `exeFound` 守門轉檔(R-DIAG-1).
- 站點:`src/utils.mjs` `checkDocxReady`、`startBinProbe`、`binProbe`;`src/rmApiServer.mjs` `getState`(`exeDownloading`).盤點:Grep `checkDocxReady`(`src/` 內僅 `getState` 一處呼叫).
- 測試:`test/unit-utils.test.mjs`〈checkDocxReady〉〈他行程持有取得鎖〉5 案(持鎖不等候、持鎖期間重複與併發不累積〔`ensureBins` 只呼叫 1 次〕、他方釋放後恢復、他方下載完成後釋放、快取命中不受影響)與既有案之 `exeDownloading` 欄位;`test/api-rmApiServer.test.mjs`〈GET /api/health: 他行程持有轉檔器取得鎖時不等候〉.替身持鎖與「記錄用轉呼叫包覆 `WHtml2docx.ensureBins`」之共用工具 `test/tools/foreignBinLock.mjs`(`mkForeignLock`、`rmForeignLock`、`withForeignBinLock`;`unit-binEnsure` 之鎖逾時案同用之,原內嵌之 `mkForeignLock` 已移入).同步點為 Promise 落定與 `setImmediate` 巨任務邊界(事件),防懸置上限由 `withForeignBinLock` 持有(逾時移除替身鎖並令 `guarded` 為 true,測試斷言其為 false),不以 `sleep` 後斷言.
- 判準:修前紅(不改 `src/`,新測試對舊碼)10 failing(持鎖 5 案依防懸置上限轉紅〔`guarded`〕,另 5 案因新欄位缺);變異 9 項皆轉紅(取消單一探測、事件名改錯、落定後不清除、欄位恆 false、`wait` 時回 false、落定時回 true、`offline` 改 false、`getState` 欄位恆 false、`getState` 不帶欄位).
- 殘餘:背景等候期間 `ensureBins` 仍以 50 毫秒起漸增至 1 秒之間隔輪詢他程序之鎖,至多一個取得預算;若 wsemi 提供「不等鎖之查詢」(例:`lockWait: false`)可改用以免此輪詢(見 `sgud/feedback/feedback.md`).

### R-HINT-1 w-html2docx 失敗訊息之提示(原文保留、附指引)

- 規則:`cvMdToDocx` 對 `Failed to convert html to docx: ` 之內容:含 `can not find folder for tmp.docx` → 附 `(cwd=…, w-html2docx resolves its default template from cwd, …)`;以 `[E_XXX] ` 開頭(轉檔器取不到,如 `E_OFFLINE_MISSING`、`E_HASH_MISMATCH`)→ 附指引 w-html2docx README〈外部執行檔〉;其餘(含 `unresolved linked picture: …`、`code[1]:…com_error`)原樣.
- 站點:`src/cvMdToDocx.mjs:164-173`.
- 測試:`test/unit-cvMdToDocx.test.mjs`(假轉檔器逐案表;真 w-html2docx 於離線且快取空夾之子程序;錯 cwd 之預設模板).
