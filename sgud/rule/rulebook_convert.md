# 規則帳本:轉檔、大小上限與診斷

## 一、規則(以規則為單位,非以缺陷站點為單位)

### R-IMG-1 轉 docx 之中介 html 恆以本機絕對路徑引用圖,不內嵌 base64

- 規則:`cvMdToDocx` 傳予 `WMd2html` 之 `imgConvertToBase64` 恆為 `false`,置於展開 `optMd2html` 之後,呼叫端不得覆寫;圖由 Word 讀檔,經 w-html2docx 斷開連結內嵌於 docx.`fpOutHtml` 為供 Word 之中介檔,不自足.
- 盤點:Grep `imgConvertToBase64` `src/`.
- 站點全集:`src/cvMdToDocx.mjs`(false,已套)、`src/cvMdTo.mjs` 之 html 分支(true,回傳用,見 R-IMG-2,刻意相反),各 1 處.例外:`data:` 之 SVG 於交予 Word 前改為檔案,見 R-IMG-5.
- 判準:`WMd2html(` 之呼叫處恆明寫 `imgConvertToBase64`,且其值依該 html 之用途(供 Word → false;回傳給呼叫端 → true).
- 測試:`test/unit-cvMdToDocxImg.test.mjs`(中介 html 無 `data:`、`optMd2html` 給 true 不得覆寫、`fpOutHtml` 與交予轉檔器者相同)、`test/unit-cvMdToDocx.test.mjs`〈圖片內嵌於docx〉(真 Word:`word/media` 圖數、`r:embed`、無 `TargetMode="External"`、原檔位元組與順序、與 base64 方案同輪雙產之顯示尺寸).

### R-IMG-2 `cvMdTo` 回傳之 html 恆自足

- 規則:`out` 含 html 時以 `WMd2html`(`imgConvertToBase64: true`,不論 `optMd2html`)另行產製於轉 docx 之前;轉 docx 之中介 html 另存 `<name>.word.html`(除錯模式 `keepWork` 時保留).`both` 之 html 與 `html` 逐字相同.
- 站點:`src/cvMdTo.mjs` 之 html 分支與 `cvMdToDocx(...fpOutHtml: <name>.word.html)`.
- 測試:`test/unit-cvMdTo.test.mjs`(`out=html` 與 `both` 自足、與 html 同輸入逐字相同、Word 階段之中介 html 為絕對路徑、`both` 圖片過大不呼叫轉檔器).

### R-IMG-3 缺圖訊息單一出口

- 規則:w-md2html 缺圖 reject 之 `N image file(s) do not exist:` + 逐行絕對路徑,於 `cvMdTo`(內容 API,有工作夾)一律經 `transErrAsset` 轉為不含工作夾路徑之可行動訊息(單數 `the referenced file (x) does not exist, please make sure it is included in assets`、複數 `the referenced files (x, y) do not exist, please make sure they are included in assets`);缺圖路徑不全在工作夾內或非缺圖訊息則原樣;`cvMdToDocx`(檔案 API)原樣傳出絕對路徑.
- 站點:`src/cvMdTo.mjs` 之 html 分支與 docx 分支(皆 `transErrAsset`);`src/utils.mjs` `transErrAsset`.
- 測試:`test/unit-utils.test.mjs`〈transErrAsset〉、`test/unit-cvMdTo.test.mjs`(單/複數、docx/both/html 皆不呼叫轉檔器)、`test/unit-cvMdToDocxImg.test.mjs`(原樣絕對路徑)、`test/api-rmApiServer.test.mjs`(500 + 訊息).
- `rmApiClient.cvMdTo` 之 `allowMissingAssets` 已移除(轉檔端對缺圖一律 reject,放行無意義).

### R-IMG-4 用戶端夾帶之圖以轉檔端之同一段程式判讀,與轉檔時實際引用者一致(2026-12-30,md1813;2027-01-01 mx2009 改用 `getImgRefs`)

- 規則:`rmApiClient` 之圖清單只由 w-md2html 之 `getImgRefs(md)` 產生(匯入 `w-md2html/src/getImgRefs.mjs`,不匯入整個套件),本套件不另維持掃描器;該函數以轉檔時之同一段程式取圖,故圖表編號為取代後者,程式碼、html 註解與數學式內之同形文字不算,次序為輸出文件之出現順序.`scanAssetPaths`、`readAssets` 因此為非同步.
- 判定後之處置(`scanAssetPaths`、`readAssetsCore`):協定(至少 2 個字元)、協定相對、錨點不夾帶;**任一平台上算絕對路徑者(含以 `\` 開頭、`C:a.png`)不讀取、不夾帶**,原字串與 URL 解碼後之字串皆判,且先於任何檔案系統呼叫;查詢字串與錨點原樣保留(轉檔端亦不去除);`{title}` 於本機以 md 檔名、送出之路徑以服務端之檔名主體代入(`cvMdTo`);直接呼叫 `readAssets` 者給 `opt.title` 才代入,`scanAssetPaths` 一律不代入.
- why:兩端判讀不一時,用戶端漏夾帶者於服務端才成為缺圖,多判者則使可轉換之 md 在本機即被拒;絕對路徑只以本機平台判定者,他平台寫法之絕對路徑會被讀取並送出.
- 代價:每次呼叫皆跑轉檔之判讀,耗時比只掃描文字者多;1,000 行 md 首次約 0.8 秒(含載入),其後約 0.1 秒.判讀只留一份優先於此耗時(2027-01-01 裁定).
- 仍須由本套件測試者:`<template>`、`<title>` 內之圖、`src` 之值後有多餘之引號、值之引號不成對等寫法,以 w-md2html 實際轉檔所讀之圖為準比對;升 `w-md2html` 後即重跑.
- 盤點:Grep `getImgRefs` `src/`(只在 `rmApiClient.mjs`:匯入與呼叫各 1 處,另註解 1 處);Grep `await scanAssetPaths\(|await readAssetsCore\(` 同檔;Grep `isAbsPath` `src/`.
- 測試:`unit-mdImgRefs`(各寫法一案,測 `scanAssetPaths`);`unit-mdImgRefsSame`(以固定種子組合之 md 比對「w-md2html 轉檔時所讀之圖」與本清單);`api-rmApiClient`(絕對路徑以替身計次為讀取 0 次、夾帶清單、`{title}`、呼叫後改變工作目錄).

### R-IMG-5 轉 docx 時,以 `data:` 給之 SVG 先驗內容再改為引用檔案(2026-12-30,md1813)

- 規則:Word 解析不到 `data:` 之 SVG(其餘 `data:` 圖照常).`cvMdToDocx` 於中介 html 產出後以 `takeDataSvgs` 取出 `img` 之 `data:image/svg+xml`,寫成系統暫存夾之 `.svg` 檔並另寫一份 html 供 Word 讀取,其後同 SVG 檔(w-html2docx 以向量加點陣預覽內嵌);兩者於結束時刪除.另存之 `fpOutHtml` 與 `sizeHtml` 不變.內容不能解析為 SVG 者(`isSvgBuf`:以 XML 解析,根為 SVG 命名空間之 `svg`)於啟動 Word 前以固定訊息 `invalid md: N SVG picture(s) given as data URIs can not be parsed as SVG` 拒絕,服務端因而回 400.
- why:內容不是 SVG 之 `.svg` 檔交給 Word 不報錯而成為破圖,故先判斷內容,不得靜默缺圖.
- 限制:以檔案給之 `.svg` 不驗內容,損壞者仍為破圖(回饋 #39);未編碼之 `data:` SVG 含 `</title`、`</style` 者於 w-md2html 清理時整個 `src` 被移除,html 與 docx 皆缺圖而無提示(回饋 #38),應以 base64 給.
- 取 `src` 以 `indexOf` 逐屬性前進,不以單一正規式比對整個標籤:數十 MB 之 `data:` 會使正規式之堆疊不足.
- 站點:`src/htmlDataSvg.mjs`、`src/cvMdToDocx.mjs`(1 處).盤點:Grep `takeDataSvgs\(|isSvgBuf\(` `src/`.
- `isSvgBuf` 每次判斷後關閉解析所用之 jsdom 視窗,並於回傳前讓出一個巨任務(`setTimeout 0`)(2026-12-31,mx2009).why:逐張累積,且兩者缺一不可(各 3,000 個元素之圖):改前每 12 張約增 65 MB 而不停,120 張達 828 MB;只關閉視窗者 831 MB,只讓出巨任務者 708 MB 而仍在增加;兩者並用時 240 張持平於 371~386 MB(另一次 120 張持平於約 575 MB,視回收時點而定).
- 測試:`unit-htmlDataSvg`(改寫、內容判斷、每次皆關閉視窗並讓出)、`unit-cvMdToDocxImg` 之 `data:` SVG 2 案;`unit-cvMdToDocx`〈圖片內嵌於docx〉之 `data:` SVG 案(真 Word).

### R-OUT-1 寫到使用者所給位置之成品全部完成後才以改名取代,任一步失敗則輸出位置維持原狀(2026-12-25;2026-12-30 md1813 擴及轉檔全程)

- 規則:內容在記憶體者用 wsemi `fsWriteBufferAtomic`,內容為檔案者用 wsemi `fsCopyFileSafe`,已是同夾之完整暫存檔者用 wsemi `fsRenameFileSafe`(`{ overwrite: true }`);寫到一半失敗或中斷時,原有之檔不變.各函數不拋錯而回傳 `{ error }`,呼叫端一律檢查並轉為 reject,訊息不含路徑.不自寫暫存檔與改名,不以 `fs.promises.copyFile` 或 `fs.writeFile` 直接寫到使用者之檔.
- `cvMdToDocx`:轉檔、`keepCaption`、`toc` 皆於就位處同資料夾之暫存檔 `wmd-<9 個英數>.docx` 進行,全部成功才改名取代 `fpOutDocx`;任一步失敗者輸出位置維持原狀(原有之檔不變、原本沒有者仍沒有)並刪除暫存檔.取代失敗(如被其他程式開著)以固定訊息 `Failed to convert html to docx: can not write fpOutDocx` 拒絕.輸出位置為檔案連結者,暫存檔置於所指之檔旁並取代所指之檔,連結維持.名稱取短係因 Word 之完整路徑至多 255 字元;副檔名須為 `.docx`,Word 才照常開啟.行程中止者會留下 `wmd-` 開頭之檔.
- `rmApiClient` 先確認要寫出之產物皆有內容才開始寫檔,缺其一者不動任何既有之檔.
- 站點全集(2026-12-30):`src/cvMdToDocx.mjs` 之 `keepCaption` 寫回暫存檔(`fsWriteBufferAtomic`)與就位(`fsRenameFileSafe`)、`src/rmApiClient.mjs` 寫出產物(`fsWriteBufferAtomic`)、`src/addDocxToc.mjs` 覆寫原檔(`fsCopyFileSafe`),皆已套.
- 刻意不套:另存之中介 html(`fpOutHtml`)由 w-md2html 直接寫出,md 轉 html 成功後即存在,其後之步驟失敗時亦保留;本套件自己之暫存檔(`addDocxToc` 交給 Word 之輸入檔、`data:` SVG 之暫存檔、作業夾內之 md 與資產、服務端之暫存模板),名稱含亂數或在新建之作業夾內,不會取代既有之檔.
- `addDocxToc` 給 `retries: 9`:等候為 50×n 毫秒,合計 2250,與改前(每次 400 毫秒、共 5 次)相近.預設之 3 次只等 300 毫秒,防毒或索引器之短暫占用即會使 Word 已算好之目錄作廢.等候為同步,其間同一行程不處理其他事.
- 改用取代後之差異(寫於 JSDoc 與 README〈Breaking changes〉45):原檔被他程式開著者(含只讀)不能取代;須能在該資料夾建立檔案;行程中止者會留下 `.tmp` 檔;原檔自身之權限不保留,改採所在資料夾之權限(`fsWriteBufferAtomic` 亦同);硬連結之其他名稱維持舊內容;處理期間所在資料夾被刪除者會重建並寫入(改前為 reject `ENOENT`);`fpDocx` 本身為連結者於入口即 reject `fpDocx does not exist`(`fsIsFile` 不跟進連結),處理期間才被換成連結或資料夾者 reject 而不經其寫入.
- 盤點:Grep `copyFile|CopyFile|writeFile|WriteBuffer|RenameFile` `src/`,逐處判寫入位置是否為使用者所給.
- 寫出位置之 opt 給了而無效者一律拒絕,見 R-SEC-2;不得為輸入檔者見 R-OUT-2.
- 測試:`unit-cvMdToDocxOut`(轉檔失敗、同頁處理失敗、目錄失敗、取代失敗 × 輸出檔原本存在、不存在,輸出位置為連結);`unit-addDocxToc`〈addDocxToc 覆寫原檔(以替身代替Word)〉5 案(成功、寫到一半而行程中止、寫到一半而失敗、暫時無法取代、處理期間被換成連結)與〈fpDocx本身為連結時視為不存在…〉;真 Word 為 `unit-cvMdToDocx`〈Word更新: 有Word時…〉;`api-rmApiClient`〈服務回應缺產物或寫檔失敗時指出項目…〉.

### R-OUT-2 輸出位置不得與來源 md、模板或彼此為同一檔(2026-12-30,md1813)

- 規則:凡寫出檔案之入口,於任何寫入、建夾與連線之前以 `src/utils.mjs` 之 `chkOutsApart(outs, ins)` 檢查,違者以固定訊息拒絕(`invalid <輸出參數名>: must not be the same file as <輸入參數名>`,不含路徑).未給輸出而由 md 檔名推得之位置亦須檢查.判定用 wsemi `fsIsPathOverlap`(大小寫、`..`、短檔名、連結、硬連結),位置判不出來者一律不通過;不自寫路徑比對.
- `cvMdToDocx` 之輸入另含未給模板時 w-html2docx 所用之內建模板(`getFpTempDef` 只供本檢查,模板仍由 w-html2docx 自行查找,不違 R-DIAG-1).
- 刻意不套:`addDocxToc` 只有一個檔案參數,就地更新為其用途;`cvMdTo` 與 `rmApiServer` 之檔案皆在本套件新建之作業夾內.
- 站點全集(2026-12-30):`src/cvMdToDocx.mjs`、`src/rmApiClient.mjs` 之 `cvMdTo` 各 1 處,皆已套.盤點:Grep `chkOutsApart\(` `src/`;新增寫出檔案之入口須套用.
- 測試:`unit-utils`〈chkOutsApart〉、`unit-cvMdToDocxOut`、`api-rmApiClient`(同一檔之各種寫法,來源內容不變且沒有連線).

### R-XML-1 改寫 docx 之 XML(2026-12-30,md1813)

- 規則:①段落屬性之增改一律經 `src/docxXml.mjs` 之 `editPPr`(自閉合之 `<w:p …/>`、`<w:pPr/>` 先展開;沒有 `w:pPr` 者補上),不自行拼接開頭標籤;開關類元素(`w:keepNext`、`w:keepLines`)以 `turnOn` 判定,自閉合與成對寫法、`w:val` 為關者皆認得.②`.replace(` 之第二引數含使用端文字(標籤、樣式名稱、文件內容)或含整段 XML 者,一律以函數給:字串引數內之 `$&`、`$1` 等會被當成樣式而改壞內容.③同一份文件之多處修改收集後一次組回,不逐處重建整份字串(處理時間隨段落數平方增加).
- 盤點:Grep `\.replace\(` `src/docx*.mjs`,第二引數為字串者只能是空字串、固定之實體字與固定樣式(`$1`、`\\$&`);Grep `editPPr\(|<w:pPr>` `src/`.
- 站點全集(2026-12-30):`docxKeep.mjs` 之 `addKeepLines`、`addKeepNext`,`docxToc.mjs` 之 `moveBold`(段落樣式)與 `prepDocxToc`(封面節之分節設定),皆經 `editPPr`.
- 測試:`unit-docxKeep`、`unit-docxToc`:以 `test/tools/docxRandom.mjs` 之固定種子隨機段落組合,經 `test/tools/xmlTree.mjs`(saxes)解析,驗「輸出可解析,且只多了應加之設定、其餘不變」;標籤含 `$` 之案.

### R-LIM-1 整份讀入記憶體之 docx 於讀檔前先檢查 `assertReadable`

- 規則:`fs.readFileSync` 單檔上限 2 GiB-1 位元組(`ERR_FS_FILE_TOO_LARGE`,訊息不指出是哪個檔);須整份讀入之 docx 於讀檔前呼叫 `assertReadable(fp, what)`,超過時以指出原因之訊息 reject,行程不中止.
- 盤點:Grep `readFileSync(` `src/`.
- 站點全集與判準:
  - `src/cvMdToDocx.mjs` 之 keepCaption(已套)、轉出後解除與移除欄位(R-FIELD-1;已套,`imgFdLimit` 有給或模板與 md 有不可更新之欄位時才讀);中介 html 整份讀為字串(R-IMG-5),圖以路徑引用故其大小由 md 之文字與 `data:` 圖決定,逾字串上限者為通用錯誤,不另套
  - `src/addDocxToc.mjs` 之 toc 輸入 docx(已套)、Word 更新後之輸出 docx(已套;**未測**——需 Word 產出 > 2 GiB 之 docx)
  - `src/cvMdTo.mjs` 回傳用 docx/html:由 R-LIM-2 管(合計上限遠小於 2 GiB),不另套
  - `src/rmApiClient.mjs` 之資產、模板、md 文字:用戶端請求端,資產合計受服務端 `maxMb`(預設 256 MB)限制;單檔 > 2 GiB 或請求 JSON > 字串上限仍為通用錯誤(**已知不修**,範圍外)
  - `docxKeep.mjs`、`docxToc.mjs`、`docxXml.mjs`、`docxFields.mjs`、`htmlDataSvg.mjs`、`htmlFields.mjs`:記憶體內處理,不讀檔(不適用)
  - `src/cvMdToDocx.mjs` 之模板(R-FIELD-1):讀不出者(含逾 2 GiB)照原模板交由 Word 判定,不另套
- 測試:`test/unit-utils.test.mjs`〈assertReadable〉(邊界 2^31-1 通過、2^31 拋錯,稀疏檔)、`test/unit-cvMdToDocx.test.mjs`(keepCaption、toc 經假轉檔器產 2^31 稀疏檔)、`test/unit-cvMdToDocxFields.test.mjs`(`imgFdLimit`,同上)、`test/unit-addDocxToc.test.mjs`.

### R-LIM-2 回傳 base64 之合計於讀檔與轉 base64 前先檢查 `assertB64Fit`

- 規則:`cvMdTo`(及其上之 `POST /api/convert`)將 docx 與 html 以 base64 置於同一物件(服務端為單一 JSON 字串),受 V8 字串長度上限(`buffer.constants.MAX_STRING_LENGTH` = 536,870,888)限制;各檔 base64 字元數(每 3 位元組 4 字元,含進位)合計 > 上限 - 1 MiB(預留給 JSON 外殼與其他欄位)時,於讀檔前以指出原因之訊息 reject(約 401,866,734 位元組之檔案合計).
- 站點:`src/cvMdTo.mjs` 1 處;`src/utils.mjs` `assertB64Fit`.服務端不另檢查(由 cvMdTo reject → `500 {success:false,error}`).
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
- 站點:`src/cvMdToDocx.mjs` 之 html 轉 docx 失敗處.
- 測試:`test/unit-cvMdToDocx.test.mjs`(假轉檔器逐案表;真 w-html2docx 於離線且快取空夾之子程序;錯 cwd 之預設模板).
