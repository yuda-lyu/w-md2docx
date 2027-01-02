# 規則帳本:輸入檢查、錯誤訊息與權杖

## 一、規則(以規則為單位,非以缺陷站點為單位)

### R-SEC-1 服務端請求之 `optMd2html`／`optHtml2docx` 只轉交排版類白名單鍵(2026-12-11,md1069)

- 規則:`rmApiServer` 交予 `cvMdTo` 之兩鍵一律經 `normMd2htmlReq`／`normHtml2docxReq`(`src/utils.mjs`),只取白名單之自有屬性(經 `getOptReader` 之 `rd.read`),未列之鍵忽略、不拒收;非一般物件得 `{}`.白名單常數 `keysMd2htmlReq`／`keysHtml2docxReq` 置於 `src/utils.mjs` 檔頭,每鍵一行理由,不列者另列原因(`htmlTemp`、`imgConvertToBase64`、`funProcFpOut`、`funWalkTokens`、`mergeStyle`;`fpInTemp`、`timeout`、`saveRetryCount`、`saveRetryInterval`).函式庫入口(`cvMdTo`、`cvMdToDocx`)不套白名單(呼叫端為程式碼).新增白名單鍵須寫理由並同步 README〈Security and input checks〉之表.
- 盤點:Grep `optMd2html|optHtml2docx` `src/rmApiServer.mjs`.
- 站點全集(2026-12-11):`src/rmApiServer.mjs` 之 `convertCore` 兩處(已套).
- 判準:服務端交出之兩鍵皆為 norm 函數之結果.
- 測試:`unit-utils`〈normMd2htmlReq/normHtml2docxReq〉;`api-rmApiServer`〈optMd2html: 白名單鍵(tableBorderColor)生效, htmlTemp與未列之鍵不轉交〉〈optHtml2docx與optMd2html: 只轉交白名單鍵…(子程序以假轉檔器記錄所收設定)〉.
- 白名單鍵之值由 w-md2html 1.1.80 起之樣式選項格式檢查負責(21 個樣式選項,不合格式者取預設);`optHtml2docx.fontFamilies` 由 w-html2docx 以 COM 屬性指定字型名(`srcPython/htmlToDocx.py` 之 `rng.Font.Name`),不拼入程式碼,數值鍵由其驗證(2026-12-12 md1080 盤點).

### R-SEC-2 opt 與請求之檢查:安全、寫入目標類給了而無效即拒,一般執行參數無效取預設;訊息只含參數名與說明(2026-12-11,md1069)

- 規則(依主控跨套件規格〈輸入參數之檢測機制〉K3、V4、V19、V20):opt 一律經 wsemi `getOptReader` 讀自有屬性;opt 非一般物件時嚴格讀取 reject `invalid opt: must be a readable object`.各鍵:
  - `rmApiServer`:`port` `rd.strictInt`(`{ use: 'listenPort' }`,wsemi 1.9.113 起;0~65535,0 為系統配發;數字字串轉為數值;邊界由 `api-rmApiServer`〈port邊界…〉逐值斷言)、`host` `rd.strict`(非全空白字串,trim)、`token` `rd.strict`(`''` 或非全空白字串,trim;`undefined`／`null`／`''` 為不啟用)、`dirWork` `rd.strict`(`chkPath` nonBlank,`''` 為預設)、`maxMb` `rd.num`(`{ use: 'positive', max: 8589934591 }`,上限使換算之位元組數為安全整數;無效取 256)、`maxQueue` `rd.int`(`{ use: 'count' }`,無效取 20)、`queueTimeoutMs` 與 `wordTimeoutMs` `rd.int`(`{ use: 'timer', min: 1 }`,無效取 300000 與 1800000;無效取預設而不是不設限,R-LIM-3~5);全部於啟動與建夾之前讀.`token` 之格式(1 至 4096 個可見 ASCII 字元、無空白)由關卡 `createServGate` 判定,訊息原樣交出,不在本套件重寫(R-SEC-4).
  - `rmApiClient`:`url` `rd.strict`(`isHttpUrl`,`''` 為未給)、`port` `rd.strictInt`(`{ use: 'port' }`)、環境變數 `WMD2DOCX_PORT`(經 `getEnvValue`;空字串為未設,非空而無效即拋 `invalid WMD2DOCX_PORT: …`;給 `url` 時不讀)、`host`／`token`(與其環境變數)全空白視為未給且 trim、`timeoutMs` `rd.int`(`{ use: 'timer', min: 1 }`)、`retries` `rd.int`(`{ use: 'count' }`),重試以 `pmRetry`(等待 `[0, 3000, 8000, 15000][n] || 15000`,逾時不重試).寫出位置 `fpOutDocx`、`fpOutHtml` 經 `readFpOut`(`rd.strict`,`''` 或 `chkPath` nonBlank;未給、`null`、`''` 為預設),於送出請求與寫任何檔之前讀完;給了而無效者不可視為未給,否則改寫到 md 旁同名之 docx,使用者既有之檔被取代而沒有提示(2026-12-25).
  - `cvMdTo`:`mdBase64` `rd.strict`(`isb64`)、`dirWork` 同服務端、`out` `rd.enum`(`html`、`docx`、`both`,無效取 `docx`);固定清單之選項一律用 `rd.enum`,不自寫比對與說明文字;作業夾之名稱由 `utils.mjs` 之 `genJobName` 產生(R-LIM-6).
  - 請求之 base64(`mdBase64`、`templateBase64`／`template.base64`、`assets[i].base64`)以 `isb64` 判定,無效為 400;`templateBase64`／`template.base64`、`assets[i].base64` 可帶 `data:<型別>[;參數…];base64,` 前綴(不分大小寫,一律由 `src/utils.mjs` 之 `stripDataUri` 去除後再判,2026-12-31 mx2009;盤點:Grep `stripDataUri\(` `src/` 為定義 1 處與使用 2 處,Grep `/\^data:` `src/` 用於去前綴者只有該函數),`mdBase64` 不可(經 `cvMdTo` 嚴格判定,帶前綴即 400);`assets` 先全部檢查(路徑經 `isPathInside`)再寫檔.
  - `src/utils.mjs`:`retryBusy` 之 `tries` `rd.int`(`{ min: 1 }`)／`delayMs` `rd.num`(`{ gt: 0, max: 2147483647 }`)(`pmRetry`,只重試 EBUSY、EPERM、EACCES)、`cleanWorkDir` 之 `msAge` `rd.strictNum`(決定刪除時機);`docxToc.mjs` 之 `maxLevels` `rd.int`(`{ min: 1 }`)後仍以 9 截斷(安全整數範圍內大於 9 者皆為 9,維持既有行為);`addDocxToc.mjs` 之 `timeoutMs` 經 `readTimeoutMs`(`rd.int`,`{ use: 'timer', min: 1 }`);`cvMdTo`、`cvMdToDocx`、`addDocxToc`、`runExclusive` 之 `queueTimeoutMs` 一律經 `readQueueTimeoutMs(rd)`(同規格,無效或未給為 `null` 即不限等候,R-LIM-4).`tries`、`maxLevels` 不用 `use: 'count'`:其上限 4294967295 會使更大之正整數改採預設,與修前(`ispint`)不同.
  - 設定物件之快照(2026-12-30,md1813):使用端所給、會被展開或轉交之設定物件(`optMd2html`、`optHtml2docx`、`toc`、`keepCaption`)一律先經 `src/utils.mjs` 之 `snapOpt` 取快照,各鍵只讀一次,讀取拋錯與值為 `undefined` 者視為未給,不以 `{ ...opt }` 直接展開(任一鍵讀取拋錯即整個失敗,且原錯誤會原樣傳出).
  - 設定物件之型別與快照(2026-12-31,mx2009):上列四鍵與 `toc.titles` 只收一般物件(wsemi `isPlainObj`),`toc`、`keepCaption` 另收布林值;類別實例與自訂原型之物件視為無效而用預設,`debug` 為真時警告.入口之判定須與快照之讀取器相同(皆為 `isPlainObj`):入口以 `isobj` 放行者快照為空,設定全部失效而沒有提示,`toc`、`keepCaption` 則以預設啟用.快照一律於首個 `await` 之前取得並含內層(`snapDeep`;開關型經 `readSwitchOpt`),呼叫端其後之改動不影響該次.`rmApiClient.cvMdTo` 於首個 `await` 之前即組成請求本體之字串,故 `optMd2html`、`optHtml2docx` 用 `snapOpt` 即可.刻意不套:`addDocxToc`、`normTocOpt`、`prepDocxKeep` 之 `opt` 本身為函數之設定參數而非其內之設定物件,由 `getOptReader` 判定,非一般物件者等同未給.盤點:Grep `isobj\(` `src/`,逐處判是否為上述刻意不套者;Grep `readSwitchOpt\(|snapDeep\(` `src/`.測試:`unit-optSnapshot`(三入口:呼叫後立即改動四設定各一;類別實例、自訂原型、陣列、字串、沒有原型之物件).
  - 快照之盤點:Grep `snapOpt\(|snapDeep\(|readSwitchOpt\(` `src/`;Grep `\{ \.\.\.` `src/`,展開之對象須為快照或本套件自建之物件.測試:`unit-utils`〈snapOpt〉〈snapDeep〉、`unit-optSnapshot`、`unit-cvMdToDocxOut`〈…讀取拋錯之鍵視為未給…〉、`unit-cvMdTo`、`api-rmApiClient`.
  - `imgFdLimit` 以 wsemi `chkPath`(`{ nonBlank: true }`)檢查字串,全空白與含 NUL 者於入口即拒(R-SEC-5).
  - 請求之 `templateName`(2026-12-30,md1813):給了者須恰為 `listTemplates` 清單內之名稱(大小寫相同,不去空白),否則 400 固定訊息;`undefined`、`null`、`''` 才取 `templateDef`;同時夾帶模板者亦檢查.why:改用預設者會產出版面不同之 docx 而不提示.
  - (md1080)`cvMdToDocx`:`fpOutHtml` `rd.strict`(`''` 或 `chkPath` nonBlank)、`imgFdLimit` `rd.strict`(R-SEC-5),`optMd2html`／`optHtml2docx`／`fpInTemp` 無效取預設,`keepCaption`／`toc` 以 `rd.read` 取值;全部於寫任何檔之前讀完.`docxToc.mjs` 之 `normTocOpt` 與 `docxKeep.mjs` 之 `labels` 以 `getOptReader` 讀自有屬性(無效取預設).`rmApiServer` 之 `keepWork`(無效取 false;請求端之 `keepWork`／`keepTmp` 一律忽略)、`logDetail`／`funLog`(R-SEC-6).
  - (md1080)`rmApiClient` 組出之服務網址帶帳密(`isHttpUrl` 通過而 `{ noAuth: true }` 不通過)即於讀 opt 時 reject `invalid <opt.url|opt.host|WMD2DOCX_HOST>: must not contain a username or password`,不連線、不重試.
- 盤點:Grep `ispint|ispnum|isp0int|\bcint\(|\bcdbl\(` `src/`(應為 0);Grep `get\(opt,` `src/`(應為 0;`get(inp, …)` 為請求內容,非 opt).
- 輸入檔(md、模板檔、圖檔、服務端之模板)為指向檔案之連結者照常讀取(`fsIsFile` 給 `{ followLink: true }`,2026-12-30 md1813);輸出位置為連結者見 R-OUT-1,`addDocxToc` 之 `fpDocx` 為連結者視為不存在.盤點:Grep `fsIsFile\(` `src/`,未給 `followLink` 者只能是本套件自己寫出之檔與 `fpDocx`.
- 測試:`api-rmApiServer`〈opt之token、host、port、dirWork給了而無效即reject…〉〈token未給/null/空字串不啟用認證…〉〈mdBase64、templateBase64、assets[i].base64非base64時回400…〉〈請求之keepWork、keepTmp忽略…〉;`api-rmApiClient`〈服務位置、權杖、逾時與重試之opt(以fetch替身, 不連網)〉〈url、host、WMD2DOCX_HOST帶帳密即reject…〉〈fpOutDocx、fpOutHtml給了而非字串或不合路徑規則即reject…〉〈fpOutDocx、fpOutHtml未給、undefined、null、空字串…〉;`unit-cvMdTo`〈out: 非預期之值採預設docx…〉;`unit-cvMdTo`、`unit-cvMdToDocx`〈opt非一般物件、fpOutHtml給了而無效即reject…〉〈opt之鍵只讀自有屬性…〉、`unit-utils`(retryBusy、cleanWorkDir、resolveAssetPaths、writeAssets)、`unit-docxToc`(maxLevels、只讀自有屬性)、`unit-docxKeep`(只讀自有屬性)、`unit-addDocxToc`.

### R-SEC-3 錯誤不外洩、不回顯(2026-12-11,md1069)

- 規則:①服務端之失敗只有一個出口:轉檔失敗一律於路由之 `catch` 以 `toFail(err, data)` 換成 `gate.genFail(kind, status, msg, { data, cause })` 拋出,由關卡回覆 `{ ...data, success: false, error }`(形狀只由 `toReply` 決定);不是轉檔產生之 400(本體不是物件、`download` 與 `out` 之組合)直接拋 `gate.genFail`,共三處.判定順序在 `classifyFail`:受理已滿、等候逾時(503)、引用夾外資源、輸入錯誤(`isInputError`,`^(md is empty|invalid )`,400)、缺圖、結果過大、圖片過大,其餘一律固定訊息 `msgConvertFailed`(500).`msg` 與 `data` 會送給請求端,只放固定文字與可公開之資料;原錯誤只放 `cause`(一律為 `Error` 物件),依 R-SEC-6 記於服務端.缺圖之檔名不放訊息而放結構欄位 `missing`(2026-12-25 起;原以 `isPassMsg` 放行含檔名之訊息,已廢).`GET /api/selftest` 之失敗另有 `ms`、`env`.`toFail` 不得收到已是 `genFail` 結果之錯誤,故 `/api/convert` 之 `try` 只包轉檔.②本機檔不存在之訊息不帶路徑(`fpInMd does not exist`、`fpInTemp does not exist`、`fpDocx does not exist`).③用戶端之服務網址於訊息與重試提示一律為 `maskDiagUrl` 之結果,fetch 錯誤文字經 `maskDiagText`(服務網址為帶標籤之秘密、權杖為秘密).④資產路徑與 base64 之訊息只帶索引(`assets[i]`),不帶值.⑤`rmApiClient` 收到之回覆帶 `missing`(非空陣列)者,由 `textMissing` 把檔名附於 reject 訊息之後,使用者才知道缺哪些;至多 10 個,超過者附總數.服務可能是別人的,而訊息常直接印到終端機,故回覆之 `error` 與 `missing` 各檔名一律經 `cleanServText` 才組入訊息:先以 `errText` 遮罩服務網址與權杖(內建之憑證樣式亦作用,如 `token: <值>` 之值),再把控制字元(`\p{Cc}`)與雙向控制字元(`\p{Bidi_Control}`)換為空白,最後以 `strOneline` 壓成單行並限長(`error` 2000 字元、檔名 200 字元).先遮罩再截斷,跨越截斷處之權杖才不會留下前段.沒有可顯示之字元者(`isShowable`):`error` 視為未給而顯示 HTTP 狀態碼,檔名不列也不計入總數.⑥`Hapi.server` 給 `routes.response.ranges: false`:hapi 於關卡之後才處理 `Range`,會把 JSON 截斷(206),或以自己之形狀回 416 而沒有紀錄.⑦用戶端讀取本機之 md、模板與圖一律經 `readInput`(why:通過存在檢查之檔於讀取時仍可能失敗,如被占用或無權限,而 Node 之訊息含完整路徑):失敗時以 `can not read <固定說明>: <錯誤碼>` 拒絕且不送出請求,圖之說明帶 md 內所寫之路徑.
- 適用範圍為進到服務之請求.HTTP 語法不合、HTTP/1.1 而沒有 `Host`、標頭過長、`Expect` 之值不認得者,由 Node 直接回 400 或 417,沒有 JSON 本文也沒有紀錄;文件敘述「每個失敗」時須排除此類.
- 盤點:Grep `reject\(|throw new Error\(` `src/`,逐處判訊息是否含路徑、網址、權杖或請求之值;Grep `gate\.genFail\(` `src/rmApiServer.mjs` 為 4 處(`toFail` 內 1 處、直接拋出之 400 共 3 處);Grep `success: false` `src/rmApiServer.mjs` 只有 `toReply` 1 處;Grep `\.code\(` 為 0;Grep `readFileSync\(` `src/rmApiClient.mjs` 為 1 處(`readInput` 內);Grep `get\(rt, '(error|missing)'` `src/rmApiClient.mjs` 為 2 處,皆經 `cleanServText`(`missing` 由 `textMissing` 為之).
- 回傳值同此:`rmApiServer` 之 `settings.token` 有設定時為 `'***'`(呼叫端常把 settings 寫入日誌),不回傳權杖本身.
- 刻意例外:`rmApiClient` 缺資產訊息列 md 內之相對名、`transErrAsset` 之相對名(呼叫端自己之輸入,供其修正;服務端以 `missing` 回傳檔名,相對名由 `dirJob` 決定,作業夾以上之資料夾名不帶出);`GET /api/health`、`/api/selftest` 之 `env` 含服務端環境路徑,照回(診斷用,須權杖).起 `tasklist` 失敗(含 `execFile` 直接拋錯)者 `winwordProcesses` 為 -1,其餘狀態照回.
- 測試:`api-rmApiServerGate`〈失敗之紀錄〉〈本體之檢查〉〈範圍請求〉;`api-rmApiServerLimit`〈起子行程即拋錯者…〉;`api-rmApiClient`〈服務回覆之missing附於訊息之後…〉〈服務回覆之error與missing: 遮罩服務網址與權杖…〉〈cvMdTo 用戶端之掃描看不到之缺圖…〉〈來源md、模板檔、圖檔存在而讀取失敗…〉;`api-rmApiServer`〈轉檔器失敗: 回500與固定訊息…〉〈輸入錯誤回400…訊息不回顯輸入值〉;`unit-utils`〈transErrAsset〉之〈給dirJob〉;`api-rmApiClient`〈url含帳密: reject訊息與重試提示皆遮罩網址…〉;`unit-cvMdToDocx`〈輸入檢查(不需Word)〉;`unit-addDocxToc`〈輸入檢查〉;`unit-utils`(resolveAssetPaths、writeAssets).

### R-SEC-4 請求一律經關卡,每條路由宣告誰能使用(2026-12-25,gm1531 改寫)

- 規則:`rmApiServer` 以 w-serv-gate 之 `createServGate` 建立關卡,順序固定為:讀完全部選項 → `createServGate` → `cleanWorkDir` → `Hapi.server` → `gate.attach(server)` → 設定 `server.app.gate` → `gate.route([...])` → `server.start()`.每條路由帶 `gate` 宣告(`GET /` 為 `'public'`,`/api/health`、`/api/selftest`、`/api/convert` 為 `'login'`),不以路徑開頭判斷;權杖之格式、比對、來源標頭與預檢、Host 與 Cookie 標頭之檢查皆由關卡負責,本套件不另寫.`token` 為空字串(未給)者以 `usePublic: true` 建立,啟動時由關卡提示一則.
- 使用端要在同一伺服器加路由者用 `server.app.gate.route`(`server.app.gate` 只有 `route` 與 `table` 兩鍵);逕以 `server.route` 加入者,啟動前加入使伺服器不能啟動,啟動後加入者 403.
- 盤點:Grep `server\.route\(|server\.ext\(|cors:` `src/rmApiServer.mjs`(應為 0);Grep `x-api-token` `src/rmApiServer.mjs`(JSDoc 之外只有 `tokenHeader` 1 處);Grep `isTokenEqual` `src/`(應為 0).
- 判準:`server.app.gate.table()` 與測試內寫死之權限宣告表全等;新增路由須帶 `gate` 並同改該表.
- 測試:`api-rmApiServerGate`〈路由之宣告〉〈啟動時之提示與檢查〉〈標頭之檢查〉;`api-rmApiServer`〈權杖比對: 等長錯值、前綴、大小寫不同皆401…〉.
- 已廢(2026-12-11 md1069 之原文「權杖以等長摘要定時比對」):`isTokenEqual(a, b)` 以兩邊之 SHA-256 摘要經 `crypto.timingSafeEqual` 比對,該函數已移除,固定時間比對改由關卡負責.

### R-SEC-5 服務端之 md 只能引用本次作業夾內之圖檔、`data:` 與錨點(2026-12-12,md1080)

- 規則:`rmApiServer` 之轉檔路徑一律傳 `cvMdTo` `imgFdLimit: true`(限定於本次作業夾,即 assets 所給者;轉 html 與轉 docx 之中介皆套用,置於 `optMd2html` 展開之後而不得放寬),由 w-md2html ≥ 1.1.80 之 `opt.imgFdLimit` 判定(不在本套件重寫判定規則);拒絕時回 400 固定訊息 `msgRefRefused`(以 `isRefRefused` 比對 w-md2html 之固定訊息,不回顯引用值),不讀該檔、不連線、不啟動 Word.超連結(`<a href>`)不限;`<style>` 元素由 w-md2html 之清理移除,不屬可載入之引用.函式庫入口 `cvMdTo`、`cvMdToDocx` 預設不限定(相容),`opt.imgFdLimit` 為 `true`(本次作業夾/md 所在資料夾)、資料夾字串、`false`;給了而無效即 reject(`isImgFdLimit`).
- 盤點:Grep `cvMdTo(`、`cvMdToDocx(` `src/`(服務端僅 `rmApiServer` `convertCore` 一處呼叫 `cvMdTo`);Grep `imgFdLimit` `src/`.
- 站點全集(2026-12-12):`src/rmApiServer.mjs` `convertCore`(true)、`src/cvMdTo.mjs`(html 與傳予 `cvMdToDocx`)、`src/cvMdToDocx.mjs`(中介 html).
- 判準:服務端之每一條 md → html 路徑皆帶 `imgFdLimit`;新增服務端之轉檔路由須套用並加哨兵案.
- 測試:`api-rmApiServer`〈資源來源限定(imgFdLimit)〉6 案(偵測器自檢;out=html 各類引用共 29 類皆 400 且不讀哨兵、不查網路分享、不連線;請求給 `optMd2html.imgFdLimit=false` 亦不放寬;清理移除之載入元素〔link、iframe、object、embed、meta refresh、svg use〕照常轉換且不連線;夾內相對圖、data:、超連結照常;out=docx 各類引用 400 且不交轉檔器);`unit-cvMdTo`〈cvMdTo opt.imgFdLimit〉4 案;`unit-cvMdToDocx`〈opt.imgFdLimit: 引用夾外資源即於md轉html階段reject…〉;`unit-utils`〈isImgFdLimit〉.
- 字串形式之 `imgFdLimit`(`cvMdTo`):限定於該資料夾,但 md 與 assets 一律寫於本次作業夾,指向他處時 assets 所給之圖亦被拒,服務端與不受信任之 md 一律用 `true`(見 JSDoc).
- 已知範圍外:w-md2html 之 `console.log` 警告不受 R-SEC-6 管轄,見 rulebook_limit.md.

### R-SEC-6 服務端診斷輸出預設只含固定詞彙(2026-12-12,md1080;2026-12-25 gm1531 改由關卡輸出)

- 規則(依主控跨套件規格〈診斷輸出與遮罩〉D2):`rmApiServer` 之失敗紀錄一律由關卡輸出,標籤為 `[w-md2docx rmApiServer] request failed`,摘要為 `{ kind, reason, reasonCode, status, route, errType?, errCode? }`(`reasonCode` 自 w-serv-gate 1.0.7 起,為固定代碼,給程式判斷用);5xx 一律恰記一則;4xx 只交給 `opt.funLog`,唯啟動後未經關卡而加入之路由被呼叫者(403,`kind` 為 `undeclared`)同 5xx 記一則.`src/rmApiServer.mjs` 不直接呼叫 `console.*`(JSDoc 範例除外),也不自建遮罩.
- 不屬於任何請求之失敗只有每小時之清理(R-LIM-6):關卡只記請求,故另以 wsemi `getDiag`(關卡所用之同一函數)輸出,`funLog`、`logDetail` 與關卡共用同一個 `optDiag`,權杖同為秘密;標籤為 `[w-md2docx rmApiServer] cleanup failed`,摘要為 `{ kind: 'cleanFailed', errType?, errCode? }`,沒有 `reason`、`status`、`route`.
- `kind` 由 `classifyFail` 決定:`busy`、`queueTimeout`、`refRefused`、`badInput`、`assetMissing`、`resultTooLarge`、`imagesTooLarge`,其餘依 `src/utils.mjs` 之 `stageOfFail` 對應如下;不是轉檔產生者為關卡自己之名稱(如 `unauthorized`、`badRequest`、`handlerError`).

| `stageOfFail` | `kind` |
|---|---|
| `md2html` | `md2htmlFailed` |
| `html2docx` | `html2docxFailed` |
| `keepCaption` | `keepCaptionFailed` |
| `toc` | `tocFailed` |
| `other` | `convertFailed` |

- 原錯誤只在 `opt.logDetail === true`(第二引數改為 `{ kind, reason, reasonCode, status, route, err }`,`err` 為遮罩後之 `Error` 連同堆疊)或給 `opt.funLog(label, safe, detail)` 時附;啟動時之提示交予 `funLog` 之 `safe` 為 `{ reasonCode: 'noVerification' }`.`cause` 一律為 `Error`(轉檔各階段以字串 reject 者包成 `Error`,原字串在 `message`),故 `detail` 為遮罩後之 `Error`,沒有原錯誤者為 `undefined`.
- 盤點:Grep `console\.|logFail` `src/rmApiServer.mjs`(JSDoc 之外應為 0);Grep `getDiag|diag\(` 同檔,為匯入 1 行、建立 1 行、清理之紀錄 1 行.
- 站點全集(2026-12-25):`createServGate` 之 `tag` 與 `optDiag` 一處;`toFail` 之 `cause` 一處;每小時清理之回調一處.
- 測試:`api-rmApiServerGate`〈失敗之紀錄〉(摘要、`logDetail`、`funLog`、權杖遮罩、4xx、未預期之拋錯、`errCode`);`api-rmApiServer`〈POST /api/convert與GET /api/selftest 轉檔器失敗…〉;`api-rmApiServerLimit`(`busy`、`queueTimeout`、`tocFailed`、`cleanFailed`);`unit-utils`〈stageOfFail〉(各前綴對應之階段名與前綴不全相符者為 other).

### R-ASSET-1 請求之資產名稱須為 Windows 之其他程式開得了、刪得掉者(2026-12-30,md1813)

- 規則:`assets[i].path` 之各層名稱以 wsemi `chkPath`(`{ winName: true, platform: 'win32' }`)檢查,保留裝置名、以點或空格結尾、含控制字元或 `<>:"|?*` 者(最末段與上層資料夾皆同)回 400 固定訊息(只帶索引,不帶值);通過檢查而寫檔仍失敗者(如路徑過長、以檔案當資料夾)同為 400 固定訊息 `must be a path that can be written as a file`,不帶本機路徑.why:node 寫得出這類名稱而轉檔端讀不到,作業夾也刪不掉而留在磁碟.
- 路徑照請求所給之原字串使用,不去頭尾空白(2026-12-31,mx2009):轉檔端以 md 內之原字串取圖,去除者即對不上;起首空白為名稱之一部分,以空格結尾者依上條拒收,全空白視為空字串.名稱之規則於各作業系統皆以 Windows 為準;最末段含控制字元或 `<>:"|?*` 者由 wsemi 1.9.134 起之 `winName` 判定(宣告下限).
- 站點:`src/utils.mjs` 之 `checkAssetPath`(`resolveAssetPaths`、`writeAssets` 共用)與 `writeAssets` 之寫檔處.盤點:Grep `checkAssetPath\(|winName` `src/`.
- 測試:`unit-utils`(resolveAssetPaths、writeAssets);`api-rmApiServer`(400、訊息不含路徑、作業夾已清除);`api-rmApiClient`〈…名稱以空白起首者照常轉檔〉(所送路徑與轉檔時實際引用者相同,端對端).

### R-CWD-1 以相對路徑給之輸入於呼叫當時定案(2027-01-01,mx2009)

- 規則:對外函數之路徑引數與選項,於第一個 `await` 之前即以 `path.resolve` 依當時之工作目錄定案,其後 `process.chdir()` 不影響該次.空字串與全空白照各選項原有之意義.設定物件內之路徑鍵(`optMd2html.imgFdLimit`、`optHtml2docx.fpInTemp`)以 `src/utils.mjs` 之 `fixPath` 處理.
- 站點全集:`cvMdToDocx`(`fpInMd`、`fpOutDocx`、`fpOutHtml`、`fpInTemp`、`imgFdLimit`、上列兩鍵)、`cvMdTo`(`dirWork`、`fpInTemp`、`imgFdLimit`、上列兩鍵)、`addDocxToc`(`fpDocx`)、`rmApiClient`(`cvMdTo` 之 `fpInMd`、`fpInTemp`、`fpOutDocx`、`fpOutHtml`;`readAssets` 之 `dirMd`)、`rmApiServer`(`dirWork`、`dirTemplates`),皆已套.
- 不適用:未給模板時之內建模板由 w-html2docx 依其載入時之工作目錄查找.
- 盤點:Grep `path\.resolve\(|fixPath\(` `src/`;新增路徑選項者須於 `unit-relPath` 補一格.
- 測試:`unit-relPath`(各入口於呼叫後立即換至另一夾,該夾不得留下任何檔案;以子程序之假轉檔器與假目錄更新執行)、`api-rmApiClient`(`readAssets`)、`unit-utils`(`fixPath`).

### R-NET-1 用戶端之一次嘗試含讀完回應本體;非成功之回應一律 reject(2026-12-30,md1813)

- 規則:①`cvMdTo` 與 `health` 皆經 `fetchText` 送出並讀完本體,讀取期間之斷線與連線階段者同樣重試,逾時者同樣以逾時回報;不得只重試 `fetch()`.②回應一律由 `parseReply` 判讀:HTTP 成功且本體為 `success: true` 之物件才算成功;失敗訊息依序取服務端之 `error`(經 `cleanServText`)、`HTTP <狀態碼>`,狀態為成功而內容不合者為固定文字,不得出現 `HTTP 200`.`health` 以 `Health check failed: …` 拒絕.③主機位址以 `net.isIPv6` 判定,IPv6 者加中括號(`toOrigin` 一處組網址,環境變數同);已帶者照用.
- 重試不使服務端留下未取走之結果:服務端於同一請求內回覆,回覆前即刪除該次之作業夾,沒有另存待領之結果;已受理之轉檔仍會做完,重試者因此再轉一次.
- 盤點:Grep `fetch\(|\.json\(\)|\.text\(\)` `src/rmApiClient.mjs`(只在 `fetchText`);Grep `http://\$\{` `src/`(只在 `toOrigin`).
- 測試:`api-rmApiClient`(本體讀到一半斷線、本體逾時、內容不合、`health` 之非成功、IPv6).

### R-SEC-8 請求夾帶之模板不得含外部關聯、匯入之文件與會讀外部或詢問之欄位(2026-12-31;2027-01-01 加後二者,mx2009)

- 規則:`templateBase64`／`template.base64` 解碼後依序檢查,有者回 400 與固定訊息(`invalid templateBase64: ` 或 `invalid template.base64: ` 開頭),不含所指位址與欄位內容:
  1. 關聯(`src/docxExtRels.mjs` 之 `chkDocxRels(u8)`,檢查 docx 內之全部 `.rels`):`TargetMode` 為 `External` 而型別不是超連結者為 `must not contain external relationships other than hyperlinks`;型別結尾為 `/aFChunk`(過渡、嚴格兩種命名,不論 `TargetMode`)者為 `must not contain imported documents (altChunk)`,因其內容於 Word 開檔時才併入而不在檢查範圍.判定不分大小寫、前後空白、屬性次序、引號、實體編碼與命名空間前綴,故以 XML 解析器讀屬性,不以正規式比對原文;超連結之型別須全等於兩種標準命名.
  2. 欄位(`w-html2docx/src/docxFields.mjs` 之 `hasBannedFields(u8)`,檢查 docx 內全部內容為 XML 之檔):有 `load` 或 `odd` 類者(R-FIELD-1)為 `must not contain fields that read files, connect or ask, or that are not recognized`,不論有無更新標示.`keep` 類不拒(更新時保有原文字);`settings.xml` 之 `w:updateFields` 不拒(Word 經自動化開檔時不詢問).
  不論量測上 Word 是否會讀取,一律拒收(規則單純優先).
- 無法判定者(不是 zip、沒有關聯檔、有同名之檔、不是合法 XML、含 DTD、編碼不是 UTF-8／UTF-16、關聯檔個數逾 1,000 或解開後合計逾 4 MiB、全部檔案解開後合計逾 256 MiB 或其中 XML 合計逾 64 MiB)依損壞模板之既有處置:產 docx 時回 500 固定訊息(`kind` 為 `html2docxFailed`),不再啟動 Word;`out: 'html'` 不使用模板,照常轉檔.上限為本條自訂(本套件之前沒有 zip 之上限;一般模板之關聯檔為數十個、合計數十 KB,XML 合計數 MB),個數與大小於解壓縮之前以宣告值判斷.
- 判定在寫入工作夾與啟動 Word 之前,在取得受理名額之後(滿額者先回 503).
- 不適用:服務端自己之模板(`dirTemplates`、`templateName`、`templateDef`),以及函式庫入口之 `fpInTemp`(呼叫端自己之檔案).
- 站點全集:`src/rmApiServer.mjs` 之 `readTemplate` 一處(已套).盤點:Grep `chkDocxRels\(|hasBannedFields\(|readTemplateB64\(` `src/`;新增收模板內容之入口者須套用.
- 範圍:只看關聯與欄位,不看模板其餘內容;不受信任之用戶端仍以 `templateName` 為宜(README〈Security and input checks〉).
- 測試:`unit-docxExtRels`(各種寫法、全部關聯檔、超連結、altChunk、損壞與上限);w-html2docx 之 `unit-docxFields`〈hasBannedFields〉;`api-rmApiServerTemplate`(400 與訊息、不建工作夾、不起轉檔器、超連結與未帶模板者照常、服務端與本機之模板不受影響、損壞者).

### R-SEC-7 請求目標不含路徑者回 400(2026-12-24;2026-12-25 gm1531 改由關卡判定)

- 規則:請求目標不含路徑者由關卡回 400 `{ success: false, error: 'bad request' }`(不回顯請求目標),先於權杖驗證,不因方法或 `token` 有無而異;`OPTIONS *` 同此.本套件不自寫此檢查(原以第一個 `onRequest` 擴充判定,常數 `msgNoReqPath`,已移除).
- 盤點:Grep `Hapi\.server\(` `src/`,逐一確認其後即為 `gate.attach(server)`;Grep `msgNoReqPath` `src/`(應為 0).
- 站點全集(2026-12-25):`src/rmApiServer.mjs` 建立伺服器一處(已套);本套件不收使用端交來之伺服器.
- 判準:有無設定 `token` 時,不含路徑者各方法皆得上列回應,其後之一般請求照常受理.
- 測試:`api-rmApiServer`〈請求目標之檢查〉3 案(未設定 token、設定 token 而請求未帶:GET、HEAD、POST、PUT、OPTIONS × 有無查詢字串,各得 400 且其後之一般請求與轉檔照常受理;含路徑者不受影響);以原始 socket 逐字送出請求目標(`test/tools/serverChild.mjs` 之 `sendRaw`),不用會將網址正規化之 `fetch`.
