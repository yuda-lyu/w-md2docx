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
  - `rmApiServer`:`port` `rd.strictInt`(`{ use: 'listenPort' }`,wsemi 1.9.113 起;0~65535,0 為系統配發;數字字串轉為數值;邊界由 `api-rmApiServer`〈port邊界…〉逐值斷言)、`host` `rd.strict`(非全空白字串,trim)、`token` `rd.strict`(`''` 或非全空白字串,trim;`undefined`／`null`／`''` 為不啟用)、`dirWork` `rd.strict`(`chkPath` nonBlank,`''` 為預設)、`maxMb` `rd.num`(`{ use: 'positive', max: 8589934591 }`,上限使換算之位元組數為安全整數;無效取 256);全部於啟動與建夾之前讀.
  - `rmApiClient`:`url` `rd.strict`(`isHttpUrl`,`''` 為未給)、`port` `rd.strictInt`(`{ use: 'port' }`)、環境變數 `WMD2DOCX_PORT`(經 `getEnvValue`;空字串為未設,非空而無效即拋 `invalid WMD2DOCX_PORT: …`;給 `url` 時不讀)、`host`／`token`(與其環境變數)全空白視為未給且 trim、`timeoutMs` `rd.int`(`{ use: 'timer', min: 1 }`)、`retries` `rd.int`(`{ use: 'count' }`),重試以 `pmRetry`(等待 `[0, 3000, 8000, 15000][n] || 15000`,逾時不重試).
  - `cvMdTo`:`mdBase64` `rd.strict`(`isb64`)、`dirWork` 同服務端;工作夾 `job_<genID(16)>`.
  - 請求之 base64(`mdBase64`、`templateBase64`／`template.base64`、`assets[i].base64`)以 `isb64` 判定,無效為 400;`templateBase64`／`template.base64`、`assets[i].base64` 可帶 `data:…;base64,` 前綴(先去前綴再判),`mdBase64` 不可(經 `cvMdTo` 嚴格判定,帶前綴即 400);`assets` 先全部檢查(路徑經 `isPathInside`)再寫檔.
  - `src/utils.mjs`:`retryBusy` 之 `tries` `rd.int`(`{ min: 1 }`)／`delayMs` `rd.num`(`{ gt: 0, max: 2147483647 }`)(`pmRetry`,只重試 EBUSY、EPERM)、`cleanWorkDir` 之 `msAge` `rd.strictNum`(決定刪除時機);`docxToc.mjs` 之 `maxLevels` `rd.int`(`{ min: 1 }`)後仍以 9 截斷(安全整數範圍內大於 9 者皆為 9,維持既有行為);`addDocxToc.mjs` 之 `timeoutMs` 經 `readTimeoutMs`(`rd.int`,`{ use: 'timer', min: 1 }`).`tries`、`maxLevels` 不用 `use: 'count'`:其上限 4294967295 會使更大之正整數改採預設,與修前(`ispint`)不同.
  - (md1080)`cvMdToDocx`:`fpOutHtml` `rd.strict`(`''` 或 `chkPath` nonBlank)、`imgFdLimit` `rd.strict`(R-SEC-5),`optMd2html`／`optHtml2docx`／`fpInTemp` 無效取預設,`keepCaption`／`toc` 以 `rd.read` 取值;全部於寫任何檔之前讀完.`docxToc.mjs` 之 `normTocOpt` 與 `docxKeep.mjs` 之 `labels` 以 `getOptReader` 讀自有屬性(無效取預設).`rmApiServer` 之 `keepWork`(無效取 false;請求端之 `keepWork`／`keepTmp` 一律忽略)、`logDetail`／`funLog`(R-SEC-6).
  - (md1080)`rmApiClient` 組出之服務網址帶帳密(`isHttpUrl` 通過而 `{ noAuth: true }` 不通過)即於讀 opt 時 reject `invalid <opt.url|opt.host|WMD2DOCX_HOST>: must not contain a username or password`,不連線、不重試.
- 盤點:Grep `ispint|ispnum|isp0int|\bcint\(|\bcdbl\(` `src/`(應為 0);Grep `get\(opt,` `src/`(應為 0;`get(inp, …)` 為請求內容,非 opt).
- 測試:`api-rmApiServer`〈opt之token、host、port、dirWork給了而無效即reject…〉〈token未給/null/空字串不啟用認證…〉〈mdBase64、templateBase64、assets[i].base64非base64時回400…〉〈請求之keepWork、keepTmp忽略…〉;`api-rmApiClient`〈服務位置、權杖、逾時與重試之opt(以fetch替身, 不連網)〉〈url、host、WMD2DOCX_HOST帶帳密即reject…〉;`unit-cvMdTo`、`unit-cvMdToDocx`〈opt非一般物件、fpOutHtml給了而無效即reject…〉〈opt之鍵只讀自有屬性…〉、`unit-utils`(retryBusy、cleanWorkDir、resolveAssetPaths、writeAssets)、`unit-docxToc`(maxLevels、只讀自有屬性)、`unit-docxKeep`(只讀自有屬性)、`unit-addDocxToc`.

### R-SEC-3 錯誤不外洩、不回顯(2026-12-11,md1069)

- 規則:①服務端轉檔失敗回 500 時,除 `isPassMsg` 所列(缺資產之相對名、回傳超過 base64 上限、圖片過大無法內嵌)外一律回固定訊息 `msgConvertFailed`,原訊息只依 R-SEC-6 記於服務端;`GET /api/selftest` 之失敗同回固定訊息(`env` 照回);400 以 `isInputError`(`^(md is empty|invalid )`)判定.②本機檔不存在之訊息不帶路徑(`fpInMd does not exist`、`fpInTemp does not exist`、`fpDocx does not exist`).③用戶端之服務網址於訊息與重試提示一律為 `maskDiagUrl` 之結果,fetch 錯誤文字經 `maskDiagText`(服務網址為帶標籤之秘密、權杖為秘密).④資產路徑與 base64 之訊息只帶索引(`assets[i]`),不帶值.
- 盤點:Grep `reject\(|throw new Error\(` `src/`,逐處判訊息是否含路徑、網址、權杖或請求之值.
- 回傳值同此:`rmApiServer` 之 `settings.token` 有設定時為 `'***'`(呼叫端常把 settings 寫入日誌),不回傳權杖本身.
- 刻意例外:`rmApiClient` 缺資產訊息列 md 內之相對名、`transErrAsset` 之相對名(呼叫端自己之輸入,供其修正);`GET /api/health`、`/api/selftest` 之 `env` 含服務端環境路徑,照回(診斷用,須權杖).
- 測試:`api-rmApiServer`〈轉檔器失敗: 回500與固定訊息…〉〈輸入錯誤回400…訊息不回顯輸入值〉;`api-rmApiClient`〈url含帳密: reject訊息與重試提示皆遮罩網址…〉;`unit-cvMdToDocx`〈輸入檢查(不需Word)〉;`unit-addDocxToc`〈輸入檢查〉;`unit-utils`(resolveAssetPaths、writeAssets).

### R-SEC-4 權杖以等長摘要定時比對(2026-12-11,md1069)

- 規則:`isTokenEqual(a, b)`(`src/utils.mjs`):任一非字串回 false;兩邊各取 SHA-256 摘要以 `crypto.timingSafeEqual` 比對,不以 `===`／`!==` 比對權杖.
- 盤點:Grep `token` `src/rmApiServer.mjs`,比對處只有 `isTokenEqual`.
- 測試:`unit-utils`〈isTokenEqual〉;`api-rmApiServer`〈權杖比對: 等長錯值、前綴、大小寫不同皆401…〉.

### R-SEC-5 服務端之 md 只能引用本次作業夾內之圖檔、`data:` 與錨點(2026-12-12,md1080)

- 規則:`rmApiServer` 之轉檔路徑一律傳 `cvMdTo` `imgFdLimit: true`(限定於本次作業夾,即 assets 所給者;轉 html 與轉 docx 之中介皆套用,置於 `optMd2html` 展開之後而不得放寬),由 w-md2html ≥ 1.1.80 之 `opt.imgFdLimit` 判定(不在本套件重寫判定規則);拒絕時回 400 固定訊息 `msgRefRefused`(以 `isRefRefused` 比對 w-md2html 之固定訊息,不回顯引用值),不讀該檔、不連線、不啟動 Word.超連結(`<a href>`)不限;`<style>` 元素由 w-md2html 之清理移除,不屬可載入之引用.函式庫入口 `cvMdTo`、`cvMdToDocx` 預設不限定(相容),`opt.imgFdLimit` 為 `true`(本次作業夾/md 所在資料夾)、資料夾字串、`false`;給了而無效即 reject(`isImgFdLimit`).
- 盤點:Grep `cvMdTo(`、`cvMdToDocx(` `src/`(服務端僅 `rmApiServer` `convertCore` 一處呼叫 `cvMdTo`);Grep `imgFdLimit` `src/`.
- 站點全集(2026-12-12):`src/rmApiServer.mjs` `convertCore`(true)、`src/cvMdTo.mjs`(html 與傳予 `cvMdToDocx`)、`src/cvMdToDocx.mjs`(中介 html).
- 判準:服務端之每一條 md → html 路徑皆帶 `imgFdLimit`;新增服務端之轉檔路由須套用並加哨兵案.
- 測試:`api-rmApiServer`〈資源來源限定(imgFdLimit)〉6 案(偵測器自檢;out=html 各類引用共 29 類皆 400 且不讀哨兵、不查網路分享、不連線;請求給 `optMd2html.imgFdLimit=false` 亦不放寬;清理移除之載入元素〔link、iframe、object、embed、meta refresh、svg use〕照常轉換且不連線;夾內相對圖、data:、超連結照常;out=docx 各類引用 400 且不交轉檔器);`unit-cvMdTo`〈cvMdTo opt.imgFdLimit〉4 案;`unit-cvMdToDocx`〈opt.imgFdLimit: 引用夾外資源即於md轉html階段reject…〉;`unit-utils`〈isImgFdLimit〉.
- 字串形式之 `imgFdLimit`(`cvMdTo`):限定於該資料夾,但 md 與 assets 一律寫於本次作業夾,指向他處時 assets 所給之圖亦被拒,服務端與不受信任之 md 一律用 `true`(見 JSDoc).
- 已知範圍外:w-md2html 之 `console.log` 警告不受 R-SEC-6 管轄,見 rulebook_limit.md.

### R-SEC-6 服務端診斷輸出預設只含固定詞彙(2026-12-12,md1080)

- 規則(依主控跨套件規格〈診斷輸出與遮罩〉D2):`rmApiServer` 之日誌一律經 `getDiag(opt, { secrets: [token], safeKeys: ['stage'] })`,摘要為 `{ stage, ...diag.brief(err) }`(`stage` 由 `src/utils.mjs` 之 `stageOfFail` 依訊息之固定前綴取固定詞彙:md2html、html2docx、keepCaption、toc、其餘 other),原訊息只在 `opt.logDetail === true` 或給 `opt.funLog(label, safe, detail)` 時附(權杖遮罩);`src/rmApiServer.mjs` 不直接呼叫 `console.*`(JSDoc 範例除外).
- 盤點:Grep `console\.|logFail\(` `src/rmApiServer.mjs`.
- 站點全集(2026-12-12):`logFail` 兩處(`/api/selftest` 失敗、`/api/convert` 失敗).
- 測試:`api-rmApiServer`〈POST /api/convert與GET /api/selftest 轉檔器失敗: 回500與固定訊息; 日誌預設只記摘要, logDetail與funLog才有原文…〉(含設 token 且 logDetail 時原文中之權杖遮罩;日誌經 `console.error`、標籤依來源、funLog 收 `{ stage: 'html2docx', errType: 'string' }`);`unit-utils`〈stageOfFail〉(各前綴對應之階段名與前綴不全相符者為 other).

### R-SEC-7 請求目標不含路徑者回 400(2026-12-24)

- 規則:`rmApiServer` 以第一個 `onRequest` 擴充判定 `request.path` 是否為非空字串(wsemi `isestr`),不是即回 400 `{ success: false, error: 'invalid request target: must contain a path' }` 並 `takeover()`(常數 `msgNoReqPath`,不回顯請求目標);恆啟用且先於權杖驗證,不因方法或 `token` 有無而異.其餘一律放行:含路徑者之受理、401、404,以及請求目標不是合法網址者之回應皆不變.
- 盤點:Grep `Hapi\.server\(|server\.ext\(` `src/`,逐一確認每個 `Hapi.server` 之第一個 `onRequest` 為本檢查.
- 站點全集(2026-12-24):`src/rmApiServer.mjs` 建立伺服器一處(已套);本套件不收使用端交來之伺服器.
- 判準:有無設定 `token` 時,不含路徑者各方法皆得上列回應;新增之 `onRequest` 擴充置於本檢查之後.
- 測試:`api-rmApiServer`〈請求目標之檢查〉3 案(未設定 token、設定 token 而請求未帶:GET、HEAD、POST、PUT、OPTIONS × 有無查詢字串,各得 400 且其後之一般請求與轉檔照常受理;含路徑者不受影響);以原始 socket 逐字送出請求目標(`test/tools/serverChild.mjs` 之 `sendRaw`),不用會將網址正規化之 `fetch`.
