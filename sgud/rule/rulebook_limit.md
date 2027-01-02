# 規則帳本:服務端之上限、破壞性變更與已知限制

## 一、規則(以規則為單位,非以缺陷站點為單位)

### R-LIM-3 服務端受理之件數有上限(2026-12-25,gm1531)

- 規則:`rmApiServer` 之每一次轉檔(含轉 html 與自我測試)一律經 `runJob` 執行;未完成之件數達 `1 + opt.maxQueue`(預設 20)即以固定字串 `msgBusy` reject,回 503.位置在本體與 `download` 之檢查之後、`pickTemplate` 寫檔之前,滿額時不建立作業夾也不寫模板檔.每個服務各自計數;`getState().pending` 為其件數.
- why:避免單一服務被大量或過大之請求占滿;受理中之每一件都保留其請求內容,至多 `1 + maxQueue` 份,故調高 `maxMb` 時應一併調低 `maxQueue`.
- 名額只計已受理者:正在上傳之請求不計入,其內容亦占用記憶體,故件數上限不是記憶體上限.檢查刻意置於收完並解析本體之後(先收本體才能分辨錯誤種類),滿額之 503 因此也在收完本體後才回;同時上傳者多時,由部署者調低 `maxMb` 或於前方之代理限制連線數(README〈Security and input checks〉已寫明).
- 同時到達之 `GET /api/selftest` 共用一次轉檔而只占一個名額(`runSelftest`),不快取結果;`getWinwordCount` 亦共用進行中之查詢.
- 盤點:Grep `convertCore\(` `src/rmApiServer.mjs`,呼叫處皆在 `runJob` 內(2 處).
- 測試:`api-rmApiServerLimit`〈受理件數〉〈自我測試與健康檢查〉;`api-rmApiClient`〈cvMdTo 服務滿額…〉.

### R-LIM-4 等候 Word 有時限(2026-12-25,gm1531)

- 規則:時限只在 Word 佇列本身(`src/utils.mjs` 之 `runExclusive`,以 wsemi `pmKeyMutex` 之 `waitMs`)實作,不在服務層另加一道鎖,使轉 html 者與輸入錯誤者不必排隊.逾時未開始者以固定字串 `msgQueueTimeout` reject 且永不執行;已開始者不受限;以 `started` 旗標判斷,不比對 `pmKeyMutex` 之訊息.服務端以 `opt.queueTimeoutMs`(預設 300000)傳入;函式庫入口 `cvMdTo`、`cvMdToDocx`、`addDocxToc` 未給者不限等候.
- `cvMdToDocx` 外層有給 `queueTimeoutMs` 才取代 `toc` 內之同名鍵;請求之 `toc.timeoutMs`、`toc.queueTimeoutMs` 由 `normTocReq` 移除.
- 服務端以全文相等辨認逾時(`isQueueTimeout`:轉 docx 與更新目錄兩種階段前綴),回 503.
- 盤點:Grep `runExclusive\(` `src/`,每一處皆傳 `queueTimeoutMs`(`cvMdToDocx.mjs`、`addDocxToc.mjs` 各 1 處).
- 測試:`unit-utils`〈runExclusive之queueTimeoutMs〉;`api-rmApiServerLimit`〈等候Word之時限〉〈直接呼叫之等候時限〉.

### R-LIM-5 服務端每次使用 Word 有時限(2026-12-25,gm1531)

- 規則:`rmApiServer` 以 `opt.wordTimeoutMs`(預設 1800000,同 `addDocxToc` 之 `timeoutMs` 預設)作為轉 docx 之 `optHtml2docx.timeout` 與目錄之 `toc.timeoutMs`,置於請求之內容之後,請求不能覆寫.函式庫入口之預設不變(`cvMdTo`、`cvMdToDocx` 不限時).
- 三者之大小關係:一件在服務內至多約 2 ×(`queueTimeoutMs` + `wordTimeoutMs`),預設約 70 分鐘;兩者相加應小於 3 小時,否則仍在處理之作業夾可能被 6 小時之定期清理刪除.帶 `toc` 者可能等候兩次,用戶端之 `timeoutMs` 須大於兩次等候加轉檔時間:兩邊皆用預設值時(等候合計至多 600 秒,用戶端 600 秒)用戶端可能先逾時.
- 不另設路由之 `options.timeout.server`:每個階段都已有時限,總時限會在 Word 仍執行時先回覆,使名額與回覆脫節.
- 盤點:Grep `wordTimeoutMs` `src/rmApiServer.mjs`,程式碼內為讀取、`toc`、`optHtml2docx`、`settings` 共 4 行.
- 測試:`api-rmApiServerLimit`〈使用Word之時限〉;`api-rmApiServer`〈只轉交白名單鍵…〉(預設值).

### R-LIM-6 定期清理只刪本套件自己寫出之名稱與種類,失敗不影響服務(2026-12-25)

- 規則:工作資料夾內本套件寫出者只有兩類,命名之產生(`genJobName`、`genFpTmpl`)與辨認(`kindOfWorkName`)集中於 `src/utils.mjs` 同一處,他處不得自組或自判:

| 類別 | 名稱(全文相符) | 種類 | 1.0.90(含)以前之命名 |
|---|---|---|---|
| 作業夾 | `job_<16 個英數>` | 資料夾 | `job_<13 位毫秒時戳>_<1 至 6 個小寫英數>` |
| 暫存模板 | `tmpl_<數字>.<8 個英數>.docx`(wsemi `genTmpFilePath` 之格式) | 一般檔案 | `tmpl_<13 位毫秒時戳>_<1 至 6 個小寫英數>.docx` |

- `cleanWorkDir` 只刪名稱與種類皆符合且逾 `msAge` 者;作業夾之時間取其自身與其內各項目之最新者(`msNewest`),任一項讀不到時間者不刪;why:對既有之檔寫入不會更新所在資料夾之修改時間,只看資料夾會把使用中之作業夾當成逾時.名稱相符之連結依其自身之時間判定,只刪連結.其餘名稱不論多相近、放了多久,一律不動.個別項目刪不掉者(如被占用)略過而不拋錯,其後各項照常處理,該項留待其後之清理(其內已刪去部分內容者時間會更新,約再過 `msAge` 才刪);why:拋錯者會使服務不能啟動,其後各項也不清理.
- why:只比前綴會把使用者自己之檔案或整個資料夾(如 `tmpl_company.docx`)當成本套件所留而刪除,無法復原;產生與辨認分處兩地者,日後只改一邊即不再清除.
- 工作資料夾與模板資料夾本身可以是目錄連結:`cleanWorkDir` 與 `listTemplates` 之 `fsIsFolder` 給 `{ followLink: true }`.wsemi 之 `fsIsFolder` 預設不跟進連結,未給者整夾不清理、模板清單為空,而且沒有任何提示.
- `rmApiServer` 於啟動時與其後每小時各清理一次.啟動時失敗者拋錯而不能啟動;每小時之回調自行接住拋錯,記一則 `[w-md2docx rmApiServer] cleanup failed`(R-SEC-6),下一小時再試.why:計時器回調之拋錯無人接住,會結束整個行程.
- 改 `job_`、`tmpl_` 之命名或升 wsemi 而 `genID`、`genTmpFilePath` 之格式改變時,舊格式須併入 `kindOfWorkName`,舊版留下者才清得掉.
- `listTemplates` 只列檔案(`fsIsFile` 給 `{ followLink: true }`),列出者與可指定者為同一集合(2026-12-31,mx2009;測試:`api-rmApiServerTemplate`〈模板夾內…〉2 案).
- 盤點:Grep `job_|tmpl_` `src/`,產生與辨認只在 `utils.mjs` 之上述三個函數(`transErrAsset` 由訊息內之路徑找作業夾者除外);Grep `cleanWorkDir\(|genFpTmpl\(|genJobName\(` `src/`,呼叫處為 `rmApiServer.mjs` 之清理 2 處與暫存模板 1 處、`cvMdTo.mjs` 之作業夾 1 處;Grep `fsIsFolder\((dirWork|dirTemplates)` `src/`,2 處皆給 `followLink`.
- 測試:`unit-utils`〈cleanWorkDir〉(相近名稱之檔案與資料夾各一輪、種類不符、舊命名、產生與辨認互相釘住、工作夾為連結、個別項目暫時刪不掉、其內有新寫之檔、讀不到時間);`api-rmApiServerLimit`〈殘留之清理〉(啟動與每小時之接線、失敗後服務照常、工作夾與模板夾為連結).

### R-STOP-1 服務之停止可重複呼叫(2027-01-02)

- 規則:`rmApiServer` 回傳之 `stop` 於停止進行中、停止之事件處理函數內、停止完成後再呼叫者,皆得首次呼叫之同一個 Promise,不拋錯;經 `server.start()` 再次啟動者重新計.why:hapi 之 `server.stop()` 於停止進行中再呼叫會拋錯,而使用端之收尾常不只一處.
- 每小時之清理於首次呼叫 `stop` 時即停止.
- 盤點:Grep `server\.stop\(` `src/rmApiServer.mjs` 為 1 處(`stop` 內).
- 測試:`api-rmApiServer`〈stop:…〉.

## 三、破壞性變更紀錄

見 `README.md`〈Breaking changes〉(前輪:中介 html 不自足、內嵌圖之格式與尺寸、缺圖一律 reject 與 `allowMissingAssets` 移除、解析不到之圖 reject、`cvMdTo` 回傳自足 html、`checkDocxReady` 改 async 與 `getFpExe` 移除、硬上限之明確錯誤;md96:`toc.titleStyle` 預設改為中性之 `報告目錄標題`、原模板移除並改附中性 `temp.docx`,見 R-TPL-1;md1069:README 第 10~16 項,服務端與用戶端給了而無效之 opt 改拒、請求白名單、base64 嚴格、訊息不含值與 500 固定訊息、暫存檔與工作夾命名,見 R-SEC-1~4;md1080:README 第 17~21 項,服務端拒夾外資源引用、請求之 `keepWork` 忽略、selftest 固定訊息、日誌只含固定詞彙、settings 之權杖遮罩、用戶端拒帶帳密之網址、`cvMdToDocx` 之 opt 檢查、w-md2html 1.1.80,見 R-SEC-2、3、5、6;gm1531:README 第 25~46 項,請求改由關卡檢查、失敗之回覆形狀統一、受理與等候與使用 Word 之上限、紀錄之標籤與摘要、檔名與附檔標頭、缺圖改列於 `missing`、清理只刪本套件所寫出者、不處理範圍請求、用戶端顯示服務端文字前先遮罩並壓成單行、用戶端拒無效之寫出位置、目錄以改名取代原檔、`cvMdTo` 之 `out` 之警告文字,見 R-SEC-2、3、4、6、7,R-OUT-1 與 R-LIM-3~6;md1813:README 第 47~57 項,`fpOutDocx`、`fpOutHtml` 不得與輸入或彼此為同一檔、失敗時輸出位置維持原狀、圖清單之判讀、絕對路徑之圖不讀不夾帶、`templateName` 須恰為清單內之名稱、`health` 對非成功之回應 reject、資產名稱、`imgFdLimit` 之檢查、`data:` 之 SVG、正文頁碼為阿拉伯數字、編號前導零與目錄範圍,見 R-OUT-1~2、R-IMG-4~5、R-ASSET-1、R-NET-1、R-SEC-2、R-TPL-2、R-TOC-1;mx2009:README 第 58 項起,服務端拒收含外部關聯之模板、資產路徑照原字串、用戶端以 `name` 命名產出、設定物件只收一般物件、可用模板只列檔案、Word 只更新只用文件自身內容之欄位、`scanAssetPaths` 與 `readAssets` 為非同步、相對路徑於呼叫當時定案,見 R-SEC-8、R-ASSET-1、R-SEC-2、R-LIM-6、R-FIELD-1、R-IMG-4、R-CWD-1).

## 四、已知限制(不修,留待另案)

- 整個請求須於約 300 秒內送完(Node 之 `server.requestTimeout` 預設),逾時回 400;路由之 `payload.timeout: false` 只關掉 hapi 自己之本體時限,不延長此值.要更久者由使用端調整回傳之 `server.listener.requestTimeout`.
- (gm1531)JSON 本體之元素數沒有獨立上限,只受 `maxMb` 間接限制.
- (gm1531)使用 Word 逾時只結束轉檔器或 `powershell.exe`,由它啟動之 WINWORD 可能留下;本套件不結束它,由 `GET /api/health` 之 `winwordProcesses` 看出.
- (gm1531)缺圖之 `missing` 由訊息以 `, ` 切開,檔名本身含 `, ` 而有兩個以上缺圖時會多切一個.
- `logDetail: true` 時檔案系統錯誤之路徑由關卡遮為 `***`,轉檔器之失敗為字串,其中之路徑照舊可見.(2026-12-25 原載「輸出沒有 `kind`、`status`、`route`」→ w-serv-gate 1.0.7 起已有,見 R-SEC-6.)
- 輸出檔名以 120 個碼位為限(`toSafeName` 經 wsemi `sanitizeFileName`):一個碼位可佔兩個 UTF-16 單位,工作夾路徑較長而檔名多為此類字元時,docx 之全路徑可能超過 Word 可開啟之長度而轉檔失敗(未以 Word 實測);由多個碼位組成之表情符號與組合字元以多個計,放不下者整個略去(wsemi 1.9.133 起;先前可能於其間截斷).
- (gm1531)請求端離開後,其等候中之件照常開始或到期,不提前取消;服務停止時亦不清空佇列(佇列為整個行程共用).
- `cvMdTo`/服務回傳 docx 以 base64 置於 JSON,合計 ≤ 約 401,866,734 位元組;改串流/檔案回傳為另案.
- `rmApiClient` 夾帶資產/模板之請求端 JSON 受字串上限限制;資產單檔 > 2 GiB 時為通用錯誤.
- 內容非圖片但副檔名為 `.png` 之檔,Word 不報錯(w-html2docx 不偵測).
- (已解除)舊註記「w-md2html:同一行多個 `<img src="">` 擲 `size(s)!==2`;單引號/無引號 `src` 不處理」於 w-md2html 1.1.80 不再成立:2026-12-12 以 `cvMdTo` out=html 實測,同一行兩個 `<img>`(雙引號、單引號與無引號混用)與單引號、無引號 `src` 皆轉換成功,`imgFdLimit` 給 `true` 與否結果相同.
- 不帶 `pHYs` 且小於版心之 PNG 依 96 dpi 顯示(每像素 0.75 點),過去為 1 點;不補償(主控 2026-12-30 定案:與瀏覽器、Word 對無解析度資訊之圖之慣例相同).
- (2026-12-22 原載 → 改為)原載「w-html2docx 內建模板(未給 `fpInTemp`)有封面時 `toc: true` 被拒(`the cover section should have no footer`),範圍外未修」→ 改為已解除(R-TPL-2);原載之成因「內建模板含 even/default/first 之頁首頁尾」不成立:內建模板檔只有一個 default 頁尾,是轉出之 docx 帶 6 個參照、Word 存檔時替封面節補參照.
- (mt354,2026-12-22 實測,w-html2docx 1.0.109)`toc` 對下列模板形狀之行為,屬 Word 或模板本身之限制:①開啟奇偶頁不同者,Word 於重編頁碼之節前插入空白頁(印出之頁碼仍依序);無偶數頁頁尾者偶數頁不顯示頁碼;②模板無頁尾者各頁不顯示頁碼(`toc.warns` 有提示,目錄內之頁碼仍正確),本套件不自行加頁尾;③只有首頁專用(`first`)而無 `default` 頁首頁尾且設首頁不同者保留 `titlePg`,正文第 2 頁起無頁碼;④`partDraws` 只認直接格式之底線(定位字元、空白),由字元樣式或段落樣式帶入之底線不判定(Word 補上之封面部件無文字串,實測未見).
- 跨行程同時驅動 Word(兩個 node 行程各自呼叫 `cvMdToDocx`/`addDocxToc`,或其他程式同時以 COM 驅動 Word)不受本套件之佇列保護:`runExclusive` 只排同一行程.w-html2docx 之轉檔器現以 `DispatchEx` 每次另起實例,不連上執行中之 Word(舊版 1.0.51 以前會連上並於轉畢 `Quit`,使對方之文件被關).佇列屬各份套件自己:同一行程內載入兩份本套件(如他套件之 `node_modules` 內另有一份)者,兩份之佇列互不相通,同樣不受保護(2026-12-30 裁定列為已知限制,不處理).README〈Table of contents〉已寫明佇列限於同一行程內之同一份套件.
- (md1080)函式庫入口 `cvMdTo`、`cvMdToDocx` 預設不限定資源來源(相容修前;不受信任之 md 須給 `imgFdLimit`),見 R-SEC-5.
- (md1080)SVG 圖本身所含之外部引用不另檢(w-md2html 之 `imgFdLimit` 只判 md／html 之引用).2026-12-12 以真 Word 與本機記錄伺服器(哨兵檔為紅色 PNG)實測,`imgFdLimit` 為 `true`:①作業夾內之 SVG 檔(`![](a.svg)`)內之 `href`、`xlink:href`、檔案網址、相對跳出與 CSS `url()`,html 與 docx 兩路徑皆 0 次請求、未讀入哨兵;②md 內之 `data:image/svg+xml` SVG(內含 http 與 file 引用):作 `<img>` 於 out=html 原樣保留(`data:`)、0 次請求,於 out=docx 當時因 Word 無法解析而轉換失敗(2026-12-30 起改為 SVG 檔後轉換,R-IMG-5;其內含外部引用者即同①,未另以記錄伺服器重測);作 style 背景於 html 與 docx 皆 0 次請求;③`<style>` 元素與使用端之 `<link>` 由清理移除,style 屬性內之 `@import`、`image-set()` 等一律被 `imgFdLimit` 拒絕,故 `data:text/css` 無可載入之入口(此項為依 w-md2html 行為之推論,未以 `data:text/css` 逐一實測).探測腳本為一次性,未入專案.
- (2026-12-30 原載 → 改為)原載「請求上傳之模板所含之外部關聯不檢查」→ 改為服務端拒收(超連結除外),見 R-SEC-8.該檢查只看關聯,不看模板其餘內容.
- w-md2html 於圖表編號對不上時以 `console.log` 印一行 `warning: N reference(s) match no figure/table name`,只有筆數,不含 md 之文字(1.1.96 實測;1.1.80 曾連同 `{…}` 原文印出,該敘述已過時).不受 `logDetail`／`funLog` 控制;w-md2html 另有 `funLog` 選項可接管並取得原文,本套件不轉接(R-SEC-6 之範圍為本套件自身之輸出).
- 產物內不可更新之欄位(如 `FILENAME`、`AUTHOR`)存於檔內之文字為模板或 md 原有者,由 Word 更新該欄位時才換成實際值(R-FIELD-1).不經 Word 直接讀取 docx 內容之程式看到的是原有之文字.
- 結構讀不出之本機模板(不是 zip、XML 不合格式)照原檔交由 Word 判定(w-html2docx 之 R-FIELD-03),其內之欄位不經 R-FIELD-1 處理;服務端夾帶者已拒收(R-SEC-8).
