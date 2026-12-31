# 規則帳本:驅動 Word 之方式與模板

## 一、規則(以規則為單位,非以缺陷站點為單位)

### R-AV-1 不以獨立腳本檔驅動 Word(Gitea #53,2026-11-02 由「隔離訊息」改為「不落地」)

- 規則:`addDocxToc` 以 Windows PowerShell 5.1(`powershell.exe`,Windows 內建)經 COM 驅動 Word 更新欄位,腳本以 `-NoProfile -NonInteractive -EncodedCommand <UTF-16LE base64>` 帶於命令列,**不寫成任何腳本檔**(.ps1、.vbs、暫存腳本皆無);原因:獨立之 `updateDocxToc.vbs` 曾被 Microsoft Defender 以機器學習誤判為 `Trojan:Script/ObfusScript.A!ml`(任何程式一讀取即隔離),且 VBScript 已公告淘汰.
  - 路徑不拼進腳本字串:由環境變數 `W_MD2DOCX_SRC`、`W_MD2DOCX_DST` 帶入(`execPs` 以 wsemi `execProcess` 之 `opt.env` 逐次給,只作用於該次子行程;不寫 `process.env`〔2026-12-30 md1813〕:整個行程共用,行程內另有一份本套件或同時執行兩次者會互相覆蓋;`-EncodedCommand` 之後不可再接引數,實測會被拒);含空白、中文與 `&^%!;,='` `` ` `` `$"` 之路徑原樣通過.
  - 輸出格式、離開碼、訊息字頭與舊 vbs 相同:成功 `toc=<n> tof=<n> pages=<n>` + `ok`、離開碼 0;失敗 `error: <原因>`、離開碼 1,字頭 `cannot start Microsoft Word: `/`open failed: `/`update failed: `/`save failed: `(另存失敗時統計行在前);缺環境變數為用法錯誤、離開碼 2.原因文字之換行折為空格(舊 vbs 保留換行).
  - 各階段 try/catch 分段(對應 `On Error Resume Next` 與分段檢查);失敗先印錯誤、再關閉文件與 Word;`$word.Quit([ref]0)`、`$doc.Close([ref]0)` **須 `[ref]`**(實測 `Quit(0)` 擲「引數應該是 PSReference」,被收尾 `catch {}` 吞掉,WINWORD 每次殘留一個);`$ProgressPreference` 置首行(否則 stderr 被導向時先輸出 CLIXML 進度);stdout 設 UTF-8,`execProcess` 以 `codeCmd: 'auto'`(stdout UTF-8、stderr 系統字碼頁各自判定);`fromClixml` 還原未捕捉例外之 CLIXML.
  - src 與打包不含 .vbs/.ps1;腳本僅含 ASCII;編碼後命令列 5,384 字元(上限 32,767).
- 盤點:Grep `cscript|wscript|\.vbs|\.ps1|powershell` `src/`、`test/`;`src/`、`test/` 無 .vbs/.ps1.
- 盤點(環境變數):Grep `process\.env` `src/`,只有讀取(`rmApiClient.mjs` 之 `readEnv`),沒有寫入.
- 站點全集:`src/addDocxToc.mjs` 之 `psScript`、`execPs`、`runWord`——全套件驅動 Word 之腳本僅此一處.測試資產 `test/tools/figurePages.mjs`(量測圖名頁碼,`imgFixture.mjs` 取用)同法以 `execPs` 執行,全套件沒有獨立之 .vbs、.ps1(2026-12-31,mx2009;原為 `figurePages.vbs`).
- 判準:`src/` 無 .vbs/.ps1、原始碼不呼叫 cscript/wscript、`package.json` 不提 .vbs;執行前後系統暫存夾與套件目錄無新增 .ps1;成功與各階段失敗後無本次新啟動之 WINWORD.
- 測試:`test/unit-addDocxToc.test.mjs`(腳本 ASCII/不含路徑/命令列長度、無腳本檔、`fromClixml`、`execPs` 環境變數原樣帶入而 `process.env` 不變、離開碼/未捕捉例外/逾時、用法錯誤與 Word 無法啟動之字頭)、`test/unit-cvMdToDocx.test.mjs`(〈addDocxToc Word更新〉無 .ps1 落地與暫存檔清除〔md407 自 `unit-addDocxToc` 移入,R-TEST-1〕;〈Word更新腳本(PowerShell)〉真 Word:成功/open/update/save 各字頭與無 WINWORD 殘留;〈powershell.exe無法啟動〉;〈README之TOC節〉).
- 不做/限制:受限語言模式(Constrained Language Mode,AppLocker/WDAC)下 `New-Object -ComObject` 被禁,無法以此法驅動 Word(模擬實測 `Cannot create type`);逾時時 `powershell.exe` 樹被結束而 COM 啟動之 WINWORD 不在其中,可能殘留(與舊 cscript 作法相同).
- 作業守則:不再有須避讀之 .vbs.

### R-FIELD-1 Word 只更新只用文件自身內容之欄位,其餘保有原文字(2026-12-31 檔名欄位;2027-01-01 擴為全部欄位,mx2009)

- 規則:以允許清單判定,清單為 `src/docxFields.mjs` 之 `namesFree`(`INFO`、`DOCPROPERTY` 另看參數,`propsFree`);不在清單內、不認得、讀不出者一律不更新.四類:`free` 可更新;`keep` 保有原文字(會帶出執行主機或暫存檔之資料者,與合併列印、表單、巨集、條碼、書目、增益集等);`load` 讀別的檔案、連線或詢問;`odd` 不認得或讀不出.清單依 ECMA-376 Part 1 §17.16.5 之欄位與 Word 之欄位清單;新增可更新者須先確認其不讀外部、不詢問、不顯示主機資料.
- 處理之時機為交給 Word 之前,兩階段各一次:①`cvMdToDocx` 之轉檔(模板與中介 html);②`addDocxToc` 之更新(`lockFields`、`unlockFields`).不在 Word 內處理:Word 於開檔時即可能更新欄位.
  - docx 端(`lockFields`):`free` 以外者加鎖定(`w:fldLock`),`load` 與 `odd` 另於各段代碼前加記號,使 Word 不當成任何一種欄位;Word 存檔後解除鎖定、移除記號(`unlockFields`;存檔時記號可能被拆到兩段文字,故於各段相接後查找),日後於 Word 內可照常更新.原已鎖定者維持鎖定.
  - html 端(`src/htmlFields.mjs` 之 `markHtmlFields`):md 可經 html 之 style 宣告欄位(`mso-element`、`mso-field-code`),於 `free` 以外者之代碼前加記號;寫法無法確定者移除該屬性值.須於 html 端處理:有些欄位於匯入時即更新,待產出 docx 後已來不及.可更新者完全不動.
  - 沒有 `free` 以外之欄位者,交給 Word 之模板、html 與轉出之 docx 皆不另改寫.模板之更新標示(`w:dirty`、`w:updateFields`)不移除:移除會使可更新之欄位之結果與過去不同,而不可更新者已不受其影響.
- 限定資源來源者(`opt.imgFdLimit` 或 `optMd2html.imgFdLimit` 有給;服務端必給):轉出之 docx 另以 `dropFields` 移除 `load` 與 `odd` 之欄位而保留其文字,不論來自模板或 md.`keep` 者保留(文字為原文字).
- 轉出之 docx 讀不出者(須還原或移除時才讀取)以 `Failed to convert html to docx: can not restore the fields: …` 失敗,服務端之 `kind` 為 `html2docxFailed`.故服務端各案之假產物須為可讀之 docx(`FAKE_HTML2DOCX_ZIP`).
- 元素與屬性以命名空間辨認(`scanFields`;WordprocessingML 之過渡與嚴格兩種命名),前綴不拘;不屬於該命名空間者不是欄位,位於代碼區內者使該欄位成為讀不出;同名屬性不只一個者拋錯.加鎖定時採用該標籤可用之前綴.
- 名稱之認定(`kindOf`):不分大小寫,其後須為空白、引號、反斜線或結尾;分散於多段文字者相接後判定.下列一律視為讀不出:名稱由其他欄位組成、其前或其中有文字以外之內容、含已刪除之修訂、各段文字之隱藏設定不一致、欄位沒有結束.其他欄位之內者各自判定.本文、頁首、頁尾、註腳、文字方塊等全部部件皆處理.
- 站點全集:`src/cvMdToDocx.mjs`(模板 1 處、html 1 處、轉出後 1 處);`src/addDocxToc.mjs`(1 處);服務端夾帶之模板另以 `hasBannedFields` 拒收(R-SEC-8).盤點:Grep `lockFields\(|unlockFields\(|dropFields\(|markHtmlFields\(|hasBannedFields\(` `src/`;新增交給 Word 之內容者須套用.
- 測試:`unit-docxFields`(名稱之各種寫法、命名空間、清單、巢狀、鎖定與解除逐字還原、移除、上限)、`unit-htmlFields`(宣告之各種寫法、可更新者不變、耗時)、`unit-cvMdToDocxFields`(假轉檔器:暫存模板與 html、還原、限定來源、失敗路徑)、`unit-addDocxToc`(交給 Word 者為鎖定)、`unit-cvMdToDocx`〈檔名欄位…〉〈模板與md所帶之…欄位〉(真 Word).

### R-TPL-1 隨套件附帶之模板與預設樣式名稱須中性,且經真 Word 驗證不被更名(Gitea #96,2026-11-07)

- 規則:
  1. `src/templates/` 只附中性模板 `temp.docx`:樣式名稱不帶業主、計畫或其簡稱(README〈Templates〉之表為其清單),樣式 id 前綴為 `Rpt`,文件屬性之作者/最後修改者/套用範本名稱皆空,無附加模板(`attachedTemplate`)與其外部連結.不附任何帶業主樣式之模板(原模板已於本輪移除,需要舊外觀之使用端自備模板並給 `fpInTemp` 與 `titleStyle`);`rmApiServer` 之 `templateDef` 預設 `temp.docx`.
  2. 預設樣式名稱皆為中性:`toc.titleStyle`=`報告目錄標題`、`toc.headStyles`=`['章標題','節標題','小節標題']`;其名稱出現在產出 docx 之樣式清單.
  3. 樣式名稱不得為 Word 內建樣式之本地化名稱:繁體中文版 Word 以「目錄標題」為內建樣式 TOC Heading 之本地化名稱,自訂樣式同名時於轉檔時被更名為「目錄標題1」(2026-11-07 Word 16 實測),使模板自有之樣式不被沿用(`idOf` 找不到),另建者於另存時亦被更名(「目錄標題2」).故預設名稱不用「目錄標題」;更動預設名稱或模板樣式名稱時,須以真 Word 確認轉檔後仍為原名(模板全部樣式名稱經 Word 轉檔後皆保留,28 個報告樣式中僅「目錄標題」曾被更名).
  4. 無舊名相容:模板只有舊名樣式而未給 `titleStyle` 者,三目錄標題改用新建之置中粗體樣式(README〈Breaking changes〉8、9).
- 排版不變:`temp.docx` 與原模板之差異僅為樣式名稱、樣式 id 前綴、`settings.xml` 之 `attachedTemplate` 與其 rels、`docProps` 之作者/最後修改者/範本名稱;其餘部件逐位元組相同,`styles.xml`/`numbering.xml`/`document.xml` 將對照表反向套回後與原模板逐字相同(2026-11-07 驗證,腳本不入 repo,因原模板已移除而不能重跑);以真 Word 對同一 md(封面、2 層標題、圖、表、`toc`、`keepCaption`)用原模板與 `temp.docx` 各轉一次(`titleStyle` 各用其自有之目錄標題樣式):`toc` 回傳(項目數、頁數 6、`levels`、`lists`)相同、圖尺寸相同、全部 `sectPr`(頁面、邊界、行格線、頁碼)相同,`document.xml` 將 pStyle/rStyle/tblStyle 之 id 換為樣式名稱、新名反向還原後逐字相同(25,103 字元;Word 另存會自行重編部分樣式 id 如 `Rpt11`→`aff2`,故不以 id 比對).
- 盤點:Grep `titleStyle|headStyles` `src/`;`ls src/templates`(只有 `temp.docx`);Grep 模板外之 `\.docx` 範例路徑(`README.md`、`g.mjs`、`src/` JSDoc、`test/`)皆為 `temp.docx`.
- 站點全集:`src/docxToc.mjs:17`(`tocDef.titleStyle`)、`:20`(`headStyles`)、`:349-355`(模板無該樣式時另建並於呼叫端指定時提示)、`src/addDocxToc.mjs:170`(JSDoc)、`src/rmApiServer.mjs:108,160`(`templateDef`)、`src/cvMdToDocx.mjs:47,112`(舉例)、`README.md`(範例、〈Templates〉、〈Breaking changes〉8、9)、`g.mjs:12`.
- 測試:`test/unit-docxToc.test.mjs`〈未給titleStyle(temp.docx與內建模板)〉〈模板只有舊名樣式…〉〈temp.docx(本套件所附之中性模板)〉(自訂段落樣式清單、樣式 id 前綴、參照皆有對應、文件屬性與附加模板為空、A4/邊界/行格線、預設名稱不為「目錄標題」);`test/unit-cvMdToDocx.test.mjs`〈toc:true且未給titleStyle(temp.docx)〉〈…(模板只有舊名樣式)〉(真 Word:三目錄標題之樣式名稱、模板全部樣式名稱經轉檔後原名保留、樣式 id 前綴;衍生模板於 `test/_tmp`);`test/api-rmApiServer.test.mjs`、`test/api-rmApiClient.test.mjs`(模板清單只有 `temp.docx`).
- 限制(2026-12-22 原載 → 改為):原載「w-html2docx 內建模板含頁首頁尾,其上 `toc: true` 於真 Word 被拒,範圍外未修」→ 改為已解除(R-TPL-2);本條之樣式名稱案仍以 `temp.docx` 與其衍生模板驗(內建模板無報告樣式).

### R-TPL-2 不論模板之頁首頁尾形狀,封面頁不顯示頁首頁尾與頁碼,目錄自 I、正文自 1(mt354,2026-12-22)

- 規則(`src/docxToc.mjs`):
  1. `checkDocxToc` 對封面節之每一個 `headerReference`/`footerReference` 依**所指部件是否畫出東西**判定(`partDraws`:文字、刪除文字、欄位、圖形、物件、符號、表格、altChunk、mc:AlternateContent、oMath、直接格式之底線定位字元或空白、編號、段落框線、底色;段落屬性依直接格式 → 段落樣式鏈〔沿 basedOn 至多追 20 層祖先,同大綱階層之上限,防循環〕→ 文件預設),不以有無參照判定;部件查無、外部目標或無 r:id 者視為不符.Word 存檔時會自行替封面節補參照(實測:w-html2docx 內建模板轉出者 6 個參照,所指為空段落部件).
  2. 正文節(最後分節)之 `titlePg` 於原分節有 `default` 之頁首或頁尾參照時移除(首頁不同原為封面而設);只有首頁專用者保留.正文節之 `w:pgNumType` 一律換成 `<w:pgNumType w:start="1"/>`,即頁碼為阿拉伯數字自 1 起,不沿用模板所設之格式(2026-12-30 md1813);`pageNumbers: false` 與未開 `toc` 者不動.
  3. 有封面、原分節有頁首頁尾參照、且 `header` 或 `footer` 樣式(含 basedOn、文件預設)畫框線/底色/編號時,`prepDocxToc` 給封面節 6 個參照指向兩個空白部件(`word/header_wmdcover.xml`、`footer_wmdcover.xml`,段落明示 nil 框線);其餘情形(含 `temp.docx`)不加任何部件,輸出逐位元組同改前.
- 站點全集:`src/docxToc.mjs` 之 `styleInfo`(`chainOf`)、`pDraws`、`partDraws`、`relPart`、`addBlankHf`、`prepDocxToc`(pageNumbers 分支)、`checkDocxToc`(分節核對).
- 測試:`test/unit-docxToc.test.mjs`〈封面節之頁首頁尾與首頁不同〉(部件各種畫法、樣式鏈、無法解析、titlePg、空白部件);`test/unit-cvMdToDocx.test.mjs`〈封面無頁首頁尾與頁碼〉(真 Word+pdftotext 逐頁取字:內建模板、內建模板 header 樣式框線、titlePg、奇偶頁、無頁首頁尾;衍生模板以 `test/tools/hfFixture.mjs`,版面以 `test/tools/wordPdf.mjs`).正文頁碼格式:`unit-docxToc`〈模板之頁碼格式非阿拉伯數字者…〉.

### R-TOC-1 三個目錄之範圍,與圖名表名編號之格式(2026-12-30,md1813)

- 規則:
  1. 文件內有任何不列入預期清單之圖名表名(在正文第一個標題之前者,如封面內之表名)或有前置章節時,章節、圖、表三個目錄欄位皆以書籤 `_WMdTocBody` 限定於正文;判準為「文件內之圖名表名數與正文內者不同」,不以有無前置章節判斷.why:欄位未限定時,Word 會把正文之前者一併收入,更新後之核對即失敗而整份不產出.
  2. 圖名表名之編號換成 `SEQ` 欄位時,編號有前導零者(`圖01`)格式為 `\# "00"`(零之個數即原編號之位數),其餘為 `\* ARABIC`;why:一律用 `\* ARABIC` 者更新後成為 `圖1`,與原文不同.
  3. 編號為全形數字、或其後非空白者不視為圖名表名,列入 `warns` 之提示,不得不提示即略過.
- 既有前提不變:同一標籤之編號於整份文件(含正文之前者)須自 1 起連續.
- 站點全集:`src/docxToc.mjs` 之 `prepDocxToc`(`bookmark`)、`toSeq`;`src/docxKeep.mjs` 之 `findCaptions`、`warnCapsLike`(`keepCaption` 與 `toc` 共用).
- 測試:`unit-docxToc`〈封面有圖名或表名而無前置章節…〉〈編號有前導零者…〉〈編號為全形數字者…〉;`unit-docxKeep`(全形數字之提示);`unit-cvMdToDocx`〈封面有表名而無前置章節: …〉(真 Word:表目錄只收正文之表名、`圖01` 更新後維持原樣).
