# w-md2docx
A tool for Markdown to Docx.

![language](https://img.shields.io/badge/language-JavaScript-orange.svg) 
[![npm version](http://img.shields.io/npm/v/w-md2docx.svg?style=flat)](https://npmjs.org/package/w-md2docx) 
[![license](https://img.shields.io/npm/l/w-md2docx.svg?style=flat)](https://npmjs.org/package/w-md2docx) 
[![npm download](https://img.shields.io/npm/dt/w-md2docx.svg)](https://npmjs.org/package/w-md2docx) 
[![npm download](https://img.shields.io/npm/dm/w-md2docx.svg)](https://npmjs.org/package/w-md2docx) 
[![jsdelivr download](https://img.shields.io/jsdelivr/npm/hm/w-md2docx.svg)](https://www.jsdelivr.com/package/npm/w-md2docx)

## 定位
把Markdown轉為Word文件之工具,含目錄與遠端轉檔服務

## 何時用 / 不適用
- 適用:把含本機圖片之 Markdown 報告轉成 docx(圖片內嵌),可套用 docx 模板
- 適用:加章節目錄、圖目錄、表目錄並重編頁碼(`toc`),或使圖名、表名與其圖、表同頁(`keepCaption`)
- 適用:沒有 Word 之機器,以 `rmApiClient`(`cvMdTo`、`health`)呼叫部署於有 Word 之 Windows 上之 `rmApiServer` 轉檔
- 不適用:執行轉檔之機器(含服務端)非 Windows,或未安裝 Microsoft Word
- 不適用:只需 html 請用 w-md2html;html 轉 docx 請用 w-html2docx;以模板套印資料產出 docx 請用 w-tmper-docx

## API 一覽
<!-- wpt:api:start files=WMd2docx.mjs -->

| 名稱 | 參數 | 說明 |
| --- | --- | --- |
| WMd2docx.cvMdToDocx | fpInMd, fpOutDocx, [opt], [opt.imgFdLimit], [opt.fpInTemp], [opt.fpOutHtml], [opt.optMd2html], [opt.optHtml2docx], [opt.keepCaption], [opt.toc], [opt.queueTimeoutMs] | Markdown檔轉Docx檔 |
| WMd2docx.cvMdTo | [opt], [opt.md], [opt.mdBase64], [opt.name], [opt.out], [opt.assets], [opt.dirWork], [opt.fpInTemp], [opt.imgFdLimit], [opt.optMd2html], [opt.optHtml2docx], [opt.keepWork], [opt.keepCaption], [opt.toc], [opt.queueTimeoutMs] | Markdown內容轉Html與Docx內容 |
| WMd2docx.addDocxToc | fpDocx, [opt], [opt.labels], [opt.titles], [opt.frontHeadings], [opt.maxLevels], [opt.titleStyle], [opt.headStyles], [opt.pageNumbers], [opt.keepLines], [opt.keepWithObject], [opt.replaceTocStyles], [opt.timeoutMs], [opt.queueTimeoutMs] | 於docx添加章節目錄、圖目錄、表目錄並重編頁碼 |
| WMd2docx.rmApiServer | [opt], [opt.port], [opt.host], [opt.token], [opt.maxMb], [opt.dirTemplates], [opt.dirWork], [opt.templateDef], [opt.autoStart], [opt.keepWork], [opt.maxQueue], [opt.queueTimeoutMs], [opt.wordTimeoutMs], [opt.logDetail], [opt.funLog] | 建立並啟動Markdown轉Html/Docx之API服務 |

<!-- wpt:api:end -->

## Core
> `w-md2docx` is based on `w-md2html` (Markdown to Html) and `w-html2docx` (Html to Docx via `win32com` of `Microsoft Word`), so the docx conversion only runs in `Windows` with `Microsoft Word` installed.

> The converter `htmlToDocx.exe` is not part of the npm package of `w-html2docx`: on the first docx conversion `w-html2docx` downloads it, verifies its SHA-256 and keeps it in its cache (`bin-cache/` in the package folder, or the folder given by `W_BIN_CACHE`), independent of the current working directory. A machine without network access needs `W_BIN_MIRROR` / `W_BIN_OFFLINE`, or `WHtml2docx.ensureBins()` called beforehand, see the section 外部執行檔 of the README of `w-html2docx`; a failure there rejects with an error code such as `[E_OFFLINE_MISSING]`. Only the default template of `w-html2docx` is still looked up from the current working directory: run your program from the project root that contains `node_modules/w-html2docx`, or give `fpInTemp`.

It provides five entries:
- `cvMdToDocx`: convert a Markdown file to a Docx file.
- `cvMdTo`: convert Markdown content (with attached assets) to Html/Docx content in base64.
- `addDocxToc`: add a table of contents, a table of figures and a table of tables to a docx, and renumber its pages.
- `rmApiServer`: a hapi service (`GET /api/health`, `GET /api/selftest`, `POST /api/convert`) that wraps `cvMdTo`, so machines without Word can convert through it.
- `rmApiClient`: a client for `rmApiServer`, reading a local Markdown file with its images and writing back the converted files.

## Installation

### Using npm(ES6 module):
```alias
npm i w-md2docx
```

#### Example:
> **Link:** [[dev source code](https://github.com/yuda-lyu/w-md2docx/blob/master/g.mjs)]
```alias
import w from 'wsemi'
import WMd2docx from './src/WMd2docx.mjs'
//import WMd2docx from 'w-md2docx/src/WMd2docx.mjs'
//import WMd2docx from 'w-md2docx'


async function test() {

    let fpIn = `./test/report.md`
    let fpOut = `./test/report.docx`
    let opt = {
        fpInTemp: './src/templates/temp.docx', //docx模板, 未給則用w-html2docx內建模板
        optMd2html: {
            imgWidthMax: '500px',
        },
        optHtml2docx: {
            imgRatioWidthMax: 0.5,
        },
    }

    let r = await WMd2docx.cvMdToDocx(fpIn, fpOut, opt)
    console.log(r)
    // => { fpOutDocx: '...\\test\\report.docx', sizeDocx: 40960, sizeHtml: 61785, ms: 6532 }

    w.fsDeleteFile(fpOut)

}
test()
    .catch((err) => {
        console.log('catch', err)
    })
```

#### API service and client:
```alias
import WMd2docx from 'w-md2docx/src/WMd2docx.mjs'

let token = process.env.WMD2DOCX_TOKEN
if (!token) {
    throw new Error('WMD2DOCX_TOKEN is not set') //without a token the service does not verify requests
}

//server (Windows with Microsoft Word)
let { server } = await WMd2docx.rmApiServer({ port: 22000, token })
console.log(`listening on ${server.info.uri}`)

//client (any machine), with the same token
let r = await WMd2docx.rmApiClient.cvMdTo({
    host: '127.0.0.1',
    port: 22000,
    token,
    fpInMd: './test/report.md',
    fpOutDocx: './test/report.docx',
})
console.log(r)
// => { ms: 6532, nAssets: 1, template: 'default', docx: { fp: '...', size: 40960 } }
```

> When `token` is not given, the service does not verify requests and anyone who can connect can use it. An environment variable that is not set is `undefined`, which counts as not given, so check that it has a value before passing it, as above.

#### Security and input checks of the service and the client:
> The messages of the checks below name the option and what it must be, never the value given (a token, a path or a URL is not echoed).

- `token` of `rmApiServer`: `undefined`, `null` or `''` turns the verification off, and one warning is printed at the start (`[w-md2docx rmApiServer] no verification is set, …`; with `funLog` it goes there instead). Leading and trailing spaces are removed. A token that is not a string, or only whitespace, rejects with `invalid opt.token: must be an empty string or a string that is not only whitespace`, and one with spaces, with characters outside visible ASCII or longer than 4096 characters rejects with `createServGate: invalid opt.token: must be a string of 1 to 4096 visible ASCII characters without spaces`. With a token, `/api/health`, `/api/selftest` and `/api/convert` require it in the `x-api-token` header; it is checked before the body is read, and the time taken does not depend on how many characters match. `GET /` is public. Browsers may call the service from any origin.
- The other options of `rmApiServer` reject before anything is started or created when they are given but invalid: `port` (an integer from 0 to 65535, 0 lets the system choose), `host` (a non-empty string, default `0.0.0.0`), `dirWork` (a path without NUL, `''` for the default). An `opt` that is not a plain object rejects with `invalid opt: must be a readable object`. `maxMb` must be a positive number up to 8589934591 (so that the limit in bytes stays a safe integer), otherwise 256 is used.
- Three limits keep a single service from being filled up by many or large requests. An invalid value gives the default, not "no limit":

| Option of `rmApiServer` | Default | Limits | When exceeded |
|---|---|---|---|
| `maxQueue` | 20 | the conversions accepted besides the one in progress (html and the self test count too; 0 accepts one at a time) | 503 `too many conversions are waiting` as soon as the body of the request has arrived; a self test reads the state of the machine first, which can take up to about 8 seconds |
| `queueTimeoutMs` | 300000 | each wait for Word, which converts one document at a time | 503 `the conversion did not start in time`, and the conversion is not run |
| `wordTimeoutMs` | 1800000 | each use of Word (the conversion, and the update of the tables of contents); a request can not change it | 500; the next conversions go on. The `WINWORD` process may remain, see `winwordProcesses` of `GET /api/health` |

- Every accepted conversion keeps its request in memory, up to `1 + maxQueue` of them, so lower `maxQueue` when you raise `maxMb`. `maxQueue` counts accepted conversions only: requests that are still uploading are not counted, and their bodies take memory too. When many clients upload at the same time, lower `maxMb` or limit the number of connections at a proxy in front of the service. Keep `queueTimeoutMs` plus `wordTimeoutMs` under 3 hours, because the service removes its job folders older than 6 hours. A request with `toc` may wait twice, so `timeoutMs` of the client must be greater than two waits plus the conversion; with the defaults of both sides, the client may time out first. `GET /api/health` shows `pending` (the conversions of this service that are not finished), `maxQueue` and `queue` (the Word queue of the whole process).
- At the start and then every hour, the service removes what it left in `dirWork` more than 6 hours ago: folders named `job_<16 letters or digits>` and files named `tmpl_<digits>.<8 letters or digits>.docx`, and the names used up to `1.0.90` (`job_<13 digits>_<1 to 6 lowercase letters or digits>`, and the same after `tmpl_` with `.docx`). The whole name and the kind (folder or file) must match; anything else in `dirWork` is never removed, however similar its name is. When the cleanup at the start fails, the service does not start; when a later one fails, it is logged (see below) and tried again an hour later. `dirWork` and `dirTemplates` may themselves be links to folders.
- `optMd2html` and `optHtml2docx` of `POST /api/convert` only pass the layout keys listed at the head of `src/utils.mjs` (`keysMd2htmlReq`, `keysHtml2docxReq`, each key with its reason). Any other key is ignored without an error:

| Request key | Passed keys | Ignored keys and why |
|---|---|---|
| `optMd2html` | `linkBlank`, `tableHorizontalAlignmentCenter`, `tableBorderColor`, `fontFamilies`, `fontSizeUnit`, `fontSizeScale`, `fontSizeDef`, `fontSizeH1` … `fontSizeH6`, `fontSizeP`, `fontSizeTab`, `fontSizeCode`, `textAlignH1` … `textAlignH6`, `imgWidthMax` | `htmlTemp` (the html shell handed to Word, which may refer to local or network resources), `imgConvertToBase64` (decided by the service), `funProcFpOut`, `funWalkTokens`, `mergeStyle` (functions or internal keys), and keys not listed |
| `optHtml2docx` | `fontFamilies`, `imgRatioWidthMax`, `imgRatioHeightMax`, `imgHeightReserveLines` | `fpInTemp` (a path on the service, templates are given by `templateName` or `templateBase64`), `timeout`, `saveRetryCount`, `saveRetryInterval` (how long Word may be used is decided by the service, see `wordTimeoutMs`), and keys not listed |

- `mdBase64`, `templateBase64` (or `template.base64`) and `assets[i].base64` must be base64 without spaces or line breaks, otherwise 400. `templateBase64` (`template.base64`) and `assets[i].base64` may start with a `data:<type>;base64,` prefix, in any letter case and with or without parameters after the type (`data:image/png;name=a.png;base64,`); `mdBase64` may not. `assets[i].path` must be the path as `md` writes it (a space at its beginning is part of the name): a relative path inside the work folder, without a name that Windows reserves (such as `con`) or that ends with a period or a space, and one that can be written as a file; otherwise 400. The names follow the rules of Windows on every system: a file or folder name with a control character or one of `< > : " | ? *` is refused too. Every asset is checked before any of them is written.
- `templateName` must be exactly one of the names listed by `GET /api/health` (`templates`), otherwise 400, also when a template is given with the request. `undefined`, `null` and `''` count as not given and use `templateDef`. The list holds the files of `dirTemplates` whose names end with `.docx` (also links to files); a folder with such a name is not listed.
- A template given with a request (`templateBase64` or `template.base64`) must not refer to anything outside the file. One with an external relationship other than a hyperlink, such as a linked picture or an attached template, returns 400 with `invalid templateBase64: must not contain external relationships other than hyperlinks` (or `invalid template.base64: …`), whatever `out` is. One that imports another document (`altChunk`) returns 400 with `invalid templateBase64: must not contain imported documents (altChunk)`, and one with a field that reads another file, connects or asks the user, or with a field that is not known, returns 400 with `invalid templateBase64: must not contain fields that read files, connect or ask, or that are not recognized`. Nothing is written, Word is not started, and the message does not hold the address or the code of the field. A template that can not be read as a docx gives the 500 of a failed conversion, also without starting Word; with `out: 'html'` no template is used, so such a template is ignored. The templates in `dirTemplates`, and `fpInTemp` of `cvMdToDocx` and `cvMdTo` called directly, are not checked.
- The `md` of a request may only load the pictures given in `assets`, `data:` URIs and anchors (`#…`). A picture given by an absolute path, a UNC path, a relative path leaving the work folder, a URL (also `//…`) or `file:`, and any other loadable reference to anything but `data:` (`srcset`, audio or video, `href` of svg, `background`, `url()` in a `style` attribute), returns 400 with `invalid md: must not reference resources outside the working folder (images must be files given in assets or data URIs, other resources only data URIs)`. The file is not read, nothing is connected to and Word is not started. Links (`<a href>`) are not limited. The check is the `imgFdLimit` of `w-md2html`; `cvMdToDocx` and `cvMdTo` called directly do not limit by default, give `imgFdLimit: true` (the folder of the Markdown file, or the job folder) or a folder when the Markdown comes from an untrusted source.
- What the limit does not cover: the content of a picture file given in `assets` (an SVG may name other resources inside itself; with Word and a recording local server such references were not loaded, see `sgud/rule/rulebook_limit.md`). The check of a template given with a request reads its relationships and its fields, not the rest of its content, so for clients you do not trust leave the choice to `templateName`.
- With `imgFdLimit` (always on in the service, also when given in `optMd2html`) the docx keeps no field that reads another file, connects or asks the user, and no field that is not known, whether it comes from the Markdown or the template. Their text stays. Other fields are described under Fields below.
- `w-md2html` prints one line `warning: N reference(s) match no figure/table name` through `console.log`, with the number only and no text of the Markdown; `logDetail` and `funLog` do not control this line.
- `optMd2html`, `optHtml2docx`, `keepCaption` and `toc` of `cvMdToDocx`, `cvMdTo` and `rmApiClient.cvMdTo` must be plain objects (`{…}`, or made with `Object.create(null)`); the last two may also be `true`. An instance of a class and an object with a prototype of its own are invalid like any other wrong type: the default is used, with a warning when `debug` is `true`. The settings are copied when the function is called, the nested ones too, so changing them afterwards does not affect that conversion.
- `keepWork` and `keepTmp` of a request are ignored. The work folder of every job is removed unless the service was created with `keepWork: true` (for debugging).
- Every failure of a request that reaches the service is answered with `{ success: false, error }`. A failed `GET /api/selftest` also has `ms` and `env`, and a missing picture also has `missing`. A request that is not valid HTTP, an HTTP/1.1 request without a `Host` header, headers that are too long and an unknown value of `Expect` do not reach it: Node answers them itself with 400 or 417, without a JSON body, and they are not logged. `Range` is ignored, an answer is always complete. Use the status to tell the failures apart:

| Status | `error` | When |
|---|---|---|
| 400 | the message of the check, such as `md is empty: …` or `invalid …` | invalid input |
| 400 | `bad request` | the body is not valid JSON or its compression is broken, the `Cookie` header is malformed (checked before the token), or the request target has no path |
| 401 | `unauthorized` | the token is missing or wrong |
| 403 | `forbidden host` | the request target is a full URL whose host is not the one of the `Host` header, or the `Host` header is repeated or malformed |
| 403 | `forbidden` | a route added to the running server without `server.app.gate.route` |
| 404 | `not found` | an unknown path, or a method the path does not have, with or without a token |
| 413 | `payload too large` | the body is larger than `maxMb` |
| 415 | `unsupported media type` | the body is not `application/json` |
| 500 | `Failed to convert: an error occurred on the conversion service, please see the service log for details` | a failed conversion |
| 500 | `the referenced asset does not exist, please make sure it is included in assets` | `md` names a picture that is not in `assets`; the relative names are listed in `missing` |
| 500 | `the result is too large …` or `… images are too large to embed as base64 …` | see Pictures and size limits below |
| 500 | `internal server error` | an unexpected error |
| 503 | `too many conversions are waiting` or `the conversion did not start in time` | see the limits above; try again later |

- The whole request must arrive within about 300 seconds, otherwise it is answered with 400 `bad request`, whether the client stopped sending or was only slow. To allow more time, set `server.listener.requestTimeout` (in milliseconds) of the returned `server`. A body that is too large or of the wrong type is cut off earlier when it does not arrive completely (the service closes the connection after 60 seconds without an answer), and so is one sent to an unknown path (after 10 seconds). A request without a valid token is answered without reading its body, so a client sending a large file may only see a closed connection. When a large upload is cut off, check the token first, then whether the size is over `maxMb`.
- Every 5xx is logged once with `console.error` as `[w-md2docx rmApiServer] request failed` and `{ kind, reason, reasonCode, status, route, errType, errCode }` (the last two only when there are any), which holds fixed words only; a 4xx is not logged, except the 403 of a route that was not added through the gate (`kind` `undeclared`). `kind` is `busy`, `queueTimeout`, `assetMissing`, `resultTooLarge`, `imagesTooLarge`, `md2htmlFailed`, `html2docxFailed`, `keepCaptionFailed`, `tocFailed`, `convertFailed`, or a name of `w-serv-gate` such as `handlerError`. `logDetail: true` prints `{ kind, reason, reasonCode, status, route, err }` instead, where `err` is the original `Error` with its stack (it may hold paths of the service; the token is masked, and the paths of file system errors are shown as `***`). `funLog(label, safe, detail)` receives everything instead of the console, the 4xx, the warning about a missing token and a failed cleanup too: `safe` is the object above, and `detail` is the masked `Error`, or `undefined` when there is none, so read it as `detail?.message`. A failed hourly cleanup is not part of a request: its label is `[w-md2docx rmApiServer] cleanup failed` and its object is `{ kind: 'cleanFailed', errType, errCode }`, without `status`.
- To add a route to the same server, use `server.app.gate.route({ method, path, gate, handler })` of the returned `server`, with `gate: 'login'` (requires the token) or `gate: 'public'`. `server.app.gate.table()` lists the registered routes. A route added with `server.route` keeps the server from starting, or is answered with 403 when it is added later.
- `rmApiServer` returns `settings` with a set token as `***`.
- `rmApiClient`: `url` must be an http or https URL (`''` counts as not given) without a username or password (also one given through `host`), `port` an integer from 1 to 65535 (also `WMD2DOCX_PORT`, where `''` counts as not set); when given but invalid they reject without connecting. `fpOutDocx` and `fpOutHtml` of `cvMdTo` reject in the same way when they are given but are not a path (not a string, only whitespace, or with NUL): nothing is sent or written, and the default place next to `fpInMd` is not used instead. `undefined`, `null` and `''` count as not given. When neither is given, the docx is written next to `fpInMd` and named after `name` (made usable as a file name in the same way as on the service), or after the Markdown file without `name`; an existing file of that name is replaced. They, and the default place, must not be the same file as `fpInMd`, `fpInTemp` or each other, whatever the spelling (letter case, `..`, links): `invalid opt.fpOutDocx: must not be the same file as opt.fpInMd`. A `templateName` that is not a string rejects too. An IPv6 address may be given to `host` with or without brackets. `token` (and `WMD2DOCX_TOKEN`) is trimmed, and a token of whitespace only counts as not given. `timeoutMs` must be an integer from 1 to 2147483647 and `retries` an integer from 0 up, otherwise the default is used (600000 and 3; 20000 for `health`). The retries wait 3, 8 and 15 seconds (15 afterwards) and a timeout is not retried. Reading the answer is part of an attempt: a connection lost in the middle of the answer is retried, and `timeoutMs` covers it. A retry leaves nothing to fetch on the service, which answers a conversion within the same request and keeps no result. `health` rejects with `Health check failed: …` unless the service answers `success: true`. The URL of the service appears masked (`http://***`) in the messages and in the retry lines printed by `console.log`, and a local file that does not exist is reported without its path (`fpInMd does not exist`). When the service answers with `missing`, the names are added to the message, at most 10 of them and 200 characters each: `Conversion failed: the referenced asset does not exist, please make sure it is included in assets (pics/a.png, b.png)`. `cvMdTo` shows the `error` of the service and these names on one line: the URL of the service and the token in them are masked, control characters and bidirectional controls become spaces, and the `error` is cut to 2000 characters.
- The pictures `rmApiClient.cvMdTo` sends (`scanAssetPaths` and `readAssets` of `src/rmApiClient.mjs`) are the ones the conversion uses, because the Markdown is read by the same code of `w-md2html` (`getImgRefs`): every form of the picture syntax and `<img src>`, but nothing inside code, comments or formulas. Both functions return a Promise, and the pictures are listed in the order of the document. Absolute paths, also those starting with `\`, are never read or sent on any platform. `{title}` in a picture path is replaced by `cvMdTo` as the conversion does: by the name of the Markdown file to find the picture, and by the output name in the path that is sent. `readAssets(md, dirMd, { title })` called directly does the same with the `title` you give, and leaves `{title}` as it is without one. `scanAssetPaths` always leaves it as it is.

#### Tables of contents:
> Give `toc: true` (or a settings object) to `cvMdToDocx`, `cvMdTo` or `rmApiClient.cvMdTo`, or call `addDocxToc` on a docx just converted. Word computes the entries and page numbers, so it also requires `Windows` with `Microsoft Word` and `powershell.exe`, and the conversions and the TOC updates share one queue. `queueTimeoutMs` of `cvMdTo`, `cvMdToDocx` and `addDocxToc` limits each wait in this queue (not limited by default); when it runs out, the call rejects with `the conversion did not start in time` at the end of the message and Word is not used.
```alias
import WMd2docx from 'w-md2docx/src/WMd2docx.mjs'

let r = await WMd2docx.cvMdToDocx('./test/report.md', './test/report.docx', {
    fpInTemp: './src/templates/temp.docx',
    toc: true, //or settings, e.g. { labels: { fig: 'Figure', tab: 'Table' }, titles: { toc: 'Contents', fig: 'List of Figures', tab: 'List of Tables' } }
})
console.log(r.toc)
// => { skip: '', cover: true, levels: [2, 4], front: [], lists: ['toc'], toc: 26, fig: 0, tab: 0, pagesFirst: '1', pages: 10, warns: [], ms: 2589 }
```

- Headings are paragraphs with an outline level. The tables are inserted before the first heading of the body, and only the headings of the body are listed (`maxLevels`, default 3).
- Captions are paragraphs starting with a label, a number and a space, such as `圖1 名稱` and `表1 名稱` (`labels`, default `圖`/`表`). Their numbers must run from 1 in document order and become `SEQ` fields. A number with leading zeros keeps them (`圖01`). A paragraph like `圖1：名稱`, or one with a full-width number (`圖１`), is not a caption and is reported in `warns`. Captions before the first heading of the body count in the numbering but are not listed.
- Pages: the content before the first heading is the cover, without header, footer or page number, whatever the template (the built-in template of `w-html2docx` too). The front headings (`frontHeadings`, default `摘要`/`ABSTRACT`/`Abstract`) and the tables are numbered I, II, III..., and the body 1, 2, 3... from 1, whatever number format the template sets. A document without a cover gets no cover page. Set `pageNumbers: false` to keep the sections and page numbers as they are.
- The header and footer of the template (the default ones, and the even ones with odd and even pages) are shown after the cover. The following depends on the template:
    - "Different first page" is meant for the cover, which now is a section of its own. When the template has a default header or footer, the setting is removed from the body, so the first page of the body shows page 1. A template with only a first-page header or footer keeps it.
    - With different odd and even pages, Word inserts a blank page where a restarted numbering would fall on the wrong side of the sheet. A template without an even footer shows no number on the even pages.
    - A template without a footer shows no page numbers, and `toc.warns` says so. The numbers in the tables of contents are still right.
    - A header or footer style with a border or shading is not applied to the cover.
- A Markdown file whose title is the only `#` heading lists the title as the first entry and starts the body from it. Write the title as a non-heading paragraph (e.g. `<div pretitle>`) to keep it on the cover.
- The entries use the font of the first heading. `replaceTocStyles: false` keeps the `toc N` and `table of figures` styles of the template.
- A document without headings is not changed and `toc.skip` tells why. Otherwise any mismatch rejects: `addDocxToc` leaves the docx unchanged, and `cvMdToDocx` leaves the place of `fpOutDocx` as it was.
- `addDocxToc` writes the new docx as a temporary file in the same folder and renames it over the old one, so the old docx stays complete when the writing fails or is interrupted. Close the docx in other programs first: it can not be replaced while another program has it open, even only for reading (see item 45 of Breaking changes).
- The service ignores `toc.timeoutMs` and `toc.queueTimeoutMs` of a request (see `wordTimeoutMs` and `queueTimeoutMs` of `rmApiServer`), and `rmApiClient.cvMdTo` rejects without writing the docx when the service does not report the TOC result (a service without TOC support).
- Word updates the fields that use the document itself, and leaves the text of the others as it is, see Fields below.
- Word is driven through COM by Windows PowerShell 5.1 (`powershell.exe`, built into Windows), so the TOC needs `Windows`, `Microsoft Word` and `powershell.exe`. The script is passed on the command line (`-EncodedCommand`) and is never written to a file, because a stand-alone script file may be quarantined by antivirus software as a false positive. The paths of the docx are passed through the environment variables `W_MD2DOCX_SRC` and `W_MD2DOCX_DST`, which only that `powershell.exe` receives; the environment of your process does not change. A machine that blocks PowerShell scripts through Constrained Language Mode (AppLocker, WDAC) can not drive Word this way.
- When an update times out, `powershell.exe` is ended with its child processes, but the `WINWORD` process started through COM is not one of them and may remain, so it has to be ended manually.
- The queue for Word belongs to one copy of the package in one process. Two copies (for example two installed versions), or two processes, do not wait for each other.
- The TOC options `keepLines` and `keepWithObject` (default `true`) apply the same rules as `keepCaption` below to the captions, and `keepLines` also to the listed headings.
- The names given by `titleStyle` (default `報告目錄標題`, the style of the three TOC titles) and `headStyles` (default `章標題`/`節標題`/`小節標題`) appear in the style list of the produced docx, so use neutral names when the docx is delivered to a client. When the template has no style of that name, the package creates one (centered and bold for `titleStyle`, bold for `headStyles`). `temp.docx` (see Templates below) has `報告目錄標題`, so the three TOC titles use its own style, and the three heading styles are created.
- Do not name a style `目錄標題`: Word in Traditional Chinese uses it as the local name of its built-in style `TOC Heading`, so a style of your own with that name is renamed `目錄標題1` (the style of a template is then not found, and one the package creates is renamed too).

#### Fields:
> A template can contain Word fields, and so can the Markdown (html with the styles that Word uses for fields). While Word converts and while it adds the tables of contents, only the fields that use nothing but the document are updated. Every other field keeps the text that it already has.

| Fields | While converting and with `toc` | With `imgFdLimit` |
|---|---|---|
| `TOC`, `TC`, `TOA`, `TA`, `INDEX`, `XE`, `REF`, `PAGEREF`, `NOTEREF`, `STYLEREF`, `SEQ`, `HYPERLINK`, `PAGE`, `NUMPAGES`, `SECTION`, `SECTIONPAGES`, `NUMWORDS`, `NUMCHARS`, `REVNUM`, `DATE`, `TIME`, `CREATEDATE`, `SAVEDATE`, `PRINTDATE`, `EDITTIME`, `TITLE`, `SUBJECT`, `KEYWORDS`, `COMMENTS`, `DOCVARIABLE`, `=`, `IF`, `COMPARE`, `QUOTE`, `SET`, `SYMBOL`, `EQ`, `ADVANCE`, `LISTNUM`, `AUTONUM`, `AUTONUMLGL`, `AUTONUMOUT`, `BIDIOUTLINE`, and `INFO` and `DOCPROPERTY` with a title, subject, keywords, comments, category, count or date | updated by Word as before | the same |
| Fields that show data of the computer that runs Word or of a temporary file (`FILENAME`, `FILESIZE`, `AUTHOR`, `LASTSAVEDBY`, `USERNAME`, `USERINITIALS`, `USERADDRESS`, `TEMPLATE`, `AUTOTEXT`, and `INFO` and `DOCPROPERTY` with any other name), and fields for mail merge, forms, macros, barcodes, citations and add-ins | keep their text | the same |
| Every other field, also one that is not known or whose code can not be read with certainty | keep their text | removed, their text stays |

- A field that keeps its text is still a field in the docx. Word updates it the next time you update it in Word (for example, select it and press `F9`), so `FILENAME` then shows the real file name.
- A field that is locked in the template stays locked.
- `addDocxToc` called directly treats the fields of its docx in the same way (it has no `imgFdLimit`).
- The template file is not changed: when it has such a field, Word opens a temporary copy.
- The docx does not name the user of the computer that runs Word. Its "last modified by" is empty, and its author is the one of the template (empty when the template has none). When the template records changes (track changes), the changes recorded during the conversion have an empty author. `addDocxToc` called directly does the same with the author of its docx.

#### Keep captions with figures and tables:
> Give `keepCaption: true` (or `{ labels }`) to `cvMdToDocx`, `cvMdTo` or `rmApiClient.cvMdTo` to keep each caption on the same page as its figure or table, with or without a TOC. It only changes paragraph properties after the conversion, so Word is not called again.
```alias
let r = await WMd2docx.cvMdToDocx('./test/report.md', './test/report.docx', {
    keepCaption: true, //or { labels: { fig: 'Figure', tab: 'Table' } }
})
console.log(r.keepCaption)
// => { figs: 0, tabs: 0, keepNext: 0, keepLines: 0, changed: false, warns: [], ms: 4 } (test/report.md has no captions, so the docx is not rewritten)
```

- Captions are recognized as in the TOC, and each caption is kept from splitting across pages (`keepLines`).
- A caption is kept with the table or figure right after it, or with the figure right before it (`keepNext`). A figure is a paragraph holding a picture or an object without text, so a horizontal line (`---`) or text with an inline picture is not a figure. Empty paragraphs between them are crossed and kept too, but a page break or a section break between them (in an empty paragraph, or as a page break before the later one) stops it.
- A caption with a figure or table on both sides (e.g. figures following each other: figure, caption, figure, caption) follows the captions of its kind that have one on one side only: it goes to the side most of them use, and on a tie to the figure before it for a figure caption and to the table or figure after it for a table caption, as figure captions are usually below their figures and table captions above their tables. A figure or table already taken by another caption is left to it, and a caption whose both sides are taken is not kept with either. Two captions with a figure between them and nothing on their other sides are both kept with it.
- A table above a caption is not kept with it (that would take every row). When the other captions of its kind show that the captions of the document are below their tables, such a caption is only kept from splitting, and is not kept with a table after it either. The paragraphs in or holding text boxes are neither captions nor figures, which is reported in `warns`. A figure made of several paragraphs is kept only by the paragraph next to its caption.
- The rules of the TOC do not apply: captions numbered out of order, several sections, no headings or an existing TOC are processed as usual. With `toc`, captions are kept even when the TOC is skipped or its `keepWithObject` is `false`.
- `changed: false` means nothing was needed and the docx is not rewritten. Otherwise the docx is rewritten (not by Word) through a temporary file, and a failure rejects and leaves the place of `fpOutDocx` as it was.
- `labels` of `keepCaption` and of `toc` are independent. The service passes `keepCaption` on, and `rmApiClient.cvMdTo` rejects without writing the docx when the service does not report the result.

#### Pictures and size limits:
> `cvMdToDocx` (so `cvMdTo` and the service too) does not embed the pictures as base64 into the html it hands to Word. That intermediate html refers to each local picture by its absolute path (`imgConvertToBase64: false` of `w-md2html`, which `optMd2html` can not override), Word reads the files, and `w-html2docx` breaks the links and embeds the pictures into the docx, so the docx does not depend on the original files.

- A report with many pictures is no longer limited by the string length of Node (about 5.4e8 characters) or by the default heap. Measured with the default heap (4288 MB): 720 PNG pictures of 1600×900 that do not compress (0.5 MB each, 393 MB in total) became a docx of 392,757,546 bytes holding all 720 pictures byte for byte, in 417 seconds with `keepCaption: true`; the intermediate html was 169 KB, and the peak of Node was about 1.3 GB (resident set) and that of Word 534 MB. Word needs about 0.6 seconds per picture.
- PNG and JPG are embedded as they are, SVG as vector (svg) with a bitmap preview (png). An SVG given as a `data:` URI is handled like an SVG file; one that can not be parsed rejects before Word starts, with `invalid md: N SVG picture(s) given as data URIs can not be parsed as SVG`.
- `cvMdToDocx` works on a temporary file (`wmd-<9 letters or digits>.docx`) in the folder of `fpOutDocx` and renames it over `fpOutDocx` when every step has succeeded. When any step fails, an existing `fpOutDocx` keeps its content, and one that did not exist is not created. Close the old docx in other programs first: when it can not be replaced, the call rejects with `Failed to convert html to docx: can not write fpOutDocx`.
- `fpOutDocx`, `opt.fpOutHtml`, `fpInMd` and the template must be different files, whatever the spelling (letter case, `..`, links). Otherwise the call rejects before anything is written, for example with `invalid fpOutDocx: must not be the same file as fpInMd`. `fpInMd` and the template may be links to files.
- A picture file that does not exist rejects in the md to html stage and lists the absolute paths of all missing pictures (`cvMdTo` lists them relative to the assets when all of them are inside the job folder; the service lists them in `missing`). A picture that Word can not resolve (for example an unreachable URL) rejects in the html to docx stage with one `unresolved linked picture: <source>` line per picture, and no docx is written. A file that is not a picture is not detected.
- `fpOutHtml` of `cvMdToDocx` is the intermediate file for Word: it refers to the pictures by absolute local paths, so it is not self-contained. It is written as soon as the md to html stage has succeeded, and stays when a later stage fails. For a self-contained html use `w-md2html`, or `cvMdTo` with `out: 'html'` or `'both'` (always base64, whatever `optMd2html.imgConvertToBase64` says; `w-md2html` rejects with a message when the pictures exceed about 96 MiB of PNG).
- The hard limits left reject with a message that tells the cause, before the file is read:
  - `keepCaption`, `toc` and `imgFdLimit`, and a template or Markdown with fields that Word must not update (see Fields below), read the whole docx into memory: at most 2 GiB - 1 bytes (`fs.readFileSync`).
  - `cvMdTo` and `POST /api/convert` return the docx and the html as base64 in one string (JSON for the service): the files together at most 401,866,734 bytes (the string length limit of V8 less 1 MiB for the rest of the response). Write a bigger docx with `cvMdToDocx`.
  - The service still limits a request (the assets and the template it carries) to `maxMb`.

#### Tall figures and captions:
> With a template that has a line grid (Word: Layout > Page Setup > Document Grid > Specify line grid only, as `temp.docx`), Word rounds the height of each paragraph up to whole grid lines, so a figure as tall as the page pushes its caption to the next page. `cvMdToDocx` (and so `cvMdTo` and the service) therefore passes `imgHeightReserveLines: 4` to `w-html2docx` unless `optHtml2docx` gives it. The height of a figure is limited to leave 4 grid lines below it: an empty paragraph between figure blocks (such as `<div data-for="br"></div>` written in the Markdown), a caption of up to 2 lines of 12pt text and 1 line of margin.
```alias
let r = await WMd2docx.cvMdToDocx('./test/report.md', './test/report.docx', {
    fpInTemp: './src/templates/temp.docx',
    optHtml2docx: {
        imgHeightReserveLines: 6, //default 4, null to disable
    },
    keepCaption: true,
})
```

- The limit lets a figure and its caption fit in one page, and `keepCaption` (or `toc`) keeps them together. With `temp.docx` (38 grid lines of 18pt a page), the tallest figure becomes (38 - 4) × 18 - 0.5 = 611.5pt instead of about 654pt.
- Give a larger number for larger or longer captions: a line of 14pt `標楷體` takes 2 grid lines. Paragraph spacing before or after, and a header or footer taller than the margin, take more room, hence the line of margin.
- `imgRatioHeightMax` of `optHtml2docx` still applies on top of it (0.95 gives about 581pt), so drop it if it was set only to make room for captions.
- Give `null` to keep the default maximum height of `w-html2docx` (0.937 of the content height). The setting has no effect with a template without a line grid, such as the built-in template of `w-html2docx`, see `imgHeightReserveLines` of `w-html2docx` for the exact conditions.

#### Templates:
> `src/templates/temp.docx` is the template that ships with the package: the default template of `rmApiServer` (`templateDef`) and the one the examples use. It is an A4 template with a line grid (38 lines of 18pt a page), and its style names carry no name of an owner or a project, so a docx made from it can be delivered to any client. The styles of a template are listed in the style list of every docx made from it, so when you make your own template, name its styles neutrally too.

| Style name | Style id | Use |
|---|---|---|
| `封面主標題` `封面次標題` `封面委託單位` `封面執行單位` `封面日期` `封面作者` | `Rpt01` … `Rpt06` | cover |
| `摘要主標題` `摘要作者` `摘要標題` | `Rpt07` `Rpt08` `Rpt09` | abstract |
| `摘要與本文` | `Rpt10` | abstract and body text |
| `報告目錄標題` | `Rpt11` | the three TOC titles (default `titleStyle`) |
| `圖本身` `圖標題` | `Rpt12-` `Rpt13-` | figure and its caption |
| `圖表註解(單個)` `圖表註解(多個)` | `Rpt14-1-` `Rpt14-2-` | note below a figure or table (one / several) |
| `表標題` `表頭` `表內容` `表內容純數字` | `Rpt15-` … `Rpt18-` | table caption, header, cells, numeric cells |
| `參考文獻` `數學公式` | `Rpt19` `Rpt20` | references, formulas |
| `項目1` … `項目7` | `Rpt211` `Rpt222` `Rpt233` `Rpt244` `Rpt255` `Rpt266` `Rpt277` | numbered items, level 1 to 7 |

- The ids end with the number the style had in the template that the package shipped before (`01` … `27`), whose style names were the same names with a three-letter prefix of a former owner, the number and the word `報告` in front (for example `<prefix>01報告封面(主標題)`), and the character-linked styles with the suffix ` 字元`. `temp.docx` keeps the page layout, fonts and paragraph formats of that template. Every style name of `temp.docx` is kept by Word when it converts (checked by the tests).
- The properties of the document (author, last modified by, the name of the attached template and its link) are empty, and `temp.docx` has no attached template.

## 用法
前置條件:Windows 且已安裝 Microsoft Word;轉檔器由 w-html2docx 於首次轉檔時下載;未給 `fpInTemp` 時,須於含 `node_modules/w-html2docx` 之專案根目錄執行.請自 `src/` 匯入(主入口之 `dist` 目前找不到轉檔器清單 `bin/manifest.json`,轉檔會失敗).

```js
import WMd2docx from 'w-md2docx/src/WMd2docx.mjs'

async function test() {

    let r = await WMd2docx.cvMdToDocx('./report.md', './report.docx')
    console.log(r)
    // => { fpOutDocx: '…', sizeDocx: …, sizeHtml: …, ms: … }

}
test()
    .catch((err) => {
        console.log('catch', err)
    })
```

## Tests

> `npm test` (`mocha --parallel`) needs `Windows` and `Microsoft Word` for the real conversions. The tests that convert for real, and the cache cases of `unit-utils`, first get the converter `htmlToDocx.exe` of `w-html2docx` (about 9 MB) in one place: a `before` hook that calls `WHtml2docx.ensureBins()` (`test/tools/binEnsure.mjs`). The first time it is downloaded from `raw.githubusercontent.com` (or copied from the mirror `W_BIN_MIRROR`) and verified, afterwards it comes from the cache (`bin-cache/` in the folder of `w-html2docx`, or `W_BIN_CACHE`). With `wsemi` `1.9.75` or later the download takes a cross-process lock, so the workers of `mocha --parallel` download it once and the others wait and read the cache; the time limit of the hook follows the download budget of `wsemi` (11 minutes, 21 minutes with a mirror, plus one minute) instead of the 180 seconds of `--timeout`. A machine without network access sets `W_BIN_MIRROR` or fills the cache beforehand, see the section 外部執行檔 of the README of `w-html2docx`. Nothing else in the tests needs the network: `test/unit-binEnsure.test.mjs` uses a mirror on `127.0.0.1`, and the other tests use fake converters or local files.

## Breaking changes

Changes after `1.0.18`, together with the dependencies `w-md2html` `^1.1.12` and `w-html2docx` `^1.0.40`:

1. **The intermediate html of `cvMdToDocx` is no longer self-contained.** It always refers to the pictures by absolute local paths instead of embedding base64, and `optMd2html.imgConvertToBase64` no longer has any effect on it. Before, the pictures of the whole report were joined into one html string, which failed with `Invalid string length` at about 400 MB of pictures, and ran out of memory (the process aborted, nothing to catch) at about 80 to 100 MB with the default heap. A program that uses `fpOutHtml` as a self-contained html must call `w-md2html` instead.
2. **The pictures embedded in the docx differ.** Before, every picture was decoded and encoded again as PNG at 96 dpi; now the picture files are embedded as they are: PNG and JPG keep their format and bytes (JPG was a PNG), SVG is embedded as vector (svg) with a bitmap preview (it was a 1067 px PNG). The displayed size is the same, except for a picture that is smaller than the page width and does not carry a resolution of 96 dpi, which Word now displays at 96 dpi (0.75 pt per pixel, as a browser does): a JPG of 72 dpi (100 px: 99.75 pt before, 75.00 pt now) and a PNG without a resolution (`pHYs`) chunk (40 px: 39.75 pt before, 30.00 pt now). A picture wider than the page is scaled to the page width as before, and a PNG with a resolution keeps its size. The Word stage takes about 0.6 seconds per picture instead of about 0.3.
3. **A missing picture always rejects.** Before, a missing picture of the Markdown syntax was only logged and left as a broken picture in the docx, and one of a raw `<img>` line rejected with `fp[…] does not exist`. Now both reject with `N image file(s) do not exist:` followed by the absolute paths; `cvMdTo` and the service turn it into `the referenced file (pics/a.png) does not exist, please make sure it is included in assets` (or `the referenced files (…) do not exist, please make sure they are included in assets`). `allowMissingAssets` of `rmApiClient.cvMdTo` is removed, because the service can not convert a report with a missing picture; the client keeps checking before it sends the assets, and the message no longer ends with `Set allowMissingAssets:true to skip this check`.
4. **A picture that Word can not resolve rejects.** Before, the docx kept a broken 24×24 picture link and the conversion succeeded. Now `cvMdToDocx` rejects with the `unresolved linked picture: <source>` lines of `w-html2docx` and writes no docx.
5. **`cvMdTo` returns a self-contained html.** With `out: 'both'` the html is no longer the intermediate html of the docx (which would point into the work folder that is deleted afterwards): it is produced by `w-md2html` with the pictures embedded as base64 and is identical to `out: 'html'`. With `out: 'html'` or `'both'`, `optMd2html.imgConvertToBase64: false` is ignored. The html is produced before the docx, so too large or missing pictures reject without starting Word.
6. **The diagnosis of the converter changed.** `checkDocxReady()` of `src/utils.mjs` returns a Promise and `getFpExe()` is removed. `exeFound` and `exePath` (also of `GET /api/health`) tell whether `htmlToDocx.exe` is ready in the cache of `w-html2docx` (`ensureBins({ offline: true, mirror: '' })`: the cache only, no download, a hit is verified), no longer whether it lies in `src/` of the current working directory. A failure to obtain the converter rejects with `[E_…]` and the pointer to the README of `w-html2docx` instead of the old hint about downloading from the working directory.
7. **New errors at the hard limits**, see above: a docx over 2 GiB - 1 bytes for `keepCaption` and `toc`, and a result over 401,866,734 bytes for `cvMdTo` and the service (before, `ERR_FS_FILE_TOO_LARGE` or `ERR_STRING_TOO_LONG` without the cause).
8. **The default `titleStyle` of `toc` is now `報告目錄標題`** (a neutral name, like the default `headStyles`). Before, the default was the TOC-title style of the template that the package shipped before, whose name began with the prefix of a former owner, so every docx made with `toc` and no `titleStyle` listed that name in its style list. A template that has no style named `報告目錄標題` (that includes your copy of the earlier template, which has only the old style) now gets a created centered bold 16pt style for the three TOC titles, where the old style was centered, regular, 14pt. To keep the old look, give `titleStyle` the full name of the old style. A template that has `報告目錄標題`, or a `titleStyle` that you give, is not affected. There is no fallback to the old name.
9. **The earlier template file is removed, and the package ships `temp.docx` instead.** `temp.docx` is the default template of `rmApiServer` (`templateDef`, so the service now lists `temp.docx` only) and the one every example uses. It has the same layout (page, grid, fonts and paragraph formats) with neutral style names and ids (see Templates above), and its document properties and attached-template link are empty. A client that asks the service for the earlier template by `templateName`, or relies on its style names, has to change; whoever wants the old look keeps a copy of that template of their own and gives its path as `fpInTemp` (or `templateBase64`) and the name of its title style as `titleStyle`.

Changes after `1.0.90` (the checks of the service and the client, see Security and input checks above):

10. **`rmApiServer` rejects invalid options instead of using the defaults.** A `token` that is not a string or only whitespace, a `host` that is not a non-empty string, a `port` that is not an integer from 0 to 65535, a `dirWork` that is not a usable path, and an `opt` that is not a plain object now reject. Before, a `token` that was not a string, or only whitespace, turned the authentication off without notice, and an invalid `port` or `host` became 22000 or `0.0.0.0`. A `maxMb` over 8589934591 now gives 256 (before, a value such as `1e308` made the creation of the server throw).
11. **The service passes only the layout keys of `optMd2html` and `optHtml2docx`.** `htmlTemp`, `imgConvertToBase64`, `fpInTemp`, `timeout`, `saveRetryCount`, `saveRetryInterval` and every key not in the whitelist are ignored. A client that set them through the service has to drop them, or give the template with `templateName` or `templateBase64`.
12. **Base64 and assets are checked strictly.** `mdBase64`, `templateBase64` (`template.base64`) and `assets[i].base64` with spaces or line breaks (for example base64 wrapped at 76 characters) or other characters are rejected with 400, where `Buffer.from` used to skip them (`mdBase64` of `cvMdTo` too). A `data:…;base64,` prefix on `mdBase64` is rejected as well (it used to be decoded into stray bytes ahead of the markdown). All assets are checked before any is written, so an invalid asset leaves no file of the other assets.
13. **Messages changed and no longer contain values.**
    - `cvMdToDocx`, `cvMdTo` and `rmApiClient.cvMdTo`: `fpInMd does not exist`, `fpInTemp does not exist`; `addDocxToc`: `fpDocx does not exist` (before, the path followed in brackets).
    - The service: `invalid templateName: must be one of the available templates (…)`, `invalid assets[i].path: must be a relative path` / `must be inside the working folder` / `must be a non-empty string`, `invalid assets[i].base64: must be a non-empty base64 string`, `invalid opt.mdBase64: must be a base64 string`, `invalid templateBase64: must be a base64 string`.
    - A failed conversion on the service returns the fixed 500 message above instead of the internal error, which may hold paths of the service.
    - `rmApiClient`: the URL of the service is masked (`http://***`) in every message and in the retry lines, and a failed write of the result rejects with `Failed to write html: …` or `docx is empty after being written` without the path.
    - `toErrText` of `src/utils.mjs` (now `getErrorMessage` of `wsemi`) returns `''` for `null`, `undefined` and an `Error` without a message, where it returned `null`, `undefined` and `{}`.
14. **`rmApiClient` rejects an invalid `url`, `port` or `WMD2DOCX_PORT`** without connecting, where it used the defaults. `timeoutMs` must be an integer from 1 to 2147483647 (a fraction now gives the default; a value over the limit gave a timeout of 1 ms in Node before), and a `host` or `token` of whitespace only counts as not given.
15. **`cleanWorkDir` of `src/utils.mjs` throws when `msAge` is given but is not a positive number** (it used 6 hours before), and `retryBusy` takes `tries` from 1 and `delayMs` greater than 0 and up to 2147483647, otherwise the defaults.
16. **Names of the work folders and temporary files changed.** The job folders of `cvMdTo` are `job_<16 letters or digits>`, and the temporary files are `wmd2docx_<pid>.<8 characters>.html` (`cvMdToDocx`), `wmd2docx_toc_in_<pid>.<8 characters>.docx` and `wmd2docx_toc_out_…` (`addDocxToc`) and `tmpl_<pid>.<8 characters>.docx` in the work folder of the service (an uploaded template). A tool that cleans leftovers by name has to follow. The docx rewritten for `keepCaption` is written atomically through a temporary file of `wsemi` `fsWriteBufferAtomic`, which retries a busy target 3 times.

Changes after `1.0.91`, together with the dependency `w-md2html` `^1.1.80`:

17. **The service refuses `md` that loads anything but its assets, `data:` URIs and anchors** (400, see Security and input checks above). Before, the service read local files and shares named in `md` and fetched URLs, and embedded them into the returned docx and html. A client has to send pictures in `assets` or as `data:` URIs, and download network pictures itself; `rmApiClient.cvMdTo` sends only the pictures given by a relative path, so a report with a picture URL now fails.
18. **A request can no longer keep the work folder** (`keepWork`, `keepTmp` are ignored), a failed `GET /api/selftest` returns the fixed message, `settings.token` of `rmApiServer` is `***`, and the log of a failed conversion holds only fixed words unless `logDetail` or `funLog` is given.
19. **`rmApiClient` rejects a `url` or `host` with a username or password**, where every request failed and was retried before.
20. **`cvMdToDocx` rejects an `opt` that is not a plain object and an invalid `fpOutHtml`**, where it ignored them. `cvMdToDocx`, `addDocxToc` and the `labels` of `keepCaption` and `toc` read only own properties of the options.
21. **`w-md2html` `^1.1.80`** uses the default for a style option (colors, fonts, sizes, alignments) that is not in its format, and escapes the `alt` and `title` of pictures.

Changes after `1.0.103`:

22. **`toc` works without `fpInTemp` when the document has a cover.** Before, it rejected with `TOC check failed (1): the cover section should have no footer`, because Word adds empty headers and footers to the cover section when the docx comes from the built-in template. The check now looks at the referenced parts: the cover section passes when they draw nothing (no text, field, picture, table, numbering, border or shading), and a header that draws something is rejected with `the cover section should have no header`.
23. **A template with "Different first page" no longer hides the page number of the first page of the body.** Before, `toc` succeeded and the first page of the body showed the first-page header and footer of the template, often without any page number. The first-page header and footer of the template are not shown after the cover now, when the template also has a default one.

Changes after `1.0.104`:

24. **The service answers 400 to a request whose target is a URL without a path** (for example `x://host`), with `{ success: false, error: 'invalid request target: must contain a path' }`, whether or not a `token` is set. Requests with a path are answered as before.

Changes after `1.0.105` (the service checks its requests with `w-serv-gate` and limits how many conversions wait, the client rejects invalid output paths, and the TOC replaces the docx with a complete file). A request whose body is followed by content that is not legal is answered with 400, and the service goes on. To find the places to look at before upgrading, run:

```alias
git grep -nE "rmApiServer|rmApiClient|x-api-token|unauthorized|isTokenEqual|failed to convert|addDocxToc|cvMdTo|toc:"
```

25. **The message of a wrong token is shorter.**
    - Before: 401 with `unauthorized: a valid x-api-token header is required`.
    - Now: 401 with `unauthorized`.
    - What to do: check the status 401. Change the code that compares the text.
26. **An unknown path under `/api/` is 404 without a token too.**
    - Before: 401 without a valid token.
    - Now: 404 for an unknown path or a method the path does not have. A request with a body is answered after the body has arrived; the connection is closed when that takes more than 10 seconds.
    - What to do: do not use 401 to tell whether a path exists.
27. **All failures of requests that reach the service have the same shape.**
    - Before: invalid JSON, a broken compressed body, a body that stopped for 300 seconds, a body too large, a wrong content type, a malformed `Cookie` header, 404 and an unexpected 500 returned `{ statusCode, error, message }`.
    - Now: `{ success: false, error }` with the same status, except that a malformed `Cookie` header without a valid token is 400 instead of 401, because it is checked before the token.
    - What to do: read `success` and `error`. Use the HTTP status instead of `statusCode` and `message`.
28. **The message for a request target without a path changed.**
    - Before: 400 with `invalid request target: must contain a path`; `OPTIONS *` returned `{ statusCode, error, message }` with `message` `Invalid URL`.
    - Now: both return 400 with `{ success: false, error: 'bad request' }`.
    - What to do: change the code that compares the text.
29. **The `Host` header is checked.**
    - Before: a request whose URL names another host than its `Host` header, or with a repeated `Host` header, was accepted. A malformed `Host` header was 400.
    - Now: 403 with `forbidden host`.
    - What to do: make both the same and send one `Host` header. Behind a proxy, check the headers it forwards.
30. **`token` must be visible ASCII without spaces.**
    - Before: spaces inside and other characters were accepted.
    - Now: `rmApiServer` rejects such a token, or one longer than 4096 characters.
    - What to do: use a token of 1 to 4096 visible ASCII characters, on the service and the clients.
31. **A service without a token prints a warning.**
    - Before: nothing was printed.
    - Now: one warning at the start.
    - What to do: set `token` to limit who can use the service. When it comes from an environment variable, check that it has a value first: a variable that is not set is `undefined`, and the service starts without verification. For a service that is public on purpose, ignore the warning or receive it with `funLog`.
32. **The service accepts a limited number of conversions.**
    - Before: any number of conversions waited.
    - Now: 20 besides the one in progress; more are answered with 503 `too many conversions are waiting`.
    - What to do: try again later after a 503. Set `maxQueue` to fit the machine.
33. **Waiting for Word has a time limit on the service.**
    - Before: no limit.
    - Now: 5 minutes for each wait, then 503 with `the conversion did not start in time`.
    - What to do: raise `queueTimeoutMs` when large documents often wait. `timeoutMs` of the client must be greater than the wait plus the conversion, and with `toc` two waits count: with the defaults of both sides, a request with `toc` may time out on the client first.
34. **Using Word has a time limit on the service.**
    - Before: the conversion to docx had no limit.
    - Now: 30 minutes for each use of Word, then 500.
    - What to do: raise `wordTimeoutMs` when a single document takes longer.
35. **The log of the service changed.**
    - Before: the label was `failed to convert` or `failed to run the self test` with `{ stage, … }`. `funLog` received failed conversions only, with the original text as a string in its third argument, and `logDetail: true` printed that string.
    - Now: the label is always `request failed` with `{ kind, reason, status, route, … }`. `funLog` also receives the 4xx and the warning of item 31, and its third argument is an `Error` (the text is in `message`) or `undefined`. `logDetail: true` prints that `Error` with its stack. The paths of file system errors are shown as `***`. A missing picture and the other 500 with their own message are logged too. An hourly cleanup that fails no longer ends the process; it is logged with the label `cleanup failed` and has no `status`.
    - What to do: filter by `kind` instead of the text or `stage`, and by `status >= 500` for the failed requests. Read the third argument as `detail?.message`; using it as a string throws.
36. **The self test is shared.**
    - Before: the keys of a failed `GET /api/selftest` were in the order `success, error, ms, env`, and every request ran its own conversion.
    - Now: the order is `ms, env, success, error`, and requests arriving at the same time share one conversion.
    - What to do: nothing when the keys are read by name.
37. **More names give a usable file name.**
    - Before: names such as `CON` or with control characters made the conversion fail, a period at the end was kept, and `filename*` had quotes and parentheses that were not encoded.
    - Now: they are changed to a usable name (`CON` gives `_CON`), a period at the end is removed, and `filename*` follows RFC 5987. A name over 120 characters is still shortened, now counted in code points and keeping the part after the last period. An emoji or a letter made of several code points counts as several, and may be cut between them.
    - What to do: use the `fileName` of the answer or the header, do not compute the name yourself.
38. **Routes added to the returned `server` must be declared.**
    - Before: any route could be added with `server.route`, and `res.result` of `server.inject()` was an object.
    - Now: such a route keeps the server from starting, or is 403 when it is added later. `res.result` is a JSON string.
    - What to do: use `server.app.gate.route` with a `gate` for each route. In tests, use `JSON.parse(res.payload)`.
39. **Browsers can call the service from another origin with a token, and an unfinished body is cut off earlier.**
    - Before: the preflight request failed. A body that was too large, of the wrong type or sent to an unknown path, and did not arrive completely, ended with 400 after 300 seconds.
    - Now: the preflight request passes. The service closes the connection without an answer after 60 seconds for a body too large or of the wrong type, and after 10 seconds for an unknown path. JSON sent in chunks that is too large still closes the connection at once.
    - What to do: nothing. When a large upload is cut off, check the token first, then whether the size is over `maxMb`.
40. **`src/utils.mjs` changed, and the cleanup of the work folder removes only what the package wrote.**
    - Before: it exported `isTokenEqual`. `cleanWorkDir`, which the service runs at the start and every hour, removed every old file and folder whose name starts with `job_`, left the uploaded templates (`tmpl_…`), used the time of the target of a link, and did nothing when the work folder itself is a link. `retryBusy` did not retry `EACCES`.
    - Now: `isTokenEqual` is removed. `cleanWorkDir` removes old folders named `job_<16 letters or digits>` and old files named `tmpl_<digits>.<8 letters or digits>.docx`, and those named as up to `1.0.90` (see Security and input checks above). The whole name and the kind must match, and everything else is kept. It uses the time of the link itself, removes only the link, and works when the work folder itself is a link. `EACCES` is retried.
    - What to do: use `w-serv-gate` instead of `isTokenEqual`. When other programs write `job_…` entries with other names into the work folder, remove them yourself.
41. **The message for a missing picture has no file name.**
    - Before: the service returned `Failed to convert md to html: the referenced file (no.png) does not exist, …`.
    - Now: a fixed message, with the missing names in the array `missing`.
    - What to do: read `missing` instead of taking the names from the message. A caller of `rmApiClient` gets the names at the end of the message (`… (pics/a.png, b.png)`) when both the client and the service are of a version with this change. The message of `cvMdTo` called directly still has the names; when a missing picture lies outside the job folder (for example, the Markdown gives an absolute path), it rejects with the original message, which lists the full paths.
42. **`Range` is ignored.**
    - Before: a `GET` with a `Range` header got a part of the JSON (206), or 416 with `{ statusCode, error, message }`.
    - Now: 200 with the complete answer.
    - What to do: nothing. Do not send `Range`.
43. **`rmApiClient.cvMdTo` shows the text of the service on one line.**
    - Before: `Conversion failed: …` had the `error` of the answer as it was, with its line breaks and control characters, of any length.
    - Now: line breaks, control characters and bidirectional controls become spaces, the URL of the service and the token are masked, and the text is cut to 2000 characters (`...` follows). An `error` with nothing to show gives `HTTP <status>`, as when there is none.
    - What to do: nothing for the messages of `rmApiServer` listed above. Change the code that splits the message into lines.
44. **`rmApiClient.cvMdTo` rejects an invalid `fpOutDocx` or `fpOutHtml`.**
    - Before: a value that is not a string counted as not given. When neither was given, the docx was written next to `fpInMd` under the same name and replaced an existing file without notice. A string of only whitespace was used as the file name, and one with NUL failed after the conversion.
    - Now: it rejects before anything is sent or written, with `invalid opt.fpOutDocx: must be a non-blank path string without NUL (or an empty string for the default)` (or the same text with `opt.fpOutHtml`). `undefined`, `null` and `''` still count as not given.
    - What to do: give the path as a string, or leave the option out.
45. **`addDocxToc` and `toc` replace the docx instead of writing into it.**
    - Before: the docx was overwritten in place, so an interruption while writing could leave a damaged docx. The message of a failure held the paths of the files.
    - Now: the new docx is written as a temporary file in the same folder and renamed over the old one, and the old docx does not change when the writing is interrupted or fails. The consequences are:
        - A docx that another program has open, even only for reading, can not be replaced. It is tried again up to 9 times; meanwhile the process waits synchronously, at most 2.25 seconds in total, and does nothing else. Then it rejects with `can not write docx: operation failed (code …)`, without the paths.
        - The process needs permission to create files in the folder of the docx. When the process is ended while writing, a file whose name starts with the name of the docx and ends with `.tmp` may remain.
        - The permissions set on the old docx itself are not kept; the new docx takes those of its folder. A docx that only one account could open may then be open to everyone who can open the files of the folder.
        - Other hard links of the docx keep the old content.
        - When the folder of the docx is deleted while Word is working, it is created again and the docx is written into it. Before, the call rejected with `ENOENT`.
        - When the docx is replaced by a link or a folder while Word is working, nothing is written through it: it rejects with `can not write docx: invalid fpTar: must be a file or not exist`. A path that is a link from the start still rejects with `fpDocx does not exist`.
    - What to do: close the docx in other programs before the call, and remove a remaining `.tmp` file yourself. When the docx has permissions of its own, set them on the folder instead, or set them again after the call. Change the code that compares the message of a failed write.
46. **The warning about an invalid `out` of `cvMdTo` has another text.** It is printed only with `debug: true`.
    - Before: `[w-md2docx cvMdTo] invalid opt.out: must be 'html', 'docx' or 'both', using the default`.
    - Now: `[w-md2docx cvMdTo] invalid opt.out: must be one of 'html', 'docx', 'both', using default 'docx'`. The accepted values and the default (`docx`) are the same.
    - What to do: nothing, unless you compare the text.

Changes after `1.0.108` (the output files are safe when a conversion fails, the client sends the pictures the conversion really uses, and more invalid input is rejected):

47. **An output file must not be an input file or the other output file.** This is for `cvMdToDocx` and `rmApiClient.cvMdTo`.
    - Before: the conversion succeeded and replaced the Markdown file or the template, or the html and the docx were written into one file.
    - Now: it rejects before anything is written or sent, with `invalid fpOutDocx: must not be the same file as fpInMd` and similar texts. The places are compared, not the spelling, so links, letter case and `..` make no difference. The built-in template of `w-html2docx` is protected too. `addDocxToc` still writes its result into `fpDocx`.
    - What to do: give different files.
48. **`cvMdToDocx` changes `fpOutDocx` only when every step has succeeded.**
    - Before: the docx was written in place, and a failure of `keepCaption` or `toc` deleted it, also when an older docx had been there.
    - Now: the steps work on a temporary file `wmd-<9 letters or digits>.docx` in the same folder, which is renamed over `fpOutDocx` at the end. After a failure the older docx is still there. The process needs permission to create files in that folder, the replaced docx takes the permissions of the folder, a docx that another program has open is not replaced (`Failed to convert html to docx: can not write fpOutDocx`), and the temporary file may remain when the process is ended.
    - What to do: use the result of the call to tell whether the docx is new, not whether the file exists. Close the docx in other programs before the call.
49. **`rmApiClient` finds the pictures of the Markdown with the parser of the conversion.** This is for `cvMdTo`, `scanAssetPaths` and `readAssets`.
    - Before: text in code, comments and formulas counted as pictures, and paths with parentheses, in angle brackets, given by reference or without quotes were missed or cut. A query string or an anchor at the end was removed from the path. A path starting with `\` was read as a local file.
    - Now: exactly the pictures the conversion uses, with their paths as they are written. A path with a query string or an anchor is looked up with it, as the conversion does. Absolute paths, also those starting with `\`, are not read or sent, and the service refuses the Markdown.
    - What to do: remove query strings and anchors from the paths of local pictures, and use relative paths.
50. **`rmApiClient` reads the whole answer before it decides.**
    - Before: a connection lost in the middle of the answer, or a timeout while reading it, gave `Conversion failed: HTTP 200` without a retry. `health` resolved with the answer of a failed request, such as `{ success: false, error: 'unauthorized' }`. When the answer had only one of the two files asked for, that one was written.
    - Now: a lost connection is retried and a timeout is reported as one. An answer with a success status that is not the expected JSON gives `the response is not the expected JSON`. `health` rejects with `Health check failed: …`. No file is written unless all the files asked for are in the answer.
    - What to do: handle the rejection of `health`, and do not look for `success: false` in its result.
51. **`templateName` must be one of the available templates.**
    - Before: the service used the last part of a path, ignored spaces around the name, and used the default template for a value that is not a string.
    - Now: 400 with `invalid templateName: must be one of the available templates (…)` unless it is exactly a listed name, also when `templateBase64` is given. `rmApiClient.cvMdTo` rejects a value that is not a string. `undefined`, `null` and `''` still use the default.
    - What to do: use a name of `templates` of `GET /api/health`, or leave the key out.
52. **The names in `assets[i].path` are checked.**
    - Before: a name that Windows reserves or that ends with a period or a space was written but could not be used, and the job folder could remain. When a file could not be written, the message held paths of the service.
    - Now: 400 with `invalid assets[i].path: must not contain a name that is reserved on Windows or ends with a dot or space` or `invalid assets[i].path: must be a path that can be written as a file`.
    - What to do: rename such pictures.
53. **The pages of the body are always numbered 1, 2, 3 with `toc`.**
    - Before: a number format set by the template, such as lowercase Roman, was kept for the body and shown in the tables of contents.
    - Now: Arabic numbers. With `pageNumbers: false`, or without `toc`, the numbers of the template stay.
    - What to do: nothing, unless you want another format; then set `pageNumbers: false`.
54. **More captions are handled by `toc` and `keepCaption`.**
    - Before: a caption on the cover of a document without front headings, or a number with leading zeros (`圖01`), made `toc` reject. A full-width number was passed over without a warning.
    - Now: the caption on the cover is not listed, the zeros are kept, and a full-width number is reported in `warns`. The text of that warning ends with `that is not followed by a space or has full-width digits, so they are not treated as captions: …`.
    - What to do: nothing, unless you compare the text of `warns`.
55. **The message for an invalid `imgFdLimit` changed, and a path with NUL is invalid.**
    - Before: `invalid opt.imgFdLimit: must be true, false or a non-empty string`. A path with NUL was accepted at first and failed later.
    - Now: `invalid opt.imgFdLimit: must be true, false or a non-blank path string without NUL`.
    - What to do: change the code that compares the text.
56. **An SVG given as a `data:` URI is converted.**
    - Before: the conversion to docx rejected with `unresolved linked picture: data:image/svg+xml…`.
    - Now: it is embedded like an SVG file. One that can not be parsed rejects with `invalid md: N SVG picture(s) given as data URIs can not be parsed as SVG` (400 from the service).
    - What to do: nothing.
57. **The log of the service has `reasonCode`** (`w-serv-gate` `^1.0.7`).
    - Before: the object was `{ kind, reason, status, route, … }`, `logDetail: true` printed the `Error` alone, and the warning of item 31 reached `funLog` with `{}`.
    - Now: `{ kind, reason, reasonCode, status, route, … }`; `logDetail: true` prints `{ kind, reason, reasonCode, status, route, err }` with the `Error` in `err`; the warning comes with `{ reasonCode: 'noVerification' }`.
    - What to do: nothing when the keys are read by name.

Changes after `1.0.109` (templates sent to the service, fields, names, and settings objects):

58. **The service refuses a template that refers to something outside the file.**
    - Before: a template given with `templateBase64` or `template.base64` was handed to Word as it was.
    - Now: 400 with `invalid templateBase64: must not contain external relationships other than hyperlinks` (or `invalid template.base64: …`), `… must not contain imported documents (altChunk)`, or `… must not contain fields that read files, connect or ask, or that are not recognized` (the fields are listed under Fields above). Hyperlinks are allowed. A template that can not be read as a docx still gives 500, now without starting Word. The templates of the service itself, and `fpInTemp` of `cvMdToDocx` and `cvMdTo` called directly, are not checked.
    - What to do: embed the pictures of the template, remove its attached template (Word: Developer > Document Template), turn such fields into text (select them and press `Ctrl+Shift+F9`) and open and save a template with imported documents once in Word, or put the template into `dirTemplates` and give `templateName`.
59. **`assets[i].path` is used as it is written.**
    - Before: spaces at both ends were removed, so a picture in a folder or with a name that starts with a space was not found.
    - Now: a space at the beginning is part of the name, and a path that ends with a space gives 400 with `invalid assets[i].path: must not contain a name that is reserved on Windows or ends with a dot or space`. A path of only spaces still counts as empty.
    - What to do: send exactly the path that `md` contains. `rmApiClient.cvMdTo` does.
60. **`rmApiClient.cvMdTo` names the docx after `name`.** This is when neither `fpOutDocx` nor `fpOutHtml` is given.
    - Before: `<name of the Markdown file>.docx` next to `fpInMd`, also when `name` was given.
    - Now: `<name>.docx` next to `fpInMd`, where characters that a file name can not have are changed as on the service. An existing file of that name is replaced. Without `name` nothing changes.
    - What to do: give `fpOutDocx` to keep the old place, or read `docx.fp` of the result.
61. **Settings objects must be plain objects.** This is for `optMd2html`, `optHtml2docx`, `keepCaption` and `toc` of `cvMdToDocx`, `cvMdTo` and `rmApiClient.cvMdTo`, and `titles` of `toc`.
    - Before: an instance of a class was accepted without a warning although none of its keys had an effect; as `keepCaption` or `toc` it turned the function on with the defaults. A change to `toc` or `keepCaption`, or to a nested value of the other two, while the conversion was running could affect it.
    - Now: such an object is invalid and the default is used (`keepCaption` and `toc` stay off), with a warning when `debug` is `true`. All four are copied when the function is called.
    - What to do: give a plain object, for example `{ ...settings }`.
62. **`templates` of `GET /api/health` lists files only.**
    - Before: a folder whose name ends with `.docx` was listed, but could not be used as `templateName`.
    - Now: it is not listed. Every listed name can be used.
    - What to do: nothing.
63. **Word updates only the fields that use the document itself.** This is for `cvMdToDocx`, `cvMdTo`, `addDocxToc` and the service, and for fields of the template and of the Markdown.
    - Before: with `toc` Word updated all fields. `FILENAME` got the name of a temporary file (`wmd2docx_toc_in_…`), `AUTHOR`, `USERNAME`, `TEMPLATE` and similar fields got data of the computer that runs Word, fields for mail merge got their placeholder, and `AUTOTEXT` and custom properties without a value got an error text.
    - Now: these fields keep the text that they have in the template or the Markdown, see Fields above. Tables of contents, references, numbers, dates, counts, `TITLE`, calculations and conditions are updated as before. With `imgFdLimit` (always on in the service) the fields that read files, connect or ask, and the ones that are not known, are removed and their text stays. With `imgFdLimit`, or with fields that are not updated, the conversion fails when the docx made by Word can not be read or is over 2 GiB - 1 bytes.
    - What to do: nothing when the text in the template is right. Otherwise write the text you want into the field of the template, or update the field in Word afterwards. A program that reads the docx without Word finds the text of the template.
64. **A name over 120 characters is not cut inside an emoji or a letter made of several code points.**
    - Before: only a part of it could stay at the end of the file name.
    - Now: it is kept or left out as a whole. It still counts as several characters.
    - What to do: nothing.
65. **`scanAssetPaths` and `readAssets` of `src/rmApiClient.mjs` return a Promise.** They now use `getImgRefs` of `w-md2html`.
    - Before: they returned the result directly, with the pictures of `<img>` first. A picture path containing `圖n` or `表n` was looked up with that text.
    - Now: the Promise gives the same result in the order of the document, and such a path is looked up with the number, as the conversion does. `readAssets` takes `{ title }` as a third argument to replace `{title}`. `cvMdTo` sends the same pictures as before, apart from such a path.
    - What to do: write `await scanAssetPaths(md)` and `await readAssets(md, dirMd)`.
66. **A file name in `assets[i].path` can not contain a control character or one of `< > : " | ? *`.** A folder name could not before either.
    - Before: `a:b.png` was accepted and could not be used by the conversion.
    - Now: 400 with `invalid assets[i].path: must not contain a name with control characters or <>:"|?*`.
    - What to do: rename such pictures.
67. **A relative path is resolved when the function is called.** This is for every path given to `cvMdToDocx`, `cvMdTo` and `readAssets`, also inside `optMd2html` and `optHtml2docx`.
    - Before: `fpInTemp` and a folder given as `imgFdLimit` were resolved later, so `process.chdir()` during the conversion could change them.
    - Now: a later `process.chdir()` makes no difference.
    - What to do: nothing.

Changes after `1.0.110` (names in the docx, modules, messages, and the service):

68. **The docx does not name the user of the computer that runs Word.** This is for `cvMdToDocx`, `cvMdTo`, `addDocxToc` and the service.
    - Before: "last modified by" was the user name set in Word, and so was the author when the template had none. With a template that records changes, it was also the author of every recorded change.
    - Now: "last modified by" is empty, the author is the one of the template or empty, and the changes recorded during the conversion have an empty author. Nothing else in the docx differs.
    - What to do: nothing. To show an author, set it in the template, or set the properties after the conversion.
69. **`src/docxFields.mjs` and `src/htmlFields.mjs` moved to `w-html2docx`,** and so did `decodeXml`, `unesc`, `editText` and `writeDocx` of `src/docxXml.mjs` and `nameOf` of `src/docxExtRels.mjs`. `escRe` is removed.
    - Before: they were files of this package. The functions of this package did not export them.
    - Now: `w-html2docx/src/docxFields.mjs`, `w-html2docx/src/htmlFields.mjs` and `w-html2docx/src/docxXml.mjs`. `w-html2docx` treats the fields of the template and of the html itself, so calling it directly gives the same result.
    - What to do: nothing, unless you import these files. Then change the path.
70. **`rmApiClient.cvMdTo` gives a fixed text when a file can not be read.**
    - Before: an `Error` of Node with the full path.
    - Now: the string `can not read opt.fpInMd: <code>`, `can not read opt.fpInTemp: <code>` or `can not read the asset file referenced in md (<the path as written in the Markdown>): <code>`, and no request is sent.
    - What to do: change the code that reads the `Error`.
71. **`stop()` of `rmApiServer` can be called again.**
    - Before: a second call while the service was stopping threw an error.
    - Now: it returns the same Promise. After `server.start()` it stops the service again.
    - What to do: nothing.
72. **The service keeps a job folder as long as a file in it is newer than 6 hours.**
    - Before: only the time of the folder itself counted, which does not change when a file in it is written again.
    - Now: the newest time of the folder and everything in it counts. A folder in which a time can not be read is kept.
    - What to do: nothing.
73. **`powershell.exe` is started from the Windows folder** (`%SystemRoot%\System32\WindowsPowerShell\v1.0`) for the tables of contents.
    - Before: by its name only, so a file of the same name in the working directory or in `PATH` could be started.
    - Now: always the one of Windows.
    - What to do: nothing.

## Documentation
To view documentation or get support, visit [docs](https://yuda-lyu.github.io/w-md2docx/global.html).
