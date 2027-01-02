import fs from 'fs'
import path from 'path'
import { pathToFileURL } from 'url'
import assert from 'assert/strict'
import { unzipSync, strFromU8 } from 'fflate'
import runWithFakeHtml2docx from './tools/fakeHtml2docx.mjs'
import { parts, buildDocx, field } from './tools/docxFixture.mjs'


//規則帳本 R-FIELD-1: 模板與md所帶之欄位於html轉docx期間之處理歸w-html2docx, 本套件不先處理; 限定資源來源者不留下讀檔、連線、詢問與不認得之欄位
describe('cvMdToDocx 模板與md所帶之欄位(假轉檔器, 不需Word)', function() {

    //check, 假轉檔器掛鉤僅支援Windows
    if (process.platform !== 'win32') {
        return
    }

    let fdTmp = path.resolve('./test/_tmp/unit-cvMdToDocxFields')
    let fdSys = path.resolve(fdTmp, 'sys') //子程序之系統暫存夾
    let fpFields = path.resolve(fdTmp, 'fields.docx') //含各種欄位之模板
    let fpFree = path.resolve(fdTmp, 'free.docx') //只有可更新之欄位
    let fpBroken = path.resolve(fdTmp, 'broken.docx')
    let lockOf = (s) => s.replace('w:fldCharType="begin"', 'w:fldLock="true" w:fldCharType="begin"')
    let paras = (codes) => codes.map((c, i) => `<w:p>${field(c, `KEEP${i}`)}</w:p>`).join('')
    let mdField = (code, text) => `<p><span style="mso-element:field-begin"></span> ${code} <span style="mso-element:field-separator"></span>${text}<span style="mso-element:field-end"></span></p>`
    let docOf = (b) => strFromU8(unzipSync(new Uint8Array(b))['word/document.xml'])
    let reMark = /W[0-9A-Za-z]{12} /g

    //makes: 假轉檔器產出docx之方式, 於子程序內執行, 引數為所收之html與模板內容
    let makes = {
        echo: '(html, temp) => temp', //如同Word將模板內容帶入結果
        fields: '() => fs.readFileSync(process.env.T_FIELDS)', //轉出含各種欄位者
        broken: `() => 'not a docx'`,
        imgs: '(html) => JSON.stringify([...html.matchAll(/ src="([A-Za-z]:[^"]*)"/g)].map((m) => fs.readFileSync(m[1], "utf8")))', //html所引用之圖檔內容
    }

    //convs: 於同一子程序內依序轉檔各案{ opt, make, reject, size, md, proto }(make為makes之鍵, size為產出該大小之檔, 皆未給者轉出fpFree; proto為轉檔期間放在Object.prototype之鍵值), 回傳各案之{ err, out, opt, html, fpHtml, temp, sys, rest }
    //  out為轉出之內容(沒有為null), 其後四者為假轉檔器所收; sys為系統暫存夾、rest為輸出夾內留下之暫存檔
    let convs = (cases) => {
        let script = [
            `import fs from 'fs'`,
            `import path from 'path'`,
            `let { default: cv } = await import(process.env.T_MOD)`,
            `let fd = process.env.T_FD, out = []`,
            //小檔讀得之Buffer與其他內容共用一塊記憶體; 以其後緊接另一個空zip之結尾, 驗證只取該檔之範圍
            `let read = fs.readFileSync`,
            `fs.readFileSync = (f, ...a) => {`,
            `    let b = read(f, ...a)`,
            `    if (!Buffer.isBuffer(b) || !/^wmd-.*[.]docx$/.test(path.basename(String(f)))) { return b }`,
            `    let u = new Uint8Array(b.length + 38)`,
            `    u.set(b, 16)`,
            `    u.set([0x50, 0x4B, 5, 6], b.length + 16)`,
            `    return Buffer.from(u.buffer, 16, b.length)`,
            `}`,
            `let makes = { ${Object.entries(makes).map(([k, v]) => `${k}: ${v}`).join(', ')} }`,
            `for (let [i, { opt = {}, make = '', reject = '', size = '', md = '# t\\n\\n內容', proto = {} }] of JSON.parse(process.env.T_CASES).entries()) {`,
            `    globalThis.fakeHtml2docxMake = makes[make]`,
            `    for (let k of ['Html', 'In', 'Temps', 'Opts']) { globalThis['fakeHtml2docx' + k] = [] }`,
            `    process.env.FAKE_HTML2DOCX_REJECT = reject`,
            `    process.env.FAKE_HTML2DOCX_SIZE = String(size)`,
            `    let fpMd = path.join(fd, 'in' + i + '.md'), fpOut = path.join(fd, 'out' + i + '.docx')`,
            `    fs.writeFileSync(fpMd, md)`,
            `    fs.rmSync(fpOut, { force: true })`,
            `    let err = null`,
            `    for (let k of Object.keys(proto)) { Object.defineProperty(Object.prototype, k, { value: proto[k], enumerable: false, configurable: true, writable: true }) }`, //不可列舉: 相依套件以for-in走訪物件
            `    await cv(fpMd, fpOut, opt).catch((e) => { err = typeof e === 'string' ? e.slice(0, 300) : 'not a string' })`,
            `    for (let k of Object.keys(proto)) { delete Object.prototype[k] }`,
            `    out.push({ err, out: fs.existsSync(fpOut) ? fs.readFileSync(fpOut, 'base64') : null, opt: globalThis.fakeHtml2docxOpts[0], html: globalThis.fakeHtml2docxHtml[0], fpHtml: globalThis.fakeHtml2docxIn[0], temp: globalThis.fakeHtml2docxTemps[0], sys: fs.readdirSync(process.env.TEMP), rest: fs.readdirSync(fd).filter((v) => v.startsWith('wmd-')) })`,
            `}`,
            `process.stdout.write('@@RESULT@@' + JSON.stringify(out))`,
        ].join('\n')
        let rs = runWithFakeHtml2docx(script, {
            fpDocx: fpFree,
            env: { T_MOD: pathToFileURL(path.resolve('./src/cvMdToDocx.mjs')).href, T_FD: fdTmp, T_FIELDS: fpFields, T_CASES: JSON.stringify(cases), TEMP: fdSys, TMP: fdSys },
        })
        for (let r of rs) {
            r.out = r.out === null ? null : Buffer.from(r.out, 'base64')
        }
        assert.deepEqual(rs.map((r) => [r.sys, r.rest]), rs.map(() => [[], []])) //不論成敗, 暫存檔皆刪除
        return rs
    }

    before(function() {
        fs.mkdirSync(fdSys, { recursive: true })
        fs.writeFileSync(fpFields, buildDocx(paras(['FILENAME', 'INCLUDETEXT "a.docx"', 'PAGE', 'NOSUCHFIELD x']) + lockOf(`<w:p>${field('AUTHOR', 'LOCKED')}</w:p>`)))
        fs.writeFileSync(fpFree, buildDocx(paras(['PAGE', 'DATE \\@ "yyyy"']) + parts.body('內容。')))
        fs.writeFileSync(fpBroken, 'not a docx')
    })

    after(function() {
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    //兩階段不得重複處理同一份文件: 欄位之記號、鎖定與還原皆於w-html2docx內
    it('模板與md含不可更新之欄位: 皆照原樣交w-html2docx(模板為原位置, html為中介html), 不改寫轉出之內容, 模板不變', function() {
        this.timeout(180000)
        let md = `# t\n\n${mdField('INCLUDETEXT x', 'A')}\n\n${mdField('PAGE', 'B')}\n\n${mdField('AUTHOR', 'C')}`
        let ori = fs.readFileSync(fpFields)
        let fpsHtml = [0, 1].map((i) => path.resolve(fdTmp, `keep${i}.html`))
        let rs = convs([{ opt: { fpInTemp: fpFields, fpOutHtml: fpsHtml[0] }, md, make: 'echo' }, { opt: { optHtml2docx: { fpInTemp: fpFields }, fpOutHtml: fpsHtml[1] }, md, make: 'echo' }])
        for (let [i, o] of rs.entries()) {
            let fpHtml = fpsHtml[i]
            assert.equal(o.err, null)
            assert.deepEqual([o.opt.fpInTemp, o.fpHtml], [fpFields, fpHtml])
            assert.equal(Buffer.from(o.temp, 'base64').equals(ori), true)
            assert.deepEqual([o.html === fs.readFileSync(fpHtml, 'utf8'), o.html.match(reMark), o.html.split('mso-element:field-begin').length - 1], [true, null, 3])
            assert.equal(o.out.equals(ori), true)
            assert.equal(fs.readFileSync(fpFields).equals(ori), true)
        }
    })

    //規則帳本 R-IMG-5
    it('md以data:網址給SVG: 交w-html2docx者為另一份引用檔案之html, 另存之html不變; 沒有者交同一份', function() {
        this.timeout(180000)
        let svg = '<svg xmlns="http://www.w3.org/2000/svg" width="20" height="10"><rect width="20" height="10"/></svg>'
        let md = `# t\n\n![a](data:image/svg+xml;base64,${Buffer.from(svg).toString('base64')})`
        let fpHtml = path.resolve(fdTmp, 'svg.html')
        let [a, b] = convs([{ opt: { fpOutHtml: fpHtml }, md, make: 'imgs' }, { opt: { fpOutHtml: path.resolve(fdTmp, 'nosvg.html') }, make: 'imgs' }])
        assert.deepEqual([a.err, a.fpHtml === fpHtml, a.html.includes('data:image/svg')], [null, false, false])
        assert.deepEqual(JSON.parse(a.out.toString()), [svg])
        assert.equal(fs.readFileSync(fpHtml, 'utf8').includes('data:image/svg'), true)
        assert.deepEqual([b.err, b.fpHtml, b.out.toString()], [null, path.resolve(fdTmp, 'nosvg.html'), '[]'])
    })

    it('模板讀不出者照原位置交轉檔器; 未給模板者不另指定; 皆不改寫轉出之內容', function() {
        this.timeout(180000)
        let [a, b] = convs([{ opt: { fpInTemp: fpBroken } }, {}])
        assert.deepEqual([a.err, a.opt.fpInTemp, b.err, Object.hasOwn(b.opt, 'fpInTemp')], [null, fpBroken, null, false])
        assert.deepEqual([a, b].map((o) => o.out.equals(fs.readFileSync(fpFree))), [true, true])
    })

    it('imgFdLimit有給: 轉出之docx不留下讀檔、連線、詢問與不認得之欄位而保留其文字, 其餘欄位不變; 未給者皆保留', function() {
        this.timeout(180000)
        let rs = convs([
            { opt: { fpInTemp: fpFields, imgFdLimit: true }, make: 'echo' }, //由模板帶入者
            { opt: { fpInTemp: fpFree, imgFdLimit: fdTmp }, make: 'fields' }, //由md帶入者
            { opt: { fpInTemp: fpFree, imgFdLimit: true } },
            { opt: { fpInTemp: fpFree }, make: 'fields' },
            { opt: { fpInTemp: fpFree, optMd2html: { imgFdLimit: fdTmp } }, make: 'fields' },
        ])
        assert.deepEqual(rs.map((o) => o.err), [null, null, null, null, null])
        for (let o of [rs[0], rs[1], rs[4]]) {
            let s = docOf(o.out)
            assert.deepEqual([/INCLUDETEXT|NOSUCHFIELD/.test(s), [0, 1, 2, 3].every((i) => s.includes(`KEEP${i}`)), / FILENAME /.test(s), / PAGE /.test(s), / AUTHOR /.test(s)], [false, true, true, true, true])
        }
        assert.equal(rs[2].out.equals(fs.readFileSync(fpFree)), true) //沒有此類欄位者不改寫
        assert.equal(rs[3].out.equals(fs.readFileSync(fpFields)), true)
    })

    //dspec V4: 只讀自有屬性
    it('放在原型上之模板與限定資料夾不採用: 不另指定模板, 轉出之欄位皆保留', function() {
        this.timeout(180000)
        for (let o of convs([{ proto: { fpInTemp: fpFields }, make: 'fields' }, { proto: { imgFdLimit: fdTmp }, make: 'fields' }])) {
            assert.deepEqual([o.err, Object.hasOwn(o.opt, 'fpInTemp')], [null, false])
            assert.equal(o.out.equals(fs.readFileSync(fpFields)), true)
        }
    })

    it('轉檔失敗、或限定資源來源而轉出者讀不出時reject字串, 不產出docx; 未限定者不讀取轉出之內容', function() {
        this.timeout(180000)
        let [a, b, c, d, e] = convs([
            { opt: { fpInTemp: fpFields }, md: `# t\n\n${mdField('AUTHOR', 'C')}`, reject: 'boom' },
            { opt: { fpInTemp: fpFields }, make: 'broken' },
            { opt: { imgFdLimit: true }, make: 'broken' },
            { make: 'broken' },
            { opt: { imgFdLimit: true }, size: 2 ** 31 }, //逾單檔可讀入之上限(不實寫)
        ])
        let msg = 'Failed to convert html to docx: can not restore the fields: invalid zip data'
        assert.deepEqual([a, c].map((o) => [o.err, o.out === null]), [['Failed to convert html to docx: boom', true], [msg, true]])
        assert.deepEqual([b, d].map((o) => [o.err, o.out.toString()]), [[null, 'not a docx'], [null, 'not a docx']])
        assert.deepEqual([e.err, e.out], ['Failed to convert html to docx: can not restore the fields: docx is too large to be read into memory in one piece (2147483648 bytes, over the limit of 2147483647 bytes = 2 GiB)', null])
    })

})
