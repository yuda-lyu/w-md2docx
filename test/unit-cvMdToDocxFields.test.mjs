import fs from 'fs'
import path from 'path'
import { pathToFileURL } from 'url'
import assert from 'assert/strict'
import { unzipSync, strFromU8 } from 'fflate'
import runWithFakeHtml2docx from './tools/fakeHtml2docx.mjs'
import { parts, buildDocx, field } from './tools/docxFixture.mjs'


//規則帳本 R-FIELD-1: 模板與md所帶之欄位, 於html轉docx期間只有可更新者會更新, 轉出後解除; 限定資源來源者不留下讀檔、連線、詢問與不認得之欄位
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
    let docOf = (b64) => strFromU8(unzipSync(new Uint8Array(Buffer.from(b64, 'base64')))['word/document.xml'])
    let hashParts = (u8) => Object.entries(unzipSync(new Uint8Array(u8))).map(([k, v]) => `${k}:${Buffer.from(v).toString('base64')}`).join('\n')
    let reMark = /W[0-9A-Za-z]{12} /g

    //makes: 假轉檔器產出docx之方式, 於子程序內執行, 引數為所收之html與模板內容
    let makes = {
        echo: '(html, temp) => temp', //如同Word將模板內容帶入結果
        fields: '() => fs.readFileSync(process.env.T_FIELDS)', //轉出含各種欄位者
        broken: `() => 'not a docx'`,
        //各欄位之代碼為html內者(含記號), 且已鎖定
        html: `(html) => {
            let z = unzipSync(new Uint8Array(fs.readFileSync(process.env.FAKE_HTML2DOCX_DOCX)))
            let codes = [...html.matchAll(/field-begin"><\\/span>(.*?)<span style="mso-element:field-separator/g)].map((m) => m[1].replace(/<[^>]*>/g, ''))
            let s = codes.map((c) => '<w:p><w:r><w:fldChar w:fldCharType="begin" w:fldLock="1"/></w:r><w:r><w:instrText xml:space="preserve">' + c + '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>x</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>').join('')
            z['word/document.xml'] = strToU8(strFromU8(z['word/document.xml']).replace(/(<w:body>)[\\s\\S]*(<w:sectPr)/, (m, a, b) => a + s + b))
            return zipSync(z)
        }`,
    }

    //convs: 於同一子程序內依序轉檔各案{ opt, make, reject, size, md, proto }(make為makes之鍵, size為產出該大小之檔, 皆未給者轉出fpFree; proto為轉檔期間放在Object.prototype之鍵值), 回傳各案之{ err, out, opt, html, fpHtml, temp, sys, rest }
    //  out為轉出之內容(沒有為null), 其後四者為假轉檔器所收; sys為系統暫存夾、rest為輸出夾內留下之暫存檔
    let convs = (cases) => {
        let script = [
            `import fs from 'fs'`,
            `import path from 'path'`,
            `import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate'`,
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

    it('模板含不可更新之欄位: 轉檔器所收者為暫存之副本, 其內鎖定且讀檔與不認得者之代碼前有記號; 轉出後還原為原內容, 模板不變', function() {
        this.timeout(180000)
        let ori = fs.readFileSync(fpFields)
        for (let o of convs([{ opt: { fpInTemp: fpFields }, make: 'echo' }, { opt: { optHtml2docx: { fpInTemp: fpFields } }, make: 'echo' }])) {
            assert.equal(o.err, null)
            let fpUsed = o.opt.fpInTemp
            assert.deepEqual([path.dirname(fpUsed), /^wmd2docx_.*\.docx$/.test(path.basename(fpUsed))], [fdSys, true])
            let s = docOf(o.temp)
            assert.equal((s.match(/ w:fldLock="true"/g) || []).length, 4) //FILENAME、INCLUDETEXT、NOSUCHFIELD與原已鎖定之AUTHOR
            let marks = s.match(reMark)
            assert.deepEqual([marks.length, new Set(marks).size, s.includes(`${marks[0]} INCLUDETEXT`), s.includes(`${marks[0]} NOSUCHFIELD`)], [2, 1, true, true])
            assert.equal(hashParts(o.out) === hashParts(ori), true) //只剩原已鎖定者之鎖定
            assert.equal(fs.readFileSync(fpFields).equals(ori), true)
        }
    })

    it('模板沒有不可更新之欄位, 或讀不出者, 照原位置交轉檔器; 未給模板者不另指定; 皆不改寫轉出之內容', function() {
        this.timeout(180000)
        let [a, b, c] = convs([{ opt: { fpInTemp: fpFree } }, { opt: { fpInTemp: fpBroken } }, {}])
        assert.deepEqual([a.err, a.opt.fpInTemp, b.err, b.opt.fpInTemp, c.err, Object.hasOwn(c.opt, 'fpInTemp')], [null, fpFree, null, fpBroken, null, false])
        assert.deepEqual([a, b, c].map((o) => o.out.equals(fs.readFileSync(fpFree))), [true, true, true])
    })

    it('md含不可更新之欄位: 交Word之html於代碼前加記號, 可更新者不變, 另存之html不加; 轉出後移除記號, 不解除轉出者之鎖定', function() {
        this.timeout(180000)
        let md = `# t\n\n${mdField('INCLUDETEXT x', 'A')}\n\n${mdField('PAGE', 'B')}\n\n${mdField('AUTHOR', 'C')}`
        let fpHtml = path.resolve(fdTmp, 'keep.html')
        let fpHtml2 = path.resolve(fdTmp, 'keep2.html')
        let [o, o2, o3] = convs([{ opt: { fpOutHtml: fpHtml }, md, make: 'html' }, { opt: { fpOutHtml: fpHtml2 } }, { opt: { fpInTemp: fpFields }, md, make: 'echo' }])
        assert.equal(o.err, null)
        assert.equal(o.html.match(reMark).length, 2)
        assert.deepEqual([/W[0-9A-Za-z]{12} (?:<[^>]*>)* *INCLUDETEXT x/, /W[0-9A-Za-z]{12} (?:<[^>]*>)* *PAGE/, /W[0-9A-Za-z]{12} (?:<[^>]*>)* *AUTHOR/].map((re) => re.test(o.html)), [true, false, true])
        let html = fs.readFileSync(fpHtml, 'utf8')
        assert.deepEqual([html.match(reMark), html.split('mso-element:field-begin').length - 1, o.fpHtml === fpHtml, path.extname(o.fpHtml)], [null, 3, false, '.html'])
        let s = docOf(o.out)
        assert.deepEqual([s.match(/W[0-9A-Za-z]{12}/g), (s.match(/fldLock="1"/g) || []).length], [null, 3])
        assert.deepEqual(['INCLUDETEXT x', 'PAGE', 'AUTHOR'].map((v) => s.includes(v)), [true, true, true])

        //沒有欄位者照用原中介html
        assert.deepEqual([o2.err, o2.fpHtml], [null, fpHtml2])

        //模板亦有者, 兩者所加之記號相同, 轉出後皆移除
        assert.equal(o3.err, null)
        assert.equal(o3.html.match(reMark)[0], docOf(o3.temp).match(reMark)[0])
        assert.equal(hashParts(o3.out) === hashParts(fs.readFileSync(fpFields)), true)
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

    it('轉檔失敗、或轉出者讀不出而無法還原時reject字串, 不產出docx; 沒有須處理者不讀取轉出之內容', function() {
        this.timeout(180000)
        let [a, b, c, d, e] = convs([
            { opt: { fpInTemp: fpFields }, md: `# t\n\n${mdField('AUTHOR', 'C')}`, reject: 'boom' },
            { opt: { fpInTemp: fpFields }, make: 'broken' },
            { opt: { imgFdLimit: true }, make: 'broken' },
            { make: 'broken' },
            { opt: { imgFdLimit: true }, size: 2 ** 31 }, //逾單檔可讀入之上限(不實寫)
        ])
        let msg = 'Failed to convert html to docx: can not restore the fields: invalid zip data'
        assert.deepEqual([a, b, c].map((o) => [o.err, o.out === null]), [['Failed to convert html to docx: boom', true], [msg, true], [msg, true]])
        assert.deepEqual([d.err, d.out.toString()], [null, 'not a docx'])
        assert.deepEqual([e.err, e.out], ['Failed to convert html to docx: can not restore the fields: docx is too large to be read into memory in one piece (2147483648 bytes, over the limit of 2147483647 bytes = 2 GiB)', null])
    })

})
