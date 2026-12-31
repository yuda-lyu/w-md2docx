import fs from 'fs'
import assert from 'assert'
import { zipSync, strToU8 } from 'fflate'
import chkDocxRels from '../src/docxExtRels.mjs'
import { withClosedCount } from './tools/jsdomSpy.mjs'


//規則帳本 R-SEC-8: docx是否含超連結以外之外部關聯或夾帶之匯入內容(altChunk), 有者回傳其說明; 無法判定者reject
describe('docxExtRels(docx之關聯)', function() {

    let nsPkg = 'http://schemas.openxmlformats.org/package/2006/relationships'
    let nsDoc = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    let nsStrict = 'http://purl.oclc.org/ooxml/officeDocument/relationships'
    let msgExt = 'must not contain external relationships other than hyperlinks'
    let msgChunk = 'must not contain imported documents (altChunk)'

    let rels = (inner) => `<?xml version="1.0" encoding="UTF-8"?>\n<Relationships xmlns="${nsPkg}">${inner}</Relationships>`
    let rel = (type, attrs) => `<Relationship Id="r1" Type="${type}" Target="x" ${attrs}/>`
    let zip = (files) => zipSync(Object.fromEntries(Object.entries(files).map(([k, v]) => [k, typeof v === 'string' ? strToU8(v) : v])))

    //one: 只有一個關聯檔之docx
    let one = (xml) => zip({ 'word/_rels/document.xml.rels': xml })

    it('內建模板可收(空字串)', async function() {
        assert.strict.equal(await chkDocxRels(new Uint8Array(fs.readFileSync('./src/templates/temp.docx'))), '')
        assert.strict.equal(await chkDocxRels(fs.readFileSync('./src/templates/temp.docx')), '') //Buffer亦可
    })

    it('TargetMode為External而型別不是超連結者不收, 不論型別', async function() {
        for (let k of ['image', 'attachedTemplate', 'oleObject', 'subDocument', 'frame', 'audio', 'hyperlinks', 'Hyperlink', 'hyperlink ', '']) {
            assert.strict.equal(await chkDocxRels(one(rels(rel(`${nsDoc}/${k}`, 'TargetMode="External"')))), msgExt, k)
        }
        assert.strict.equal(await chkDocxRels(one(rels('<Relationship Id="r1" Target="x" TargetMode="External"/>'))), msgExt) //沒有型別
    })

    it('超連結(過渡與嚴格兩種型別名稱)可收; 與其他外部關聯並存者不收, 不論先後', async function() {
        for (let ns of [nsDoc, nsStrict]) {
            let link = rel(`${ns}/hyperlink`, 'TargetMode="External"')
            let img = rel(`${ns}/image`, 'TargetMode="External"')
            assert.strict.equal(await chkDocxRels(one(rels(link + link))), '', ns)
            assert.strict.equal(await chkDocxRels(one(rels(link + img))), msgExt, ns)
            assert.strict.equal(await chkDocxRels(one(rels(img + link))), msgExt, ns)
        }
    })

    it('夾帶之匯入內容(altChunk)不收: 過渡與嚴格兩種型別名稱, 不論有無TargetMode與其值、大小寫、前後空白、實體編碼; 名稱相近者可收', async function() {
        for (let ns of [nsDoc, nsStrict]) {
            for (let v of ['', 'TargetMode="Internal"', 'TargetMode=""']) {
                assert.strict.equal(await chkDocxRels(one(rels(rel(`${ns}/aFChunk`, v)))), msgChunk, `${ns} ${v}`)
            }
            assert.strict.equal(await chkDocxRels(one(rels(rel(`${ns}/aFChunk`, 'TargetMode="External"')))) !== '', true, ns)
            assert.strict.equal(await chkDocxRels(one(rels(rel(`${ns}/image`, '') + rel(`${ns}/aFChunk`, '')))), msgChunk, ns) //位於其他關聯之後
        }
        for (let type of [`${nsDoc}/AFCHUNK`, `${nsDoc}/afchunk`, ` ${nsDoc}/aFChunk `, `${nsDoc}/&#97;FChunk`, 'http://example.com/other/aFChunk']) {
            assert.strict.equal(await chkDocxRels(one(rels(rel(type, '')))), msgChunk, type)
        }
        for (let type of [`${nsDoc}/aFChunks`, `${nsDoc}/aFChunk/x`, `${nsDoc}/xaFChunk`, 'aFChunk']) {
            assert.strict.equal(await chkDocxRels(one(rels(rel(type, '')))), '', type)
        }
        assert.strict.equal(await chkDocxRels(one(rels(`<Relationship Id="r1" Type="${nsDoc}/image" Target="media/aFChunk"/>`))), '') //只看型別
        assert.strict.equal(await chkDocxRels(zip({ 'word/_rels/document.xml.rels': rels(''), 'word/_rels/header1.xml.rels': rels(rel(`${nsDoc}/aFChunk`, '')) })), msgChunk)
    })

    it('沒有TargetMode、或其值不是External者可收', async function() {
        for (let v of ['', 'TargetMode="Internal"', 'TargetMode=""', 'TargetMode="Externals"', 'Mode="External"']) {
            assert.strict.equal(await chkDocxRels(one(rels(rel(`${nsDoc}/image`, v)))), '', v)
        }
        assert.strict.equal(await chkDocxRels(one(rels(`<!-- ${rel(`${nsDoc}/image`, 'TargetMode="External"')} -->`))), '') //註解內者不是關聯
    })

    it('TargetMode之寫法: 大小寫、前後空白、屬性次序、單引號、實體編碼、前綴皆辨認', async function() {
        for (let v of ['TargetMode="external"', 'TargetMode="EXTERNAL"', 'TargetMode=" External "', 'TargetMode="\n\tExternal"', `TargetMode='External'`, 'TargetMode = "External"', 'TargetMode="&#69;xternal"', 'TargetMode="&#x45;xternal"', 'targetmode="External"', `xmlns:z="${nsPkg}" z:TargetMode="External"`]) {
            assert.strict.equal(await chkDocxRels(one(rels(rel(`${nsDoc}/image`, v)))), msgExt, v)
        }
        assert.strict.equal(await chkDocxRels(one(rels(`<Relationship TargetMode="External" Target="x" Type="${nsDoc}/image" Id="r1"/>`))), msgExt)
        assert.strict.equal(await chkDocxRels(one(`<p:Relationships xmlns:p="${nsPkg}"><p:Relationship Id="r1" Type="${nsDoc}/image" Target="x" TargetMode="External"></p:Relationship></p:Relationships>`)), msgExt)
    })

    it('全部關聯檔皆檢查: 頁首、頁尾、設定、根目錄、較後面之檔; 副檔名大小寫、反斜線、百分號編碼之名稱亦同', async function() {
        let ok = rels(rel(`${nsDoc}/image`, ''))
        let bad = rels(rel(`${nsDoc}/image`, 'TargetMode="External"'))
        for (let k of ['_rels/.rels', 'word/_rels/header1.xml.rels', 'word/_rels/footer1.xml.rels', 'word/_rels/settings.xml.rels', 'customXml/_rels/item1.xml.rels', 'WORD/_RELS/A.XML.RELS', 'word\\_rels\\a.xml.rels', 'word/_rels/a.xml%2Erels', 'word/_rels/a.xml.rels/[0].last.piece', 'word/_rels/100%.xml.rels']) {
            assert.strict.equal(await chkDocxRels(zip({ 'word/_rels/document.xml.rels': ok, [k]: bad })), msgExt, k)
            assert.strict.equal(await chkDocxRels(zip({ 'word/_rels/document.xml.rels': ok, [k]: ok })), '', k)
        }
        assert.strict.equal(await chkDocxRels(zip({ 'word/_rels/document.xml.rels': ok, 'word/document.xml': bad })), '') //不是關聯檔者不看
    })

    it('編碼: UTF-8與UTF-16(有無BOM)皆辨認, 其他編碼與不合法之位元組reject', async function() {
        let xml = rels(rel(`${nsDoc}/image`, 'TargetMode="External"')).replace(' encoding="UTF-8"', '')
        let bom = String.fromCharCode(0xFEFF)
        let le = Buffer.from(xml, 'utf16le')
        let be = Buffer.from(le).swap16()
        for (let b of [Buffer.from(bom + xml), le, be, Buffer.from(bom + xml, 'utf16le'), Buffer.from(bom + xml, 'utf16le').swap16()]) {
            assert.strict.equal(await chkDocxRels(one(new Uint8Array(b))), msgExt)
        }
        for (let e of ['utf-8', 'UTF-16']) {
            assert.strict.equal(await chkDocxRels(one(xml.replace('?>', ` encoding='${e}'?>`))), msgExt, e)
        }
        for (let e of ['UTF-7', 'big5', 'UTF-32', '']) {
            await assert.rejects(chkDocxRels(one(xml.replace('?>', ` encoding="${e}"?>`))), { message: 'unsupported encoding of a relationships part' }, e)
        }
        await assert.rejects(chkDocxRels(one(new Uint8Array([...Buffer.from(rels('')), 0xff]))), Error)
        await assert.rejects(chkDocxRels(one(new Uint8Array(Buffer.from(rels(rel(`${nsDoc}/image`, 'x="\xff"')), 'latin1')))), Error) //位於屬性值內者亦然
    })

    it('內容不是docx、沒有關聯檔、關聯檔不是合法XML、含DTD、名稱重複者reject', async function() {
        let ok = rels('')
        let tpl = fs.readFileSync('./src/templates/temp.docx')
        for (let b of [Buffer.alloc(0), Buffer.from('not a docx'), tpl.subarray(0, 5000)]) {
            await assert.rejects(chkDocxRels(new Uint8Array(b)), { message: 'invalid zip data' })
        }
        await assert.rejects(chkDocxRels(zip({ 'word/document.xml': ok })), { message: 'no relationships part' })
        for (let xml of ['', 'x', ok.replace('</Relationships>', ''), `${ok}x`, rels('<Relationship Id="a" Id="b"/>'), rels('&e;')]) {
            await assert.rejects(chkDocxRels(one(xml)), Error, xml)
        }
        await assert.rejects(chkDocxRels(one(ok.replace('<Relationships', '<!DOCTYPE Relationships [<!ENTITY e "External">]><Relationships'))), { message: 'a relationships part must not have a DTD' })
        for (let k of ['word/_rels/DOCUMENT.xml.rels', 'word\\_rels\\document.xml.rels', 'word/_rels/document%2Exml.rels']) {
            await assert.rejects(chkDocxRels(zip({ 'word/_rels/document.xml.rels': ok, [k]: ok })), { message: 'duplicate relationships part' }, k)
        }
    })

    it('關聯檔之個數與解開後之大小有上限(1000個、合計4 MiB), 恰為上限者照常檢查', async function() {
        this.timeout(120000)
        let msg = { message: 'relationships parts are too many or too large' }
        let ok = rels('')
        let ext = rels(rel(`${nsDoc}/image`, 'TargetMode="External"'))
        let many = (n) => zip(Object.fromEntries(Array.from({ length: n }, (_, i) => [`word/_rels/a${i}.xml.rels`, i === 0 ? ext : ok])))
        assert.strict.equal(await chkDocxRels(many(1000)), msgExt) //第一個檔即查得, 不必解析其餘各檔
        await assert.rejects(chkDocxRels(many(1001)), msg)
        let max = 4 * 1024 * 1024
        let pad = (n) => `${ok}<!--${'a'.repeat(n - ok.length - 7)}-->`
        for (let level of [0, 6]) { //未壓縮存放者亦同
            let one2 = (n) => zipSync({ 'word/_rels/a.xml.rels': [strToU8(ok), { level }], 'word/_rels/b.xml.rels': [strToU8(pad(n - ok.length)), { level }] })
            assert.strict.equal(await chkDocxRels(one2(max)), '', level)
            await assert.rejects(chkDocxRels(one2(max + 1)), msg, level)
        }

        //宣告之大小小於實際者: 未壓縮存放者以實際佔用計
        let b = Buffer.from(zipSync({ 'word/_rels/a.xml.rels': [strToU8(pad(max + 1)), { level: 0 }] }))
        let i = b.lastIndexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]))
        assert.strict.equal(b.readUInt32LE(i + 24), max + 1)
        b.writeUInt32LE(1, i + 24)
        await assert.rejects(chkDocxRels(new Uint8Array(b)), msg)
    })

    it('解析用之視窗逐一關閉, 且各檔之間讓出事件循環', async function() {
        let ok = rels('')
        let { value, opened, closed } = await withClosedCount(() => chkDocxRels(zip({ 'a.rels': ok, 'b.rels': ok, 'c.rels': ok })))
        assert.strict.deepEqual([value, opened, closed], ['', 3, 3])
        let r = await withClosedCount(() => chkDocxRels(zip({ 'a.rels': rels(rel(`${nsDoc}/image`, 'TargetMode="External"')), 'b.rels': ok })))
        assert.strict.deepEqual([r.value, r.opened, r.closed], [msgExt, 1, 1]) //查得即止
        let n = 0
        let id = null
        let count = () => {
            n++
            id = setImmediate(count)
        }
        count()
        await chkDocxRels(zip(Object.fromEntries(Array.from({ length: 20 }, (_, i) => [`${i}.rels`, ok]))))
        clearImmediate(id)
        assert.strict.equal(n >= 20, true, `${n}`)
    })

})
