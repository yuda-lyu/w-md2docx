import fs from 'fs'
import assert from 'assert/strict'
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate'
import { scanFields, kindOf, genMark, lockFields, unlockFields, dropFields, hasBannedFields } from '../src/docxFields.mjs'
import { field, listFields } from './tools/docxFixture.mjs'


//規則帳本 R-FIELD-1: Word 處理期間只有可更新之欄位會更新, 其餘鎖定而保有原文字, 存檔後解除
describe('docxFields(欄位之判讀與於Word更新期間保有原文字)', function() {

    let nsW = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    let doc = (s) => `<w:document xmlns:w="${nsW}"><w:body><w:p>${s}</w:p></w:body></w:document>`
    let mk = (parts) => zipSync(Object.fromEntries(Object.entries({ '[Content_Types].xml': '<Types/>', ...parts }).map(([k, v]) => [k, typeof v === 'string' ? strToU8(v) : v])))
    let get = (u8, name = 'word/document.xml') => strFromU8(unzipSync(u8)[name])
    let run = (tag, s, rPr = '') => `<w:r>${rPr === '' ? '' : `<w:rPr>${rPr}</w:rPr>`}<w:${tag} xml:space="preserve">${s}</w:${tag}></w:r>`
    let code = (s, rPr) => run('instrText', s, rPr)
    let chr = (type, attr = '') => `<w:r><w:fldChar w:fldCharType="${type}"${attr}/></w:r>`
    //cx: 以代碼區之XML組成欄位
    let cx = (x, text = 'KEEP') => `${chr('begin')}${x}${chr('separate')}${run('t', text)}${chr('end')}`
    //kinds: 各欄位之種類, 依起點排序
    let kinds = (x, hide) => scanFields(doc(x)).map((f) => kindOf(f, hide))
    let nLock = (s) => (s.match(/ w:fldLock="true"/g) || []).length

    //asWord: 仿Word存檔後之寫法: 鎖定寫成1而置於類型之後; 代碼文字可能於任意處拆成兩段, 前後有空白之段才帶空白保留之設定
    let instr = (t) => `<w:instrText${/^\s|\s$/.test(t) ? ' xml:space="preserve"' : ''}>${t}</w:instrText>`
    let asWord = (u8, nCut = 0) => {
        let z = unzipSync(u8)
        for (let k of Object.keys(z).filter((k) => /\.xml$/.test(k))) {
            let s = strFromU8(z[k]).replace(/<w:fldChar w:fldLock="true" w:fldCharType="begin"\/>/g, '<w:fldChar w:fldCharType="begin" w:fldLock="1"/>')
            if (nCut > 0) {
                s = s.replace(/<w:instrText xml:space="preserve">([^<]*)<\/w:instrText>/g, (m, t) => `${instr(t.slice(0, nCut))}</w:r><w:r>${instr(t.slice(nCut))}`)
            }
            z[k] = strToU8(s)
        }
        return zipSync(z)
    }

    //listKinds: 各名稱之種類; 可更新者只用文件自身之內容、日期或計算
    let listKinds = {
        free: [
            'TOC \\o "1-3"', 'TC "x"', 'TOA \\c 1', 'TA \\l "x"', 'INDEX', 'XE "x"',
            'REF bm \\h', 'PAGEREF bm \\h', 'NOTEREF bm', 'FTNREF bm', 'STYLEREF 1', 'SEQ 圖', 'HYPERLINK "https://x.com/"',
            'PAGE', 'NUMPAGES', 'SECTION', 'SECTIONPAGES', 'NUMWORDS', 'NUMCHARS', 'REVNUM',
            'DATE \\@ "yyyy"', 'TIME', 'CREATEDATE', 'SAVEDATE', 'PRINTDATE', 'EDITTIME',
            'TITLE', 'SUBJECT', 'KEYWORDS', 'COMMENTS', 'DOCVARIABLE v',
            '= 1 + 2', '=1+2', 'IF 1 = 1 "Y" "N"', 'COMPARE 1 = 1', 'QUOTE "x"', 'SET bm "x"',
            'SYMBOL 65', 'EQ \\f(1,2)', 'ADVANCE \\r1', 'LISTNUM', 'AUTONUM', 'AUTONUMLGL', 'AUTONUMOUT', 'BIDIOUTLINE',
            'INFO TITLE', 'info "NumPages"', 'INFO CREATEDATE', 'DOCPROPERTY Title', 'DOCPROPERTY "Pages"', 'DOCPROPERTY Category \\* MERGEFORMAT',
        ],
        keep: [
            'FILENAME', 'FILENAME \\p', 'FILESIZE', 'AUTHOR', 'LASTSAVEDBY', 'USERNAME', 'USERINITIALS', 'USERADDRESS', 'TEMPLATE \\p',
            'INFO', 'INFO AUTHOR', 'INFO FILENAME', 'INFO "Template"', 'INFO TITLES', 'INFO "TITLE x"', 'INFO "TITLE',
            'DOCPROPERTY Author', 'DOCPROPERTY Company', 'DOCPROPERTY "My Title"', 'DOCPROPERTY 自訂',
            'AUTOTEXT x', 'AUTOTEXTLIST "x"', 'GLOSSARY x',
            'FORMTEXT', 'FORMCHECKBOX', 'FORMDROPDOWN', 'MACROBUTTON m x', 'GOTOBUTTON b x', 'ADDIN x', 'CONTROL x', 'HTMLCONTROL x', 'EMBED x', 'SHAPE \\* MERGEFORMAT', 'PRINT "x"', 'PRIVATE',
            'MERGEFIELD x', 'MERGEREC', 'MERGESEQ', 'NEXT', 'NEXTIF 1 = 1', 'SKIPIF 1 = 1', 'ADDRESSBLOCK', 'GREETINGLINE',
            'BARCODE "1"', 'DISPLAYBARCODE "1" QR', 'MERGEBARCODE x QR', 'BIBLIOGRAPHY', 'CITATION x',
        ],
        load: ['INCLUDEPICTURE "x"', 'INCLUDETEXT "x"', 'INCLUDE "x"', 'IMPORT "x"', 'LINK a "b"', 'DDE a b', 'DDEAUTO a b', 'DATABASE \\d "x"', 'ASK bm "x"', 'FILLIN "x"', 'RD "x"'],
        odd: ['', 'x', 'bm', 'NOSUCHFIELD x', 'PAGES', 'PAGE1', 'PAGE,', 'PAGE-X', 'IFX 1', '"PAGE"', '\'PAGE\'', '1', '\\* MERGEFORMAT', '頁'],
    }

    it('kindOf: 清單內之各名稱; 清單外之名稱、名稱帶引號、名稱後緊接其他字元、沒有代碼者為讀不出', function() {
        for (let [kind, codes] of Object.entries(listKinds)) {
            for (let c of codes) {
                assert.deepEqual(kinds(field(c, 'x')), [kind], c)
                assert.deepEqual(kinds(`<w:fldSimple w:instr=" ${c.replace(/"/g, '&quot;')} "><w:r><w:t>x</w:t></w:r></w:fldSimple>`), [kind], `fldSimple ${c}`)
            }
        }
    })

    //名稱讀到一半即結束時(如其後之內容讀不到), 不致將不可更新者當成可更新者
    it('可更新之名稱皆不是不可更新之名稱之開頭', function() {
        let namesOf = (ks) => [...new Set(ks.flatMap((k) => listKinds[k]).map((c) => c.match(/^[A-Z]*/)[0]).filter((v) => v !== ''))]
        let free = namesOf(['free']).filter((v) => v !== 'INFO' && v !== 'DOCPROPERTY')
        assert.equal(free.length > 40, true)
        assert.deepEqual(namesOf(['keep', 'load']).filter((v) => free.some((f) => v.startsWith(f))), [])
    })

    it('kindOf: 大小寫、前後空白、名稱後緊接引號或反斜線、分散於多段文字、實體編碼、CDATA、無結果者, 同一般寫法', function() {
        let en = (s) => [...s].map((c) => `&#x${c.charCodeAt(0).toString(16)};`).join('')
        for (let [name, kind] of [['page', 'free'], ['Fillin', 'load'], ['Author', 'keep'], ['nosuch', 'odd']]) {
            for (let s of [name, name.toUpperCase(), `\t${name}\n`, `\r\n  ${name}  `, `${name}"q"`, `${name}\\* Upper`, en(name), `${name.slice(0, 2)}<!-- x -->${name.slice(2)}`, `<![CDATA[ ${name} ]]>`]) {
                assert.deepEqual(kinds(cx(code(s))), [kind], s)
            }
            assert.deepEqual(kinds(cx([...` ${name} `].map((c) => code(c)).join(''))), [kind], name)
            assert.deepEqual(kinds(cx(`${code(name.slice(0, 1))}<w:proofErr w:type="spellStart"/><w:bookmarkStart w:id="1" w:name="b"/>${code(name.slice(1))}<w:bookmarkEnd w:id="1"/>`)), [kind], name)
            assert.deepEqual(kinds(cx(`${code(name.slice(0, 1))}</w:p><w:p><w:pPr><w:jc w:val="both"/></w:pPr>${code(name.slice(1))}`)), [kind], name) //跨段落
            assert.deepEqual(kinds(`${chr('begin')}${code(name)}${chr('end')}`), [kind], name)
            assert.deepEqual(kinds(cx(code(`${String.fromCharCode(160)}${name}`))), ['odd'], name)
            assert.deepEqual(kinds(cx(code(`${name}${String.fromCharCode(160)}`))), ['odd'], name)
        }
    })

    it('kindOf: 名稱由其他欄位組成、其前或其中有文字以外之內容、含已刪除之修訂者為讀不出; 名稱結束後者不影響', function() {
        let q = field('QUOTE "A"', 'A')
        let cases = [
            [`${q}${code(' x')}`, ['odd', 'free']],
            [`${code('PA')}${q}${code('GE ')}`, ['odd', 'free']],
            [`${code('PAGE')}${q}`, ['odd', 'free']],
            [`${code('PAGE ')}${q}`, ['free', 'free']],
            [`${code('IF 1 = 1 "')}${field('INCLUDEPICTURE "x"', 'P')}${code('" "n"')}`, ['free', 'load']],
            [`${code('INFO')}${q}`, ['odd', 'free']],
            [`${code('INFO ')}${q}`, ['keep', 'free']],
            [`${code('INFO TITLE')}${q}`, ['keep', 'free']],
            [`${code('INFO "TITLE"')}${q}`, ['free', 'free']],
            [code('INFO TITLE'), ['free']],
            [run('t', ' PAGE '), ['odd']], //一般文字
            [`${code('PAGE')}${run('t', 'X')}`, ['odd']],
            [`${code('PA')}<w:r><w:tab/></w:r>${code('GE')}`, ['odd']],
            [`${code('PA')}<w:hyperlink>${code('GE')}</w:hyperlink>`, ['odd']],
            [`${code(' PAGE ')}<w:del>${run('delInstrText', 'x')}</w:del>`, ['odd']],
            [`${code(' PAGE ')}<w:moveFrom>${code('x')}</w:moveFrom>`, ['odd']],
            [`<w:ins>${code(' PAGE ')}</w:ins>`, ['free']],
        ]
        for (let [x, exp] of cases) {
            assert.deepEqual(kinds(cx(x)), exp, x)
        }
    })

    it('kindOf: 各段代碼文字之隱藏設定不一致者為讀不出; 樣式內有隱藏設定時另看字元樣式與段落', function() {
        for (let v of ['<w:vanish/>', '<w:specVanish/>', '<w:webHidden/>', '<w:vanish w:val="0"/>']) {
            assert.deepEqual(kinds(cx(`${code(' PAGE ', v)}${code('x')}`)), ['odd'], v)
            assert.deepEqual(kinds(cx(`${code(' PAGE ')}${code('x', v)}`)), ['odd'], v)
            assert.deepEqual(kinds(cx(`${code(' PAGE ', v)}${code('x', v)}`)), ['free'], v)
        }
        assert.deepEqual(kinds(cx(`${code(' PAGE ', '<w:b/>')}${code('x')}`)), ['free'])
        for (let [a, b] of [['<w:vanish/>', '<w:vanish w:val="0"/>'], ['<w:vanish/><w:webHidden/>', '<w:webHidden/>']]) {
            assert.deepEqual(kinds(cx(`${code(' PAGE ', a)}${code('x', b)}`)), ['odd'], b)
        }
        for (let x of [`${code(' PAGE ', '<w:rStyle w:val="a"/>')}${code('x')}`, `${code(' PAGE ')}</w:p><w:p>${code('x')}`]) {
            assert.deepEqual([kinds(cx(x)), kinds(cx(x), true)], [['free'], ['odd']], x)
        }
        assert.deepEqual(kinds(cx(`${code(' PAGE ', '<w:rStyle w:val="a"/>')}<w:proofErr w:type="spellStart"/>${code('x', '<w:rStyle w:val="a"/>')}`), true), ['free']) //同一段落而設定相同

        //樣式之隱藏設定由樣式部件判定
        let x = cx(`${code(' PAGE ', '<w:rStyle w:val="a"/>')}${code('x')}`)
        let styles = (s, tag = 'styles') => `<w:${tag} xmlns:w="${nsW}"><w:style w:styleId="a"><w:rPr>${s}</w:rPr></w:style></w:${tag}>`
        for (let [xml, exp] of [[styles('<w:vanish/>'), 1], [styles('<w:specVanish />'), 1], [styles('<w:webHidden/>'), 1], [styles('<w:b/>'), 0], [styles('<w:vanish/>', 'settings'), 0]]) {
            let { u8 } = lockFields(mk({ 'word/document.xml': doc(x), 'word/a.xml': xml }))
            assert.equal(nLock(get(u8)), exp, xml)
        }
    })

    it('scanFields: 依起點列出各欄位與其結果文字; 沒有結束或分隔者該位置為null; 文字方塊與註腳內之欄位自成一區', function() {
        let brief = (x) => scanFields(doc(x)).map((f) => [f.parts.map((p) => p.s ?? '#').join('|'), f.text, f.sep !== null, f.end !== null])
        assert.deepEqual(brief(''), [])
        assert.deepEqual(brief(field('A', 'x') + field('B', 'y')), [[' A ', 'x', true, true], [' B ', 'y', true, true]])
        assert.deepEqual(brief(cx(`${code('IF ')}${field('A', 'in')}${code(' z')}`, 'out')), [['IF |#| z', 'out', true, true], [' A ', 'in', true, true]])
        assert.deepEqual(brief(`${chr('begin')}${code('A')}${chr('end')}`), [['A', '', false, true]])
        assert.deepEqual(brief(`${chr('begin')}${code('A')}`), [['A', '', false, false]])
        assert.deepEqual(brief(`${chr('end')}${chr('separate')}${code('A')}${run('t', 'x')}${field('B', 'y')}`), [[' B ', 'y', true, true]])
        assert.deepEqual(brief(`<w:fldSimple w:instr="A">${run('t', 'x')}${field('B', 'y')}</w:fldSimple>${field('C', 'z')}`), [['A', 'x', true, true], [' B ', 'y', true, true], [' C ', 'z', true, true]])
        assert.deepEqual(brief('<w:fldSimple w:instr="A"/><w:fldSimple/>'), [['A', '', true, true], ['', '', true, true]])
        assert.deepEqual(scanFields(doc('<w:fldSimple w:instr="A"/>')).map((f) => [f.sep.i, f.sep.j]), scanFields(doc('<w:fldSimple w:instr="A"/>')).map((f) => [f.open.i, f.open.j]))
        assert.deepEqual(brief('<w:fldSimple w:instr = \'"A" &#x10FFFF;&#x110000;\'/>'), [[`"A" ${String.fromCodePoint(0x10FFFF)}&#x110000;`, '', true, true]]) //逾範圍之數值參照不還原
        assert.deepEqual(brief('<w:fldSimple w:instr="A &#38;lt; &#x26;amp; &lt;"/>'), [['A &lt; &amp; <', '', true, true]]) //只還原一次
        assert.deepEqual(brief(`<w:fldSimple w:instr="A">${chr('begin')}${code('B')}</w:fldSimple>${chr('end')}`), [['A', '', true, true], ['B', '', false, false]]) //結束不跨越該元素
        for (let t of ['txbxContent', 'footnote', 'endnote', 'comment', 'hdr', 'ftr']) {
            assert.deepEqual(brief(cx(`${code('A')}<w:${t}>${field('B', 'y')}${chr('end')}</w:${t}>${code('C')}`)), [['A|#|C', 'KEEP', true, true], [' B ', 'y', true, true]], t)
        }
    })

    it('scanFields: 元素與屬性以命名空間辨認: 前綴不拘, 兩種命名與預設命名空間皆可', function() {
        let ks = (xml) => scanFields(xml).map((f) => kindOf(f))
        let s = doc(field('AUTHOR', 'x') + '<w:fldSimple w:instr="PAGE"/>')
        let nsOther = 'xmlns:w="urn:x"'
        for (let v of [
            s,
            s.replace(nsW, 'http://purl.oclc.org/ooxml/wordprocessingml/main'),
            s.replace(nsW, nsW.replace(':', '&#58;')),
            s.replace(`"${nsW}"`, `'${nsW}'`),
            s.replaceAll('w:', 'y:').replace('xmlns:w=', 'xmlns:y='),
            s.replace(/<(\/?)w:(r|fldChar|instrText|fldSimple)\b/g, '<$1$2').replace('<w:body>', `<w:body xmlns="${nsW}">`),
            s.replace('<w:p>', `<w:p><w:r ${nsOther}><w:fldChar w:fldCharType="begin"/></w:r><w:r ${nsOther}/>`), //宣告只及於該元素之內
        ]) {
            assert.deepEqual(ks(v), ['keep', 'free'], v)
        }
        assert.deepEqual(ks(s.replace(nsW, 'urn:x')), [])
        assert.deepEqual(ks(s.replace('xmlns:w=', 'xmlns:y=')), []) //前綴未宣告
    })

    it('scanFields: 不屬於Word之命名空間之元素不是欄位, 於代碼區內者為讀不出; 不屬於該命名空間與沒有前綴之屬性不採用; 同名屬性不只一個者拋錯', function() {
        let ks = (x) => scanFields(doc(x).replace('<w:body>', `<w:body xmlns:x="urn:x" xmlns:y="${nsW}">`)).map((f) => kindOf(f))
        let own = code(' AUTHOR ')
        assert.deepEqual(ks(cx(`<w:r><x:instrText>PAGE </x:instrText></w:r>${own}`)), ['odd'])
        assert.deepEqual(ks(cx(`<w:r><x:fldChar x:fldCharType="separate"/></w:r>${own}`)), ['odd'])
        assert.deepEqual(ks(cx(own).replace('w:fldCharType="begin"', 'x:fldCharType="end" fldCharType="end" w:fldCharType="begin"')), ['keep'])
        assert.deepEqual(ks('<w:fldSimple x:instr="PAGE" instr="PAGE" w:instr="AUTHOR"/>'), ['keep'])
        assert.deepEqual(ks('<w:fldSimple x:instr="PAGE"/><w:fldSimple instr="PAGE"/>'), ['odd', 'odd'])
        assert.deepEqual(ks(cx(`${code(' PAGE ', '<w:rStyle w:val="a" x:val="b"/><x:vanish/>')}${code('x')}`)), ['free'])
        assert.throws(() => ks('<w:r><w:fldChar fldCharType="begin"/></w:r>'), { message: 'invalid type of a field character' })
        assert.throws(() => ks('<w:r><w:fldChar x:fldCharType="begin"/></w:r>'), { message: 'invalid type of a field character' })
        for (let v of ['w:instr="PAGE" y:instr="AUTHOR"', 'w:instr="PAGE" w:instr="AUTHOR"']) {
            assert.throws(() => ks(`<w:fldSimple ${v}/>`), { message: 'invalid XML' }, v)
        }
    })

    it('scanFields: 欄位標籤之類型不明、標籤不成對、含DTD、沒有或多個根元素、根元素外有文字者拋錯', function() {
        assert.throws(() => scanFields(doc(chr('x'))), { message: 'invalid type of a field character' })
        assert.throws(() => scanFields(doc('<w:r><w:fldChar/></w:r>')), { message: 'invalid type of a field character' })
        for (let s of ['', 'x', '<a>', '</a>', '<a></b>', '<a/><b/>', '<a/>x', 'x<a/>', '<a/><![CDATA[x]]>', '<!DOCTYPE a><a/>', '<a b=c/>', '<a b="<"/>', '<a', '<a><!-- </a>']) {
            assert.throws(() => scanFields(s), { message: 'invalid XML' }, s)
        }
        assert.deepEqual(scanFields('<?xml version="1.0"?>\n<!-- <x> --><a b=\'>\' c = "1" ><![CDATA[<x>]]></a>\n<!-- -->'), [])
    })

    it('lockFields: 不可更新者加鎖定, 其中讀檔、連線、詢問、讀不出者另於代碼前加記號; 可更新者不變; 解除後與原內容逐字相同', function() {
        for (let [kind, codes] of Object.entries(listKinds)) {
            for (let c of codes) {
                for (let x of [field(c, 'KEEP'), `<w:fldSimple w:instr=" ${c.replace(/"/g, '&quot;')} "><w:r><w:t>KEEP</w:t></w:r></w:fldSimple>`]) {
                    let s = doc(`${run('t', '前')}${x}${field('PAGE', '1')}`)
                    let ori = mk({ 'word/document.xml': s })
                    let r = lockFields(ori)
                    if (kind === 'free') {
                        assert.ok(r.u8 === ori && r.keep === null, c)
                        continue
                    }
                    let s1 = get(r.u8)
                    assert.match(r.keep.mark, /^W[0-9A-Za-z]{12}$/)
                    assert.equal(nLock(s1), 1, c)
                    assert.match(s1, /<w:t xml:space="preserve">前<\/w:t><\/w:r>(?:<w:r><w:fldChar|<w:fldSimple) w:fldLock="true"/, c) //位於該欄位之起始標籤
                    let marked = s1.replace(' w:fldLock="true"', '')
                    let { mark } = r.keep
                    assert.equal(marked, kind === 'keep' ? s : s.replace(/<w:instrText xml:space="preserve">|w:instr="/, (m) => `${m}${mark} `), c)
                    if (kind !== 'keep') {
                        assert.deepEqual(kinds(s1.match(/<w:p>([\s\S]*)<\/w:p>/)[1]).slice(0, 1), ['odd'], c) //前提: 加記號後不再是該欄位
                    }
                    assert.equal(get(unlockFields(asWord(r.u8), r.keep)), s, c)
                }
            }
        }
    })

    it('lockFields: 每一段代碼文字皆加記號, 含一般文字與隱藏者', function() {
        let x = cx(`${code(' PAGE ', '<w:vanish/>')}${run('t', 'x')}${code('INCLUDE')}${code('PICTURE "a"')}`)
        let r = lockFields(mk({ 'word/document.xml': doc(x) }))
        let m = r.keep.mark
        assert.equal(listFields(get(r.u8))[0].code, `${m}  PAGE ${m} x${m} INCLUDE${m} PICTURE "a"`)
        assert.equal(get(unlockFields(r.u8, r.keep)), doc(x))
    })

    it('lockFields: 鎖定屬性採用該標籤可用之前綴; 既有之屬性位於最前者不重複', function() {
        let at = (s, exp) => {
            let r = lockFields(mk({ 'word/document.xml': s }))
            assert.equal(get(r.u8), exp)
            assert.equal(get(unlockFields(r.u8, r.keep)), s.replace(' w:fldLock="0"', ''))
        }
        let s = doc(field('AUTHOR', 'x'))
        at(s.replaceAll('w:', 'y:').replace('xmlns:w=', 'xmlns:y='), s.replace('<w:fldChar', '<w:fldChar w:fldLock="true"').replaceAll('w:', 'y:').replace('xmlns:w=', 'xmlns:y='))
        let s2 = doc(`<fldSimple xmlns="${nsW}" w:instr="AUTHOR"/>`)
        at(s2, s2.replace('<fldSimple', '<fldSimple w:fldLock="true"'))
        let s3 = s.replace('<w:fldChar', '<w:fldChar w:fldLock="0"')
        at(s3, s3.replace('"0"', '"true"'))
        let s4 = doc(`<fldSimple xmlns="${nsW}"/><w:fldSimple/>`) //沒有代碼; 沒有可用之前綴者不加
        at(s4, s4.replace('<w:fldSimple', '<w:fldSimple w:fldLock="true"'))
        let s5 = s.replace('<w:fldChar', `<fldChar xmlns="${nsW}"`)
        at(s5, s5.replace('<fldChar', '<fldChar w:fldLock="true"'))
    })

    it('unlockFields: 存檔時代碼被拆成多段者, 記號亦完整移除而代碼文字不變', function() {
        let s = doc(`${field('INCLUDETEXT "a"', 'x')}${field('FILENAME', 'y')}${cx(`${code('FILL')}${code('IN "q"')}`, 'z')}`)
        let want = listFields(s)
        let r = lockFields(mk({ 'word/document.xml': s }))
        for (let nCut = 1; nCut <= 16; nCut++) {
            let s2 = get(unlockFields(asWord(r.u8, nCut), r.keep))
            assert.deepEqual(listFields(s2), want, `${nCut}`)
            assert.equal(/fldLock/.test(s2), false, `${nCut}`)
            assert.equal(/<w:instrText>\s/.test(s2), false, `${nCut}`) //開頭之空白須有保留設定, 否則讀取時被略去
        }
        //記號分散於三段以上
        let mark = r.keep.mark
        let cut = get(asWord(r.u8)).replace(mark, `${mark.slice(0, 2)}</w:instrText></w:r><w:r><w:instrText>${mark.slice(2, 7)}</w:instrText></w:r><w:r><w:instrText>${mark.slice(7)}`)
        assert.deepEqual(listFields(get(unlockFields(mk({ 'word/document.xml': cut }), r.keep))), want)
        //只於記號所在之段加空白保留之設定
        let near = (m) => doc(`<w:r><w:t>a</w:t></w:r><w:r><w:instrText${m === '' ? ' xml:space="preserve"' : ''}>${m}</w:instrText></w:r><w:r><w:instrText>AUTHOR</w:instrText></w:r>`)
        assert.equal(get(unlockFields(mk({ 'word/document.xml': near(mark) }), r.keep)), near(''))
        //成為一般文字者(沒有結束之欄位)亦移除
        assert.equal(get(unlockFields(mk({ 'word/document.xml': doc(run('t', `a${mark} b ${mark}c`)) }), r.keep)), doc(run('t', 'ab c')))
    })

    it('其他欄位之內者各自判定: 外層可更新者不鎖定, 內層不可更新者鎖定; 皆不可更新者皆鎖定', function() {
        let nested = `${chr('begin')}${code(' IF 1 = 1 "')}${field('FILENAME', 'in.docx')}${code('" "x" ')}${chr('separate')}${run('t', 'out.docx')}${chr('end')}`
        let s1 = get(lockFields(mk({ 'word/document.xml': doc(nested) })).u8)
        assert.equal(nLock(s1), 1)
        assert.ok(s1.includes(`"</w:instrText></w:r><w:r><w:fldChar w:fldLock="true" w:fldCharType="begin"/></w:r>${code(' FILENAME ')}`), s1)
        assert.deepEqual(listFields(s1), [{ code: 'FILENAME', text: 'in.docx' }, { code: 'IF 1 = 1 "in.docx" "x"', text: 'out.docx' }])

        let s = doc(`${chr('begin')}${code(' FILENAME ')}${field('INCLUDETEXT "a"', 'in')}${chr('separate')}${field('AUTHOR', 'out')}${chr('end')}${field('FILENAME', 'z')}`)
        let r = lockFields(mk({ 'word/document.xml': s }))
        assert.equal(nLock(get(r.u8)), 4)
        assert.equal(get(unlockFields(asWord(r.u8), r.keep)), s)
    })

    it('全部部件皆處理, 不限資料夾; 圖片等其餘內容與檔案次序不變; UTF-16之部件改以UTF-8寫出', function() {
        let two = doc(`${field('FILENAME', 'a')}${field('PAGE', '1')}${field('INCLUDE "x"', 'b')}`)
        let names = ['word/document.xml', 'word/header1.xml', 'word/footer12.xml', 'word/footnotes.xml', 'word/endnotes.xml', 'word/comments.xml', 'word/glossary/document.xml', 'other/A.XML']
        let u8 = mk(Object.fromEntries([...names, 'word/media/image1.png', 'word/settings.xml'].map((k) => [k, k.endsWith('.png') ? 'fldChar-png' : k.includes('settings') ? '<w:settings/>' : two])))
        let r = lockFields(u8)
        assert.deepEqual(names.map((k) => nLock(get(r.u8, k))), names.map(() => 2))
        let z = unzipSync(u8)
        let z2 = unzipSync(unlockFields(asWord(r.u8), r.keep))
        assert.deepEqual(Object.keys(z2), Object.keys(z))
        assert.deepEqual(Object.keys(z).filter((k) => !Buffer.from(z[k]).equals(Buffer.from(z2[k]))), [])

        let xml16 = `<?xml version="1.0" encoding="UTF-16"?>${two}`
        let r16 = lockFields(mk({ 'word/document.xml': new Uint8Array(Buffer.from(String.fromCharCode(0xFEFF) + xml16, 'utf16le')) }))
        assert.equal(get(unlockFields(r16.u8, r16.keep)), xml16.replace('UTF-16', 'UTF-8'))

        //沒有XML宣告而根元素即為欄位者
        let root = `<w:fldSimple xmlns:w="${nsW}" w:instr="FILENAME"><w:r><w:t>a</w:t></w:r></w:fldSimple>`
        let r1 = lockFields(mk({ 'word/a.xml': root }))
        assert.equal(nLock(get(r1.u8, 'word/a.xml')), 1)
        assert.equal(get(unlockFields(asWord(r1.u8), r1.keep), 'word/a.xml'), root)
    })

    it('原已鎖定者不分種類維持鎖定; 屬性值為0、false、off與空字串者視為未鎖定', function() {
        let lockAs = (x, v) => x.replace('w:fldCharType="begin"', `w:fldCharType="begin" w:fldLock="${v}"`)
        let own = lockAs(field('FILENAME', 'own.docx'), '1')
        let ownDate = lockAs(field('DATE', '2026'), 'on')
        let vs = ['0', 'false', ' OFF ', '']
        let r = lockFields(mk({ 'word/document.xml': doc(`${own}${ownDate}${field('FILENAME', 'a.docx')}${vs.map((v) => lockAs(field('FILENAME', `v${v}.docx`), v)).join('')}`) }))
        assert.equal(nLock(get(r.u8)), 5)
        assert.equal((get(r.u8).match(/w:fldLock=/g) || []).length, 7) //不重複加
        assert.equal(get(unlockFields(asWord(r.u8), r.keep)), doc(`${own}${ownDate}${field('FILENAME', 'a.docx')}${vs.map((v) => field('FILENAME', `v${v}.docx`)).join('')}`))

        //文字相同而代碼不同、代碼相同而文字不同者各自判定
        for (let other of [field('FILENAME \\p', 'own.docx'), field('FILENAME', 'x')]) {
            let r2 = lockFields(mk({ 'word/document.xml': doc(`${own}${other}`) }))
            assert.equal(get(unlockFields(asWord(r2.u8), r2.keep)), doc(`${own}${other}`))
        }

        //原已鎖定而為讀檔類者仍加記號
        let ownPic = lockAs(field('INCLUDEPICTURE "a"', 'p'), '1')
        let r3 = lockFields(mk({ 'word/document.xml': doc(ownPic) }))
        assert.equal(get(r3.u8), doc(ownPic.replace(' INCLUDE', `${r3.keep.mark}  INCLUDE`)))
        assert.equal(get(unlockFields(asWord(r3.u8), r3.keep)), doc(ownPic))

        //存檔時改以另一種寫法存放者, 仍視為同一欄位; 種類於存檔後改變者照樣解除
        let one = '<w:fldSimple w:instr=" FILENAME " w:fldLock="1"><w:r><w:t>own.docx</w:t></w:r></w:fldSimple>'
        let r4 = lockFields(mk({ 'word/document.xml': doc(`${one}${field('FILENAME', 'a.docx')}`) }))
        assert.equal(get(unlockFields(mk({ 'word/document.xml': get(asWord(r4.u8)).replace(one, own) }), r4.keep)), doc(`${own}${field('FILENAME', 'a.docx')}`))
        let tab = '<w:r><w:tab/></w:r>' //存檔時略去代碼區內文字以外之內容者, 原鎖定亦保留
        let s6 = doc(`${lockAs(cx(`${code(' AUTHOR ')}${tab}`), '1')}${field('AUTHOR', 'b')}`)
        let r6 = lockFields(mk({ 'word/document.xml': s6 }))
        assert.equal(get(unlockFields(mk({ 'word/document.xml': get(r6.u8).replace(tab, '') }), r6.keep)), s6.replace(tab, ''))
        let odd = cx(`${code(' PAGE ')}${code('x', '<w:vanish w:val="0"/>')}`)
        let r5 = lockFields(mk({ 'word/document.xml': doc(odd) }))
        assert.equal(get(unlockFields(mk({ 'word/document.xml': get(asWord(r5.u8)).replace('<w:rPr><w:vanish w:val="0"/></w:rPr>', '') }), r5.keep)), doc(cx(`${code(' PAGE ')}${code('x')}`)))
    })

    it('unlockFields: 未給原已鎖定者(null)時只移除記號而不解除鎖定; 沒有記號與鎖定者回傳原內容', function() {
        let mark = genMark()
        let own = field('DATE', '2026').replace('w:fldCharType="begin"', 'w:fldCharType="begin" w:fldLock="1"')
        let u8 = mk({ 'word/document.xml': doc(`${own}${cx(code(`${mark}  AUTHOR `))}`) })
        assert.equal(get(unlockFields(u8, { mark, keys: null })), doc(`${own}${field('AUTHOR', 'KEEP')}`))
        assert.ok(unlockFields(u8, { mark: genMark(), keys: null }) === u8)
        assert.notEqual(genMark(), mark)
    })

    it('沒有不可更新之欄位者回傳原內容而keep為null; 一般文字與註解內者不是欄位', function() {
        for (let x of [field('NUMPAGES', '9'), field('QUOTE "FILENAME"', 'FILENAME'), field('INFO TITLE', 'FILENAME'), run('t', ' FILENAME '), `<!-- ${field('FILENAME', 'x')} -->`, '']) {
            let u8 = mk({ 'word/document.xml': doc(x) })
            let r = lockFields(u8)
            assert.ok(r.u8 === u8 && r.keep === null, x)
        }
    })

    it('欄位標籤不成對者不拋錯: 沒有起始者略過, 沒有結束者視為讀不出而鎖定', function() {
        let s = doc(`${chr('end')}${chr('separate')}${code(' FILENAME ')}${field('FILENAME', 'a')}${chr('begin')}${code(' PAGE ')}`)
        let r = lockFields(mk({ 'word/document.xml': s }))
        assert.equal(nLock(get(r.u8)), 2)
        assert.equal(get(unlockFields(r.u8, r.keep)), s)
    })

    it('dropFields: 移除讀檔、連線、詢問與讀不出之欄位而保留結果文字; 其餘不變; 沒有此類者為null', function() {
        let drop = (x) => {
            let r = dropFields(mk({ 'word/document.xml': doc(x), 'word/header1.xml': doc(x) }))
            if (r === null) {
                return null
            }
            assert.equal(get(r, 'word/header1.xml'), get(r))
            assert.deepEqual(scanFields(get(r)).filter((f) => ['load', 'odd'].includes(kindOf(f))), []) //處理後不再有此類欄位
            return get(r).match(/<w:p>([\s\S]*)<\/w:p>/)[1]
        }
        let plain = (x) => x.replace(/<w:r>(?:<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?<\/w:r>/g, '') //不計已無內容之段
        for (let c of [...listKinds.load, ...listKinds.odd]) {
            assert.equal(plain(drop(`${run('t', '前')}${field(c, 'KEEP')}${field('PAGE', '1')}`)), `${run('t', '前')}${run('t', 'KEEP')}${field('PAGE', '1')}`, c)
            assert.equal(drop(`<w:fldSimple w:instr=" ${c.replace(/"/g, '&quot;')} "><w:r><w:t>KEEP</w:t></w:r></w:fldSimple>`), '<w:r><w:t>KEEP</w:t></w:r>', c)
        }
        for (let c of [...listKinds.free, ...listKinds.keep]) {
            assert.equal(drop(field(c, 'x')), null, c)
        }
        let bad = (text) => field('INCLUDETEXT "a"', text)
        let cases = [
            //[內容, 移除後]
            [`${chr('begin')}${code('ASK b "q"')}${chr('end')}`, ''], //沒有結果
            [`${chr('begin')}${code('ASK b "q"')}`, code('ASK b "q"')], //沒有結束者只移除其起始
            ['<w:fldSimple w:instr="ASK b"/>', ''],
            [cx(`${code('ASK b "')}${field('PAGE', '1')}${code('"')}`, 'r'), run('t', 'r')], //代碼區內之其他欄位一併移除
            [cx(`${code('IF 1 = 1 "')}${bad('in')}${code('" "n"')}`, 'r'), cx(`${code('IF 1 = 1 "')}${run('t', 'in')}${code('" "n"')}`, 'r')],
            [`${chr('begin')}${code('ASK b')}${chr('separate')}${field('PAGE', '1')}${bad('in')}${chr('end')}`, `${field('PAGE', '1')}${run('t', 'in')}`], //結果內之欄位各自判定
            [cx(`${code('ASK ', '<w:b/>')}<w:bookmarkStart w:id="1" w:name="b"/>${code('b')}<w:bookmarkEnd w:id="1"/>`, 'r'), `<w:bookmarkStart w:id="1" w:name="b"/><w:bookmarkEnd w:id="1"/>${run('t', 'r')}`], //書籤保留
            [cx(`${code('ASK ')}</w:p><w:p><w:pPr><w:jc w:val="both"/></w:pPr>${code('b')}`, 'r'), `</w:p><w:p><w:pPr><w:jc w:val="both"/></w:pPr>${run('t', 'r')}`], //跨段落者段落保留
            [cx(`${code('ASK ')}<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>`, 'r'), run('t', 'r')],
            [`<w:fldSimple w:instr="ASK b"><w:fldSimple w:instr="ASK c">${run('t', 'r')}</w:fldSimple></w:fldSimple>`, run('t', 'r')], //緊接而沒有間隔者
            ['<w:fldSimple w:instr="ASK b"></w:fldSimple>', ''],
            [`${chr('begin')}${code('ASK b')}<w:r><w:fldChar w:fldCharType="separate"/><w:fldChar w:fldCharType="end"/></w:r>`, ''],
        ]
        for (let [x, exp] of cases) {
            assert.equal(plain(drop(x)), exp, x)
        }
        let deep = `${chr('begin')}${code('ASK b')}<w:r><w:x><w:fldChar w:fldCharType="separate"/></w:x></w:r>${chr('end')}`
        assert.throws(() => drop(deep), { message: 'can not remove a field' }) //分隔位於一段文字之其他元素內, 無法只移除代碼區
    })

    it('hasBannedFields: 只有讀檔、連線、詢問與讀不出者為true; 不看檔名, 圖片之svg與非XML之檔不看', function() {
        let has = (parts) => hasBannedFields(mk(parts))
        for (let [kind, codes] of Object.entries(listKinds)) {
            for (let c of codes) {
                assert.equal(has({ 'word/document.xml': doc(field(c, 'x')) }), kind === 'load' || kind === 'odd', c)
            }
        }
        let bad = doc(field('ASK b', 'x'))
        for (let k of ['word/header1.xml', 'word/glossary/document.xml', 'word/x', 'word/x.bin', 'a.rels', 'x.png']) {
            assert.equal(has({ 'word/document.xml': doc(''), [k]: bad }), true, k)
        }
        for (let head of [String.fromCharCode(0xFEFF), '\r\n\t ', '<?xml version="1.0"?>', '<!-- <svg> -->']) {
            assert.equal(has({ 'word/x': head + bad }), true, head)
        }
        for (let b of [Buffer.from(bad, 'utf16le'), Buffer.from(bad, 'utf16le').swap16(), Buffer.from(String.fromCharCode(0xFEFF) + bad, 'utf16le'), Buffer.from(String.fromCharCode(0xFEFF) + bad, 'utf16le').swap16()]) {
            assert.equal(has({ 'word/x': new Uint8Array(b) }), true)
        }
        let dtd = '<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd" [\n<!ENTITY a "b">\n]>'
        for (let s of ['<svg/>', '<svg>', '<s:svg a="b">', `<?xml version="1.0" encoding="big5"?>\n<!-- x -->${dtd}\n<svg `]) {
            assert.equal(has({ 'word/media/a.svg': `${s}<w:fldChar w:fldCharType="begin"/>` }), false, s)
        }
        assert.equal(has({ 'word/a.bin': 'fldChar ASK', 'word/empty': '' }), false)
        for (let b of [[0x4C, 0, 0, 0], [0x4C, 0x6F, 0, 0], [0x4C, 0x6F, 0xA7, 0], [0x4C, 0x6F, 0, 0x94], [0x4C, 0, 0xA7, 0x94], [0, 0x6F, 0xA7, 0x94]]) { //只有開頭部分相同者不是EBCDIC
            assert.equal(has({ 'word/a.bin': new Uint8Array(b) }), false, `${b}`)
        }
        assert.equal(hasBannedFields(new Uint8Array(fs.readFileSync('./src/templates/temp.docx'))), false) //內建模板
        assert.equal(hasBannedFields(zipSync({ 'word/document.xml': strToU8('<x:styles/>'), 'a.xml': strToU8(doc(cx(`${code(' PAGE ', '<w:rStyle w:val="a"/>')}${code('x')}`))), 'b.xml': strToU8('<x:styles><x:vanish/></x:styles>') })), true)
    })

    it('hasBannedFields: 不是docx、XML不合格式、含DTD、編碼不明者拋錯', function() {
        let bad = (v, msg) => assert.throws(() => hasBannedFields(mk({ 'word/document.xml': v })), msg)
        assert.throws(() => hasBannedFields(new Uint8Array(Buffer.from('not a docx'))), { message: 'invalid zip data' })
        bad('<a>fldChar', { message: 'invalid XML' })
        bad(`<!DOCTYPE a>${doc('')}`, { message: 'an XML part must not have a DTD' })
        for (let e of ['big5', 'UTF-7', 'UTF-32', 'ibm037']) {
            bad(`<?xml version="1.0" encoding="${e}"?>${doc('')}`, { message: 'unsupported encoding of an XML part' })
        }
        bad(doc(String.fromCharCode(0)), { message: 'unsupported encoding of an XML part' })
        bad(new Uint8Array([0x4C, 0x6F, 0xA7, 0x94, 0x93]), Error) //EBCDIC之XML宣告
        for (let k of ['WORD/Document.xml', 'word\\document.xml', 'word/documen%74.xml']) { //同名之檔只解得其中一份
            assert.throws(() => hasBannedFields(mk({ [k]: doc(field('ASK b', 'x')), 'word/document.xml': doc('') })), { message: 'duplicate part' }, k)
        }
        let two = Buffer.from(mk({ 'word/documenX.xml': doc(field('ASK b', 'x')), 'word/document.xml': doc('') }))
        let same = new Uint8Array(Buffer.from(two.toString('latin1').replaceAll('documenX', 'document'), 'latin1'))
        assert.equal(Object.keys(unzipSync(same)).length, 2) //前提: 三個檔只得兩個名稱
        assert.throws(() => hasBannedFields(same), { message: 'duplicate part' })
        bad(new Uint8Array(Buffer.from(`<svgx>${String.fromCharCode(0xFF)}</svgx>`, 'latin1')), Error)
    })

    it('hasBannedFields: 解開後合計逾256 MiB或其中XML合計逾64 MiB者拋錯, 以宣告之大小於解壓縮前判斷', function() {
        this.timeout(60000)
        //sizeAs: 改寫中央目錄內該檔所宣告之解開後大小
        let sizeAs = (u8, n) => {
            let b = Buffer.from(u8)
            b.writeUInt32LE(n, b.lastIndexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02])) + 24)
            return new Uint8Array(b)
        }
        let u8 = zipSync({ 'a.bin': [strToU8('x'), { level: 0 }], 'b.bin': [strToU8('xx'), { level: 0 }] })
        assert.equal(hasBannedFields(sizeAs(u8, 256 * 1024 * 1024 - 1)), false)
        assert.throws(() => hasBannedFields(sizeAs(u8, 256 * 1024 * 1024)), { message: 'the docx is too large' })
        let max = 64 * 1024 * 1024
        let xml = (n) => zipSync({ 'a.xml': [strToU8(`<a>${' '.repeat(n - 11)}</a>`), { level: 1 }], 'b.xml': strToU8('<b/>') })
        assert.equal(hasBannedFields(xml(max)), false)
        assert.throws(() => hasBannedFields(xml(max + 1)), { message: 'the XML parts are too large' })
    })

    it('大量未結束之欄位與巢狀: 耗時隨長度約成正比', function() {
        this.timeout(60000)
        let cost = (n, unit) => {
            let s = doc(unit.repeat(n))
            let t0 = process.hrtime.bigint()
            dropFields(mk({ 'word/document.xml': s }))
            return Number(process.hrtime.bigint() - t0) / 1e6
        }
        for (let unit of [`${chr('begin')}${code('ASK b')}`, field('ASK b', 'x'), '<w:r><!-- ']) {
            let u = unit.endsWith('-- ') ? `${unit}--></w:r>` : unit
            cost(500, u)
            let a = Math.max(Math.min(cost(1000, u), cost(1000, u), cost(1000, u)), 1)
            let b = Math.min(cost(8000, u), cost(8000, u), cost(8000, u))
            assert.equal(b / a < 30, true, `${unit}: ${a} ms -> ${b} ms`)
        }
    })

})
