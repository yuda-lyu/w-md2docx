import fs from 'fs'
import path from 'path'
import assert from 'assert/strict'
import WMd2html from 'w-md2html/src/WMd2html.mjs'
import markHtmlFields from '../src/htmlFields.mjs'


//規則帳本 R-FIELD-1: md經html之style所宣告之欄位, 不可更新者於交給Word之前加記號, 可更新者與其餘內容不變
describe('htmlFields(html內之欄位宣告)', function() {

    let mark = 'W0123456789ab'
    let sp = (type, tail = '') => `<span style="mso-element:field-${type}${tail}"></span>`
    let field = (code, res = 'KEEP') => `${sp('begin')} ${code} ${res === null ? '' : `${sp('separator')}${res}`}${sp('end')}`
    let marked = `${sp('begin')}${mark} <span style=""></span>` //加記號後之起始
    let head = '<!DOCTYPE html><html><head><style>a > b { color: red }</style></head><body><p style="color:red">前'
    let tail = '後</p></body></html>'
    let doc = (x) => `${head}${x}${tail}`
    let conv = (x) => {
        let h = markHtmlFields(doc(x), mark)
        assert.equal(h.startsWith(head) && h.endsWith(tail), true, h) //其外之內容不變
        return h.slice(head.length, -tail.length)
    }

    it('可更新之欄位不變; 不可更新者(讀檔、連線、詢問、主機資料、不認得)之代碼前加記號', function() {
        for (let c of ['PAGE', 'page', 'DATE \\@ "yyyy"', 'SEQ 圖 \\* ARABIC', '= 1 + 2', 'INFO TITLE', 'HYPERLINK "https://x.com/?a=1&amp;b=2"', 'IF 1 &lt; 2 "Y" "N"']) {
            for (let res of ['KEEP', null, '<b>x</b>']) {
                assert.equal(conv(field(c, res)), field(c, res), c)
            }
        }
        for (let c of ['INCLUDEPICTURE "x"', 'fillin "x"', 'AUTHOR', 'PRIVATE', 'INFO AUTHOR', 'NOSUCHFIELD', '', '&nbsp;PAGE', 'P&amp;AGE']) {
            for (let res of ['KEEP', null]) {
                assert.equal(conv(field(c, res)), field(c, res).replace(sp('begin'), marked), c)
            }
        }
    })

    it('巢狀者各自判定; 同一文件內多個欄位各自處理', function() {
        let x = `${sp('begin')}IF 1 = 1 "${field('AUTHOR', 'a')}" "${field('PAGE', '1')}" ${sp('separator')}r${sp('end')}${field('ASK b')}${field('DATE')}`
        assert.equal(conv(x), `${sp('begin')}IF 1 = 1 "${field('AUTHOR', 'a').replace(sp('begin'), marked)}" "${field('PAGE', '1')}" ${sp('separator')}r${sp('end')}${field('ASK b').replace(sp('begin'), marked)}${field('DATE')}`)
        let y = `${sp('begin')}${field('QUOTE "PA"', 'PA')}GE${sp('end')}` //名稱由其他欄位組成
        assert.equal(conv(y), y.replace(sp('begin'), marked))
        let w = `${sp('begin')}${field('QUOTE "x"', 'x')}PAGE${sp('end')}` //名稱之前另有其他欄位
        assert.equal(conv(w), w.replace(sp('begin'), marked))
        let z = `${sp('begin')}AUTHOR ${sp('separator')}${field('PAGE', '1')}${field('AUTHOR', 'a')}${sp('end')}` //結果內之欄位
        assert.equal(conv(z), `${marked}AUTHOR ${sp('separator')}${field('PAGE', '1')}${field('AUTHOR', 'a').replace(sp('begin'), marked)}${sp('end')}`)
    })

    it('代碼區內有標記以外之標籤, 或標記不是空元素者, 視為讀不出而加記號', function() {
        for (let x of [
            `${sp('begin')}<b>PAGE</b>${sp('end')}`,
            `<i>${sp('begin')}PAGE </i>x${sp('separator')}1${sp('end')}`,
            `${sp('begin')}PAGE <!-- x -->${sp('separator')}1${sp('end')}`,
            `${sp('begin')}PAGE <br>${sp('end')}`,
            `${sp('begin')}IF 1 = 1 "${sp('begin')}PAGE${sp('separator')}<b>1</b>${sp('end')}"${sp('end')}`, //內層之結果為外層之代碼
            `${sp('begin')}PAGE`, //沒有結束
            `${sp('begin')}PAGE ${sp('separator')}1`,
        ]) {
            let r = conv(x)
            assert.equal(r.startsWith(x.startsWith('<i>') ? `<i>${marked}` : marked), true, x)
            assert.equal(r.replace(marked, sp('begin')), x, x)
        }
        assert.equal(conv(`<span style="mso-element:field-begin"> PAGE </span>x${sp('end')}`), `${sp('begin')}${mark} <span style=""> PAGE </span>x${sp('end')}`)
        assert.equal(conv(`${sp('begin')}PAGE<span style="mso-element:field-separator">x</span>1${sp('end')}`), `${marked}PAGE<span style="mso-element:field-separator">x</span>1${sp('end')}`)
        for (let x of [sp('end'), sp('separator'), `${sp('end')}${field('PAGE')}`]) { //沒有起始
            assert.equal(conv(x), x)
        }
    })

    it('宣告之寫法: 大小寫、空白、註解、跳脫字元、與其他宣告並列, 皆辨認; 其他宣告保留', function() {
        let begins = ['MSO-Element:Field-Begin', ' mso-element : field-begin ;', 'mso-element/**/:/* ; */field-begin', 'mso-ele/* x */ment:field-begin', 'mso-\\65lement:field-begin', 'mso-element:field\\-begin', 'mso-element:&nbsp;field-begin', 'mso-element:\nfield-begin']
        for (let b of begins) {
            assert.equal(conv(`<span style="${b}"></span>AUTHOR${sp('end')}`), `${marked}AUTHOR${sp('end')}`, b)
            let ok = `<span style="${b}"></span>PAGE${sp('end')}`
            assert.equal(conv(ok), ok, b)
        }
        assert.equal(conv(`<span class="a" style="color:red;mso-element:field-begin;font-family:&quot;a;b&quot;" lang="en"></span>AUTHOR${sp('end')}`), `${sp('begin')}${mark} <span class="a" style="color:red;font-family:&quot;a;b&quot;" lang="en"></span>AUTHOR${sp('end')}`)
        assert.equal(conv(`<b style="mso-element:field-begin"></b>AUTHOR${sp('end')}`), `${sp('begin')}${mark} <b style=""></b>AUTHOR${sp('end')}`) //不限元素
        assert.equal(conv(`${sp('begin', ';mso-field-lock:yes')}AUTHOR${sp('end')}`), `${sp('begin')}${mark} <span style="mso-field-lock:yes"></span>AUTHOR${sp('end')}`)
    })

    it('mso-field-code: 不可更新者之代碼前加記號, 可更新者不變', function() {
        let fc = (v) => `<span style="mso-field-code:${v}">x</span>`
        for (let v of ['&quot;PAGE&quot;', '&quot; DATE \\\\@ \\&quot;yyyy\\&quot;&quot;', '\'SEQ a;b\'', ' = 1', '&quot;IF 1 &lt; 2 a b&quot;']) {
            assert.equal(conv(fc(v)), fc(v), v)
        }
        for (let [v, exp] of [
            ['&quot;AUTHOR&quot;', `&quot;${mark} AUTHOR&quot;`],
            ['&quot; ASK b \\&quot;q;r\\&quot;&quot;', `&quot;${mark}  ASK b \\&quot;q;r\\&quot;&quot;`],
            [' \'LINK a\'', ` '${mark} LINK a'`],
            ['AUTHOR', `${mark} AUTHOR`],
            ['&quot;PAG\\45&quot;', `&quot;${mark} PAG\\45&quot;`], //跳脫字元視為讀不出
            ['&quot;PAGE\\*&quot;', `&quot;${mark} PAGE\\*&quot;`],
            ['&quot;ASK a&nbsp;&lt;b&gt; &amp;amp;&quot;', `&quot;${mark} ASK a&nbsp;<b> &amp;amp;&quot;`], //其餘字元參照之內容不變
        ]) {
            assert.equal(conv(fc(v)), fc(exp), v)
        }
        assert.equal(conv('<span style="color:red;MSO-FIELD-CODE:&quot;AUTHOR&quot;;x:y">x</span>'), `<span style="color:red;MSO-FIELD-CODE:&quot;${mark} AUTHOR&quot;;x:y">x</span>`)
    })

    it('寫法無法確定者移除該屬性值', function() {
        for (let v of [
            'mso-element:field-begin;mso-element:field-end',
            'mso-element:field-begin x',
            'x mso-element:field-begin',
            'mso-element:field-other',
            'font-family:&quot;mso-element:field-begin&quot;',
            'font-family:&quot;;mso-element:field-begin',
            'font-family:\';mso-element:field-end',
            'mso-element:field-begin;/* x',
            'mso-field-code:&quot;AUTHOR',
            'mso-field-code/**/:&quot;AUTHOR&quot;',
            'mso-\\66ield-code:&quot;AUTHOR&quot;',
            'mso-field-code:&quot;a mso-element:field-begin&quot;',
        ]) {
            assert.equal(conv(`<b style="color:red;${v}">x</b>`), '<b style="">x</b>', v)
        }
    })

    it('文字、其他屬性值、註解與不解讀標籤之元素內之同形文字不變; 沒有欄位宣告者回傳原字串', function() {
        let bad = '<span style="mso-element:field-begin"></span>AUTHOR'
        let en = bad.replaceAll('<', '&lt;').replaceAll('>', '&gt;')
        let others = [
            `<code>${en}</code>`,
            `<b title="${bad.replaceAll('"', '&quot;')}">x</b>`,
            `<b title="a style='mso-element:field-begin' >" data-style="mso-element:field-begin">x</b>`,
            `<!-- ${bad} -->`,
            '<!---->',
            '<',
            `<script>${bad}</script>`,
            `<TITLE>${bad}</TITLE>`,
            `<script></b>${bad}</script>`,
            `<TITLE></b>${bad}</title>`,
            '<b style="mso-element:footnote">x</b>',
            '<b style="mso-elem: field">x</b>',
        ]
        for (let x of others) {
            assert.equal(conv(x), x, x)
            assert.equal(conv(`${x}${field('AUTHOR')}`), `${x}${field('AUTHOR').replace(sp('begin'), marked)}`, x) //其後之欄位照常處理
        }
        for (let h of ['', 'x', '<', '<p', '<p style="', '<p style="a:b">x</p>', `<!-- ${bad}`, '<p style="mso-element:field-begin', '<p title=">" style="mso-element:field-begin"', '<p title=">" style="mso-element:field-begin" x="']) {
            assert.equal(markHtmlFields(h, mark), h, h)
        }
    })

    it('耗時隨長度約成正比; 屬性值為數十MB者不拋錯', function() {
        this.timeout(60000)
        let cost = (n, unit) => {
            let h = doc(unit.startsWith(' ') ? `<b${unit.repeat(n)} style="mso-element:field-begin">` : unit.repeat(n))
            let t0 = process.hrtime.bigint()
            markHtmlFields(h, mark)
            return Number(process.hrtime.bigint() - t0) / 1e6
        }
        for (let unit of [field('AUTHOR'), field('PAGE'), sp('begin'), '<b style="mso-element:field-begin;mso-field-code:\'x', '<title>', ' a=""']) {
            cost(500, unit)
            let a = Math.max(Math.min(cost(1000, unit), cost(1000, unit), cost(1000, unit)), 1)
            let b = Math.min(cost(8000, unit), cost(8000, unit), cost(8000, unit))
            assert.equal(b / a < 30, true, `${unit}: ${a} ms -> ${b} ms`)
        }
        let img = `<img src="data:image/png;base64,${'A'.repeat(30 * 1024 * 1024)}" style="${'a:b;'.repeat(1000)}">`
        assert.equal(markHtmlFields(`${img}${field('AUTHOR')}`, mark).length, img.length + field('AUTHOR').length + marked.length - sp('begin').length)
    })

    //以實際之w-md2html輸出驗證屬性值之形式合於本函數之前提
    it('w-md2html之輸出: md內之欄位宣告經轉檔後仍可辨認', async function() {
        this.timeout(60000)
        let fd = path.resolve('./test/_tmp/unit-htmlFields')
        fs.mkdirSync(fd, { recursive: true })
        try {
            let md = [
                `<p>${field('INCLUDETEXT &quot;a&quot;')}</p>`,
                `<p>${field('PAGE')}</p>`,
                `<p><SPAN STYLE='MSO-ELEMENT:FIELD-BEGIN'></SPAN>AUTHOR<span style='mso-element:field-end'></span></p>`,
                `<p><span style='mso-field-code:"FILLIN x"'>z</span></p>`,
                `\`${sp('begin')}AUTHOR\``,
            ].join('\n\n')
            fs.writeFileSync(path.resolve(fd, 'a.md'), md)
            await WMd2html(path.resolve(fd, 'a.md'), path.resolve(fd, 'a.html'), {})
            let h = fs.readFileSync(path.resolve(fd, 'a.html'), 'utf8')
            let r = markHtmlFields(h, mark)
            assert.deepEqual([...r.matchAll(new RegExp(`${mark} .{0,60}`, 'g'))].map((m) => m[0].replace(/<[^>]*>/g, '').slice(mark.length).trim().split(/[\s<&]/)[0]), ['INCLUDETEXT', 'AUTHOR', 'FILLIN'])
            assert.equal(markHtmlFields(r, mark).split(mark).length, 7) //前提: 加記號後仍為不認得之欄位
        }
        finally {
            fs.rmSync(fd, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        }
    })

})
