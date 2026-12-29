import assert from 'assert'
import takeDataSvgs, { isSvgBuf } from '../src/htmlDataSvg.mjs'


//規則帳本 R-IMG-5
describe('htmlDataSvg(以data:網址給之SVG圖改為引用檔案)', function() {

    let run = (html) => {
        let n = 0
        let r = takeDataSvgs(html, () => `C:\\t&mp\\${n++}.svg`)
        return { html: r.html, svgs: r.svgs.map((v) => [v.fp, v.buf.toString('utf8')]) }
    }

    let fp0 = 'C:\\t&amp;mp\\0.svg' //位置內之'&'於屬性值內須為字元參照
    let cases = [
        //[說明, html, 改寫後之html, 各svg之內容]
        ['base64', '<p><img src="data:image/svg+xml;base64,PHN2Zy8+" alt="x"></p>', `<p><img src="${fp0}" alt="x"></p>`, ['<svg/>']],
        ['base64之網址含百分比編碼', '<img src="data:image/svg+xml;base64,PHN2Zy8%2B">', `<img src="${fp0}">`, ['<svg/>']],
        ['未編碼之內容含字元參照與中文', '<img src="data:image/svg+xml;utf8,&lt;svg a=&quot;1&quot;&gt;甲&amp;amp;乙&nbsp;&lt;/svg&gt;">', `<img src="${fp0}">`, [`<svg a="1">甲&amp;乙${String.fromCharCode(160)}</svg>`]],
        ['百分比編碼, 不合法之序列照留', '<img src="data:image/svg+xml,%3Csvg%3E%E7%94%B2 100%%zz%3C/svg%3E">', `<img src="${fp0}">`, ['<svg>甲 100%%zz</svg>']],
        ['協定大寫', '<img src="DATA:image/SVG+XML,%3Csvg/%3E">', `<img src="${fp0}">`, ['<svg/>']],
        ['沒有逗號', '<img src="data:image/svg+xml;base64">', `<img src="${fp0}">`, ['']],
        ['其前之屬性值為空', '<img alt="" src="data:image/svg+xml,a">', `<img alt="" src="${fp0}">`, ['a']],
        ['src之前後有其他屬性, 屬性值含大於符號', '<img alt="a>b" title=" src=" src="data:image/svg+xml,%3Csvg/%3E" style="a:b">', `<img alt="a>b" title=" src=" src="${fp0}" style="a:b">`, ['<svg/>']],
    ]
    for (let [name, html, exp, texts] of cases) {
        it(`改寫: ${name}`, function() {
            let r = run(html)
            assert.strict.equal(r.html, exp)
            assert.strict.deepEqual(r.svgs.map((v) => v[1]), texts)
        })
    }

    it('相同之網址共用一檔, 不同者各一檔', function() {
        let img = (k) => `<img src="data:image/svg+xml,${k}">`
        let r = run(`${img('a')}-${img('b')}-${img('a')}.`)
        assert.strict.equal(r.html, '<img src="C:\\t&amp;mp\\0.svg">-<img src="C:\\t&amp;mp\\1.svg">-<img src="C:\\t&amp;mp\\0.svg">.')
        assert.strict.deepEqual(r.svgs, [['C:\\t&mp\\0.svg', 'a'], ['C:\\t&mp\\1.svg', 'b']])
    })

    it('其餘內容原樣: 其他類型之data:、名稱相近之類型、非src之屬性、非img標籤、不完整之標籤、內文', function() {
        let html = [
            '<img src="data:image/png;base64,AAAA">',
            '<img src="data:image/svg+xmlx,a">',
            '<img src="data:text/plain,data:image/svg+xml,a">',
            '<img data-src="data:image/svg+xml,a" alt="b">',
            '<img alt="x"> src="data:image/svg+xml,a"',
            '<image src="data:image/svg+xml,a">',
            '<a href="data:image/svg+xml,a">x</a>',
            '&lt;img src="data:image/svg+xml,a"&gt;',
            '<img>',
            '<img src="data:image/svg+xml,a',
        ].join('\n')
        for (let h of [html, '', '<img>', '<img ', '<img src="data:image/svg+xml,a"', '<a title=" src="data:image/svg+xml,a"><img>', '"<b src="data:image/svg+xml,a"></b><img >']) {
            assert.strict.deepEqual(run(h), { html: h, svgs: [] })
        }
    })

    it('檔案位置含引號與&者, 於屬性值內為字元參照', function() {
        let r = takeDataSvgs('<img src="data:image/svg+xml,a">', () => '/t"&p/"0".svg')
        assert.strict.equal(r.html, '<img src="/t&quot;&amp;p/&quot;0&quot;.svg">')
        assert.strict.equal(r.svgs[0].fp, '/t"&p/"0".svg')
    })

    it('內容很大(24 MB)之data:圖不影響處理', function() {
        let png = `<img src="data:image/png;base64,${'A'.repeat(24 * 1024 * 1024)}">`
        let r = run(`${png}<img src="data:image/svg+xml,a">`)
        assert.strict.equal(r.svgs.length, 1)
        assert.strict.equal(r.html.length, png.length + `<img src="${fp0}">`.length)
    })

    it('isSvgBuf: 格式正確且根元素為svg者為true, 其餘為false', async function() {
        let ns = 'xmlns="http://www.w3.org/2000/svg"'
        let bom = String.fromCharCode(0xFEFF)
        let oks = [
            `<svg ${ns}/>`,
            `${bom}<?xml version="1.0" encoding="UTF-8"?>\n<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd">\n<!-- 註解 --><svg ${ns}><text>甲&amp;乙</text></svg>\n`,
            '<s:svg xmlns:s="http://www.w3.org/2000/svg"/>',
        ]
        let bads = ['', ' ', 'x', '<svg/>', `<svg ${ns}>`, `<svg ${ns}/>#x`, `<g ${ns}/>`, `<svg ${ns}><a></b></svg>`, `<svg ${ns}>&nope;</svg>`, `<svg ${ns}><use xlink:href="#a"/></svg>`, '<html><body><svg></svg></body></html>']
        for (let v of oks) {
            assert.strict.equal(await isSvgBuf(Buffer.from(v, 'utf8')), true, v)
        }
        for (let v of bads) {
            assert.strict.equal(await isSvgBuf(Buffer.from(v, 'utf8')), false, v)
        }
    })

})
