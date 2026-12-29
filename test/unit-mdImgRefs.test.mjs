import assert from 'assert'
import scanImgRefs, { getTagEnds, scanTags, findSrc, dropRaw } from '../src/mdImgRefs.mjs'
import { scanAssetPaths } from '../src/rmApiClient.mjs'


describe('mdImgRefs(md內會成為圖片之引用)', function() {

    //規則帳本 R-IMG-4: 標籤與屬性之判讀. 未閉合者若誤判為閉合, 掃描位置會倒退而不結束, 故先逐值驗各函數
    it('getTagEnds: 各位置所屬標籤之結尾, 引號成對而其內之角括號不算, 未閉合與引號不成對者為-1', function() {
        let cases = [
            ['', [-1]],
            ['ab', [-1, -1, -1]],
            ['a>b', [2, 2, -1, -1]],
            ['>', [1, -1]],
            ['a"x>y"b>', [8, 8, 4, 4, -1, -1, 8, 8, -1]],
            ['a\'x>y\'b>', [8, 8, 4, 4, -1, -1, 8, 8, -1]],
            ['\'a">', [-1, -1, -1, 4, -1]],
            ['"a\'>', [-1, -1, -1, 4, -1]],
            ['""">', [-1, 4, -1, 4, -1]],
            ['">', [-1, 2, -1]],
            ['\'>', [-1, 2, -1]],
        ]
        for (let [s, exp] of cases) {
            assert.strict.deepEqual([...getTagEnds(s)], exp, s)
        }
    })

    it('scanTags: 列出開始標籤, 名稱為小寫; 結束標籤、註解、非標籤之角括號、未閉合者不列', function() {
        assert.strict.deepEqual(scanTags('<a><b c="d>e"/></b><!-- <i> --><!----><U\tv><!-- <s>'), [
            { name: 'a', attrs: '', start: 0, end: 3 },
            { name: 'b', attrs: ' c="d>e"/', start: 3, end: 15 },
            { name: 'u', attrs: '\tv', start: 38, end: 43 },
        ])
        for (let c of [' ', '\t', '\n', '\f', '\r', '/']) {
            assert.strict.deepEqual(scanTags(`<ab${c}c>`), [{ name: 'ab', attrs: `${c}c`, start: 0, end: 6 }], JSON.stringify(c))
        }
        assert.strict.deepEqual(scanTags('--> <!-- <a> --> < <b> <1 c="<d>"> <<e>').map((v) => [v.name, v.start]), [['b', 19], ['d', 29], ['e', 36]])
        assert.strict.deepEqual(scanTags('<!--x--><a>').map((v) => [v.name, v.start]), [['a', 8]]) //註解之後緊接標籤
        for (let s of ['', 'x', '<', '<a', '<a b', '<a b="', '<a b=">', '<a "', '</a>', '<!-- <a>', '<!--', '<!---><a>', 'x <']) {
            assert.strict.deepEqual(scanTags(s), [], s)
        }
        //名稱後之引號不成對者, 名稱縮短至能成對之處; 都不能成對者不是標籤, 其後之標籤照常判讀
        assert.strict.deepEqual(scanTags('<a"b c">'), [{ name: 'a', attrs: '"b c"', start: 0, end: 8 }])
        assert.strict.deepEqual(scanTags('<a <b "> c'), [])
        assert.strict.deepEqual(scanTags('<a<b "c').map((v) => v.name), [])
    })

    it('scanTags: 大量未閉合之標籤起首, 耗時隨長度約成正比', function() {
        this.timeout(60000)
        let cost = (n) => {
            let s = '<a'.repeat(n)
            let t0 = process.hrtime.bigint()
            assert.strict.equal(scanTags(s).length, 0)
            return Number(process.hrtime.bigint() - t0) / 1e6
        }
        cost(1000)
        let a = Math.max(Math.min(cost(4000), cost(4000), cost(4000)), 1)
        let b = Math.min(cost(32000), cost(32000), cost(32000))
        assert.strict.equal(b / a < 30, true, `${a} ms -> ${b} ms`)
    })

    it('findSrc: 第一個名稱為src之屬性, 值可為雙引號、單引號、無引號或沒有值; 其他屬性之名稱與值含src者不算', function() {
        let cases = [
            [' src="a b"', { value: 'a b', index: 1, length: 9 }],
            [' SRC=\'a"b\'', { value: 'a"b', index: 1, length: 9 }],
            [' x src=a/b.png y', { value: 'a/b.png', index: 3, length: 11 }],
            [' src = "a"', { value: 'a', index: 1, length: 9 }],
            [' src', { value: '', index: 1, length: 3 }],
            [' src=""', { value: '', index: 1, length: 6 }],
            [' src="a" src="b"', { value: 'a', index: 1, length: 7 }],
            [' data-src="x" src="y"', { value: 'y', index: 14, length: 7 }],
            [' alt="src=x"', null],
            ['', null],
        ]
        for (let [s, exp] of cases) {
            assert.strict.deepEqual(findSrc(s), exp, s)
        }
    })

    it('dropRaw: 移除內容不進入輸出之元素, 未閉合者至結尾; 位於已移除範圍內者不另處理', function() {
        let cases = [
            ['a<b>c</b>', 'a<b>c</b>'],
            ['a<script>b</script>c', 'a</script>c'],
            ['a<style>b', 'a'],
            ['a<script>b</i></script>c', 'a</script>c'],
            ['</i>a</script><script>b</script>c', '</i>a</script></script>c'],
            ['<Title><img></TITLE>x<xmp>y</xmp>z', '</TITLE>x</xmp>z'],
            ['<script><style></script>b</style>c', '</script>b</style>c'],
            ['', ''],
        ]
        for (let [s, exp] of cases) {
            assert.strict.equal(dropRaw(s), exp, s)
        }
        for (let t of ['script', 'style', 'title', 'iframe', 'noscript', 'noembed', 'noframes', 'xmp', 'template']) {
            assert.strict.equal(dropRaw(`a<${t} x="1">b</${t}>c`), `a</${t}>c`)
        }
    })

    //規則帳本 R-IMG-4: 用戶端夾帶之圖與轉檔端實際引用之圖一致
    let cases = [
        //[說明, md, 預期之引用]
        ['行內', '![a](p/a.png)', ['p/a.png']],
        ['角括號內含空白', '![a](<p/a b.png>)', ['p/a b.png']],
        ['成對之括號', '![a](p/a(1).png)', ['p/a(1).png']],
        ['角括號內含括號與標題', '![a](<p/a (1).png> "圖")', ['p/a (1).png']],
        ['標題', '![a](p/a.png "圖")', ['p/a.png']],
        ['跳脫之括號', '![a](p/a\\(1.png)', ['p/a(1.png']],
        ['參照式(完整、簡寫、省略)', '![a][p1] ![p2][] ![p3]\n\n[p1]: p/1.png\n[p2]: <p/2 b.png> "圖"\n[p3]: p/3.png', ['p/1.png', 'p/2 b.png', 'p/3.png']],
        ['參照未定義', '![a][none]', []],
        ['參照已定義而未使用', 'x\n\n[p1]: p/1.png', []],
        ['參照用於連結而非圖片', '[a][p1]\n\n[p1]: p/1.png', []],
        ['連結內之圖片', '[![a](p/a.png)](https://x.com/)', ['p/a.png']],
        ['清單、引言、表格、標題內', '- ![a](p/1.png)\n\n> ![b](p/2.png)\n\n| h |\n|---|\n| ![c](p/3.png) |\n\n# ![d](p/4.png)', ['p/1.png', 'p/2.png', 'p/3.png', 'p/4.png']],
        ['未成圖片: 目的地含空白而無角括號', '![a](p/a b.png)', []],
        ['未成圖片: 驚嘆號經跳脫', '\\![a](p/a.png)', []],
        ['圍欄程式碼', '```\n![a](p/a.png)\n<img src="p/b.png">\n```\n\n~~~html\n<img src="p/c.png">\n~~~', []],
        ['未閉合之圍欄', '![a](p/a.png)\n\n```\n![b](p/b.png)', ['p/a.png']],
        ['縮排程式碼', 'x\n\n    ![a](p/a.png)\n    <img src="p/b.png">', []],
        ['行內程式碼', '`![a](p/a.png)` 與 ``<img src="p/b.png">``', []],
        ['html註解', '<!-- ![a](p/a.png)\n<img src="p/b.png"> -->\n\nx <!-- <img src="p/c.png"> --> y', []],
        ['數學式', '$![a](p/a.png)$\n\n$$\n![b](p/b.png)\n$$', []],
        ['數學式: 前後緊接文字', 'x$![a](p/a.png)$y', []],
        ['img: 雙引號、單引號、無引號、大小寫、等號旁之空白', '<img src="p/a.png">\n<IMG class=\'x\' SRC=\'p/b.png\'>\n<img alt=x src=p/c.png>\n<img src = "p/d.png" />', ['p/a.png', 'p/b.png', 'p/c.png', 'p/d.png']],
        ['img: 其他屬性之值含src字樣、data-src', '<img alt="src=\'p/x.png\' > y" src="p/a.png">\n<img data-src="p/b.png" src="p/c.png">\n<img data-src="p/d.png">', ['p/a.png', 'p/c.png']],
        ['img: 位於其他標籤之屬性值內', '<a title="<img src=\'p/a.png\'>">x</a>', []],
        ['img: 位於行內', '前 <img src="p/a.png"> 後', ['p/a.png']],
        ['html區塊內之md圖片語法不解析', '<div>\n![a](p/a.png)\n</div>', []],
        ['html區塊內空行後之md圖片語法照常解析', '<div>\n\n![a](p/a.png)\n\n</div>', ['p/a.png']],
        ['內容不進入輸出之元素', '<script>\nvar s = \'<img src="p/a.png">\'\n</script>\n\n<style>\n/* <img src="p/b.png"> */\n</style>\n\n<template><img src="p/c.png"></template>\n\n![d](p/d.png)', ['p/d.png']],
        ['註腳: 有引用者算, 未被引用者不算', 'x[^1]\n\n[^1]: ![a](p/a.png)\n\n[^2]: ![b](p/b.png)', ['p/a.png']],
        ['圖片說明文字內之圖片不算', '![x ![y](p/in.png) z](p/out.png)', ['p/out.png']],
        ['html標籤所引用者在前, 去重', '![a](p/a.png)\n\n<img src="p/b.png">\n\n![a2](p/a.png)\n\n<img src="p/b.png">', ['p/b.png', 'p/a.png']],
        ['查詢字串、錨點與URL編碼原樣保留', '![a](p/a.png?v=1#x)\n\n![b](p/%E5%9C%96.png)', ['p/a.png?v=1#x', 'p/%E5%9C%96.png']],
        ['開頭之BOM', `${String.fromCharCode(0xFEFF)}![a](p/a.png)`, ['p/a.png']],
        ['開頭之BOM去除後為html區塊', `${String.fromCharCode(0xFEFF)}<div>\n![a](p/a.png)\n</div>`, []],
        ['內容含本函數所用記號之字樣', 'wmdimg0 src="wmdimg0" ![a](p/a.png)', ['p/a.png']],
        ['內容含undefined之字樣', 'undefined ![a](p/a.png)', ['p/a.png']],
        ['img: 其後緊接內容不進入輸出之元素', '<div>\n<img alt="x" src="p/a.png"><template><img src="p/b.png"></template>\n</div>', ['p/a.png']],
        ['img: 註解內含元素字樣, 同一區塊內多張圖, 其後另有圖', '<!-- > <template> --><img src="p/a.png"><img src="p/b.png">\n\n![c](p/c.png)', ['p/a.png', 'p/b.png', 'p/c.png']],
        ['未閉合之img標籤', '![a](p/a.png)\n\n<img src="p/b.png"', ['p/a.png']],
        ['html區塊內未閉合之img標籤、註解與不成對之引號', '![a](p/a.png)\n\n<div>\n<img src="p/b.png"\n\n<div>\n<!-- <img src="p/c.png">\n\n<div>\n<img src="p/d.png>', ['p/a.png']],
        ['html區塊內標籤名後為定位字元或換行、非標籤之角括號', '<div>\n<img\tsrc="p/a.png">\n<img\nsrc="p/b.png">\n< <img src="p/c.png">\n<<img src="p/d.png">\n</div>', ['p/a.png', 'p/b.png', 'p/c.png', 'p/d.png']],
        ['空字串', '', []],
    ]
    for (let [name, md, exp] of cases) {
        it(`引用之判讀: ${name}`, function() {
            assert.strict.deepEqual(scanImgRefs(md), exp)
        })
    }

    it('非字串之輸入回傳空陣列', function() {
        for (let v of [undefined, null, 1, {}, ['![a](a.png)'], Buffer.from('![a](a.png)')]) {
            assert.strict.deepEqual(scanImgRefs(v), [])
        }
    })

    //未閉合之標籤與註解大量重複時亦為線性時間: 以同一內容放大8倍之耗時比判定, 平方成長者約為64倍
    it('大量未閉合之標籤與引號: 耗時隨長度約成正比', function() {
        this.timeout(60000)
        let cost = (n) => {
            let md = `<div>\n${'<img src="a '.repeat(n)}\n</div>`
            let t0 = process.hrtime.bigint()
            scanImgRefs(md)
            return Number(process.hrtime.bigint() - t0) / 1e6
        }
        cost(1000)
        let a = Math.max(Math.min(cost(4000), cost(4000), cost(4000)), 1)
        let b = Math.min(cost(32000), cost(32000), cost(32000))
        assert.strict.equal(b / a < 30, true, `${a} ms -> ${b} ms`)
    })

    it('scanAssetPaths: 排除網址、協定相對、錨點、data與任何平台上之絕對路徑', function() {
        let md = [
            '![ok](rel/ok.png)',
            '![a](https://x.com/1.png)',
            '![a](//x.com/2.png)',
            '![a](data:image/png;base64,AAAA)',
            '![a](#top)',
            '<img src="">',
            '<img src="C:/x/5.png">',
            '<img src="C:\\x\\5.png">',
            '<img src="C:5.png">',
            '<img src="/abs/6.png">',
            '<img src="\\abs\\7.png">',
            '<img src="\\\\host\\share\\8.png">',
            '<img src="%5Cabs%5C9.png">',
            '<img src="%2Fabs%2F10.png">',
            '<img src="C%3A%5Cx%5C11.png">',
            '<img src="./rel/k.png">',
        ].join('\n')
        assert.strict.deepEqual(scanAssetPaths(md), ['./rel/k.png', 'rel/ok.png'])
    })

})
