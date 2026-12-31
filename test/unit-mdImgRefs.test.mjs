import assert from 'assert/strict'
import { scanAssetPaths } from '../src/rmApiClient.mjs'


describe('scanAssetPaths(md內會成為圖片之引用)', function() {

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
        ['內容不進入輸出之元素', '<script>\nvar s = \'<img src="p/a.png">\'\n</script>\n\n<style>\n/* <img src="p/b.png"> */\n</style>\n\n<iframe><img src="p/c.png"></iframe>\n\n![d](p/d.png)', ['p/d.png']],
        ['template與title之內容於轉檔端會保留, 其內之圖片算', '<template><img src="p/c.png"></template>\n\n<title><img src="p/e.png"></title>\n\n![d](p/d.png)', ['p/c.png', 'p/e.png', 'p/d.png']],
        ['註腳: 有引用者算, 未被引用者不算', 'x[^1]\n\n[^1]: ![a](p/a.png)\n\n[^2]: ![b](p/b.png)', ['p/a.png']],
        ['圖片說明文字內之圖片不算', '![x ![y](p/in.png) z](p/out.png)', ['p/out.png']],
        ['依於文件內出現之順序, 去重', '![a](p/a.png)\n\n<img src="p/b.png">\n\n![a2](p/a.png)\n\n<img src="p/b.png">\n\n![c](p/c.png)', ['p/a.png', 'p/b.png', 'p/c.png']],
        ['{title}字樣照原樣回傳', '![a](p/{title}/a.png)\n\n<img src="{title}.png">', ['p/{title}/a.png', '{title}.png']],
        ['查詢字串、錨點與URL編碼原樣保留', '![a](p/a.png?v=1#x)\n\n![b](p/%E5%9C%96.png)', ['p/a.png?v=1#x', 'p/%E5%9C%96.png']],
        ['開頭之BOM', `${String.fromCharCode(0xFEFF)}![a](p/a.png)`, ['p/a.png']],
        ['開頭之BOM去除後為html區塊', `${String.fromCharCode(0xFEFF)}<div>\n![a](p/a.png)\n</div>`, []],
        ['內容含本函數所用記號之字樣', 'wmdimg0 src="wmdimg0" ![a](p/a.png)', ['p/a.png']],
        ['內容含undefined之字樣', 'undefined ![a](p/a.png)', ['p/a.png']],
        ['img: 其後緊接內容不進入輸出之元素', '<div>\n<img alt="x" src="p/a.png"><noscript><img src="p/b.png"></noscript>\n</div>', ['p/a.png']],
        ['img: src之值後有多餘之引號', '<div>\n<img src="p/a b.png" " \'\n>\n</div>', ['p/a b.png']],
        ['img: 值之引號與後一標籤之引號成對', '<div>\n<img src="p/a.png <img src="p/b.png">\n</div>', ['p/a.png <img src=']],
        ['img: 註解內含元素字樣, 同一區塊內多張圖, 其後另有圖', '<!-- > <noscript> --><img src="p/a.png"><img src="p/b.png">\n\n![c](p/c.png)', ['p/a.png', 'p/b.png', 'p/c.png']],
        ['未閉合之img標籤', '![a](p/a.png)\n\n<img src="p/b.png"', ['p/a.png']],
        ['html區塊內未閉合之img標籤、註解與不成對之引號', '![a](p/a.png)\n\n<div>\n<img src="p/b.png"\n\n<div>\n<!-- <img src="p/c.png">\n\n<div>\n<img src="p/d.png>', ['p/a.png']],
        ['html區塊內標籤名後為定位字元或換行、非標籤之角括號', '<div>\n<img\tsrc="p/a.png">\n<img\nsrc="p/b.png">\n< <img src="p/c.png">\n<<img src="p/d.png">\n</div>', ['p/a.png', 'p/b.png', 'p/c.png', 'p/d.png']],
        ['空字串', '', []],
    ]
    for (let [name, md, exp] of cases) {
        it(`引用之判讀: ${name}`, async function() {
            assert.deepEqual(await scanAssetPaths(md), exp)
        })
    }

    it('非字串之輸入回傳空陣列', async function() {
        for (let v of [undefined, null, 1, {}, ['![a](a.png)'], Buffer.from('![a](a.png)')]) {
            assert.deepEqual(await scanAssetPaths(v), [])
        }
    })

    //未閉合之標籤與註解大量重複時亦為線性時間: 以同一內容放大8倍之耗時比判定, 平方成長者約為64倍
    it('大量未閉合之標籤與引號: 耗時隨長度約成正比', async function() {
        this.timeout(60000)
        let cost = async (n) => {
            let md = `<div>\n${'<img src="a '.repeat(n)}\n</div>`
            let t0 = process.hrtime.bigint()
            await scanAssetPaths(md)
            return Number(process.hrtime.bigint() - t0) / 1e6
        }
        let min = async (n) => Math.min(await cost(n), await cost(n), await cost(n))
        await cost(1000)
        let a = Math.max(await min(4000), 1)
        let b = await min(32000)
        assert.equal(b / a < 30, true, `${a} ms -> ${b} ms`)
    })

    it('排除網址、協定相對、錨點、data與任何平台上之絕對路徑', async function() {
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
        assert.deepEqual(await scanAssetPaths(md), ['rel/ok.png', './rel/k.png'])
    })

})
