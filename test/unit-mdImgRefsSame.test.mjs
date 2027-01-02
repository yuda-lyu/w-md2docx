import fs from 'fs'
import path from 'path'
import assert from 'assert'
import WMd2html from 'w-md2html/src/WMd2html.mjs'
import { readAssets } from '../src/rmApiClient.mjs'
import { rndOf } from './tools/docxRandom.mjs'


//規則帳本 R-IMG-4: 用戶端夾帶之圖與轉檔端實際引用之圖一致(載入w-md2html實際轉檔比對; 各寫法之逐案見unit-mdImgRefs)
describe('readAssets(與轉檔端比對)', function() {

    let fdTmp = path.resolve('./test/_tmp/unit-mdImgRefsSame')

    after(function() {
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    //與轉檔端比對: 隨機組合之md, 本機轉檔(w-md2html)之輸出所引用之圖檔須與用戶端夾帶者相同
    it('隨機組合之md: 本機轉檔所引用之圖檔與用戶端夾帶之圖檔相同', async function() {
        this.timeout(180000)
        fs.mkdirSync(path.resolve(fdTmp, 'p'), { recursive: true })
        let names = ['a.png', 'b.png', 'c c.png', 'd(1).png', 'e (2).png', '圖.png', 'f%20f.png', 'g&g.png', 'h\'h.png', 'i_i_i.png']
        for (let name of names) {
            fs.writeFileSync(path.resolve(fdTmp, 'p', name), name) //不轉碼(imgConvertToBase64為false), 內容只供辨認
        }
        let nRef = 0
        let nZero = 0
        let nMiss = 0
        for (let seed = 1; seed <= 150; seed++) {
            let rnd = rndOf(seed)
            let pick = (vs) => vs[Math.floor(rnd() * vs.length)]
            let defs = []
            let ref = () => `p/${pick(names)}`
            let dest = (r) => (/[ ()]/.test(r) || rnd() < 0.2 ? `<${r}>` : r)
            let def = () => {
                let id = `r${seed}_${defs.length}`
                defs.push(`[${id}]: ${dest(ref())}${rnd() < 0.3 ? ' "圖"' : ''}`)
                return id
            }
            let inline = () => pick([
                () => `![t](${dest(ref())})`,
                () => `![t](${dest(ref())} "標題")`,
                () => `![t](${ref()})`, //目的地含空白者不成圖片
                () => `![t][${def()}]`,
                () => `![${def()}][]`,
                () => `![${def()}]`,
                () => `[t][${def()}]`,
                () => `<img src="${ref()}">`,
                () => `<img alt=t src=${ref()}>`,
                () => `<IMG alt="<img src=${ref()}>" SRC="${ref()}" />`,
                () => `<img data-src="${ref()}">`,
                () => `<a title="<img src=${ref()}>">x</a>`,
                () => `\`![t](${ref()})\``,
                () => `\`<img src="${ref()}">\``,
                () => `<!-- ![t](${ref()}) <img src="${ref()}"> -->`,
                () => `\\![t](${ref()})`,
                () => `[![t](${dest(ref())})](https://x.com/)`,
                () => `**![t](${dest(ref())})**`,
                () => `![o ![t](${dest(ref())}) o](${dest(ref())})`,
                () => `$x ![t](${dest(ref())})$`,
                () => '文字',
                () => '![t](https://x.com/z.png)',
            ])()
            let line = () => Array.from({ length: 1 + Math.floor(rnd() * 3) }, inline).join(' ')
            let block = () => pick([
                () => line(),
                () => line(),
                () => `- ${line()}\n- ${line()}`,
                () => `> ${line()}`,
                () => `# ${line()}`,
                () => `\`\`\`\n${line()}\n\`\`\``,
                () => `~~~html\n${line()}\n~~~`,
                () => `段落\n\n    ${line()}`,
                () => `<div>\n${line()}\n</div>`,
                () => `<div>\n\n${line()}\n\n</div>`,
                () => `| h | k |\n|---|---|\n| ${line().replaceAll('|', '')} | x |`,
                () => `<!--\n${line()}\n\n${line()}\n-->`,
                () => `<pre>\n${line()}\n</pre>`,
                () => `x[^${seed}a]\n\n[^${seed}a]: ${line()}`,
                () => `[^${seed}b]: ${line()}`,
            ])()
            let blocks = Array.from({ length: 1 + Math.floor(rnd() * 6) }, block)
            if (rnd() < 0.15) {
                blocks.push(`\`\`\`\n${line()}`) //未閉合之圍欄
            }
            let md = [...(rnd() < 0.5 ? [] : defs.splice(0)), ...blocks, ''].join('\n\n') + defs.join('\n') + '\n'

            let fpMd = path.resolve(fdTmp, 'in.md')
            let fpHtml = path.resolve(fdTmp, 'out.html')
            fs.writeFileSync(fpMd, md, 'utf8')
            let { assets, missing } = await readAssets(md, fdTmp)
            let err = await WMd2html(fpMd, fpHtml, { imgConvertToBase64: false }).then(() => '', (e) => e.message)
            if (err !== '') {
                let [head, ...fps] = err.split('\n')
                assert.strict.match(head, /^\d+ image file\(s\) do not exist:$/)
                assert.strict.deepEqual(missing.map((v) => path.resolve(fdTmp, v)).sort(), fps.sort(), `seed ${seed}\n${md}`)
                nMiss++
                continue
            }
            let h = fs.readFileSync(fpHtml, 'utf8')
            let pre = path.resolve(fdTmp, 'p') + path.sep
            let unesc = (s) => s.replaceAll('&quot;', '"').replaceAll('&lt;', '<').replaceAll('&gt;', '>').replace(/&(?:amp|#x([0-9A-F]+));/gi, (m, v) => (v ? String.fromCodePoint(parseInt(v, 16)) : '&')) //w-md2html將圖檔路徑內之&等字元寫成數字字元參照
            let local = [...new Set([...h.matchAll(/<img\b[^>]*?\ssrc="([^"]*)"/g)].map((m) => unesc(m[1])).filter((s) => s.startsWith(pre)).map((s) => s.slice(pre.length)))].sort()

            let sent = [...new Set(assets.map((v) => Buffer.from(v.base64, 'base64').toString('utf8')))].sort()
            assert.strict.deepEqual([sent, missing], [local, []], `seed ${seed}\n${md}`)
            nRef += local.length
            nZero += local.length === 0 ? 1 : 0
        }
        assert.strict.equal(nRef > 200 && nZero > 5 && nMiss > 3, true, `${nRef} ${nZero} ${nMiss}`) //隨機資料確有圖片, 亦有全無圖片與缺圖(無引號之值遇空白即結束)者
    })

    //引號或註解不成對之html, 其後內容是否為圖片取決於DOM解析, 本清單可多列(多送一檔)而不可少列(服務端即缺圖)
    it('隨機組合之畸形html(引號、註解、標籤未閉合): 轉檔端所引用之圖檔皆在清單內', async function() {
        this.timeout(180000)
        fs.mkdirSync(path.resolve(fdTmp, 'p'), { recursive: true })
        let names = ['a.png', 'b.png', 'c c.png', 'd(1).png']
        for (let name of names) {
            fs.writeFileSync(path.resolve(fdTmp, 'p', name), name)
        }
        let nLocal = 0
        let nMore = 0
        for (let seed = 1; seed <= 120; seed++) {
            let rnd = rndOf(seed)
            let pick = (vs) => vs[Math.floor(rnd() * vs.length)]
            let ref = () => `p/${pick(names)}`
            let inline = () => pick([`![t](<${ref()}>)`, `<img src="${ref()}">`, `<img alt=t src='${ref()}'>`, `<a title="<img src=${ref()}>">x</a>`, `<img src="${ref()}"`, `<img src="${ref()}`, '<b title=\'', '<!--', '-->', '"', '\'', '文字'])
            let line = () => Array.from({ length: 1 + Math.floor(rnd() * 3) }, inline).join(' ')
            let block = () => pick([line(), `<div>\n${line()}\n</div>`, `<div>\n\n${line()}\n\n</div>`, `<div>\n${line()}`, `- ${line()}`, `\`\`\`\n${line()}\n\`\`\``])
            let md = `${Array.from({ length: 1 + Math.floor(rnd() * 4) }, block).join('\n\n')}\n`
            let fpMd = path.resolve(fdTmp, 'bad.md')
            let fpHtml = path.resolve(fdTmp, 'bad.html')
            fs.writeFileSync(fpMd, md, 'utf8')
            let err = await WMd2html(fpMd, fpHtml, { imgConvertToBase64: false }).then(() => '', (e) => e.message)
            let pre = path.resolve(fdTmp, 'p') + path.sep
            let local = err !== '' ? err.split('\n').slice(1) : [...fs.readFileSync(fpHtml, 'utf8').matchAll(/<img\b[^>]*?\ssrc="([^"]*)"/g)].map((m) => m[1]).filter((v) => v.startsWith(pre))
            let { assets, missing } = await readAssets(md, fdTmp)
            let mine = [...assets.map((v) => v.path), ...missing].map((v) => path.resolve(fdTmp, v))
            assert.strict.deepEqual(local.filter((v) => !mine.includes(v)), [], `seed ${seed}\n${md}`)
            nLocal += local.length
            nMore += mine.some((v) => !local.includes(v)) ? 1 : 0
        }
        assert.strict.equal(nLocal > 50 && nMore > 0, true, `${nLocal} ${nMore}`)
    })

})
