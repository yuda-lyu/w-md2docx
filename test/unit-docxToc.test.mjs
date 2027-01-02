import fs from 'fs'
import assert from 'assert'
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate'
import { normTocOpt, prepDocxToc, checkDocxToc } from '../src/docxToc.mjs'
import { parts, buildDocx, getSectFinal, readPart, listParas, checkXml, simulateWordToc } from './tools/docxFixture.mjs'
import { rndOf, rndBody } from './tools/docxRandom.mjs'
import { parseXml, childOf, dropSets, textIn } from './tools/xmlTree.mjs'


let { run, para, heading, body, pic, capFig, capTab, blank, table, cover } = parts
let fpTplWh = './node_modules/w-html2docx/src/tmp.docx' //w-html2docx 內建模板: 無報告樣式(如報告目錄標題)與目錄樣式
let escRe = (s) => String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')


//bodyStd: 正文(章、節、小節 3 層與第 4 層標題, 圖 2、表 2), 第 1 個標題與第二章開頭帶分頁符號
let bodyStd = [
    heading('第一章 緒論', 0, { pb: true }),
    body('本章說明計畫緣起。'),
    heading('1.1 背景', 1),
    body('背景說明。'),
    pic(),
    capFig('圖1 系統架構'),
    capTab('表1 參數一覽'),
    table(),
    heading('1.1.1 細節', 2),
    heading('1.1.1.1 更細之標題', 3),
    body('細節說明。'),
    heading('第二章 方法', 0, { pb: true }),
    pic(),
    capFig('圖2 流程'),
    capTab('表2 結果'),
    table('表2 表格內之文字'),
].join('')


//prep: 合成 docx 並執行 prepDocxToc, 回傳結果與解析後之段落、欄位指令、分節設定
let prep = (bodyXml, opt, fixtureOpt) => {
    let u8In = buildDocx(bodyXml, fixtureOpt)
    let r = prepDocxToc(u8In, opt)
    if (r.info.skip) {
        return { ...r, u8In }
    }
    let doc = readPart(r.u8, 'word/document.xml')
    let sty = readPart(r.u8, 'word/styles.xml')
    let instr = (doc.match(/<w:instrText[^>]*>[^<]*<\/w:instrText>/g) || []).map((v) => v.replace(/<[^>]+>/g, '').replace(/&quot;/g, '"').trim())
    return { ...r, u8In, doc, sty, ps: listParas(doc), instr, tocs: instr.filter((v) => v.startsWith('TOC')), sects: doc.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g) || [] }
}
let byText = (ps, t) => ps.find((p) => p.text === t)
let styleOf = (sty, name) => (sty.match(new RegExp(`<w:style\\b[^>]*>(?:(?!</w:style>)[\\s\\S])*?<w:name w:val="${escRe(name)}"/>[\\s\\S]*?</w:style>`)) || [''])[0]
let childNames = (sty) => parseXml(sty).children.filter((c) => c.name === 'w:style').map((c) => (childOf(c, 'w:name') || { attrs: {} }).attrs['w:val'])
let titlesOf = (ps) => ps.filter((p) => ['目錄', '圖目錄', '表目錄'].includes(p.text))


describe('docxToc', function() {

    describe('normTocOpt', function() {

        it('未給、true或非物件時採預設', function() {
            for (let v of [undefined, true, 'x', null]) {
                let o = normTocOpt(v)
                assert.strict.deepEqual(o, {
                    labels: { fig: '圖', tab: '表' },
                    titles: { toc: '目錄', fig: '圖目錄', tab: '表目錄' },
                    frontHeadings: ['摘要', 'ABSTRACT', 'Abstract'],
                    maxLevels: 3,
                    titleStyle: '報告目錄標題',
                    titleStyleGiven: false,
                    headStyles: ['章標題', '節標題', '小節標題'],
                    pageNumbers: true,
                    keepLines: true,
                    keepWithObject: true,
                    replaceTocStyles: true,
                })
            }
        })

        //dspec V4: 只讀自有屬性, 讀取拋錯之鍵視為未給(各鍵)
        it('只讀自有屬性; 讀取拋錯之鍵視為未給', function() {
            let def = normTocOpt()
            let keys = ['labels', 'titles', 'frontHeadings', 'maxLevels', 'titleStyle', 'headStyles', 'pageNumbers', 'keepLines', 'keepWithObject', 'replaceTocStyles']
            let vals = { labels: { fig: 'Zz' }, titles: { toc: 'Zz' }, frontHeadings: ['Zz'], maxLevels: 5, titleStyle: 'Zz', headStyles: ['Zz'], pageNumbers: false, keepLines: false, keepWithObject: false, replaceTocStyles: false }
            for (let k of keys) {
                //原型上之同名鍵不採用
                // eslint-disable-next-line no-extend-native
                Object.prototype[k] = vals[k]
                let o = null
                try {
                    o = normTocOpt({})
                }
                finally {
                    delete Object.prototype[k]
                }
                assert.strict.deepEqual(o, def, k)
                //讀取拋錯
                let thr = {}
                Object.defineProperty(thr, k, {
                    enumerable: true,
                    get() {
                        throw new Error('x')
                    },
                })
                assert.strict.deepEqual(normTocOpt(thr), def, k)
            }
            //titles之子鍵亦只讀自有屬性
            // eslint-disable-next-line no-extend-native
            Object.prototype.toc = 'Zz'
            let o2 = null
            try {
                o2 = normTocOpt({ titles: {} })
            }
            finally {
                delete Object.prototype.toc
            }
            assert.strict.deepEqual(o2.titles, def.titles)
        })

        it('labels: 可部分覆寫; 空字串、非字串、含空白引號反斜線者退回預設; 兩者相同時皆退回預設', function() {
            assert.strict.deepEqual(normTocOpt({ labels: { fig: 'Figure', tab: 'Table' } }).labels, { fig: 'Figure', tab: 'Table' })
            assert.strict.deepEqual(normTocOpt({ labels: { fig: 'Figure' } }).labels, { fig: 'Figure', tab: '表' })
            for (let v of ['', 123, null, 'Fig ure', 'Fi"g', 'F\\g']) {
                assert.strict.deepEqual(normTocOpt({ labels: { fig: v } }).labels, { fig: '圖', tab: '表' }, JSON.stringify(v))
            }
            assert.strict.deepEqual(normTocOpt({ labels: { fig: 'X', tab: 'X' } }).labels, { fig: '圖', tab: '表' })
        })

        it('titles: 可部分覆寫, 非有效字串退回預設', function() {
            assert.strict.deepEqual(normTocOpt({ titles: { toc: 'Contents', fig: '', tab: null } }).titles, { toc: 'Contents', fig: '圖目錄', tab: '表目錄' })
        })

        it('frontHeadings 僅保留非空字串, 非陣列退回預設; maxLevels 為正整數且上限9', function() {
            assert.strict.deepEqual(normTocOpt({ frontHeadings: ['Summary', 1, ''] }).frontHeadings, ['Summary'])
            assert.strict.deepEqual(normTocOpt({ frontHeadings: 'Abstract' }).frontHeadings, ['摘要', 'ABSTRACT', 'Abstract'])
            let kp = [[1, 1], [2, 2], ['4', 4], [20, 9], [4294967296, 9], [0, 3], [-1, 3], [2.5, 3], ['x', 3], ['0x10', 3], [' 4 ', 4], [Infinity, 3]] //無效值(含十六進位字串)用預設3, 超過上限夾到9(安全整數範圍內之正整數皆夾到9, 同修前)
            for (let [v, e] of kp) {
                assert.strict.equal(normTocOpt({ maxLevels: v }).maxLevels, e, JSON.stringify(v))
            }
            let logs = []
            assert.strict.equal(normTocOpt({ maxLevels: -987654, debug: true, funLog: (m) => logs.push(m) }).maxLevels, 3)
            assert.strict.deepEqual(logs, ['[w-md2docx normTocOpt] invalid opt.maxLevels: must be a positive integer, using default 3']) //opt.debug為true時警告指出鍵與應給之形式(不含值)
        })

        it('titleStyle 指定時記錄titleStyleGiven; headStyles 須為非空字串組成之非空陣列; 布林設定非布林值退回預設', function() {
            let o = normTocOpt({ titleStyle: '自訂目錄標題', headStyles: ['A', 'B'], pageNumbers: false, keepLines: 'false', replaceTocStyles: false })
            assert.strict.equal(o.titleStyle, '自訂目錄標題')
            assert.strict.equal(o.titleStyleGiven, true)
            assert.strict.deepEqual(o.headStyles, ['A', 'B'])
            assert.strict.equal(o.pageNumbers, false)
            assert.strict.equal(o.keepLines, true)
            assert.strict.equal(o.replaceTocStyles, false)
            assert.strict.deepEqual(normTocOpt({ headStyles: [] }).headStyles, ['章標題', '節標題', '小節標題'])
            assert.strict.deepEqual(normTocOpt({ headStyles: ['A', 1] }).headStyles, ['章標題', '節標題', '小節標題'])
        })

        //opt.debug為true時, 無效之鍵以警告指出標籤、鍵與應給之形式(程式常數, 不含輸入值); 同標籤同鍵每行程只警告一次, 故本案之鍵不與他案重複(maxLevels已於前案)
        it('opt.debug為true: 無效之titles、frontHeadings、titleStyle、headStyles與各布林鍵以警告指出標籤、鍵與應給之形式; titles內之無效值以titles自身之debug指出', function() {
            let logs = []
            let funLog = (m) => logs.push(m)
            normTocOpt({ debug: true, funLog, titles: 5, frontHeadings: 5, titleStyle: 5, headStyles: [], pageNumbers: 'x', keepLines: 'x', keepWithObject: 'x', replaceTocStyles: 'x' })
            let t = '[w-md2docx normTocOpt]'
            assert.strict.deepEqual(logs, [
                `${t} invalid opt.titles: must be a plain object, using the default`,
                `${t} invalid opt.frontHeadings: must be an array, using the default`,
                `${t} invalid opt.titleStyle: must be a non-empty string, using the default`,
                `${t} invalid opt.headStyles: must be a non-empty array of non-empty strings, using the default`,
                `${t} invalid opt.pageNumbers: must be a boolean, using the default`,
                `${t} invalid opt.keepLines: must be a boolean, using the default`,
                `${t} invalid opt.keepWithObject: must be a boolean, using the default`,
                `${t} invalid opt.replaceTocStyles: must be a boolean, using the default`,
            ])
            logs.length = 0
            normTocOpt({ titles: { debug: true, funLog, toc: 5, fig: '', tab: [] } })
            assert.strict.deepEqual(logs, ['toc', 'fig', 'tab'].map((k) => `[w-md2docx normTocOpt titles] invalid opt.${k}: must be a non-empty string, using the default`))
        })

    })

    describe('prepDocxToc', function() {

        let rStd = prep(cover() + bodyStd)

        it('有封面: 分3節(封面無頁尾與頁碼、目錄節沿用原頁尾且大寫羅馬數字自I起、正文節不指定頁尾而自1起), 封面最後一段帶封面節設定', function() {
            assert.strict.equal(rStd.info.skip, '')
            assert.strict.equal(rStd.info.cover, true)
            assert.strict.equal(rStd.sects.length, 3)
            let [s1, s2, s3] = rStd.sects
            assert.strict.equal(/<w:footerReference\b|<w:headerReference\b|<w:pgNumType\b/.test(s1), false)
            assert.strict.equal(s2.includes('<w:footerReference w:type="default" r:id="rId8"/>'), true)
            assert.strict.equal(s2.includes('<w:pgNumType w:fmt="upperRoman" w:start="1"/>'), true)
            assert.strict.equal(/<w:footerReference\b|<w:headerReference\b/.test(s3), false)
            assert.strict.equal(/<w:pgNumType\b[^>]*w:start="1"/.test(s3), true)
            assert.strict.equal(byText(rStd.ps, '2026年10月').sectPr, s1)
        })

        it('封面節沿用原分節之紙張大小、邊界、欄與格線', function() {
            let fin = getSectFinal()
            let want = ['pgSz', 'pgMar', 'cols', 'docGrid'].map((tag) => (fin.match(new RegExp(`<w:${tag}\\b[^>]*/>`)) || [''])[0])
            assert.strict.equal(want.includes(''), false, fin)
            assert.strict.equal(rStd.sects[0], `<w:sectPr>${want.join('')}</w:sectPr>`)
        })

        it('大綱階層僅由段落樣式定義之標題亦列入目錄', function() {
            let hs = (t, id) => `<w:p><w:pPr><w:pStyle w:val="${id}"/></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`
            let r = prep(cover() + hs('第一章 樣式', '1') + body('內文。') + hs('1.1 樣式小節', '2') + body('內文。'))
            assert.strict.equal(r.info.skip, '')
            assert.strict.deepEqual(r.info.expect.toc, ['第一章 樣式', '1.1 樣式小節'])
        })

        it('目錄欄位: 層級依正文標題與maxLevels(第4層不列), 有圖名表名才列圖目錄表目錄, 無前置章節不加書籤', function() {
            assert.strict.deepEqual(rStd.tocs, ['TOC \\o "1-3" \\h \\z \\u', 'TOC \\h \\z \\c "圖"', 'TOC \\h \\z \\c "表"'])
            assert.strict.deepEqual(rStd.info.levels, [1, 3])
            assert.strict.deepEqual(rStd.info.lists, ['toc', 'fig', 'tab'])
            assert.strict.deepEqual(rStd.info.expect, {
                toc: ['第一章 緒論', '1.1 背景', '1.1.1 細節', '第二章 方法'],
                fig: ['圖1 系統架構', '圖2 流程'],
                tab: ['表1 參數一覽', '表2 結果'],
            })
            assert.strict.equal(rStd.info.bookmark, '')
            assert.strict.equal(rStd.doc.includes('_WMdTocBody'), false)
            let r2 = prep(cover() + bodyStd, { maxLevels: 2 })
            assert.strict.equal(r2.tocs[0], 'TOC \\o "1-2" \\h \\z \\u')
            assert.strict.deepEqual(r2.info.expect.toc, ['第一章 緒論', '1.1 背景', '第二章 方法'])
        })

        it('圖名表名之編號改為SEQ欄位且段落文字不變; 表格內之「表1」不改', function() {
            assert.strict.deepEqual(rStd.instr.filter((v) => v.startsWith('SEQ')), ['SEQ 圖 \\* ARABIC', 'SEQ 表 \\* ARABIC', 'SEQ 圖 \\* ARABIC', 'SEQ 表 \\* ARABIC'])
            for (let t of ['圖1 系統架構', '圖2 流程', '表1 參數一覽', '表2 結果']) {
                assert.strict.equal(byText(rStd.ps, t).nSeq, 1, t)
            }
            assert.strict.equal(rStd.doc.includes('<w:t xml:space="preserve">表1 表格內之文字</w:t>'), true)
        })

        it('列入目錄之標題改用承接樣式且文字段不帶直接粗體; 標題與圖名表名設段落內不分頁; 未列入之第4層標題不改', function() {
            let kp = [['第一章 緒論', 'WMdTocHead1'], ['1.1 背景', 'WMdTocHead2'], ['1.1.1 細節', 'WMdTocHead3'], ['第二章 方法', 'WMdTocHead1']]
            for (let [t, id] of kp) {
                let p = byText(rStd.ps, t)
                assert.strict.equal(p.pStyle, id, t)
                assert.strict.equal(p.directBold, false, t)
                assert.strict.equal(p.keepLines, true, t)
            }
            for (let t of ['圖1 系統架構', '圖2 流程', '表1 參數一覽', '表2 結果']) {
                assert.strict.equal(byText(rStd.ps, t).keepLines, true, t)
            }
            let p4 = byText(rStd.ps, '1.1.1.1 更細之標題')
            assert.strict.equal(p4.pStyle, '')
            assert.strict.equal(p4.directBold, true)
            assert.strict.equal(p4.keepLines, false)
            let s1 = styleOf(rStd.sty, '章標題')
            assert.strict.equal(s1.includes('w:styleId="WMdTocHead1"'), true)
            assert.strict.equal(s1.includes('<w:b/>'), true)
        })

        it('列入目錄之標題含各種文字段: 直接粗體移除, 原非粗體者明確設為不粗體, 其餘格式與段落屬性原樣保留', function() {
            let off = '<w:b w:val="0"/><w:bCs w:val="0"/>'
            let seg = (rPr, t) => `<w:r>${rPr}<w:t>${t}</w:t></w:r>`
            //[改前, 改後]
            let segs = [
                [seg('<w:rPr><w:b/><w:bCs/><w:sz w:val="28"/></w:rPr>', '甲'), seg('<w:rPr><w:sz w:val="28"/></w:rPr>', '甲')],
                [seg('<w:rPr><w:b w:val="1"/><w:bCs w:val="1"/><w:i/></w:rPr>', '乙'), seg('<w:rPr><w:i/></w:rPr>', '乙')],
                [seg('<w:rPr><w:b w:val="0"/><w:i/></w:rPr>', '丙'), seg('<w:rPr><w:b w:val="0"/><w:i/></w:rPr>', '丙')],
                [seg('<w:rPr><w:rStyle w:val="a1"/><w:rFonts w:ascii="Arial"/><w:i/></w:rPr>', '丁'), seg(`<w:rPr><w:rStyle w:val="a1"/><w:rFonts w:ascii="Arial"/>${off}<w:i/></w:rPr>`, '丁')],
                [seg('<w:rPr><w:rStyle w:val="a1"/><w:i/></w:rPr>', '戊'), seg(`<w:rPr><w:rStyle w:val="a1"/>${off}<w:i/></w:rPr>`, '戊')],
                [seg('<w:rPr><w:i/></w:rPr>', '己'), seg(`<w:rPr>${off}<w:i/></w:rPr>`, '己')],
                [seg('', '庚'), seg(`<w:rPr>${off}</w:rPr>`, '庚')],
                ['<w:r><w:rPr><w:b/></w:rPr><w:tab/></w:r>', '<w:r><w:rPr><w:b/></w:rPr><w:tab/></w:r>'],
            ]
            let r = prep(cover() + bodyStd.replace(run('1.1 背景', { b: true, sz: 28 }), segs.map((v) => v[0]).join('')))
            let p = byText(r.ps, '甲乙丙丁戊己庚')
            assert.strict.equal(p.xml, `<w:p><w:pPr><w:pStyle w:val="WMdTocHead2"/><w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="1"/></w:pPr>${segs.map((v) => v[1]).join('')}</w:p>`)
        })

        it('圖片段落設與下段(圖名)同頁; 表名維持與表格同頁', function() {
            for (let t of ['圖1 系統架構', '圖2 流程']) {
                let i = rStd.ps.findIndex((p) => p.text === t)
                assert.strict.equal(rStd.ps[i - 1].hasPic, true)
                assert.strict.equal(rStd.ps[i - 1].keepNext, true, t)
            }
            assert.strict.equal(byText(rStd.ps, '表1 參數一覽').keepNext, true)
        })

        it('圖片與圖名之間夾空段落時, 空段落一併設與下段同頁(與keepCaption共用之規則)', function() {
            let r = prep(cover() + bodyStd.replace(pic() + capFig('圖1 系統架構'), pic() + blank() + capFig('圖1 系統架構')))
            let i = r.ps.findIndex((p) => p.text === '圖1 系統架構')
            assert.strict.deepEqual([r.ps[i - 2].hasPic, r.ps[i - 2].keepNext, r.ps[i - 1].text, r.ps[i - 1].keepNext], [true, true, '', true])
        })

        it('正文第1個標題移除開頭之分頁符號(新節自新頁開始), 其後各章保留', function() {
            assert.strict.equal(byText(rStd.ps, '第一章 緒論').pageBreakRun, false)
            assert.strict.equal(byText(rStd.ps, '第二章 方法').pageBreakRun, true)
        })

        it('目錄標題使用模板之樣式; 分節時第1個目錄標題不加段前分頁, 圖目錄表目錄加; 無警告', function() {
            let ts = titlesOf(rStd.ps)
            assert.strict.deepEqual(ts.map((p) => p.pStyle), ['Rpt11', 'Rpt11', 'Rpt11']) //temp.docx 之「報告目錄標題」(id Rpt11)
            assert.strict.deepEqual(ts.map((p) => p.pageBreakBefore), [false, true, true])
            assert.strict.deepEqual(rStd.info.warns, [])
        })

        it('目錄項目樣式取代模板既有之toc與table of figures(第1層粗體、右縮排、懸掛縮排), 字型沿用正文第1個標題', function() {
            let toc1 = styleOf(rStd.sty, 'toc 1')
            assert.strict.equal(toc1.includes('<w:rFonts w:ascii="Times New Roman" w:eastAsia="標楷體" w:hAnsi="Times New Roman"/><w:b/>'), true)
            assert.strict.equal(toc1.includes('<w:ind w:left="0" w:right="480"/>'), true)
            assert.strict.equal(toc1.includes('w:autoRedefine'), false) //模板原有者已被取代
            assert.strict.equal(styleOf(rStd.sty, 'toc 2').includes('<w:ind w:left="960" w:right="480" w:hanging="480"/>'), true)
            assert.strict.equal(styleOf(rStd.sty, 'table of figures').includes('<w:ind w:left="720" w:right="480" w:hanging="720"/>'), true)
            assert.strict.equal((rStd.sty.match(/<w:name w:val="toc 1"\/>/g) || []).length, 1)
        })

        it('無封面(第1段即標題, 或其前僅空段落): 不建封面節而分2節, 目錄節為第1節', function() {
            for (let pre of ['', para('')]) {
                let r = prep(pre + bodyStd)
                assert.strict.equal(r.info.cover, false)
                assert.strict.equal(r.sects.length, 2)
                assert.strict.equal(r.sects[0].includes('<w:pgNumType w:fmt="upperRoman" w:start="1"/>'), true)
                assert.strict.equal(r.sects[0].includes('<w:footerReference '), true)
                assert.strict.equal(/<w:footerReference\b/.test(r.sects[1]), false)
                let iTitle = r.ps.findIndex((p) => p.text === '目錄')
                assert.strict.equal(r.ps.slice(0, iTitle).every((p) => p.sectPr === ''), true)
                assert.strict.equal(r.ps[iTitle].pageBreakBefore, false)
                assert.strict.equal(byText(r.ps, '第一章 緒論').pageBreakRun, false)
            }
        })

        it('第1個標題前有表格即視為有封面', function() {
            let r = prep(table('封面表格') + bodyStd)
            assert.strict.equal(r.info.cover, true)
            assert.strict.equal(r.sects.length, 3)
        })

        it('單一#文件標題: 文件標題列為目錄第1層且正文自其起算(已知限制, 欲置於封面須以非標題段落撰寫)', function() {
            let r = prep(para(run('測試範例')) + heading('計畫報告', 0) + heading('一、摘要', 1) + body('摘要內容。') + heading('二、背景與目的', 1) + heading('2.1 背景說明', 2) + body('內容。'))
            assert.strict.equal(r.info.cover, true)
            assert.strict.deepEqual(r.info.expect.toc, ['計畫報告', '一、摘要', '二、背景與目的', '2.1 背景說明'])
        })

        it('前置章節: 排於封面與目錄之間且不列入目錄, 三目錄以書籤限定正文, 前置章節內之圖名照樣編號但不列入', function() {
            let r = prep(cover() + heading('摘要', 0, { pb: true }) + body('摘要內容。') + pic() + capFig('圖1 摘要附圖') + bodyStd.replace('圖1 系統架構', '圖2 系統架構').replace('圖2 流程', '圖3 流程'))
            assert.strict.deepEqual(r.info.front, ['摘要'])
            assert.strict.equal(r.info.bookmark, '_WMdTocBody')
            assert.strict.deepEqual(r.tocs, ['TOC \\o "1-3" \\h \\z \\u \\b _WMdTocBody', 'TOC \\h \\z \\c "圖" \\b _WMdTocBody', 'TOC \\h \\z \\c "表" \\b _WMdTocBody'])
            assert.strict.deepEqual(r.info.expect.fig, ['圖2 系統架構', '圖3 流程'])
            assert.strict.equal(r.info.expect.toc.includes('摘要'), false)
            assert.strict.equal(byText(r.ps, '圖1 摘要附圖').nSeq, 1)
            assert.strict.equal(byText(r.ps, '目錄').pageBreakBefore, true)
            assert.strict.equal(byText(r.ps, '摘要').pageBreakRun, false)
            assert.strict.equal(byText(r.ps, '第一章 緒論').pageBreakRun, false)
            let iStart = r.doc.indexOf('<w:bookmarkStart w:id="0" w:name="_WMdTocBody"/>')
            assert.strict.equal(iStart > r.doc.lastIndexOf('Update field to build the table'), true)
            assert.strict.equal(iStart < r.doc.indexOf('第一章 緒論'), true)
            assert.strict.equal(/<w:bookmarkEnd w:id="0"\/><w:sectPr\b[^>]*>(?:(?!<\/w:sectPr>)[\s\S])*<\/w:sectPr>\s*<\/w:body>/.test(r.doc), true)
            assert.strict.equal(r.sects.length, 3)
        })

        it('插入之內容逐字: 三目錄區塊、各節之分節設定、書籤與新建之樣式', function() {
            //模板只有預設段落樣式, 故所用樣式皆為新建; 版心寬為 12000-1200-1100
            let hf = '<w:headerReference w:type="default" r:id="rId90"/><w:footerReference w:type="default" r:id="rId91"/>'
            let page = '<w:pgSz w:w="12000" w:h="16000"/><w:pgMar w:top="1000" w:right="1100" w:bottom="1000" w:left="1200" w:header="500" w:footer="500" w:gutter="0"/>'
            let grid = '<w:cols w:space="425"/><w:docGrid w:type="lines" w:linePitch="360"/>'
            let sty0 = '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="a0"><w:name w:val="Normal"/></w:style>'
            let h1 = para('<w:r><w:rPr><w:rFonts w:ascii="Georgia"/></w:rPr><w:t>第一章</w:t></w:r>', '<w:outlineLvl w:val="0"/>')
            let z = unzipSync(buildDocx(para(run('封面')) + heading('摘要', 0) + h1 + heading('1.1 節', 1) + heading('1.1.1 小節', 2) + capFig('圖1 架構') + capTab('表1 參數') + body('文'), { sect: `<w:sectPr>${hf}${page}${grid}</w:sectPr>` }))
            z['word/styles.xml'] = strToU8(`${sty0}</w:styles>`)
            let r = prepDocxToc(zipSync(z), { titles: { fig: '圖 & 錄' } })
            let doc = readPart(r.u8, 'word/document.xml')

            //封面節: 分節設定在封面最後一段, 沒有頁首頁尾與頁碼
            assert.strict.equal(doc.includes(para(run('封面'), `<w:sectPr>${page}${grid}</w:sectPr>`)), true)
            //三目錄區塊: 自前置章節之後, 至正文第 1 個標題之前
            let title = (t) => `<w:p><w:pPr><w:pStyle w:val="WMdTocTitle"/><w:pageBreakBefore/><w:spacing w:after="240"/></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`
            let field = (s) => `<w:p><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> TOC ${s} \\b _WMdTocBody </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Update field to build the table</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`
            let expect = [
                title('目錄'), field('\\o &quot;1-3&quot; \\h \\z \\u'),
                title('圖 &amp; 錄'), field('\\h \\z \\c &quot;圖&quot;'),
                title('表目錄'), field('\\h \\z \\c &quot;表&quot;'),
                `<w:p><w:pPr><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr><w:sectPr>${hf}${page}<w:pgNumType w:fmt="upperRoman" w:start="1"/>${grid}</w:sectPr></w:pPr></w:p>`,
                '<w:bookmarkStart w:id="0" w:name="_WMdTocBody"/>',
            ].join('')
            let i0 = doc.indexOf('<w:p>', doc.indexOf('摘要'))
            let i1 = doc.indexOf('<w:p><w:pPr><w:pStyle w:val="WMdTocHead1"/>')
            assert.strict.equal(doc.slice(i0, i1), expect)
            //正文節
            assert.strict.equal(doc.slice(doc.lastIndexOf('<w:bookmarkEnd')), `<w:bookmarkEnd w:id="0"/><w:sectPr>${page}<w:pgNumType w:start="1"/>${grid}</w:sectPr></w:body></w:document>`)

            //樣式: 標題承接樣式(依層)、目錄標題、目錄項目(定位點為版心寬減 10; 第 1 層粗體而 1.5 倍行距, 其下每層縮排 2 字)
            let based = '<w:basedOn w:val="a0"/>'
            let next = '<w:next w:val="a0"/>'
            let head = (n, name) => `<w:style w:type="paragraph" w:customStyle="1" w:styleId="WMdTocHead${n}"><w:name w:val="${name}"/>${based}${next}<w:qFormat/><w:rPr><w:b/><w:bCs/></w:rPr></w:style>`
            let item = (id, name, ui, pPr, b = '') => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/>${based}${next}<w:uiPriority w:val="${ui}"/><w:unhideWhenUsed/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9690"/></w:tabs>${pPr}</w:pPr><w:rPr><w:rFonts w:ascii="Georgia"/>${b}<w:noProof/><w:kern w:val="0"/></w:rPr></w:style>`
            assert.strict.equal(readPart(r.u8, 'word/styles.xml'), [
                sty0,
                head(1, '章標題'), head(2, '節標題'), head(3, '小節標題'),
                `<w:style w:type="paragraph" w:customStyle="1" w:styleId="WMdTocTitle"><w:name w:val="報告目錄標題"/>${based}<w:qFormat/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>`,
                item('WMdToc1', 'toc 1', 39, '<w:spacing w:before="120" w:line="360" w:lineRule="auto"/><w:ind w:left="0" w:right="480"/>', '<w:b/><w:bCs/>'),
                item('WMdToc2', 'toc 2', 39, '<w:ind w:left="960" w:right="480" w:hanging="480"/>'),
                item('WMdToc3', 'toc 3', 39, '<w:ind w:left="1440" w:right="480" w:hanging="480"/>'),
                item('WMdTocFigs', 'table of figures', 99, '<w:ind w:left="720" w:right="480" w:hanging="720"/>'),
                '</w:styles>',
            ].join(''))
        })

        it('pageNumbers:false: 不動分節與頁尾(原有2節亦可), 有封面時三目錄標題皆段前分頁, 無封面時第1個不加, 第1個標題保留分頁符號', function() {
            let r = prep(cover() + bodyStd, { pageNumbers: false })
            assert.strict.deepEqual(r.sects, [getSectFinal()])
            assert.strict.deepEqual(titlesOf(r.ps).map((p) => p.pageBreakBefore), [true, true, true])
            assert.strict.equal(byText(r.ps, '第一章 緒論').pageBreakRun, true)
            let r2 = prep(bodyStd, { pageNumbers: false })
            assert.strict.deepEqual(titlesOf(r2.ps).map((p) => p.pageBreakBefore), [false, true, true])
            let r3 = prep(para(run('封面'), `<w:jc w:val="center"/>${getSectFinal()}`) + bodyStd, { pageNumbers: false })
            assert.strict.equal(r3.sects.length, 2)
        })

        it('keepLines:false與keepWithObject:false: 不加段落內不分頁與圖片同頁設定', function() {
            let r = prep(cover() + bodyStd, { keepLines: false, keepWithObject: false })
            assert.strict.equal(r.ps.some((p) => p.keepLines), false)
            let i = r.ps.findIndex((p) => p.text === '圖1 系統架構')
            assert.strict.equal(r.ps[i - 1].keepNext, false)
            assert.strict.equal(byText(r.ps, '表1 參數一覽').keepNext, true) //原有之設定不動
        })

        it('圖名之編號跨文字段時亦改為SEQ欄位且文字不變', function() {
            let r = prep(cover() + bodyStd.replace(run('圖1 系統架構'), run('圖') + run('1') + run(' 系統架構')))
            assert.strict.equal(byText(r.ps, '圖1 系統架構').nSeq, 1)
            assert.strict.deepEqual(r.info.expect.fig, ['圖1 系統架構', '圖2 流程'])
        })

        it('編號欄位之各文字段沿用原文字段之格式, 除欄位外不增加任何內容; 編號後之文字沿用其自身文字段之格式', function() {
            let rA = '<w:rPr><w:sz w:val="21"/></w:rPr>'
            let rB = '<w:rPr><w:i/></w:rPr>'
            let seg = (rPr, inner) => `<w:r>${rPr}${inner}</w:r>`
            let txt = (s) => `<w:t${s.startsWith(' ') ? ' xml:space="preserve"' : ''}>${s}</w:t>`
            let field = (rPr, n) => ['<w:fldChar w:fldCharType="begin"/>', '<w:instrText xml:space="preserve"> SEQ 圖 \\* ARABIC </w:instrText>', '<w:fldChar w:fldCharType="separate"/>', txt(n), '<w:fldChar w:fldCharType="end"/>'].map((v) => seg(rPr, v)).join('')
            //[其前之圖名數, 改前, 改後]
            let cases = [
                [0, seg(rA, txt('圖1 架構')), seg(rA, txt('圖')) + field(rA, '1') + seg(rA, txt(' 架構'))],
                [9, seg(rA, txt('圖1')) + seg(rB, txt('0 架構')), seg(rA, txt('圖')) + field(rA, '10') + seg(rB, txt(' 架構'))], //編號跨兩文字段
                [0, seg('', txt('圖1 架構')), seg('', txt('圖')) + field('', '1') + seg('', txt(' 架構'))], //沒有格式者不多出格式
                [0, seg(rA, txt('圖')) + seg(rB, txt('1')) + seg(rA, txt(' 架構')), seg(rA, txt('圖')) + field(rB, '1') + seg(rA, txt(' 架構'))], //編號自成一文字段
            ]
            for (let [n, src, out] of cases) {
                let r = prep(cover() + heading('第一章', 0) + Array.from({ length: n }, (_, i) => capFig(`圖${i + 1} 圖`)).join('') + para(src, '<w:jc w:val="center"/>'))
                assert.strict.equal(r.ps[r.ps.length - 1].xml, `<w:p><w:pPr><w:keepLines/><w:jc w:val="center"/></w:pPr>${out}</w:p>`)
            }
        })

        it('段首為標籤與編號但其後非空白者(如「圖1：名稱」)不視為圖名, 以warns提示筆數與前3例', function() {
            let r = prep(cover() + bodyStd.replace('圖1 系統架構', '圖1：系統架構').replace('圖2 流程', '圖2：流程'))
            assert.strict.deepEqual(r.info.lists, ['toc', 'tab'])
            assert.strict.equal(r.instr.some((v) => v.startsWith('SEQ 圖')), false)
            assert.strict.deepEqual(r.info.warns, ['2 paragraph(s) start with a figure or table label and a number that is not followed by a space or has full-width digits, so they are not treated as captions: 圖1：系統架構; 圖2：流程'])
        })

        it('編號有前導零者: SEQ欄位帶同位數之數字格式, 更新後之顯示與原文相同; 無前導零者維持原格式', function() {
            let r = prep(cover() + bodyStd.replace('圖1 系統架構', '圖01 系統架構').replace('圖2 流程', '圖02 流程').replace('表1 參數一覽', '表001 參數一覽').replace('表2 結果', '表2 結果'))
            assert.strict.deepEqual(r.instr.filter((v) => v.startsWith('SEQ')), ['SEQ 圖 \\# "00"', 'SEQ 表 \\# "000"', 'SEQ 圖 \\# "00"', 'SEQ 表 \\* ARABIC'])
            assert.strict.deepEqual(r.info.expect.fig, ['圖01 系統架構', '圖02 流程'])
            assert.strict.equal(byText(r.ps, '圖01 系統架構').nSeq, 1)
            assert.strict.deepEqual(checkXml(r.doc), [])
            //圖09之後為圖10: 位數相同而無前導零者不需格式
            let r2 = prep(cover() + heading('第一章', 0) + Array.from({ length: 10 }, (_, i) => capFig(`圖${String(i + 1).padStart(2, '0')} 圖`)).join(''))
            assert.strict.deepEqual(r2.instr.filter((v) => v.startsWith('SEQ')).slice(8), ['SEQ 圖 \\# "00"', 'SEQ 圖 \\* ARABIC'])
        })

        it('編號為全形數字者不視為圖名表名, 以warns提示', function() {
            let r = prep(cover() + bodyStd.replace('圖1 系統架構', '圖１ 系統架構').replace('圖2 流程', '圖２ 流程'))
            assert.strict.deepEqual(r.info.lists, ['toc', 'tab'])
            assert.strict.deepEqual(r.info.warns, ['2 paragraph(s) start with a figure or table label and a number that is not followed by a space or has full-width digits, so they are not treated as captions: 圖１ 系統架構; 圖２ 流程'])
        })

        //正文之前(封面)有圖名或表名者, Word 更新未限定範圍之目錄時會一併收入而與預期清單不符
        it('封面有圖名或表名而無前置章節: 三目錄皆以書籤限定正文, 封面者照樣編號但不列入', function() {
            let bmStd = ['TOC \\o "1-3" \\h \\z \\u \\b _WMdTocBody', 'TOC \\h \\z \\c "圖" \\b _WMdTocBody', 'TOC \\h \\z \\c "表" \\b _WMdTocBody']
            let bTab = bodyStd.replace('表1 參數一覽', '表2 參數一覽').replace('表2 結果', '表3 結果')
            let bFig = bodyStd.replace('圖1 系統架構', '圖2 系統架構').replace('圖2 流程', '圖3 流程')
            for (let [x, expFig, expTab] of [
                [cover() + capTab('表1 版次') + table() + bTab, ['圖1 系統架構', '圖2 流程'], ['表2 參數一覽', '表3 結果']],
                [cover() + pic() + capFig('圖1 標誌') + bFig, ['圖2 系統架構', '圖3 流程'], ['表1 參數一覽', '表2 結果']],
            ]) {
                let r = prep(x)
                assert.strict.deepEqual(r.info.front, [])
                assert.strict.equal(r.info.bookmark, '_WMdTocBody')
                assert.strict.deepEqual(r.tocs, bmStd)
                assert.strict.deepEqual([r.info.expect.fig, r.info.expect.tab], [expFig, expTab])
                let iStart = r.doc.indexOf('<w:bookmarkStart w:id="0" w:name="_WMdTocBody"/>')
                assert.strict.equal(iStart > r.doc.lastIndexOf('Update field to build the table') && iStart < r.doc.indexOf('第一章 緒論'), true)
                assert.strict.equal(iStart > r.doc.indexOf(expTab[0] === '表2 參數一覽' ? ' 版次' : ' 標誌'), true)
                assert.strict.equal(r.doc.split('<w:bookmarkEnd w:id="0"/>').length, 2)
                assert.strict.equal(checkDocxToc(simulateWordToc(r.u8, r.info), r.info).ok, true)
            }
        })

        it('樣式名稱含$者照原樣寫入樣式表(titleStyle、headStyles)', function() {
            let names = ['A$&B', 'A$$B', 'A$`B', 'A$\'B', '$1']
            for (let name of names) {
                let r = prep(cover() + bodyStd, { titleStyle: name, headStyles: [`${name} h1`, `${name} h2`, `${name} h3`] })
                let got = childNames(r.sty)
                for (let v of [name, `${name} h1`, `${name} h2`, `${name} h3`]) {
                    assert.strict.equal(got.filter((g) => g === v).length, 1, v)
                }
                assert.strict.deepEqual(checkXml(r.sty), [], name)
            }
        })

        //既有同名樣式須為粗體, 為粗體者沿用而不另建; 樣式id含正規式字元者以原字比對, 不誤取相近之id
        it('headStyles: 模板已有同名之粗體樣式者沿用該樣式而不另建, 其id含正規式字元亦同', function() {
            let z = unzipSync(buildDocx(cover() + bodyStd))
            let sty = strFromU8(z['word/styles.xml'])
            let add = [
                '<w:style w:type="paragraph" w:customStyle="1" w:styleId="HXa"><w:name w:val="相近之樣式"/></w:style>', //不是粗體, 位於前
                '<w:style w:type="paragraph" w:customStyle="1" w:styleId="H.a"><w:name w:val="自訂章標題"/><w:rPr><w:b/></w:rPr></w:style>',
            ].join('')
            let u8 = zipSync({ ...z, 'word/styles.xml': strToU8(sty.replace('</w:styles>', () => `${add}</w:styles>`)) })
            let r = prepDocxToc(u8, { headStyles: ['自訂章標題'] })
            let ps = listParas(readPart(r.u8, 'word/document.xml'))
            assert.strict.deepEqual(['第一章 緒論', '1.1 背景', '1.1.1 細節'].map((t) => byText(ps, t).pStyle), ['H.a', 'H.a', 'H.a'])
            assert.strict.deepEqual(childNames(readPart(r.u8, 'word/styles.xml')).filter((v) => v === '自訂章標題'), ['自訂章標題'])
            assert.strict.equal(readPart(r.u8, 'word/styles.xml').includes('WMdTocHead'), false)
        })

        it('模板之頁碼格式非阿拉伯數字者: 正文節改為阿拉伯數字自1起, 目錄節為大寫羅馬數字; pageNumbers為false者不動', function() {
            let sect = getSectFinal().replace(/<w:pgNumType\b[^>]*\/>/, '')
            for (let v of ['<w:pgNumType w:fmt="lowerRoman"/>', '<w:pgNumType w:fmt="lowerRoman" w:start="5"/>', '<w:pgNumType w:start="5" w:fmt="upperLetter"/>', '<w:pgNumType w:start="5"/>', '<w:pgNumType w:fmt="lowerRoman" w:chapStyle="1"/>', '']) {
                let sectX = sect.replace(/<w:pgMar\b[^>]*\/>/, (x) => x + v)
                let r = prep(cover() + bodyStd, {}, { sect: sectX })
                assert.strict.deepEqual(r.sects.map((x) => (x.match(/<w:pgNumType\b[^>]*>/g) || []).join('')), ['', '<w:pgNumType w:fmt="upperRoman" w:start="1"/>', '<w:pgNumType w:start="1"/>'], v)
                assert.strict.equal(checkDocxToc(simulateWordToc(r.u8, r.info), r.info).ok, true, v)
                assert.strict.deepEqual(prep(cover() + bodyStd, { pageNumbers: false }, { sect: sectX }).sects, [sectX], v)
            }
        })

        it('封面最後一段為自閉合之空段落(<w:p/>、帶屬性者、只含自閉合w:pPr者): 封面節之分節設定寫入該段落之w:pPr', function() {
            for (let x of ['<w:p/>', '<w:p w:rsidR="00A1B2C3"/>', '<w:p><w:pPr/></w:p>', '<w:p><w:pPr><w:jc w:val="center"/></w:pPr></w:p>']) {
                let r = prep(cover() + x + bodyStd)
                let ps = childOf(parseXml(r.doc), 'w:body').children
                assert.strict.deepEqual(ps[2].children.map((c) => c.name), ['w:pPr'], x)
                assert.strict.equal(ps[2].children[0].children.at(-1).name, 'w:sectPr', x)
                assert.strict.equal(r.sects.length, 3, x)
            }
        })

        //與元素樹比對: 插入之目錄以外, 各段落之文字與次序不變, 標題圖名表名以外者只多了應加之設定
        it('隨機段落組合: 輸出可解析, 原有內容之次序與文字不變, 標題與圖名表名以外者只多了應加之設定', function() {
            let nBm = 0
            for (let seed = 1; seed <= 200; seed++) {
                let bodyXml = rndBody(rndOf(seed), { heading: true })
                let r = prep(bodyXml)
                assert.strict.equal(r.info.skip, '', `seed ${seed}`)
                assert.strict.deepEqual(checkXml(r.doc), [], `seed ${seed}`)
                let ps0 = childOf(parseXml(readPart(r.u8In, 'word/document.xml')), 'w:body').children
                let ps1 = childOf(parseXml(r.doc), 'w:body').children
                nBm += r.info.bookmark ? 1 : 0
                let tags = ['w:keepNext', 'w:keepLines', 'w:sectPr']
                let pure = (p) => JSON.stringify(dropSets({ name: 'x', attrs: {}, children: [p] }, tags))
                let i1 = 0
                for (let p of ps0) {
                    if (p.name === 'w:sectPr') {
                        continue
                    }
                    let t = textIn(p)
                    let isEdit = p.name === 'w:p' && (/^[圖表]\d+ /.test(t) || JSON.stringify(p).includes('w:outlineLvl'))
                    let same = (q) => (isEdit ? q.name === p.name && textIn(q) === t : pure(q) === pure(p))
                    while (i1 < ps1.length && !same(ps1[i1])) {
                        i1++
                    }
                    assert.strict.equal(i1 < ps1.length, true, `seed ${seed}: ${JSON.stringify(p).slice(0, 300)}`)
                    i1++
                }
                //新增者: 各目錄之標題與欄位、目錄節之結束段落、書籤之起訖; 封面最後不是段落者另加封面節之結束段落
                let nAdd = ps1.length - ps0.length - (r.info.lists.length * 2 + 1 + (r.info.bookmark ? 2 : 0))
                assert.strict.equal(nAdd === 0 || (nAdd === 1 && r.info.cover), true, `seed ${seed}: ${nAdd}`)
            }
            assert.strict.equal(nBm > 10, true, String(nBm))
        })

        it('英文報告: labels與titles改英文', function() {
            let b = bodyStd.replace('圖1 系統架構', 'Figure 1 Architecture').replace('圖2 流程', 'Figure 2 Flow').replace('表1 參數一覽', 'Table 1 Parameters').replace('表2 結果', 'Table 2 Results')
            let r = prep(cover() + b, { labels: { fig: 'Figure', tab: 'Table' }, titles: { toc: 'Contents', fig: 'List of Figures', tab: 'List of Tables' } })
            assert.strict.deepEqual(r.tocs, ['TOC \\o "1-3" \\h \\z \\u', 'TOC \\h \\z \\c "Figure"', 'TOC \\h \\z \\c "Table"'])
            assert.strict.deepEqual(r.instr.filter((v) => v.startsWith('SEQ')), ['SEQ Figure \\* ARABIC', 'SEQ Table \\* ARABIC', 'SEQ Figure \\* ARABIC', 'SEQ Table \\* ARABIC'])
            assert.strict.equal(['Contents', 'List of Figures', 'List of Tables'].every((t) => byText(r.ps, t)), true)
        })

        it('標題已有段落樣式者不改其粗體並列入warns', function() {
            let r = prep(cover() + bodyStd.replace(heading('1.1 背景', 1), heading('1.1 背景', 1, { pStyle: 'a' })))
            assert.strict.deepEqual(r.info.warns, ['the heading already has a paragraph style, its TOC entry may carry its direct formatting: 1.1 背景'])
            let p = byText(r.ps, '1.1 背景')
            assert.strict.equal(p.pStyle, 'a')
            assert.strict.equal(p.directBold, true)
        })

        it('replaceTocStyles:false: 沿用模板既有之目錄樣式, 僅補建缺少者', function() {
            let styTpl = readPart(new Uint8Array(fs.readFileSync('./src/templates/temp.docx')), 'word/styles.xml')
            let r = prep(cover() + bodyStd, { replaceTocStyles: false })
            for (let n of ['toc 1', 'toc 2', 'toc 3', 'table of figures']) {
                assert.strict.equal(styleOf(r.sty, n), styleOf(styTpl, n), n)
            }
            let r2 = prep(cover() + bodyStd, { replaceTocStyles: false }, { fpTemplate: fpTplWh })
            assert.strict.equal(styleOf(r2.sty, 'toc 1').includes('w:styleId="WMdToc1"'), true)
            assert.strict.equal(styleOf(r2.sty, 'table of figures').includes('w:styleId="WMdTocFigs"'), true)
        })

        it('titleStyle: 模板無預設樣式時另建置中粗體樣式而不提示; 呼叫端指定之樣式不存在時另建並提示', function() {
            let r = prep(cover() + bodyStd, {}, { fpTemplate: fpTplWh })
            assert.strict.deepEqual(r.info.warns, [])
            assert.strict.deepEqual(titlesOf(r.ps).map((p) => p.pStyle), ['WMdTocTitle', 'WMdTocTitle', 'WMdTocTitle'])
            assert.strict.equal(styleOf(r.sty, '報告目錄標題').includes('<w:jc w:val="center"/>'), true)
            assert.strict.equal(/<w:b\/>/.test(styleOf(r.sty, '報告目錄標題')), true)
            let r2 = prep(cover() + bodyStd, { titleStyle: '自訂目錄標題' }, { fpTemplate: fpTplWh })
            assert.strict.deepEqual(r2.info.warns, ['the template has no paragraph style named "自訂目錄標題", a centered bold style is created for the TOC titles'])
            assert.strict.equal(styleOf(r2.sty, '自訂目錄標題').includes('w:styleId="WMdTocTitle"'), true)
        })

        it('目錄項目字型沿用正文第1個標題之字型, 標題無字型時不指定', function() {
            let fGeorgia = '<w:rFonts w:ascii="Georgia" w:eastAsia="新細明體" w:hAnsi="Georgia"/>'
            let h1 = heading('第一章 緒論', 0, { pb: true })
            let r = prep(cover() + bodyStd.replace(h1, heading('第一章 緒論', 0, { pb: true, fonts: fGeorgia })))
            assert.strict.equal(styleOf(r.sty, 'toc 1').includes(fGeorgia), true)
            assert.strict.equal(styleOf(r.sty, 'table of figures').includes(fGeorgia), true)
            let r2 = prep(cover() + bodyStd.replace(h1, heading('第一章 緒論', 0, { pb: true, fonts: '' })))
            assert.strict.equal(styleOf(r2.sty, 'toc 1').includes('<w:rFonts'), false)
        })

        it('前提不符時拋錯', function() {
            let ex = (bodyXml, opt, re) => assert.throws(() => prepDocxToc(buildDocx(bodyXml), opt), (e) => re.test(e.message), String(re))
            ex(para(run('封面'), `<w:jc w:val="center"/>${getSectFinal()}`) + bodyStd, {}, /^the document has 2 sections, renumbering pages requires a document of 1 section \(set pageNumbers to false to keep the sections\)$/)
            ex(cover() + para('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>') + bodyStd, {}, /^the document already has a table of contents field/)
            ex(cover() + para('<w:r><w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>框</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>') + bodyStd, {}, /^text boxes are not supported$/)
            ex(cover() + bodyStd + body('表 1 之參數如下所述。'), {}, /^the numbers of the captions labeled 表 are not consecutive from 1 in document order \(1,2,1\.\.\.\)/)
            ex(cover() + bodyStd, { headStyles: ['報告目錄標題'] }, /^the template has a style named "報告目錄標題" that is not bold, please specify another name with headStyles$/)
            ex(cover() + bodyStd.replace(capFig('圖2 流程'), para('<w:r><w:t>圖2</w:t><w:tab/><w:t xml:space="preserve"> 流程</w:t></w:r>')), {}, /^the text run of the caption number contains elements other than text: /)
        })

        it('無標題或只有前置章節時不處理, skip說明原因且內容不變', function() {
            let u8 = buildDocx(cover() + body('沒有標題'))
            let r = prepDocxToc(u8)
            assert.strict.deepEqual(r.info, { skip: 'no heading (paragraph with an outline level) is found, the TOC is not added' })
            assert.strict.equal(r.u8, u8)
            assert.strict.deepEqual(prepDocxToc(buildDocx(cover() + heading('摘要', 0) + body('x'))).info, { skip: 'only front headings are found, the TOC is not added' })
        })

        it('各情境輸出之document.xml與styles.xml標籤成對且子元素順序合規', function() {
            let rs = [
                rStd,
                prep(bodyStd),
                prep(cover() + heading('摘要', 0, { pb: true }) + body('x') + bodyStd),
                prep(cover() + bodyStd, { pageNumbers: false }),
                prep(cover() + bodyStd, { replaceTocStyles: false }, { fpTemplate: fpTplWh }),
                prep(cover() + bodyStd.replace(run('圖1 系統架構'), run('圖') + run('1') + run(' 系統架構'))),
            ]
            for (let r of rs) {
                assert.strict.deepEqual(checkXml(r.doc), [])
                assert.strict.deepEqual(checkXml(r.sty), [])
            }
        })

        //Gitea #96(使用端): 未給 titleStyle 時三目錄標題用中性名稱「報告目錄標題」, 產出 docx 之樣式 id 只有 Word 自動編號、Web、本套件前綴(WMd)與模板之中性前綴(Rpt)
        it('未給titleStyle(temp.docx與內建模板): 三目錄標題套用「報告目錄標題」樣式, 樣式id無他來源之前綴', function() {
            let styleNameOf = (sty, id) => ((sty.match(new RegExp(`<w:style\\b[^>]*w:styleId="${id}"[^>]*>[\\s\\S]*?<w:name w:val="([^"]*)"/>`)) || [])[1] || '')
            for (let [name, fixtureOpt] of [['temp.docx', {}], ['builtin', { fpTemplate: fpTplWh }]]) {
                let r = prep(cover() + bodyStd, {}, fixtureOpt)
                assert.strict.deepEqual(r.info.warns, [], name)
                let ts = titlesOf(r.ps)
                assert.strict.equal(ts.length, 3, name)
                assert.strict.deepEqual(ts.map((p) => styleNameOf(r.sty, p.pStyle)), ['報告目錄標題', '報告目錄標題', '報告目錄標題'], name)
                let ids = [...r.sty.matchAll(/<w:style\b[^>]*w:styleId="([^"]+)"/g)].map((m) => m[1])
                let foreign = ids.filter((id) => !/^(Rpt[\d-]+|WMd[A-Za-z0-9]+|Web|\d+|a[a-z0-9]*)$/.test(id))
                assert.strict.deepEqual(foreign, [], name)
            }
        })

        it('模板只有舊名樣式(名稱不是titleStyle之值)而未給titleStyle: 不沿用該樣式(無舊名相容), 改建「報告目錄標題」置中粗體樣式並套用於三目錄標題, 不提示', function() {
            //模擬使用端舊模板: 把 temp.docx 之「報告目錄標題」改名為其他名稱, 其餘不動
            let u8Tpl = new Uint8Array(fs.readFileSync('./src/templates/temp.docx'))
            let files = unzipSync(u8Tpl)
            let styTpl = strFromU8(files['word/styles.xml'])
            assert.strict.equal(styTpl.includes('<w:name w:val="報告目錄標題"/>'), true)
            files['word/styles.xml'] = strToU8(styTpl.replace('<w:name w:val="報告目錄標題"/>', '<w:name w:val="舊目錄標題"/>'))
            let fpTplOld = './test/_tmp/unit-docxToc/old-title-style.docx'
            fs.mkdirSync('./test/_tmp/unit-docxToc', { recursive: true })
            fs.writeFileSync(fpTplOld, zipSync(files))
            try {
                let r = prep(cover() + bodyStd, {}, { fpTemplate: fpTplOld })
                assert.strict.deepEqual(r.info.warns, [])
                assert.strict.deepEqual(titlesOf(r.ps).map((p) => p.pStyle), ['WMdTocTitle', 'WMdTocTitle', 'WMdTocTitle'])
                let created = styleOf(r.sty, '報告目錄標題') //新建之樣式: 置中粗體, 且確有套用於三目錄標題(上一行之 WMdTocTitle)
                assert.strict.equal(created.includes('w:styleId="WMdTocTitle"'), true)
                assert.strict.equal(created.includes('<w:jc w:val="center"/>') && /<w:b\/>/.test(created), true)
                //指定該名稱者仍沿用模板之樣式
                let r2 = prep(cover() + bodyStd, { titleStyle: '舊目錄標題' }, { fpTemplate: fpTplOld })
                assert.strict.deepEqual(titlesOf(r2.ps).map((p) => p.pStyle), ['Rpt11', 'Rpt11', 'Rpt11'])
                assert.strict.deepEqual(r2.info.warns, [])
            }
            finally {
                fs.rmSync('./test/_tmp/unit-docxToc', { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
            }
        })

    })

    describe('temp.docx(本套件所附之中性模板)', function() {

        let files = unzipSync(new Uint8Array(fs.readFileSync('./src/templates/temp.docx')))
        let txt = (k) => strFromU8(files[k])

        //Gitea #96(使用端): 交付之 docx 不帶業主樣式名; 以「自訂段落樣式名稱之清單」與「樣式 id 之前綴」兩者限定模板內容(README〈Templates〉之表)
        it('樣式名稱與 id 為中性: 自訂段落樣式僅 README 所列之報告樣式與 Word 通用樣式, 樣式 id 僅 Word 自動編號、Web 或 Rpt 前綴', function() {
            let sty = txt('word/styles.xml')
            let customParas = []
            let ids = []
            for (let m of sty.matchAll(/<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g)) {
                ids.push((m[1].match(/w:styleId="([^"]+)"/) || [])[1])
                if (/w:customStyle="1"/.test(m[1]) && /w:type="paragraph"/.test(m[1])) {
                    customParas.push((m[2].match(/<w:name w:val="([^"]*)"\/>/) || [])[1])
                }
            }
            let expected = [
                '封面主標題', '封面次標題', '封面委託單位', '封面執行單位', '封面日期', '封面作者',
                '摘要主標題', '摘要作者', '摘要標題', '摘要與本文',
                '報告目錄標題',
                '圖本身', '圖標題', '圖表註解(單個)', '圖表註解(多個)',
                '表標題', '表頭', '表內容', '表內容純數字',
                '參考文獻', '數學公式',
                '項目1', '項目2', '項目3', '項目4', '項目5', '項目6', '項目7',
                '表格文字', '(1).內文', //Word 通用樣式(非報告樣式)
            ]
            let generic = customParas.filter((n) => !expected.includes(n))
            assert.strict.deepEqual(expected.filter((n) => !customParas.includes(n)), []) //清單內之樣式皆在模板內
            assert.strict.deepEqual(generic, []) //模板內無清單外之自訂段落樣式
            assert.strict.deepEqual(ids.filter((id) => !/^(Rpt[\d-]+|Web|\d+|a[a-z0-9]*)$/.test(id)), [])
            //report 樣式之 id 與名稱一一對應(例: 報告目錄標題 = Rpt11), 且參照(pStyle、link、next、basedOn)皆指向存在之 id
            assert.strict.equal(new RegExp('w:styleId="Rpt11"[^>]*>\\s*<w:name w:val="報告目錄標題"/>').test(sty), true)
            let used = [...(sty + txt('word/numbering.xml') + txt('word/document.xml')).matchAll(/<w:(?:pStyle|link|next|basedOn) w:val="([^"]+)"/g)].map((m) => m[1])
            assert.strict.deepEqual([...new Set(used)].filter((id) => !ids.includes(id)), [])
        })

        //Word 對繁體中文版內建樣式 TOC Heading 之本地化名稱為「目錄標題」, 自訂樣式同名時被更名(見 src/docxToc.mjs 之 note); 此處限定預設名稱不是該名稱, 真 Word 之驗證見 unit-cvMdToDocx.test.mjs
        it('titleStyle 預設不為「目錄標題」(Word 內建樣式 TOC Heading 之繁體中文名稱)', function() {
            assert.strict.notEqual(normTocOpt().titleStyle, '目錄標題')
            assert.strict.equal(new RegExp('<w:name w:val="目錄標題"/>').test(txt('word/styles.xml')), false)
        })

        it('文件屬性與附加模板為空: 作者、最後修改者、附加模板名稱與其外部連結皆無', function() {
            assert.strict.equal(/<dc:creator><\/dc:creator>/.test(txt('docProps/core.xml')), true)
            assert.strict.equal(/<cp:lastModifiedBy><\/cp:lastModifiedBy>/.test(txt('docProps/core.xml')), true)
            assert.strict.equal(/<Template>|<Company>[^<]/.test(txt('docProps/app.xml')), false)
            assert.strict.equal(txt('word/settings.xml').includes('attachedTemplate'), false)
            assert.strict.equal(files['word/_rels/settings.xml.rels'], undefined)
            for (let k of Object.keys(files)) {
                if (/\.rels$/.test(k)) {
                    assert.strict.equal(txt(k).includes('TargetMode="External"'), false, k)
                }
            }
        })

        it('排版為A4、上下邊界72點、行格線18點(每頁38格)', function() {
            let sect = txt('word/document.xml').match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/)[0]
            assert.strict.equal(sect.includes('<w:pgSz w:w="11906" w:h="16838"/>'), true)
            assert.strict.equal(/<w:pgMar w:top="1440" [^>]*w:bottom="1440"/.test(sect), true)
            assert.strict.equal(sect.includes('<w:docGrid w:type="lines" w:linePitch="360"/>'), true)
        })

    })

    describe('checkDocxToc', function() {

        let r = prepDocxToc(buildDocx(cover() + bodyStd))
        let chk = (opt) => checkDocxToc(simulateWordToc(r.u8, r.info, opt), r.info)

        it('Word更新後之目錄與預期相符時ok, 回傳各目錄項目數與目錄第1項之頁碼', function() {
            assert.strict.deepEqual(chk(), { ok: true, errs: [], stats: { toc: 4, fig: 2, tab: 2, pagesFirst: '1' } })
        })

        it('欄位結束位於獨立段落時亦相符', function() {
            assert.strict.equal(chk({ endSeparate: true }).ok, true)
        })

        it('項目文字不符', function() {
            assert.strict.deepEqual(chk({ tamper: 'text' }).errs, ['toc entry 2 "1.1 背景X" differs from the expected "1.1 背景"', 'toc entry 2 links to "1.1 背景" instead of the paragraph of the entry'])
        })

        it('頁碼非依序', function() {
            assert.strict.deepEqual(chk({ tamper: 'page' }).errs, ['fig entry 2 has a page number "0" that is not a number in non-decreasing order'])
        })

        it('連結落點不符', function() {
            assert.strict.deepEqual(chk({ tamper: 'anchor' }).errs, ['tab entry 1 links to "表2 結果" instead of the paragraph of the entry'])
        })

        it('目錄無項目', function() {
            assert.strict.deepEqual(chk({ emptyToc: true }).errs, ['toc has 0 entries but 4 are expected'])
        })

        it('缺少應有之目錄欄位', function() {
            assert.strict.deepEqual(chk({ tamper: 'dropFig' }).errs, ['the fig field is missing'])
        })

        it('正文節指定頁尾', function() {
            assert.strict.deepEqual(chk({ tamper: 'bodyFooter' }).errs, ['the body section should inherit the footer of the previous section and be numbered from 1'])
        })

        it('無封面之文件以2節核對', function() {
            let r2 = prepDocxToc(buildDocx(bodyStd))
            assert.strict.equal(r2.info.cover, false)
            assert.strict.equal(checkDocxToc(simulateWordToc(r2.u8, r2.info), r2.info).ok, true)
            assert.strict.deepEqual(checkDocxToc(simulateWordToc(r2.u8, r2.info, { tamper: 'bodyFooter' }), r2.info).errs, ['the body section should inherit the footer of the previous section and be numbered from 1'])
            assert.strict.deepEqual(checkDocxToc(simulateWordToc(r.u8, r.info), { ...r.info, cover: false }).errs, ['the document has 3 sections but 2 are expected'])
        })

    })

    //封面節之頁首頁尾: 使用者看到的封面頁不顯示頁首頁尾; Word 存檔時會自行替封面節補參照, 故以部件是否畫出東西判定
    describe('封面節之頁首頁尾與首頁不同', function() {

        let errFooter = 'the cover section should have no footer'
        let errHeader = 'the cover section should have no header'
        let nsW = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        let relBase = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

        //patchPart: 改寫 docx 之一個部件
        let patchPart = (u8, name, fn) => {
            let z = unzipSync(u8)
            z[name] = strToU8(fn(strFromU8(z[name])))
            return zipSync(z)
        }
        //addPPr: 於樣式之 pPr 加入內容(置於 widowControl 之後, 維持子元素順序)
        let addPPr = (u8, id, xml) => patchPart(u8, 'word/styles.xml', (s) => {
            let re = new RegExp(`(<w:style\\b[^>]*w:styleId="${id}"[^>]*>(?:(?!</w:style>)[\\s\\S])*?<w:pPr>(?:<w:widowControl\\b[^>]*/>)?)`)
            assert.strict.equal(re.test(s), true, id)
            return s.replace(re, `$1${xml}`)
        })
        let bdr = (side, val = 'single') => `<w:pBdr><w:${side} w:val="${val}" w:sz="6" w:space="1" w:color="auto"/></w:pBdr>`

        //addCover: 模擬 Word 存檔時替封面節補上頁首頁尾參照與部件; bodies 之鍵為 header、footer, 值為部件內容
        let addCover = (u8, bodies, opt = {}) => {
            let z = unzipSync(u8)
            let rels = strFromU8(z['word/_rels/document.xml.rels'])
            let refs = ''
            for (let [kind, x] of Object.entries(bodies)) {
                let id = `rIdT_${kind}${opt.sfx || ''}`
                let name = `${kind}T${opt.sfx || ''}.xml`
                let tag = kind === 'header' ? 'w:hdr' : 'w:ftr'
                z[`word/${name}`] = strToU8(`<${tag} ${nsW}>${x}</${tag}>`)
                if (opt.noRel !== true) {
                    rels = rels.replace('</Relationships>', `<Relationship Id="${id}" Type="${relBase}/${kind}" Target="${opt.target || name}"${opt.attr || ''}/></Relationships>`)
                }
                refs += `<w:${kind}Reference w:type="${opt.type || 'default'}"${opt.noId ? '' : ` r:id="${id}"`}/>`
            }
            z['word/_rels/document.xml.rels'] = strToU8(rels)
            z['word/document.xml'] = strToU8(strFromU8(z['word/document.xml']).replace(/<w:sectPr\b[^>]*>/, `$&${refs}`))
            return zipSync(z)
        }

        let r = prepDocxToc(buildDocx(cover() + bodyStd))
        let u8Word = simulateWordToc(r.u8, r.info)
        let errsOf = (u8) => checkDocxToc(u8, r.info).errs
        let pp = (pPr, inner = '') => `<w:p><w:pPr>${pPr}</w:pPr>${inner}</w:p>`
        let rn = (x) => `<w:p><w:r>${x}</w:r></w:p>`
        //a6、a4 為 temp.docx 之 header、footer 樣式(無框線), a 為預設段落樣式
        let empty = '<w:p/>'

        it('封面節有參照而部件皆不畫出東西者相符: 空段落、header與footer樣式之空段落、空白文字、段落標記之底色、白色或無色底色、明示無框線', function() {
            for (let x of [
                empty,
                pp('<w:pStyle w:val="a6"/>'),
                pp('<w:pStyle w:val="a4"/><w:spacing w:before="120"/>'),
                rn('<w:t xml:space="preserve">  </w:t>'),
                pp('<w:rPr><w:shd w:val="clear" w:color="auto" w:fill="FF0000"/></w:rPr>'),
                pp('<w:shd w:val="clear" w:color="auto" w:fill="auto"/>'),
                pp('<w:shd w:val="clear" w:color="auto" w:fill="ffffff"/>'),
                pp('<w:shd w:val="nil"/>'),
                pp(bdr('bottom', 'nil')),
                pp(bdr('top', 'none')),
                pp('<w:numPr><w:numId w:val="0"/></w:numPr>'),
                '<w:p><w:r><w:tab/></w:r></w:p>',
                '<w:p><w:pPr><w:tabs><w:tab w:val="center" w:pos="4153"/></w:tabs></w:pPr></w:p>',
                rn('<w:rPr><w:u w:val="none"/></w:rPr><w:tab/>'),
                rn('<w:rPr><w:u w:val="single"/></w:rPr>'),
                pp('<w:rPr><w:u w:val="single"/></w:rPr>'),
            ]) {
                assert.strict.deepEqual(errsOf(addCover(u8Word, { header: x, footer: x })), [], x)
            }
        })

        it('部件有文字: 頁尾沿用原訊息, 頁首為對應訊息', function() {
            let t = rn('<w:t>機密</w:t>')
            assert.strict.deepEqual(errsOf(addCover(u8Word, { footer: t })), [errFooter])
            assert.strict.deepEqual(errsOf(addCover(u8Word, { header: t })), [errHeader])
            assert.strict.deepEqual(errsOf(addCover(u8Word, { header: t, footer: t })), [errFooter, errHeader])
            assert.strict.deepEqual(errsOf(addCover(u8Word, { header: empty, footer: t })), [errFooter])
        })

        it('部件只有欄位(含PAGE)、圖形、表格、底線、編號、框線或底色者不符', function() {
            for (let x of [
                '<w:p><w:fldSimple w:instr=" PAGE "/></w:p>',
                rn('<w:fldChar w:fldCharType="begin"/>'),
                rn('<w:instrText xml:space="preserve"> PAGE </w:instrText>'),
                rn('<w:delText>x</w:delText>'),
                rn('<w:drawing/>'),
                rn('<w:pict/>'),
                rn('<w:object/>'),
                rn('<w:sym w:font="Wingdings" w:char="F0FC"/>'),
                rn('<w:contentPart r:id="rId1"/>'),
                '<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>',
                '<w:altChunk r:id="rId1"/>',
                '<w:p><mc:AlternateContent/></w:p>',
                '<w:p><m:oMath/></w:p>',
                rn('<w:rPr><w:u w:val="single"/></w:rPr><w:tab/>'),
                rn('<w:rPr><w:u w:val="double" w:color="auto"/></w:rPr><w:t xml:space="preserve">   </w:t>'),
                rn('<w:rPr><w:u w:val="single"/></w:rPr><w:ptab w:alignment="right" w:leader="none" w:relativeTo="margin"/>'),
                pp('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>'),
                ...['top', 'left', 'bottom', 'right', 'between', 'bar'].map((s) => pp(bdr(s))),
                pp('<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>'),
                pp('<w:shd w:val="pct25" w:color="000000" w:fill="auto"/>'),
                //逐邊判定: 第1個子元素明示無框線, 其後之邊有框線
                pp('<w:pBdr><w:top w:val="nil"/><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr>'),
            ]) {
                assert.strict.deepEqual(errsOf(addCover(u8Word, { footer: x })), [errFooter], x)
                assert.strict.deepEqual(errsOf(addCover(u8Word, { header: x })), [errHeader], x)
            }
        })

        it('框線與編號依段落樣式鏈與文件預設判定, 直接格式優先', function() {
            let u8Hdr = addPPr(u8Word, 'a6', bdr('bottom'))
            assert.strict.deepEqual(errsOf(addCover(u8Hdr, { header: pp('<w:pStyle w:val="a6"/>') })), [errHeader])
            assert.strict.deepEqual(errsOf(addCover(u8Hdr, { header: pp(`<w:pStyle w:val="a6"/>${bdr('bottom', 'nil')}`) })), [])
            assert.strict.deepEqual(errsOf(addCover(u8Hdr, { header: empty })), [])
            //basedOn 鏈
            let u8Based = patchPart(u8Hdr, 'word/styles.xml', (s) => s.replace('</w:styles>', '<w:style w:type="paragraph" w:styleId="myHdr"><w:name w:val="my header"/><w:basedOn w:val="a6"/></w:style></w:styles>'))
            assert.strict.deepEqual(errsOf(addCover(u8Based, { footer: pp('<w:pStyle w:val="myHdr"/>') })), [errFooter])
            //樣式互為 basedOn 時不無窮遞迴
            let u8Loop = patchPart(u8Word, 'word/styles.xml', (s) => s.replace('</w:styles>', '<w:style w:type="paragraph" w:styleId="la"><w:name w:val="la"/><w:basedOn w:val="lb"/></w:style><w:style w:type="paragraph" w:styleId="lb"><w:name w:val="lb"/><w:basedOn w:val="la"/></w:style></w:styles>'))
            assert.strict.deepEqual(errsOf(addCover(u8Loop, { footer: pp('<w:pStyle w:val="la"/>') })), [])
            //未指定樣式者依預設段落樣式
            let u8Def = addPPr(u8Word, 'a', bdr('top'))
            assert.strict.deepEqual(errsOf(addCover(u8Def, { footer: empty })), [errFooter])
            assert.strict.deepEqual(errsOf(addCover(u8Def, { footer: pp(bdr('top', 'nil')) })), [])
            //文件預設
            let u8Doc = patchPart(u8Word, 'word/styles.xml', (s) => s.replace(/<w:pPrDefault\/>/, `<w:pPrDefault><w:pPr>${bdr('left')}</w:pPr></w:pPrDefault>`))
            assert.strict.deepEqual(errsOf(addCover(u8Doc, { footer: empty })), [errFooter])
            //樣式之編號
            let u8Num = addPPr(u8Word, 'a6', '<w:numPr><w:numId w:val="2"/></w:numPr>')
            assert.strict.deepEqual(errsOf(addCover(u8Num, { header: pp('<w:pStyle w:val="a6"/>') })), [errHeader])
            assert.strict.deepEqual(errsOf(addCover(u8Num, { header: pp('<w:pStyle w:val="a6"/><w:numPr><w:numId w:val="0"/></w:numPr>') })), [])
        })

        it('封面節之每一個參照皆核對: 僅第2個(even)參照所指部件有內容亦不符', function() {
            for (let [kind, err] of [['footer', errFooter], ['header', errHeader]]) {
                let u8 = addCover(addCover(u8Word, { [kind]: rn('<w:t>機密</w:t>') }, { sfx: '2', type: 'even' }), { [kind]: empty })
                assert.strict.deepEqual(errsOf(u8), [err])
            }
        })

        it('樣式鏈沿 basedOn 至多追 20 層祖先, 超過者不追', function() {
            let chain = (k) => Array.from({ length: 22 }, (_, i) => `<w:style w:type="paragraph" w:styleId="c${i}"><w:name w:val="c${i}"/>${i < 21 ? `<w:basedOn w:val="c${i + 1}"/>` : ''}${i === k ? `<w:pPr>${bdr('top')}</w:pPr>` : ''}</w:style>`).join('')
            let errsAt = (k) => errsOf(addCover(patchPart(u8Word, 'word/styles.xml', (s) => s.replace('</w:styles>', `${chain(k)}</w:styles>`)), { footer: pp('<w:pStyle w:val="c0"/>') }))
            assert.strict.deepEqual(errsAt(20), [errFooter])
            assert.strict.deepEqual(errsAt(21), [])
        })

        it('參照指向不存在之部件、外部目標、無對應關聯或無r:id者無從確認, 不符; 目標為絕對路徑者照常解析', function() {
            let footer = { footer: empty }
            //無r:id者不得落到任一關聯(即使有Id為x、true、undefined之關聯指向空部件)
            let u8Ids = patchPart(addCover(u8Word, footer, { noId: true }), 'word/_rels/document.xml.rels', (s) => s.replace('</Relationships>', `${['x', 'true', 'undefined'].map((id) => `<Relationship Id="${id}" Type="${relBase}/footer" Target="footerT.xml"/>`).join('')}</Relationships>`))
            assert.strict.deepEqual(errsOf(u8Ids), [errFooter])
            assert.strict.deepEqual(errsOf(addCover(u8Word, footer, { target: 'missing.xml' })), [errFooter])
            assert.strict.deepEqual(errsOf(addCover(u8Word, footer, { attr: ' TargetMode="External"' })), [errFooter])
            assert.strict.deepEqual(errsOf(addCover(u8Word, footer, { noRel: true })), [errFooter])
            assert.strict.deepEqual(errsOf(addCover(u8Word, footer, { noId: true })), [errFooter])
            assert.strict.deepEqual(errsOf(addCover(u8Word, footer, { target: '/word/footerT.xml' })), [])
        })

        //sectWith: 模板之最後分節設定, 依 fn 改寫
        let sectWith = (fn) => fn(getSectFinal())
        let titlePg = (s) => s.replace('<w:docGrid', '<w:titlePg/><w:docGrid')
        let bodySect = (r2) => r2.sects[r2.sects.length - 1]

        it('首頁不同(titlePg): 有default之頁首或頁尾時自正文節移除, 僅首頁專用者保留', function() {
            let footer = prep(cover() + bodyStd, {}, { sect: sectWith(titlePg) })
            assert.strict.equal(footer.sects.some((s) => s.includes('<w:titlePg')), false)
            //移除後分節設定只含元素, 無殘留文字
            assert.strict.equal(bodySect(footer).replace(/<[^>]*>/g, ''), '')
            let header = prep(cover() + bodyStd, {}, { sect: sectWith((s) => titlePg(s).replace('<w:footerReference', '<w:headerReference')) })
            assert.strict.equal(header.sects.some((s) => s.includes('<w:titlePg')), false)
            let noCover = prep(bodyStd, {}, { sect: sectWith(titlePg) })
            assert.strict.equal(noCover.sects.some((s) => s.includes('<w:titlePg')), false)
            let firstOnly = prep(cover() + bodyStd, {}, { sect: sectWith((s) => titlePg(s).replace('w:type="default"', 'w:type="first"')) })
            assert.strict.equal(bodySect(firstOnly).includes('<w:titlePg/>'), true)
            let noPageNumbers = prep(cover() + bodyStd, { pageNumbers: false }, { sect: sectWith(titlePg) })
            assert.strict.deepEqual(noPageNumbers.sects, [sectWith(titlePg)])
        })

        //prepStyled: 以改寫樣式後之 docx 執行 prepDocxToc
        let prepStyled = (bodyXml, styles, fixtureOpt, opt) => {
            let u8 = buildDocx(bodyXml, fixtureOpt)
            for (let [id, xml] of styles) {
                u8 = addPPr(u8, id, xml)
            }
            return prepDocxToc(u8, opt)
        }
        let coverRefs = (u8) => (readPart(u8, 'word/document.xml').match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/)[0].match(/<w:(?:header|footer)Reference\b[^>]*\/>/g) || [])
        let newParts = (u8) => Object.keys(unzipSync(u8)).filter((k) => k.includes('wmdcover'))

        it('header或footer樣式畫框線或底色時: 封面節指定不畫任何東西之頁首頁尾(6個參照、2個部件並登錄關聯與內容型別), 核對通過', function() {
            for (let styles of [
                [['a6', bdr('bottom')]],
                [['a4', '<w:shd w:val="clear" w:color="auto" w:fill="FF0000"/>']],
                [['a6', bdr('bottom')], ['a4', bdr('top')]],
            ]) {
                let r2 = prepStyled(cover() + bodyStd, styles)
                let refs = coverRefs(r2.u8)
                assert.strict.deepEqual(refs.map((v) => v.replace(/<w:(\w+)Reference w:type="(\w+)" r:id="([^"]+)"\/>/, '$1 $2 $3')), ['header default rIdWmdCover_header', 'header even rIdWmdCover_header', 'header first rIdWmdCover_header', 'footer default rIdWmdCover_footer', 'footer even rIdWmdCover_footer', 'footer first rIdWmdCover_footer'])
                assert.strict.deepEqual(newParts(r2.u8), ['word/header_wmdcover.xml', 'word/footer_wmdcover.xml'])
                let rels = readPart(r2.u8, 'word/_rels/document.xml.rels')
                let types = readPart(r2.u8, '[Content_Types].xml')
                for (let kind of ['header', 'footer']) {
                    assert.strict.equal(rels.includes(`<Relationship Id="rIdWmdCover_${kind}" Type="${relBase}/${kind}" Target="${kind}_wmdcover.xml"/>`), true, rels)
                    assert.strict.equal(types.includes(`<Override PartName="/word/${kind}_wmdcover.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`), true, types)
                    let part = readPart(r2.u8, `word/${kind}_wmdcover.xml`)
                    assert.strict.deepEqual(checkXml(part), [])
                    //部件與封面節設定只含元素, 無文字節點
                    assert.strict.equal(part.replace(/<[^>]*>/g, ''), '')
                    assert.strict.equal(readPart(r2.u8, 'word/document.xml').match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/)[0].replace(/<[^>]*>/g, ''), '')
                    for (let side of ['top', 'left', 'bottom', 'right', 'between', 'bar']) {
                        assert.strict.equal(part.includes(`<w:${side} w:val="nil"/>`), true, side)
                    }
                    assert.strict.equal(part.includes('<w:pStyle '), false)
                }
                assert.strict.deepEqual(checkXml(readPart(r2.u8, 'word/document.xml')), [])
                assert.strict.deepEqual(checkDocxToc(simulateWordToc(r2.u8, r2.info), r2.info).errs, [])
            }
        })

        it('header與footer樣式皆不畫框線底色(temp.docx)、無封面、不重編頁碼或模板無頁首頁尾時, 不另給封面節頁首頁尾', function() {
            let styled = [['a6', bdr('bottom')]]
            let noRefs = sectWith((s) => s.replace(/<w:footerReference\b[^>]*\/>/, ''))
            for (let r2 of [
                prepStyled(cover() + bodyStd, []),
                prepStyled(bodyStd, styled),
                prepStyled(cover() + bodyStd, styled, undefined, { pageNumbers: false }),
                prepStyled(cover() + bodyStd, styled, { sect: noRefs }),
            ]) {
                assert.strict.deepEqual(newParts(r2.u8), [])
                assert.strict.equal(readPart(r2.u8, 'word/_rels/document.xml.rels').includes('rIdWmdCover'), false)
                assert.strict.equal(readPart(r2.u8, '[Content_Types].xml').includes('wmdcover'), false)
            }
        })

        it('模板沒有header與footer樣式時, 依預設段落樣式判定是否另給封面節頁首頁尾', function() {
            let drop = (u8) => patchPart(u8, 'word/styles.xml', (s) => s.replace(/<w:style\b[^>]*w:styleId="a[46]"[^>]*>[\s\S]*?<\/w:style>/g, ''))
            let u8 = drop(buildDocx(cover() + bodyStd))
            assert.strict.equal(readPart(u8, 'word/styles.xml').includes('<w:name w:val="header"/>'), false)
            assert.strict.deepEqual(newParts(prepDocxToc(u8).u8), [])
            assert.strict.deepEqual(newParts(prepDocxToc(drop(addPPr(buildDocx(cover() + bodyStd), 'a', bdr('bottom')))).u8), ['word/header_wmdcover.xml', 'word/footer_wmdcover.xml'])
        })

    })

})
