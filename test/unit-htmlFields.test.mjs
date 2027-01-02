import fs from 'fs'
import path from 'path'
import assert from 'assert/strict'
import WMd2html from 'w-md2html/src/WMd2html.mjs'
import markHtmlFields from 'w-html2docx/src/htmlFields.mjs'


//規則帳本 R-FIELD-1: md內以style宣告之欄位由w-html2docx處理, 本檔只驗w-md2html之輸出合於其前提(其判讀之案在w-html2docx)
describe('w-md2html之輸出與w-html2docx之欄位處理', function() {

    let mark = 'W0123456789ab'
    let sp = (type) => `<span style="mso-element:field-${type}"></span>`
    let field = (code) => `${sp('begin')} ${code} ${sp('separator')}KEEP${sp('end')}`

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
