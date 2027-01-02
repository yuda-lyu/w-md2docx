import fs from 'fs'
import { execFileSync } from 'child_process'
import assert from 'assert/strict'
import { unzipSync, strFromU8 } from 'fflate'


//規則帳本 R-AUTHOR-1: 內建模板與版控內之其他docx不帶作者與最後修改者
describe('版控內之docx', function() {

    it('作者與最後修改者皆為空字串', function() {
        let fps = execFileSync('git', ['-c', 'core.quotepath=off', 'ls-files', '-z', '--', '*.docx', '*.dotx', '*.docm'], { encoding: 'utf8', windowsHide: true }).split('\0').filter((v) => v !== '')
        assert.equal(fps.includes('src/templates/temp.docx'), true)
        for (let v of fps) {
            let xml = strFromU8(unzipSync(new Uint8Array(fs.readFileSync(v)))['docProps/core.xml'])
            let get = (name) => xml.match(new RegExp(`<${name}(?:/>|>([^<]*)</${name}>)`))?.[1] ?? ''
            assert.deepEqual([get('dc:creator'), get('cp:lastModifiedBy')], ['', ''], v)
        }
    })

})
