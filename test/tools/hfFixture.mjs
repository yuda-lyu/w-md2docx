import fs from 'fs'
import path from 'path'
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate'


//hfFixture: 由既有模板衍生頁首頁尾形狀不同之模板(以 fflate 改寫 docx, 不附新模板檔), 供頁首頁尾相關測試


let nsW = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
let nsR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
let relBase = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
let ctBase = 'application/vnd.openxmlformats-officedocument.wordprocessingml'


//hfXml: 頁首(kind 'header')或頁尾部件之內容; c 為 '' 僅空段落, 'PAGE' 為置中之 PAGE 欄位, {text} 為文字, {xml} 為指定之內容
function hfXml(kind, c) {
    let tag = kind === 'header' ? 'w:hdr' : 'w:ftr'
    let body = '<w:p/>'
    if (c === 'PAGE') {
        body = '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    }
    else if (c && c.text !== undefined) {
        body = `<w:p><w:r><w:t xml:space="preserve">${c.text}</w:t></w:r></w:p>`
    }
    else if (c && c.xml !== undefined) {
        body = c.xml
    }
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<${tag} xmlns:w="${nsW}" xmlns:r="${nsR}">${body}</${tag}>`
}


/**
 * 由模板 fpSrc 衍生模板 fpOut: 移除原有全部頁首頁尾(參照、部件、關聯、內容型別)與 titlePg, 依 spec 重建
 *
 * @param {String} fpSrc 來源模板
 * @param {String} fpOut 輸出模板
 * @param {Object} spec {headers,footers,titlePg,evenAndOdd}; headers、footers 之鍵為 default、even、first(未給該鍵即不設參照), 值見 hfXml
 * @returns {String} fpOut
 */
function deriveHfTemplate(fpSrc, fpOut, spec = {}) {
    let z = unzipSync(new Uint8Array(fs.readFileSync(fpSrc)))
    let get = (n) => strFromU8(z[n])

    //移除原有之頁首頁尾
    let out = {}
    for (let k of Object.keys(z)) {
        if (!/^word\/(header|footer)\d*\.xml$/.test(k) && !/^word\/_rels\/(header|footer)\d*\.xml\.rels$/.test(k)) {
            out[k] = z[k]
        }
    }
    let doc = get('word/document.xml')
    let rels = get('word/_rels/document.xml.rels').replace(/<Relationship [^>]*\/relationships\/(?:header|footer)"[^>]*\/>/g, '')
    let types = get('[Content_Types].xml').replace(/<Override PartName="\/word\/(?:header|footer)\d*\.xml"[^>]*\/>/g, '')
    doc = doc.replace(/<w:(?:header|footer)Reference\b[^>]*\/>/g, '').replace(/<w:titlePg\b[^>]*\/>/g, '')

    //重建
    let refs = ''
    let n = 0
    for (let kind of ['header', 'footer']) {
        let map = spec[`${kind}s`] || {}
        for (let type of ['even', 'default', 'first']) {
            if (map[type] === undefined) {
                continue
            }
            n++
            let name = `${kind}${n}.xml`
            let id = `rIdHf${n}`
            out[`word/${name}`] = strToU8(hfXml(kind, map[type]))
            rels = rels.replace('</Relationships>', `<Relationship Id="${id}" Type="${relBase}/${kind}" Target="${name}"/></Relationships>`)
            types = types.replace('</Types>', `<Override PartName="/word/${name}" ContentType="${ctBase}.${kind}+xml"/></Types>`)
            refs += `<w:${kind}Reference w:type="${type}" r:id="${id}"/>`
        }
    }
    //參照置於 sectPr 開頭(CT_SectPr 之順序: headerReference、footerReference 在前)
    doc = doc.replace(/(<w:sectPr\b[^>]*>)/, `$1${refs}`)
    if (spec.titlePg) {
        doc = /<w:docGrid\b/.test(doc) ? doc.replace(/(<w:docGrid\b)/, '<w:titlePg/>$1') : doc.replace('</w:sectPr>', '<w:titlePg/></w:sectPr>')
    }

    let settings = get('word/settings.xml').replace(/<w:evenAndOddHeaders\b[^>]*\/>/g, '')
    if (spec.evenAndOdd) {
        settings = settings.replace(/(<w:defaultTabStop\b[^>]*\/>)/, '$1<w:evenAndOddHeaders/>')
    }

    out['word/document.xml'] = strToU8(doc)
    out['word/_rels/document.xml.rels'] = strToU8(rels)
    out['[Content_Types].xml'] = strToU8(types)
    out['word/settings.xml'] = strToU8(settings)

    fs.mkdirSync(path.dirname(fpOut), { recursive: true })
    fs.writeFileSync(fpOut, zipSync(out))
    return fpOut
}


export { deriveHfTemplate, hfXml }
