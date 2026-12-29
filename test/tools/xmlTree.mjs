import { SaxesParser } from 'saxes' //由 w-md2html(jsdom)帶入


//xmlTree: 以 XML 解析器解析文件部件, 供驗證改寫後之 XML 可解析、且只多了應加之設定
//why: 正規式改寫 XML 者, 標籤成對並不代表落點正確(如 w:pPr 落在 w:p 之後仍可解析), 故另比對元素樹


//parseXml: 解析 XML 字串, 不合語法時拋錯; 回傳根元素{name,attrs,children}, children 之元素為子元素或文字字串
function parseXml(xml) {
    let parser = new SaxesParser({ xmlns: false })
    let root = null
    let stack = []
    parser.on('error', (e) => {
        throw e
    })
    parser.on('opentag', (t) => {
        let node = { name: t.name, attrs: { ...t.attributes }, children: [] }
        if (stack.length > 0) {
            stack[stack.length - 1].children.push(node)
        }
        else {
            root = node
        }
        stack.push(node)
    })
    parser.on('text', (t) => {
        if (stack.length > 0) {
            stack[stack.length - 1].children.push(t)
        }
    })
    parser.on('closetag', () => {
        stack.pop()
    })
    parser.write(xml).close()
    return root
}


//childOf: 取元素之第 1 個名稱相符之子元素, 沒有為 undefined
let childOf = (node, name) => node.children.find((c) => c.name === name)


//dropSets: 複製元素樹, 並自各段落之 w:pPr 移除 tags 所列之元素, 移除後沒有內容之 w:pPr 一併移除; 落在 w:p 以外之 w:pPr 不動(即留下差異)
function dropSets(node, tags) {
    let children = node.children.map((c) => (typeof c === 'string' ? c : dropSets(c, tags)))
    if (node.name === 'w:p') {
        children = children
            .map((c, i) => (i === 0 && c.name === 'w:pPr' ? { ...c, children: c.children.filter((v) => !tags.includes(v.name)) } : c))
            .filter((c, i) => !(i === 0 && c.name === 'w:pPr' && c.children.length === 0))
    }
    return { ...node, children }
}


//textIn: 元素內全部 w:t 之文字
let textIn = (node) => (typeof node === 'string' ? '' : node.name === 'w:t' ? node.children.join('') : node.children.map(textIn).join(''))


export { parseXml, childOf, dropSets, textIn }
