//nsWps, wp:docPr所屬之命名空間(Transitional與Strict)
let nsWps = [
    'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing',
]


//idMax, 編號上限
let idMax = 2147483647


//reNs, 命名空間之宣告: 第1群為前綴(預設命名空間無此群), 第2群為帶引號之值
let reNs = /[ \t\r\n]xmlns(?::([^ \t\r\n=]+))?[ \t\r\n]*=[ \t\r\n]*("[^"]*"|'[^']*')/g


//reDocPr, 註解、CDATA、處理指令, 或名稱為docPr之起始標籤: 前三者整段略過, 其內之同樣字樣不是元素; 第1群為前綴, 第2群為屬性(帶引號之值內可含>)
//  未結束之註解等視為至結尾, 標籤內不含<(xml不允許): 不成立之xml不會自每個起點重複掃至結尾
let reDocPr = /<!--[\s\S]*?(?:-->|$)|<!\[CDATA\[[\s\S]*?(?:\]\]>|$)|<\?[\s\S]*?(?:\?>|$)|<(?:([^ \t\r\n/<>:]+):)?docPr(?=[ \t\r\n/>])((?:"[^"<]*"|'[^'<]*'|[^"'<>])*)>/g


//reAttr, 屬性(前有空白): 第1群為名稱, 第2群為等號(含其前後空白), 第3群為帶引號之值
let reAttr = /(?<=[ \t\r\n])([^ \t\r\n=/]+)([ \t\r\n]*=[ \t\r\n]*)("[^"]*"|'[^']*')/g


//findIds, 找出xml內各wp:docPr之id, 回傳陣列, 各元素為{ start, end, id }: start與end為引號內之值之位置, id為1至idMax之整數, 不合者為0; 沒有id屬性者不列
let findIds = (xml) => {

    //prefixes, 曾宣告為該命名空間之前綴(同一前綴可於內層元素改指其他命名空間, 預設命名空間常如此, 故不以最後之宣告為準); 完全未宣告之wp視為該命名空間(範本漏宣告者)
    let decls = Array.from(xml.matchAll(reNs), ([, prefix, uri]) => ({ prefix, isWp: nsWps.includes(uri.slice(1, -1)) }))
    let prefixes = new Set(decls.filter((d) => d.isWp).map((d) => d.prefix))
    if (!decls.some((d) => d.prefix === 'wp')) {
        prefixes.add('wp')
    }

    let items = []
    for (let m of xml.matchAll(reDocPr)) {
        let [all, prefix, attrs] = m
        if (attrs === undefined || !prefixes.has(prefix)) {
            continue
        }
        let attr = Array.from(attrs.matchAll(reAttr)).find((a) => a[1] === 'id')
        if (attr === undefined) {
            continue
        }
        let value = attr[3].slice(1, -1)
        let id = /^[0-9]+$/.test(value.trim()) ? Number(value) : 0
        let start = m.index + all.length - 1 - attrs.length + attr.index + attr[1].length + attr[2].length + 1
        items.push({ start, end: start + value.length, id: id <= idMax ? id : 0 })
    }
    return items
}


//fixDocPrIds, 使zip內全部xml部件之wp:docPr之id為1至idMax之整數且整份文件不重複(ECMA-376 Part 1, 20.4.2.5): 依部件於zip內之順序, 第一次出現者不變, 已出現過或不合範圍者改為最小之未使用號
//  範圍為模板自己之圖形(如放在迴圈內而被複製者)與圖模組產生之圖; 只改該屬性值, 其餘位元組不變
//  以latin1逐位元組對應之字串處理: 標籤、屬性名與編號皆為ASCII, 其餘位元組原樣寫回; 編碼為UTF-16之部件找不到docPr而不變
let fixDocPrIds = (zip) => {

    //parts, 各部件之xml與其編號
    let parts = []
    for (let name of Object.keys(zip.files)) {
        if (!/\.xml$/i.test(name)) {
            continue
        }
        let buff = zip.files[name].asNodeBuffer()
        if (buff.includes('docPr')) {
            let xml = buff.toString('latin1')
            parts.push({ name, xml, items: findIds(xml) })
        }
    }

    //used, 各編號之第一次出現者保留; 先看完全部部件, 改用之號才不會與其後者重複
    let used = new Set([0])
    for (let { items } of parts) {
        for (let item of items) {
            item.keep = !used.has(item.id)
            used.add(item.id)
        }
    }

    //next, 最小之未使用號
    let n = 0
    let next = () => {
        while (used.has(n)) {
            n++
        }
        used.add(n)
        return n
    }

    for (let { name, xml, items } of parts) {
        let segs = []
        let pos = 0
        for (let { start, end, keep } of items) {
            if (!keep) {
                segs.push(xml.slice(pos, start), next())
                pos = end
            }
        }
        segs.push(xml.slice(pos))
        zip.file(name, Buffer.from(segs.join(''), 'latin1'), zip.files[name].options)
    }
}


export default fixDocPrIds
