import fs from 'fs'
import PizZip from 'pizzip'
import Docxtemplater from 'docxtemplater'


//測試輔助: 以指定之本文與附加part組成docx模板, 並取出輸出docx之結構, 供unit-check、unit-output使用


let nsW = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
let nsR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
let nsWp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
let nsRel = 'http://schemas.openxmlformats.org/package/2006/relationships'
let typeHeaderCt = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'


/**
 * 產製一個文字run
 *
 * @param {String} text 輸入文字
 * @returns {String} 回傳xml字串
 */
export function run(text) {
    return `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
}


/**
 * 產製只含一個文字run之段落
 *
 * @param {String} text 輸入文字
 * @returns {String} 回傳xml字串
 */
export function para(text) {
    return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
}


/**
 * 產製只有一格之表格
 *
 * @param {String} inner 輸入儲存格內之xml字串
 * @returns {String} 回傳xml字串
 */
export function cell(inner) {
    return `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`
}


/**
 * 以既有docx為底產製docx模板, 本文為指定之xml, 另可附加頁首part與不套印之part
 *
 * @param {String} body 輸入w:body內(w:sectPr之前)之xml字串
 * @param {Array} [headers=[]] 輸入附加之頁首陣列, 各元素為{ name, body, rels }, name為part名稱(如'word/header_1.xml'), body為w:hdr內之xml字串, rels為該part既有之關聯xml字串(不給者無關聯檔)
 * @param {Object} [parts={}] 輸入附加而不套印之part, 鍵為part名稱, 值為內容(字串或Buffer)
 * @returns {Buffer} 回傳docx二進位資料
 */
export function buildDocx(body, headers = [], parts = {}) {
    let zip = new PizZip(fs.readFileSync('./test/tmp.docx'))
    let xml = zip.file('word/document.xml').asText()
    let head = xml.slice(0, xml.indexOf('<w:body>') + '<w:body>'.length)
    let refs = headers.map((h, i) => `<w:headerReference w:type="${['default', 'first', 'even'][i]}" r:id="rId${100 + i}"/>`).join('')
    zip.file('word/document.xml', `${head}${body}<w:sectPr>${refs}<w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`)
    let ct = zip.file('[Content_Types].xml').asText()
    let rels = zip.file('word/_rels/document.xml.rels').asText()
    headers.forEach((h, i) => {
        zip.file(h.name, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="${nsW}" xmlns:r="${nsR}" xmlns:wp="${nsWp}">${h.body}</w:hdr>`)
        ct = ct.replace('</Types>', `<Override PartName="/${h.name}" ContentType="${typeHeaderCt}"/></Types>`)
        rels = rels.replace('</Relationships>', `<Relationship Id="rId${100 + i}" Type="${nsR}/header" Target="${h.name.replace(/^word\//, '')}"/></Relationships>`)
        if (h.rels !== undefined) {
            let [, fd, name] = /^(.*\/)([^/]+)$/.exec(h.name)
            zip.file(`${fd}_rels/${name}.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${nsRel}">${h.rels}</Relationships>`)
        }
    })
    zip.file('[Content_Types].xml', ct)
    zip.file('word/_rels/document.xml.rels', rels)
    for (let [name, data] of Object.entries(parts)) {
        zip.file(name, data)
    }
    return zip.generate({ type: 'nodebuffer' })
}


/**
 * 讀取docx內某part之文字
 *
 * @param {String} fp 輸入docx檔案路徑
 * @param {String} [name='word/document.xml'] 輸入part名稱
 * @returns {String} 回傳文字, 無該part者為null
 */
export function readPart(fp, name = 'word/document.xml') {
    let f = new PizZip(fs.readFileSync(fp)).file(name)
    return f ? f.asText() : null
}


/**
 * 取出document.xml之本文(w:body內, 不含文件末端之w:sectPr)
 *
 * @param {String} fp 輸入docx檔案路徑
 * @returns {String} 回傳xml字串
 */
export function readBody(fp) {
    let xml = readPart(fp)
    return xml.slice(xml.indexOf('<w:body>') + '<w:body>'.length, xml.lastIndexOf('<w:sectPr>'))
}


/**
 * 列出某part內各段落(w:p)之上層元素名稱與是否置中、圖數, 供驗證段落未落在w:r內
 *
 * @param {String} xml 輸入part之xml字串
 * @returns {Array} 回傳陣列, 各元素為{ parent, centered, drawings }
 */
export function listParas(xml) {
    let doc = Docxtemplater.DocUtils.str2xml(xml)
    return Array.from(doc.getElementsByTagName('w:p')).map((e) => {
        return {
            parent: e.parentNode.nodeName,
            centered: Array.from(e.getElementsByTagName('w:jc')).some((j) => j.getAttribute('w:val') === 'center'),
            drawings: e.getElementsByTagName('w:drawing').length,
        }
    })
}


/**
 * 列出docx內全部關聯檔之圖關聯
 *
 * @param {String} fp 輸入docx檔案路徑
 * @returns {Object} 回傳物件, 鍵為關聯檔名稱, 值為[Id, Target]陣列(只含圖關聯, 無圖關聯者為空陣列)
 */
export function listImageRels(fp) {
    let zip = new PizZip(fs.readFileSync(fp))
    let r = {}
    for (let n of Object.keys(zip.files).filter((x) => x.endsWith('.rels')).sort()) {
        let doc = Docxtemplater.DocUtils.str2xml(zip.file(n).asText())
        r[n] = Array.from(doc.getElementsByTagName('Relationship'))
            .filter((e) => e.getAttribute('Type').endsWith('/image'))
            .map((e) => [e.getAttribute('Id'), e.getAttribute('Target')])
    }
    return r
}
