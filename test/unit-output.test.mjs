import fs from 'fs'
import path from 'path'
import assert from 'assert/strict'
import Docxtemplater from 'docxtemplater'
import PizZip from 'pizzip'
import wtd from '../src/WTmperDocx.mjs'
import ImageModule from '../src/imageModule/index.mjs'
import { makePng, makeJpeg, sha256 } from './tools/imageFixture.mjs'
import { run, para, cell, buildDocx, readPart, readBody, listParas, listImageRels } from './tools/docxFixture.mjs'


//輸出之寫檔與結構. 規格來源(各案註解以[O?]標明), 皆為src/WTmperDocx.mjs之JSDoc與sgud/rule/rulebook.md:
//  [O1] OUT-01: 先完整寫入同資料夾之暫存檔再取代fpOut; 失敗時reject帶系統錯誤碼之Error(訊息不含路徑), 既有之fpOut不變, 不留暫存檔; 上層資料夾不自動建立
//  [O2] IMG-04: part '<夾>/<名>.xml'之圖關聯存於'<夾>/_rels/<名>.xml.rels', Target相對於該夾
//  [O3] IMG-05: 圖片之寬高須為大於0之有限數, 否則reject 'invalid kpData.<鍵>: must be an image with valid dimensions'
//  [O4] IMG-06: [[%%key]]以整段取代其所在之段落(w:p不得位於w:r內); 同段另有內容者reject; 空值者段落保留
//  [O5] IMG-07: 關聯編號於各關聯檔只掃描一次, 其後遞增


let fd = path.resolve('./test/_tmp/output')
let png = `${fd}/a.png` //200x100
let png2 = `${fd}/b.png` //60x40
let seq = 0

function tpl(body, headers) {
    let fp = `${fd}/t${seq++}.docx`
    fs.writeFileSync(fp, buildDocx(body, headers))
    return fp
}

async function render(data, body, headers) {
    let fpOut = `${fd}/o${seq++}.docx`
    await wtd(data, tpl(body, headers), fpOut)
    return fpOut
}

//取代fs之某函數後執行fun, 結束即還原
async function withFs(name, fake, fun) {
    let org = fs[name]
    fs[name] = fake(org)
    try {
        return await fun()
    }
    finally {
        fs[name] = org
    }
}

async function getErr(pm) {
    try {
        await pm
    }
    catch (err) {
        return err
    }
    return null
}


describe('unit-output', function() {

    before(function() {
        fs.rmSync(fd, { recursive: true, force: true })
        fs.mkdirSync(fd, { recursive: true })
        fs.writeFileSync(png, makePng(200, 100))
        fs.writeFileSync(png2, makePng(60, 40, [1, 2, 3]))
    })

    after(function() {
        fs.rmSync(fd, { recursive: true, force: true })
        try {
            fs.rmdirSync('./test/_tmp') //僅在已空時移除, 其他測試仍使用則保留
        }
        catch (err) {}
    })


    describe('寫檔[O1]', function() {

        //各案用自己之資料夾, 可核對全部項目
        function mkFd() {
            let f = `${fd}/w${seq++}`
            fs.mkdirSync(f)
            return f
        }

        it('寫入中途失敗: reject帶系統錯誤碼之Error, 既有輸出檔內容不變, 不留暫存檔', async function() {
            let f = mkFd()
            fs.writeFileSync(`${f}/o.docx`, 'OLD CONTENT')
            let fpTmp = tpl(para('[[text]]'))
            let err = await withFs('writeFileSync', (org) => (fp, data, ...args) => {
                org(fp, data.subarray(0, 10), ...args)
                throw Object.assign(new Error(`ENOSPC: no space left on device, write '${fp}'`), { code: 'ENOSPC' })
            }, () => getErr(wtd({ text: 'x' }, fpTmp, `${f}/o.docx`)))
            assert.ok(err instanceof Error)
            assert.equal(err.code, 'ENOSPC')
            assert.equal(err.message, 'failed to write fpOut: operation failed (code ENOSPC)')
            assert.equal(fs.readFileSync(`${f}/o.docx`, 'utf8'), 'OLD CONTENT')
            assert.deepEqual(fs.readdirSync(f), ['o.docx'])
        })

        it('就位(改名)失敗: 既有輸出檔內容不變, 不留暫存檔', async function() {
            let f = mkFd()
            fs.writeFileSync(`${f}/o.docx`, 'OLD CONTENT')
            let fpTmp = tpl(para('[[text]]'))
            let err = await withFs('renameSync', () => () => {
                throw Object.assign(new Error('EIO: i/o error'), { code: 'EIO' })
            }, () => getErr(wtd({ text: 'x' }, fpTmp, `${f}/o.docx`)))
            assert.equal(err && err.code, 'EIO')
            assert.equal(fs.readFileSync(`${f}/o.docx`, 'utf8'), 'OLD CONTENT')
            assert.deepEqual(fs.readdirSync(f), ['o.docx'])
        })

        it('上層資料夾不存在: reject ENOENT且不建立資料夾; fpOut為既有資料夾: reject EISDIR; 訊息以fpOut稱之', async function() {
            let f = mkFd()
            let fpTmp = tpl(para('[[text]]'))
            let err1 = await getErr(wtd({ text: 'x' }, fpTmp, `${f}/none/o.docx`))
            assert.deepEqual([err1.code, err1.message], ['ENOENT', 'invalid fpOut: must be in an existing folder'])
            assert.deepEqual(fs.readdirSync(f), [])
            let err2 = await getErr(wtd({ text: 'x' }, fpTmp, f))
            assert.deepEqual([err2.code, err2.message], ['EISDIR', 'invalid fpOut: must be a file or not exist'])
        })

        it('fpOut為磁碟根: reject, 不寫入任何檔', async function() {
            let fpTmp = tpl(para('[[text]]'))
            let writes = []
            //一律以只記錄之替身執行, 檢查若失效亦不會寫入根目錄
            let err = await withFs('writeFileSync', () => (fp) => {
                writes.push(fp)
                throw new Error('unexpected write')
            }, () => getErr(wtd({ text: 'x' }, fpTmp, path.parse(process.cwd()).root)))
            assert.equal(err && err.message, 'invalid fpOut: must be a file path')
            assert.deepEqual(writes, [])
        })

        it('fpOut與fpTmp為同一檔(同路徑; Windows上大小寫不同): 以套印結果取代模板', async function() {
            let f = mkFd()
            for (let name of process.platform === 'win32' ? ['t.docx', 'T.DOCX'] : ['t.docx']) {
                fs.writeFileSync(`${f}/t.docx`, buildDocx(para('[[text]]')))
                await wtd({ text: 'ZZ' }, `${f}/t.docx`, `${f}/${name}`)
                assert.ok(readBody(`${f}/t.docx`).includes('>ZZ<'), name)
                assert.equal(fs.readdirSync(f).length, 1)
            }
        })

        it('fpOut為模板之硬連結: 只取代fpOut, 模板內容不變', async function() {
            let f = mkFd()
            fs.writeFileSync(`${f}/t.docx`, buildDocx(para('[[text]]')))
            fs.linkSync(`${f}/t.docx`, `${f}/o.docx`)
            await wtd({ text: 'ZZ' }, `${f}/t.docx`, `${f}/o.docx`)
            assert.ok(readBody(`${f}/o.docx`).includes('>ZZ<'))
            assert.ok(readBody(`${f}/t.docx`).includes('[[text]]'))
        })

        it('fpOut為指向檔案之符號連結: 連結保留, 內容寫入其所指之檔(含尚不存在者)', async function() {
            let f = mkFd()
            fs.writeFileSync(`${f}/real.docx`, 'OLD')
            try {
                fs.symlinkSync(`${f}/real.docx`, `${f}/link1.docx`, 'file')
                fs.symlinkSync(`${f}/later.docx`, `${f}/link2.docx`, 'file')
            }
            catch (err) {
                this.skip() //Windows上建立檔案之符號連結須有權限
            }
            let fpTmp = tpl(para('[[text]]'))
            for (let [link, real] of [['link1.docx', 'real.docx'], ['link2.docx', 'later.docx']]) {
                await wtd({ text: 'ZZ' }, fpTmp, `${f}/${link}`)
                assert.equal(fs.lstatSync(`${f}/${link}`).isSymbolicLink(), true)
                assert.ok(readBody(`${f}/${real}`).includes('>ZZ<'))
            }
        })

        it('fpOut為懸空之連結: 寫入其所指(尚不存在)之檔, 連結保留, 不留暫存檔', async function() {
            let f = mkFd()
            fs.symlinkSync(`${f}/later.docx`, `${f}/link.docx`, 'junction') //Windows上junction不須權限; 其他平台不分種類
            try {
                await wtd({ text: 'ZZ' }, tpl(para('[[text]]')), `${f}/link.docx`)
                assert.equal(fs.lstatSync(`${f}/link.docx`).isSymbolicLink(), true)
                assert.ok(readBody(`${f}/later.docx`).includes('>ZZ<'))
                assert.deepEqual(fs.readdirSync(f).sort(), ['later.docx', 'link.docx'])
            }
            finally {
                fs.unlinkSync(`${f}/link.docx`)
            }
        })

        it('fpOut為指向資料夾之連結: 以其所指判定, reject EISDIR; 連結下之檔案照常寫入', async function() {
            let f = mkFd()
            fs.mkdirSync(`${f}/real`)
            fs.symlinkSync(`${f}/real`, `${f}/link`, 'junction')
            try {
                let fpTmp = tpl(para('[[text]]'))
                let err = await getErr(wtd({ text: 'x' }, fpTmp, `${f}/link`))
                assert.equal(err && err.code, 'EISDIR')
                await wtd({ text: 'ZZ' }, fpTmp, `${f}/link/o.docx`)
                assert.ok(readBody(`${f}/real/o.docx`).includes('>ZZ<'))
            }
            finally {
                fs.rmSync(`${f}/link`)
            }
            assert.deepEqual(fs.readdirSync(`${f}/real`), ['o.docx'])
        })

    })


    describe('part之關聯檔[O2]', function() {

        let cases = [
            //part, 關聯檔, 圖之Target
            ['word/header1.xml', 'word/_rels/header1.xml.rels', 'media/'],
            ['word/header_1.xml', 'word/_rels/header_1.xml.rels', 'media/'],
            ['word/header-default.xml', 'word/_rels/header-default.xml.rels', 'media/'],
            ['word/header.v2.xml', 'word/_rels/header.v2.xml.rels', 'media/'],
            ['word/頁首.xml', 'word/_rels/頁首.xml.rels', 'media/'],
            ['word/diagrams/drawing1.xml', 'word/diagrams/_rels/drawing1.xml.rels', '../media/'],
            ['word/a/b/document.xml', 'word/a/b/_rels/document.xml.rels', '../../media/'],
            ['other/header1.xml', 'other/_rels/header1.xml.rels', '../word/media/'],
        ]
        for (let [name, nameRels, target] of cases) {
            it(`${name}之圖關聯存於${nameRels}, Target解析後為該圖`, async function() {
                let fpOut = await render({ h: png2, b: png }, para('[[%b]]'), [{ name, body: para('[[%h]]') }])
                assert.deepEqual(listImageRels(fpOut), {
                    '_rels/.rels': [],
                    [nameRels]: [['rId1', `${target}image_generated_1.png`]],
                    'word/_rels/document.xml.rels': [['rId101', 'media/image_generated_2.png']],
                })
                assert.match(readPart(fpOut, name), /r:embed="rId1"/)
                assert.equal(path.posix.join(path.posix.dirname(name), `${target}image_generated_1.png`), 'word/media/image_generated_1.png')
                let zip = new PizZip(fs.readFileSync(fpOut))
                assert.equal(sha256(zip.file('word/media/image_generated_1.png').asNodeBuffer()), sha256(fs.readFileSync(png2)))
                assert.equal(sha256(zip.file('word/media/image_generated_2.png').asNodeBuffer()), sha256(fs.readFileSync(png)))
                let ct = readPart(fpOut, '[Content_Types].xml')
                assert.equal(ct.split('Extension="png"').length, 2)
                assert.equal(ct.split('Extension="rels"').length, 2)
                assert.ok(ct.includes(`PartName="/${name}"`))
            })
        }

        it('名稱含_而已有關聯檔之頁首: 新圖接續其編號, 原有關聯保留, 同尾碼之兩個part不共用', async function() {
            let rels = (id) => `<Relationship Id="rId${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/old${id}.png"/>`
            let fpOut = await render({ h: png2, b: png }, para('x'), [
                { name: 'word/header_1.xml', body: para('[[%h]]'), rels: rels(5) },
                { name: 'word/first_1.xml', body: para('[[%b]]'), rels: rels(8) },
            ])
            let r = listImageRels(fpOut)
            assert.deepEqual(Object.keys(r), ['_rels/.rels', 'word/_rels/document.xml.rels', 'word/_rels/first_1.xml.rels', 'word/_rels/header_1.xml.rels'])
            let zip = new PizZip(fs.readFileSync(fpOut))
            for (let [name, id, fpSrc] of [['header_1', 5, png2], ['first_1', 8, png]]) {
                let list = r[`word/_rels/${name}.xml.rels`]
                assert.deepEqual(list[0], [`rId${id}`, `media/old${id}.png`])
                assert.equal(list.length, 2)
                assert.equal(list[1][0], `rId${id + 1}`)
                assert.ok(readPart(fpOut, `word/${name}.xml`).includes(`r:embed="rId${id + 1}"`))
                assert.equal(sha256(zip.file(`word/${list[1][1]}`).asNodeBuffer()), sha256(fs.readFileSync(fpSrc)))
            }
        })

    })


    describe('圖片尺寸[O3]', function() {

        let svg = (attr) => `<svg xmlns="http://www.w3.org/2000/svg" ${attr}></svg>`
        let png0 = (at) => {
            let b = Buffer.from(makePng(1, 1))
            b.writeUInt32BE(0, at) //16為寬, 20為高
            return b
        }
        let bads = {
            'viewBox非數字之svg': svg('viewBox="0 0 a b"'),
            'viewBox寬高為0之svg': svg('viewBox="0 0 0 0"'),
            '寬為0之png': png0(16),
            '高為0之png': png0(20),
            '寬高為0之jpg': makeJpeg(0, 0),
        }
        for (let [label, buf] of Object.entries(bads)) {
            it(`${label}: reject並指出鍵名, 不寫出檔案`, async function() {
                let fp = `${fd}/img${seq++}`
                fs.writeFileSync(fp, buf)
                let fpOut = `${fd}/o${seq++}.docx`
                await assert.rejects(wtd({ im: fp }, tpl(para('[[%im]]')), fpOut), { message: 'invalid kpData.im: must be an image with valid dimensions' })
                assert.equal(fs.existsSync(fpOut), false)
            })
        }

        it('寬高為1之圖為有效', async function() {
            let fp = `${fd}/img${seq++}`
            fs.writeFileSync(fp, makePng(1, 1))
            assert.ok(readBody(await render({ im: fp }, para('[[%im]]'))).includes('<wp:extent cx="9525" cy="9525"/>'))
        })

        it('以viewBox推得尺寸之svg照常; 鍵名過長或含控制字元者於訊息內截短並取代', async function() {
            let fp = `${fd}/img${seq++}`
            fs.writeFileSync(fp, svg('viewBox="0 0 30 20"'))
            assert.ok(readBody(await render({ im: fp }, para('[[%im]]'))).includes(`<wp:extent cx="${30 * 9525}" cy="${20 * 9525}"/>`))
            fs.writeFileSync(fp, bads['寬為0之png'])
            let key = `a${String.fromCharCode(31)}${'k'.repeat(80)}`
            await assert.rejects(render({ [key]: fp }, para(`[[%${key}]]`)), { message: `invalid kpData.a?${'k'.repeat(62)}: must be an image with valid dimensions` })
        })

        it('內容不是圖片: reject, 訊息不含路徑', async function() {
            for (let buf of ['', 'hello world hello world', makePng(1, 1).subarray(0, 20), svg('')]) {
                let fp = `${fd}/img${seq++}`
                fs.writeFileSync(fp, buf)
                let err = await getErr(render({ im: fp }, para('[[%im]]')))
                assert.ok(err instanceof Error)
                assert.equal(/_tmp|img\d/.test(err.message), false, err.message)
            }
        })

    })


    describe('置中圖[[%%key]][O4]', function() {

        let msgOnly = (key) => ({ message: `invalid fpTmp: must have the centered image tag [[%%${key}]] alone in its paragraph` })
        let center = { parent: 'w:body', centered: true, drawings: 1 }
        let plain = { parent: 'w:body', centered: false, drawings: 0 }

        let mark = 'w:id="9" w:author="a" w:date="2026-01-01T00:00:00Z"' //追蹤修訂之屬性

        //沒有內容之元素, 同段有這些者照常取代
        let allowed = {
            '書籤': '<w:bookmarkStart w:id="0" w:name="_GoBack"/><w:bookmarkEnd w:id="0"/>',
            '上次分頁位置': '<w:r><w:lastRenderedPageBreak/></w:r>',
            '校對標記': '<w:proofErr w:type="spellStart"/><w:proofErr w:type="spellEnd"/>',
            '定位字元': '<w:r><w:tab/></w:r>',
            '對齊定位字元': '<w:r><w:ptab w:relativeTo="margin" w:alignment="center" w:leader="none"/></w:r>',
            '文字格式': '<w:r><w:rPr><w:rFonts w:ascii="A&gt;B"/><w:b/></w:rPr></w:r>',
            '文字格式(其內有成對之元素)': '<w:r><w:rPr><w:rFonts w:ascii="A"></w:rFonts><w:b/></w:rPr></w:r>',
            '文字格式之修訂(其內另有一層格式)': `<w:r><w:rPr><w:b/><w:rPrChange ${mark}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr></w:r>`,
            '文字格式之修訂(其內之格式為空)': `<w:r><w:rPr><w:b/><w:rPrChange ${mark}><w:rPr/></w:rPrChange></w:rPr></w:r>`,
            '插入之修訂(其內為空白)': `<w:ins ${mark}><w:r><w:t xml:space="preserve"> </w:t></w:r></w:ins>`,
            '可編輯範圍': '<w:permStart w:id="1" w:edGrp="everyone"/><w:permEnd w:id="1"/>',
            '屬性值含>': '<w:bookmarkStart w:id="1" w:name="a>b"/><w:bookmarkEnd w:id="1"/>',
            '空白文字': '<w:r><w:t xml:space="preserve"> </w:t></w:r><w:r><w:t/></w:r>',
            'xml註解': '<!-- a>b -->', //註解內含<者為docxtemplater拒收之範本
            '處理指令': '<?note a>b?>',
        }

        it('所在段落整段換為一個置中段落, 前後段落不變; 段落與run帶屬性者、標籤被拆成數個run者亦同', async function() {
            for (let x of [
                para('[[%%im]]'),
                '<w:p w:rsidR="00AA"><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>[[%%im]]</w:t></w:r></w:p>',
                `<w:p>${run('[[%')}${run('%im]]')}</w:p>`,
                `<w:p>${run('  ')}${run(' [[%%im]] ')}${run('  ')}</w:p>`,
                `<w:p><w:ins ${mark}>${run('[[%%im]]')}</w:ins></w:p>`, //標籤以追蹤修訂插入
                `<w:p><w:pPr><w:jc w:val="left"/><w:pPrChange ${mark}><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange></w:pPr><w:r><w:rPr><w:b/><w:rPrChange ${mark}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>[[%%im]]</w:t></w:r></w:p>`, //段落與標籤之格式皆有修訂
                ...Object.values(allowed).map((v) => `<w:p>${v}${run('[[%%im]]')}${v}</w:p>`),
            ]) {
                let fpOut = await render({ im: png }, para('A') + x + para('B'))
                assert.deepEqual(listParas(readPart(fpOut)), [plain, center, plain], x)
                assert.ok(readBody(fpOut).startsWith(para('A').replace('<w:t>', '<w:t xml:space="preserve">')) || readBody(fpOut).startsWith(para('A')))
                assert.ok(readBody(fpOut).endsWith('B</w:t></w:r></w:p>'))
            }
        })

        it('表格內、頁首內、段落式迴圈內亦為整段', async function() {
            let fpOut = await render({ im: png, rows: [{ r: png }, { r: png2 }] }, cell(para('[[%%im]]')) + para('[[#rows]]') + para('[[%%r]]') + para('[[/rows]]'), [{ name: 'word/header1.xml', body: para('[[%%im]]') }])
            assert.deepEqual(listParas(readPart(fpOut)), [{ ...center, parent: 'w:tc' }, center, center])
            assert.deepEqual(listParas(readPart(fpOut, 'word/header1.xml')), [{ ...center, parent: 'w:hdr' }])
        })

        it('表格列迴圈: 迴圈標籤與置中圖同段而範圍為整列者, 展開後該段只有置中圖, 每列各得一張', async function() {
            let tc = (t) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`
            let fpOut = await render({ rows: [{ r: png, v: 'V1' }, { r: '', v: 'V2' }] }, `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${tc('[[#rows]][[%%r]]')}${tc('[[v]][[/rows]]')}</w:tr></w:tbl>`)
            let inTc = { ...plain, parent: 'w:tc' }
            assert.deepEqual(listParas(readPart(fpOut)), [{ ...center, parent: 'w:tc' }, inTc, inTc, inTc])
            assert.ok(readBody(fpOut).includes('>V1<') && readBody(fpOut).includes('>V2<'))
        })

        let conflicts = {
            '同一文字內之前文': para('before [[%%im]]'),
            '同一文字內之後文': para('[[%%im]] after'),
            '另一run之前文': `<w:p>${run('before')}${run('[[%%im]]')}</w:p>`,
            '另一run之後文': `<w:p>${run('[[%%im]]')}${run('after')}</w:p>`,
            '文字標籤': `<w:p>${run('[[text]]')}${run('[[%%im]]')}</w:p>`,
            '行內圖標籤': `<w:p>${run('[[%%im]]')}${run('[[%im]]')}</w:p>`,
            '另一個置中圖標籤': `<w:p>${run('[[%%im]]')}${run('[[%%im]]')}</w:p>`,
            '迴圈標籤': `<w:p>${run('[[#rows]]')}${run('[[%%im]]')}${run('[[/rows]]')}</w:p>`,
            '迴圈標籤(同一文字內)': para('[[#rows]][[%%im]][[/rows]]'),
            '已結束之迴圈': `<w:p>${run('[[#rows]]')}${run('x')}${run('[[/rows]]')}${run('[[%%im]]')}</w:p>`,
            '分頁符號': `<w:p><w:r><w:br w:type="page"/></w:r>${run('[[%%im]]')}</w:p>`,
            '既有圖片': `<w:p>${run('[[%%im]]')}<w:r><w:drawing><wp:inline/></w:drawing></w:r></w:p>`,
            '既有圖片(舊格式)': `<w:p>${run('[[%%im]]')}<w:r><w:pict/></w:r></w:p>`,
            '內嵌物件': `<w:p>${run('[[%%im]]')}<w:r><w:object/></w:r></w:p>`,
            '數學式': `<w:p>${run('[[%%im]]')}<m:oMath xmlns:m="m"><m:r><m:t> </m:t></m:r></m:oMath></w:p>`,
            '數學式(標籤於其內)': '<w:p><m:oMath xmlns:m="m"><m:r><m:t>[[%%im]]</m:t></m:r></m:oMath></w:p>',
            '註腳': `<w:p>${run('[[%%im]]')}<w:r><w:footnoteReference w:id="2"/></w:r></w:p>`,
            '欄位(結尾)': `<w:p>${run('[[%%im]]')}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`,
            '簡單欄位': `<w:p>${run('[[%%im]]')}<w:fldSimple w:instr=" PAGE "/></w:p>`,
            '外層超連結': `<w:p><w:hyperlink r:id="rId1">${run('[[%%im]]')}</w:hyperlink></w:p>`,
            '刪除之修訂文字': `<w:p>${run('[[%%im]]')}<w:del w:id="1" w:author="a"><w:r><w:delText> </w:delText></w:r></w:del></w:p>`,
            '插入之修訂文字': `<w:p>${run('[[%%im]]')}<w:ins ${mark}>${run('x')}</w:ins></w:p>`,
            '格式修訂之後之內容': `<w:p><w:r><w:rPr><w:b/><w:rPrChange ${mark}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:cr/></w:r>${run('[[%%im]]')}</w:p>`,
            '註解': `<w:p>${run('[[%%im]]')}<w:r><w:commentReference w:id="0"/></w:r></w:p>`,
            '註解範圍': `<w:p><w:commentRangeStart w:id="0"/>${run('[[%%im]]')}<w:commentRangeEnd w:id="0"/></w:p>`,
            '不斷行連字號': `<w:p>${run('[[%%im]]')}<w:r><w:noBreakHyphen/></w:r></w:p>`,
            '符號': `<w:p>${run('[[%%im]]')}<w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r></w:p>`,
            '格式之後之內容': `<w:p><w:pPr><w:jc w:val="left"/><w:rPr/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:cr/></w:r>${run('[[%%im]]')}</w:p>`,
            '無內容之格式之後之內容': `<w:p><w:r><w:rPr/><w:cr/></w:r>${run('[[%%im]]')}</w:p>`,
            '名稱為空之標籤': `<w:p>${run('[[]]')}${run('[[%%im]]')}</w:p>`,
            '分節(無內容)': `<w:p><w:pPr><w:sectPr/></w:pPr>${run('[[%%im]]')}</w:p>`,
            '分節': `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>${run('[[%%im]]')}</w:p>`,
        }
        for (let [label, x] of Object.entries(conflicts)) {
            it(`同段另有${label}: reject並指出標籤, 不寫出檔案`, async function() {
                //與該鍵有無值無關: 有值、空字串、null、未給
                for (let data of [{ im: png }, { im: '' }, { im: null }, {}]) {
                    let fpOut = `${fd}/o${seq++}.docx`
                    await assert.rejects(wtd({ ...data, text: 'T', rows: [{}, {}] }, tpl(para('A') + x), fpOut), msgOnly('im'))
                    assert.equal(fs.existsSync(fpOut), false)
                }
            })
        }

        it('空值(空字串、null、缺鍵)不產生圖, 段落保留且與[[%key]]之空值相同', async function() {
            let bodies = [
                (t) => para(t),
                (t) => `<w:p w:rsidR="00AA"><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>${t}</w:t></w:r></w:p>`,
                (t) => cell(para(t)),
                (t) => `<w:p>${run(' ')}${run(t)}${run(' ')}</w:p>`,
                (t) => `<w:p>${run(` ${t} `)}</w:p>`,
                (t) => `<w:p>${run(t.slice(0, 3))}${run(t.slice(3))}</w:p>`, //標籤拆成數段文字
                ...Object.values(allowed).map((v) => (t) => `<w:p>${v}${run(t)}${v}</w:p>`),
            ]
            for (let body of bodies) {
                let want = readBody(await render({}, body('[[%im]]')))
                assert.equal(want.split('<w:p').length, body('').split('<w:p').length)
                for (let data of [{ im: '' }, { im: null }, {}]) {
                    assert.equal(readBody(await render(data, body('[[%%im]]'))), want)
                }
            }
        })

        it('行內圖[[%key]]不在一般文字內(數學式內): 維持模板錯誤, 不以置中圖之訊息拒絕', async function() {
            let org = [console.log, console.error]
            console.log = () => {} //docxtemplater會將模板錯誤印至console
            console.error = () => {}
            let err
            try {
                err = await getErr(render({ im: png }, '<w:p><m:oMath xmlns:m="m"><m:r><m:t>[[%im]]</m:t></m:r></m:oMath></w:p>'))
            }
            finally {
                console.log = org[0]
                console.error = org[1]
            }
            assert.equal(err && err.message, 'Multi error')
        })

        it('行內圖[[%key]]不受影響: 仍在原段落之run內, 同段之其他run保留', async function() {
            let xml = readBody(await render({ im: png }, `<w:p>${run('before')}${run('[[%im]]')}${run('after')}</w:p>`))
            assert.deepEqual(listParas(`<w:body xmlns:w="w" xmlns:wp="wp" xmlns:r="r">${xml}</w:body>`), [{ parent: 'w:body', centered: false, drawings: 1 }])
            assert.ok(xml.includes('>before<') && xml.includes('>after<'))
        })

    })


    describe('圖片模組之非同步套印(renderAsync)[O4][O5]', function() {

        //以圖片模組直接套印, kind為'render'或'renderAsync', 回傳{ xml, rels }
        async function renderBy(kind, body, data) {
            let tmer = new Docxtemplater(new PizZip(buildDocx(body)), {
                modules: [new ImageModule({
                    getImage: (v) => fs.readFileSync(v),
                    getSize: () => [10, 10],
                    notAlone: (key) => {
                        throw new Error(`not alone ${key}`)
                    },
                })],
                paragraphLoop: true,
                delimiters: { start: '[[', end: ']]' },
                nullGetter: (part) => { //圖鍵之空值由圖片模組處理, 不詢問nullGetter
                    throw new Error(`nullGetter ${part.value}`)
                },
            })
            await tmer[kind](data)
            let fp = `${fd}/o${seq++}.docx`
            fs.writeFileSync(fp, tmer.getZip().generate({ type: 'nodebuffer' }))
            return { xml: readBody(fp), rels: listImageRels(fp) }
        }

        it('空值(空字串、null、缺鍵): 行內圖與置中圖皆與同步套印相同, 段落保留', async function() {
            for (let t of ['[[%im]]', '[[%%im]]']) {
                for (let data of [{ im: '' }, { im: null }, {}]) {
                    let want = await renderBy('render', para('A') + para(t) + para('B'), data)
                    assert.equal(want.xml.split('<w:p>').length, 4)
                    assert.deepEqual(await renderBy('renderAsync', para('A') + para(t) + para('B'), data), want)
                }
            }
        })

        it('多圖(行內、置中、迴圈, 其中有空值者): 關聯編號不重複, 與同步套印相同', async function() {
            let body = para('[[%a]]') + para('[[%%b]]') + para('[[#rows]]') + para('[[%%r]]') + para('[[/rows]]')
            let data = { a: png, b: png2, rows: [{ r: png2 }, { r: '' }, { r: png }] }
            let want = await renderBy('render', body, data)
            let got = await renderBy('renderAsync', body, data)
            assert.deepEqual(listParas(`<w:body xmlns:w="w" xmlns:wp="wp" xmlns:r="r" xmlns:a="a" xmlns:pic="pic">${got.xml}</w:body>`).map((p) => p.drawings), [1, 1, 1, 0, 1])
            let ids = got.rels['word/_rels/document.xml.rels'].map((v) => v[0])
            assert.equal(ids.length, 4)
            assert.equal(new Set(ids).size, 4)
            assert.deepEqual(got, want)
        })

    })


    describe('多圖之關聯編號[O5]', function() {

        it('編號接續既有最大值逐張加1; 對關聯之查找次數不隨圖數增加', async function() {
            let proto = Object.getPrototypeOf(Docxtemplater.DocUtils.str2xml('<a/>'))
            let org = proto.getElementsByTagName
            let count = async (n) => {
                let k = 0
                proto.getElementsByTagName = function(name) {
                    if (/^Relationships?$/.test(name)) {
                        k++
                    }
                    return org.call(this, name)
                }
                let fpOut
                try {
                    fpOut = await render({ rows: Array.from({ length: n }, (x, i) => ({ pic: i % 2 ? png : png2 })) }, para('[[#rows]]') + para('[[%pic]]') + para('[[/rows]]'), [{ name: 'word/header1.xml', body: para('[[#rows]]') + para('[[%pic]]') + para('[[/rows]]') }])
                }
                finally {
                    proto.getElementsByTagName = org
                }
                let r = listImageRels(fpOut)
                let ids = (list) => list.map((x) => Number(x[0].slice(3)))
                assert.deepEqual(ids(r['word/_rels/header1.xml.rels']), Array.from({ length: n }, (x, i) => i + 1))
                assert.deepEqual(ids(r['word/_rels/document.xml.rels']), Array.from({ length: n }, (x, i) => 101 + i))
                let embeds = Array.from(readPart(fpOut).matchAll(/r:embed="rId(\d+)"/g), (m) => Number(m[1]))
                assert.deepEqual(embeds, ids(r['word/_rels/document.xml.rels']))
                return k
            }
            let k3 = await count(3)
            assert.ok(k3 > 0)
            assert.equal(await count(40), k3)
        })

    })

})
