import fs from 'fs'
import path from 'path'
import assert from 'assert'
import { spawnSync } from 'child_process'
import { pathToFileURL } from 'url'
import PizZip from 'pizzip'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import wtd from '../src/WTmperDocx.mjs'
import { writeImages, buildData, buildTemplate, summarizeDocx, makePng } from './tools/imageFixture.mjs'


//輸入檢查與缺陷修正之行為. 規格來源(各案註解以[S?]標明):
//  [S1] src/WTmperDocx.mjs JSDoc: fpTmp、fpOut為必須參數, 須為非空字串且不含NUL, 否則於讀寫前reject(訊息'invalid <名稱>: must …'); 數字不得被當成檔案描述符(fd)
//  [S2] JSDoc: 圖鍵之值須為圖檔路徑字串, 空值不產生圖(IMG-02), 非字串reject並指出鍵名
//  [S3] JSDoc: opt.widthMaxDef/heightMaxDef/kpWidthMax[key]/kpHeightMax[key]須大於0之有效數字, 無效取預設(kpXxxMax[key]無效取widthMaxDef/heightMaxDef; 其無效取1000); 鍵為模板圖鍵之完整字串
//  [S4] IMG-02: 圖檔存為word/media/image_generated_N.png, N遞增並跳過模板內既有之號; [Content_Types].xml只登錄png
//  [S5] JSDoc: 文字鍵缺鍵、undefined、null會reject, 不輸出字面'undefined'; 空字串為合法空白; 迴圈鍵缺鍵視為不迭代; 圖鍵缺鍵不產生圖


let fd = './test/_tmp/input'
let fp = null //各圖鍵路徑
let labelBySha = null
let fpMulti = `${fd}/multi.docx`
let kpBase = null
let seq = 0

//預設尺寸(opt為{}): 圖模組輸出之wp:extent(EMU=px*9525), 依出現順序imgA 120x80、imgB 400x200、imgBig 1200x900(超過1000, 縮為1000x750)、imgCell 300x150、r1 64x64、r2 90x30
let expDefault = [[1143000, 762000], [3810000, 1905000], [9525000, 7143750], [2857500, 1428750], [609600, 609600], [857250, 285750]]

function withBig(cx, cy) {
    let r = JSON.parse(JSON.stringify(expDefault))
    r[2] = [cx, cy]
    return r
}

async function run(data, opt, fpTmp = fpMulti) {
    seq++
    let fpOut = `${fd}/out${seq}.docx`
    await wtd(data, fpTmp, fpOut, opt)
    return { fpOut, buff: fs.readFileSync(fpOut) }
}

function extents(buff) {
    let sum = summarizeDocx(buff, labelBySha)
    return (sum.drawings['word/document.xml'] || []).map((d) => [d.cx, d.cy])
}

//斷言promise被reject且訊息符合re(訊息為固定文字不含輸入值)
async function assertRejectMsg(promise, re, label) {
    let err = null
    try {
        await promise
    }
    catch (e) {
        err = e
    }
    assert.ok(err !== null, `${label}: 應reject`)
    assert.ok(re.test(String(err && err.message)), `${label}: 訊息不符: ${String(err && err.message)}`)
}

//以text之第一個圖鍵改名模板內標籤(document.xml), 回傳新模板路徑
function renameTag(from, to, name) {
    let zip = new PizZip(fs.readFileSync(fpMulti))
    let xml = zip.file('word/document.xml').asText()
    assert.ok(xml.includes(from), `模板內須含${from}`)
    zip.file('word/document.xml', xml.replace(from, to))
    let fpT = `${fd}/${name}.docx`
    fs.writeFileSync(fpT, zip.generate({ type: 'nodebuffer' }))
    return fpT
}


describe('unit-input', function() {

    before(function() {
        fs.rmSync(fd, { recursive: true, force: true })
        fs.mkdirSync(fd, { recursive: true })
        let r = writeImages(fd)
        fp = r.fp
        labelBySha = r.labelBySha
        fs.writeFileSync(fpMulti, buildTemplate(fs.readFileSync('./test/tmp.docx')))
        kpBase = buildData(fp)
    })

    after(function() {
        fs.rmSync(fd, { recursive: true, force: true })
        try {
            fs.rmdirSync('./test/_tmp') //僅在已空時移除, 其他測試仍使用則保留
        }
        catch (err) {}
    })


    describe('fpTmp、fpOut必須參數[S1]', function() {

        //[標籤, fpTmp之無效值, fpOut之無效值]; Buffer路徑為fs可接受而本函數須拒收者, 兩者皆指向夾具內(放行時才不會寫到夾具外)
        let bads = [
            ['空字串', () => '', () => ''],
            ['null', () => null, () => null],
            ['undefined', () => undefined, () => undefined],
            ['true', () => true, () => true],
            ['物件', () => ({}), () => ({})],
            ['陣列', () => [], () => []],
            ['Buffer路徑', () => Buffer.from(fpMulti), () => Buffer.from(`${fd}/bufOut.docx`)],
            ['URL物件', () => pathToFileURL(path.resolve(fpMulti)), () => pathToFileURL(path.resolve(`${fd}/bufOut.docx`))],
            ['含NUL', () => 'a\0b', () => 'a\0b'],
        ]

        for (let [label, getTmp, getOut] of bads) {

            it(`fpTmp為${label}: reject 'invalid fpTmp: must …', 不寫出檔案`, async function() {
                let fpOut = `${fd}/bad-tmp-${seq++}.docx`
                await assertRejectMsg(wtd(kpBase, getTmp(), fpOut), /^invalid fpTmp: must /, `fpTmp ${label}`)
                assert.ok(!fs.existsSync(fpOut))
            })

            it(`fpOut為${label}: reject 'invalid fpOut: must …', 不寫出檔案`, async function() {
                await assertRejectMsg(wtd(kpBase, fpMulti, getOut()), /^invalid fpOut: must /, `fpOut ${label}`)
                assert.ok(!fs.existsSync(`${fd}/bufOut.docx`))
            })

        }

        it('fpTmp、fpOut為真實檔案描述符(數字)時亦reject, 輸出fd指向之檔保持為空', async function() {
            let fpFile = `${fd}/viaFd.docx`
            let fdIn = fs.openSync(fpMulti, 'r')
            let fdOut = fs.openSync(fpFile, 'w')
            try {
                await assertRejectMsg(wtd(kpBase, fdIn, `${fd}/viaFd2.docx`), /^invalid fpTmp: must /, 'fpTmp fd')
                await assertRejectMsg(wtd(kpBase, fpMulti, fdOut), /^invalid fpOut: must /, 'fpOut fd')
            }
            finally {
                fs.closeSync(fdIn)
                fs.closeSync(fdOut)
            }
            assert.strictEqual(fs.statSync(fpFile).size, 0)
            assert.ok(!fs.existsSync(`${fd}/viaFd2.docx`))
        })

        it('fpOut為數字1: reject且stdout 0位元組(不再把docx寫到標準輸出)', function() {
            let code = [
                `import wtd from ${JSON.stringify(pathToFileURL(path.resolve('./src/WTmperDocx.mjs')).href)}`,
                'try {',
                '    await wtd({ text: \'x\' }, \'./test/tmp.docx\', 1)',
                '    console.error(\'RESOLVED\')',
                '}',
                'catch (err) {',
                '    console.error(\'REJECTED \' + err.message)',
                '}',
            ].join('\n')
            let r = spawnSync(process.execPath, ['--input-type=module', '-e', code], { cwd: process.cwd(), stdio: ['ignore', 'pipe', 'pipe'], windowsHide: true, maxBuffer: 64 * 1024 * 1024, timeout: 30000 })
            assert.strictEqual(r.status, 0, String(r.stderr))
            assert.strictEqual(r.stdout.length, 0, 'stdout須無輸出')
            assert.ok(/REJECTED invalid fpOut: must /.test(String(r.stderr)), String(r.stderr))
        })

        it('合法之路徑字串不受影響', async function() {
            let { buff } = await run(kpBase, {})
            assert.deepStrictEqual(extents(buff), expDefault)
        })

    })


    describe('圖鍵之值[S2]', function() {

        it('getImage之路徑須為非空字串且不含NUL: 數字、true、含NUL字串reject並指出鍵名, 不寫出檔案', async function() {
            let cases = [
                ['數字', 123, /^invalid kpData\.imgA: must be a non-empty string$/],
                ['true', true, /^invalid kpData\.imgA: must be a non-empty string$/],
                ['含NUL', 'a\0b', /^invalid kpData\.imgA: must not contain a NUL character$/],
            ]
            for (let [label, v, re] of cases) {
                let fpOut = `${fd}/bad-img-${seq++}.docx`
                await assertRejectMsg(wtd({ ...kpBase, imgA: v }, fpMulti, fpOut), re, label)
                assert.ok(!fs.existsSync(fpOut), label)
            }
        })

        it('值為假值之非字串(0、-0、NaN、false、0n): 亦reject並指出鍵名, 不是靜默不產生圖(上游對假值不經getImage)', async function() {
            let cases = [['0', 0], ['-0', -0], ['NaN', NaN], ['false', false], ['0n', 0n]]
            for (let [label, v] of cases) {
                let fpOut = `${fd}/falsy-img-${seq++}.docx`
                await assertRejectMsg(wtd({ ...kpBase, imgA: v }, fpMulti, fpOut), /^invalid kpData\.imgA: must be a non-empty string$/, label)
                assert.ok(!fs.existsSync(fpOut), label)
            }
        })

        it('值為物件或陣列: reject並指出鍵名(不再是難解之TypeError), 不寫出檔案', async function() {
            let cases = [
                ['物件', { a: 1 }],
                ['陣列', ['x']],
                ['上游預解析形狀', { rId: 1, sizePixel: [10, 10] }],
            ]
            for (let [label, v] of cases) {
                let fpOut = `${fd}/obj-${seq++}.docx`
                await assertRejectMsg(wtd({ ...kpBase, imgA: v }, fpMulti, fpOut), /^invalid kpData\.imgA: must be a non-empty string$/, label)
                assert.ok(!fs.existsSync(fpOut), label)
            }
        })

        it('值為函數: 照常取其回傳值且只執行一次(包裝之檢查不重複取值); 回傳非字串則reject', async function() {
            let n = 0
            let fnPath = () => {
                n++
                return fp.imgA
            }
            let { buff } = await run({ ...kpBase, imgA: fnPath }, {})
            assert.strictEqual(n, 1, '函數之值只應被取一次')
            assert.deepStrictEqual(extents(buff), expDefault) //imgA照常產生
            let m = 0
            let fnNum = () => {
                m++
                return 123
            }
            await assertRejectMsg(wtd({ ...kpBase, imgA: fnNum }, fpMulti, `${fd}/fn-${seq++}.docx`), /^invalid kpData\.imgA: must be a non-empty string$/, '函數回傳數字')
            assert.strictEqual(m, 1)
        })

        it('空值(空字串、null、undefined、缺鍵)不產生圖(IMG-02維持)', async function() {
            for (let v of ['', null, undefined, 'omit']) {
                let data = { ...kpBase, imgA: v }
                if (v === 'omit') {
                    delete data.imgA
                }
                let { buff } = await run(data, {})
                assert.deepStrictEqual(extents(buff), expDefault.slice(1), String(v)) //少imgA
                let labels = summarizeDocx(buff, labelBySha).media.map((m) => m.label)
                assert.ok(!labels.includes('imgA'), String(v))
            }
        })

    })


    describe('尺寸上限須大於0之有效數字[S3]', function() {

        let invalids = [
            ['0', 0],
            ['負數', -5],
            ['\'0x10\'', '0x10'],
            ['Infinity', Infinity],
            ['-Infinity', -Infinity],
            ['NaN', NaN],
            ['空字串\'\'', ''],
            ['\'abc\'', 'abc'],
            ['true', true],
            ['null', null],
        ]

        for (let key of ['widthMaxDef', 'heightMaxDef']) {
            it(`opt.${key}無效(0、負數、'0x10'、Infinity等)取預設1000`, async function() {
                for (let [label, v] of invalids) {
                    let { buff } = await run(kpBase, { [key]: v })
                    assert.deepStrictEqual(extents(buff), expDefault, `${key}=${label}`)
                }
            })
        }

        for (let key of ['kpWidthMax', 'kpHeightMax']) {
            it(`opt.${key}[圖鍵]無效取預設1000`, async function() {
                for (let [label, v] of invalids) {
                    let { buff } = await run(kpBase, { [key]: { imgBig: v } })
                    assert.deepStrictEqual(extents(buff), expDefault, `${key}.imgBig=${label}`)
                }
            })
        }

        it('kpWidthMax[圖鍵]、kpHeightMax[圖鍵]無效時各取widthMaxDef、heightMaxDef(不是固定1000)', async function() {
            //imgBig 1200x900; widthMaxDef 800: ratio=min(800/1200,1000/900)=2/3 → 800x600
            let r1 = await run(kpBase, { widthMaxDef: 800, kpWidthMax: { imgBig: -1 } })
            assert.deepStrictEqual(extents(r1.buff), withBig(7620000, 5715000))
            //heightMaxDef 600: ratio=min(1000/1200,600/900)=2/3 → 800x600
            let r2 = await run(kpBase, { heightMaxDef: 600, kpHeightMax: { imgBig: 0 } })
            assert.deepStrictEqual(extents(r2.buff), withBig(7620000, 5715000))
        })

        it('有效值照常縮放: 數字與數字字串, 含小數', async function() {
            //kpWidthMax.imgBig=600: ratio=min(600/1200,1000/900)=0.5 → 600x450
            for (let v of [600, '600', ' 600 ']) {
                let { buff } = await run(kpBase, { kpWidthMax: { imgBig: v } })
                assert.deepStrictEqual(extents(buff), withBig(5715000, 4286250), String(v))
            }
            //widthMaxDef=900.8: ratio=min(900.8/1200,1000/900)=0.75066.. → 900.8x675.6, EMU為8580120x6435090(皆為整數, 不受捨入影響)
            let r = await run(kpBase, { widthMaxDef: 900.8 })
            assert.deepStrictEqual(extents(r.buff)[2], [8580120, 6435090])
        })

        it('大於0而小於等於1之有效值照常採用(下限只排除小於等於0): 0.8px', async function() {
            //imgBig 1200x900; 寬上限0.8或高上限0.6皆得ratio=1/1500 → 0.8x0.6px, EMU為7620x5715
            for (let opt of [{ widthMaxDef: 0.8 }, { heightMaxDef: 0.6 }, { kpWidthMax: { imgBig: 0.8 } }, { kpHeightMax: { imgBig: 0.6 } }]) {
                let { buff } = await run(kpBase, opt)
                assert.deepStrictEqual(extents(buff)[2], [7620, 5715], JSON.stringify(opt))
            }
        })

        it('預設高度上限1000: 高圖(600x1200)縮為500x1000, 不是1001或999', async function() {
            let fpTall = `${fd}/tall.png`
            fs.writeFileSync(fpTall, makePng(600, 1200))
            //ratio=min(1000/600, 1000/1200)=5/6 → 500x1000, EMU為4762500x9525000
            let { buff } = await run({ ...kpBase, imgBig: fpTall }, {})
            assert.deepStrictEqual(extents(buff)[2], [4762500, 9525000])
        })

        it('kpWidthMax、kpHeightMax非一般物件或opt本身非一般物件: 視為未給取預設, 不拋錯', async function() {
            class Inst {
                constructor() {
                    this.imgBig = 100
                }
            }
            let cases = [[], 'x', 5, true, null, new Map([['imgBig', 100]]), new Inst()]
            for (let v of cases) {
                let { buff } = await run(kpBase, { kpWidthMax: v, kpHeightMax: v })
                assert.deepStrictEqual(extents(buff), expDefault)
            }
            for (let v of [null, [], 'x', 5, true]) {
                let { buff } = await run(kpBase, v)
                assert.deepStrictEqual(extents(buff), expDefault)
            }
        })

        it('opt.debug為true時, 無效值以opt.funLog提示(訊息不含輸入值)', async function() {
            getOptReader.resetWarned()
            let msgs = []
            await run(kpBase, { widthMaxDef: 0, kpWidthMax: 5, kpHeightMax: 'x', debug: true, funLog: (msg) => msgs.push(msg) })
            assert.deepStrictEqual(msgs, [
                '[w-tmper-docx] invalid opt.widthMaxDef: must be a number greater than 0, using default 1000',
                '[w-tmper-docx] invalid opt.kpWidthMax: must be an object, using default {}',
                '[w-tmper-docx] invalid opt.kpHeightMax: must be an object, using default {}',
            ])
        })

        it('opt.debug為true時, kpWidthMax[圖鍵]、kpHeightMax[圖鍵]之無效值亦提示(只指出kpWidthMax或kpHeightMax, 不含圖鍵與輸入值); 未給、null、有效者不提示; 同一訊息每個行程一次', async function() {
            getOptReader.resetWarned()
            let msgs = []
            let funLog = (msg) => msgs.push(msg)
            //imgA、imgBig各有一個無效值, imgB為null(視為未給), imgCell有效
            await run(kpBase, { debug: true, funLog, kpWidthMax: { imgA: -1, imgB: null, imgBig: 0, imgCell: 300 }, kpHeightMax: { imgA: 'abc', imgBig: 600 } })
            assert.deepStrictEqual(msgs, [
                '[w-tmper-docx] invalid opt.kpWidthMax: must be an object whose values are numbers greater than 0, using default opt.widthMaxDef',
                '[w-tmper-docx] invalid opt.kpHeightMax: must be an object whose values are numbers greater than 0, using default opt.heightMaxDef',
            ])
            //debug非恰為true(字串'true'、1)或未給: 不提示
            for (let dbg of ['true', 1, false, undefined]) {
                getOptReader.resetWarned()
                let msgs2 = []
                await run(kpBase, { debug: dbg, funLog: (msg) => msgs2.push(msg), kpWidthMax: { imgBig: 0 }, kpHeightMax: { imgBig: -1 } })
                assert.deepStrictEqual(msgs2, [], String(dbg))
            }
        })

    })


    describe('kpWidthMax、kpHeightMax之鍵為圖鍵完整字串(圖鍵含.時不當成路徑)[S3]', function() {

        it('圖鍵[[%a.b]]取opt.kpWidthMax[\'a.b\']與kpHeightMax[\'a.b\']', async function() {
            let fpT = renameTag('[[%imgBig]]', '[[%a.b]]', 'dot')
            let data = { ...kpBase, 'a.b': fp.imgBig } //docxtemplater預設解析器不拆路徑, kpData之鍵即為'a.b'
            delete data.imgBig
            //kpWidthMax['a.b']=300: ratio=min(300/1200,1000/900)=0.25 → 300x225
            let r1 = await run(data, { kpWidthMax: { 'a.b': 300 } }, fpT)
            assert.deepStrictEqual(extents(r1.buff), withBig(2857500, 2143125))
            //再加kpHeightMax['a.b']=150: ratio=min(0.25,150/900)=1/6 → 200x150
            let r2 = await run(data, { kpWidthMax: { 'a.b': 300 }, kpHeightMax: { 'a.b': 150 } }, fpT)
            assert.deepStrictEqual(extents(r2.buff), withBig(1905000, 1428750))
        })

        it('巢狀物件{ a: { b: 300 } }不再被當成路徑讀取: 取預設', async function() {
            let fpT = renameTag('[[%imgBig]]', '[[%a.b]]', 'dot2')
            let data = { ...kpBase, 'a.b': fp.imgBig }
            delete data.imgBig
            let { buff } = await run(data, { kpWidthMax: { a: { b: 300 } } }, fpT)
            assert.deepStrictEqual(extents(buff), expDefault)
        })

        it('圖鍵名為讀取器之保留字debug、funLog時, kpWidthMax[鍵]仍為該圖之寬度上限(不被當成opt.debug、opt.funLog)', async function() {
            for (let name of ['debug', 'funLog']) {
                let fpT = renameTag('[[%imgBig]]', `[[%${name}]]`, `special-${name}`)
                let data = { ...kpBase, [name]: fp.imgBig }
                delete data.imgBig
                //kpWidthMax[name]=300: ratio=0.25 → 300x225
                let { buff } = await run(data, { kpWidthMax: { [name]: 300 } }, fpT)
                assert.deepStrictEqual(extents(buff), withBig(2857500, 2143125), name)
            }
        })

    })


    describe('以本函數之輸出再套印時, 圖檔命名與內容類型[S4]', function() {

        it('既有image_generated_N.png之號被跳過: 新圖為_8、_9, 副檔名維持.png, [Content_Types].xml只登錄png', async function() {
            let first = await run(kpBase, {})
            let names1 = Object.keys(new PizZip(first.buff).files).filter((n) => n.startsWith('word/media/')).sort()
            assert.deepStrictEqual(names1, [1, 2, 3, 4, 5, 6, 7].map((n) => `word/media/image_generated_${n}.png`))

            //於輸出之文件開頭加兩個新標籤, 作為第二次套印之模板
            let zip = new PizZip(first.buff)
            let xml = zip.file('word/document.xml').asText()
            assert.ok(xml.includes('<w:body>'))
            zip.file('word/document.xml', xml.replace('<w:body>', '<w:body><w:p><w:r><w:t>[[%again1]]</w:t></w:r></w:p><w:p><w:r><w:t>[[%again2]]</w:t></w:r></w:p>'))
            let fpT = `${fd}/rerun-tmpl.docx`
            fs.writeFileSync(fpT, zip.generate({ type: 'nodebuffer' }))

            let second = await run({ again1: fp.imgA, again2: fp.r1 }, {}, fpT)
            let z2 = new PizZip(second.buff)
            let names2 = Object.keys(z2.files).filter((n) => n.startsWith('word/media/')).sort()
            assert.deepStrictEqual(names2, [1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => `word/media/image_generated_${n}.png`).sort())

            let sum = summarizeDocx(second.buff, labelBySha)
            //新圖: 文件內第1、2張圖(again1、again2)依其rId指向_8、_9
            let relsDoc = sum.rels['word/_rels/document.xml.rels']
            let drawings = sum.drawings['word/document.xml']
            let targets = drawings.slice(0, 2).map((d) => relsDoc.find((r) => r.Id === `rId${d.rId}`).Target)
            assert.deepStrictEqual(targets, ['media/image_generated_8.png', 'media/image_generated_9.png'])
            let labelOf = (n) => sum.media.find((m) => m.name === `word/media/image_generated_${n}.png`).label
            assert.strictEqual(labelOf(8), 'imgA')
            assert.strictEqual(labelOf(9), 'r1')
            //既有7張圖之位元組保留
            assert.deepStrictEqual([1, 2, 3, 4, 5, 6, 7].map(labelOf).sort(), ['hdr', 'imgA', 'imgB', 'imgBig', 'imgCell', 'r1', 'r2'])

            //內容類型: png只登錄一次, 無帶括號之副檔名
            assert.deepStrictEqual(sum.contentTypeDefaults.filter((x) => x.Extension.includes('png')), [{ Extension: 'png', ContentType: 'image/png' }])
            assert.ok(!Object.keys(z2.files).some((n) => n.includes('(')), '無帶括號之檔名')
            //同一rels內Id不重複
            let ids = relsDoc.map((r) => r.Id)
            assert.strictEqual(new Set(ids).size, ids.length)
        })

        it('既有之號不連續(_1、_3)時: 新圖依序取_2、_4、_5…不漏號不重號, 既有檔之位元組保留, 內容類型只登錄一次png', async function() {
            let dummy1 = Buffer.from('dummy-image-1')
            let dummy3 = Buffer.from('dummy-image-3')
            let zip = new PizZip(fs.readFileSync(fpMulti))
            zip.file('word/media/image_generated_1.png', dummy1)
            zip.file('word/media/image_generated_3.png', dummy3)
            let fpT = `${fd}/gap-tmpl.docx`
            fs.writeFileSync(fpT, zip.generate({ type: 'nodebuffer' }))

            let { buff } = await run(kpBase, {}, fpT)
            let z = new PizZip(buff)
            let names = Object.keys(z.files).filter((n) => n.startsWith('word/media/')).sort()
            //7張新圖取_2、_4、_5、_6、_7、_8、_9, 加上既有之_1、_3, 共_1~_9
            assert.deepStrictEqual(names, [1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => `word/media/image_generated_${n}.png`).sort())
            assert.ok(z.file('word/media/image_generated_1.png').asNodeBuffer().equals(dummy1), '_1保留')
            assert.ok(z.file('word/media/image_generated_3.png').asNodeBuffer().equals(dummy3), '_3保留')
            let ct = z.file('[Content_Types].xml').asText()
            assert.strictEqual((ct.match(/Extension="png"/g) || []).length, 1)
            assert.ok(!ct.includes('png('), '無image/png(1)型之內容類型')
        })

    })


    describe('文字鍵缺值[S5]', function() {

        it('文字鍵缺鍵、undefined、null: reject \'invalid kpData.text: must be provided …\', 不寫出檔案', async function() {
            for (let v of ['omit', undefined, null]) {
                let data = { ...kpBase, text: v }
                if (v === 'omit') {
                    delete data.text
                }
                let fpOut = `${fd}/miss-${seq++}.docx`
                await assertRejectMsg(wtd(data, fpMulti, fpOut), /^invalid kpData\.text: must be provided /, String(v))
                assert.ok(!fs.existsSync(fpOut), String(v))
            }
        })

        it('以./test/tmp.docx之[[text]]缺鍵亦reject(範本之文字鍵)', async function() {
            let fpOut = `${fd}/miss-basic.docx`
            await assertRejectMsg(wtd({ image: './test/image.png' }, './test/tmp.docx', fpOut), /^invalid kpData\.text: must be provided /, 'tmp.docx')
            assert.ok(!fs.existsSync(fpOut))
        })

        it('迴圈內之文字鍵缺鍵(item無name且上層亦無)reject, 訊息指出鍵名\'name\'', async function() {
            let data = { ...kpBase, rows: [{ pic: fp.r1 }] }
            await assertRejectMsg(wtd(data, fpMulti, `${fd}/miss-loop-${seq++}.docx`), /^invalid kpData\.name: must be provided /, 'loop name')
        })

        it('缺鍵訊息內之鍵名: 控制字元與不可見之格式字元換成?, 空白與可見字元(含~、中文)保留, 至多64字元', async function() {
            //控制字元以String.fromCharCode產生(測試檔內不放字面控制字元)
            let c31 = String.fromCharCode(31)
            let c127 = String.fromCharCode(127)
            let long = 'k' + 'x'.repeat(99)
            let cases = [
                ['31換成?而空白32保留', `a${c31}b c`, 'a?b c'],
                ['127換成?而~(126)保留', `a${c127}b~c`, 'a?b~c'],
                ['C1控制字元、零寬與方向控制字元、行分隔字元換成?', `a${String.fromCharCode(0x85, 0x200b, 0x202e, 0x2028)}b`, 'a????b'],
                ['中文鍵名原樣', '姓名', '姓名'],
                ['超過64字元截至64字元', long, long.slice(0, 64)],
            ]
            for (let [label, name, exp] of cases) {
                let fpT = renameTag('[[text]]', `[[${name}]]`, `key${seq++}`) //以另一個缺鍵之標籤取代body之[[text]], 資料仍含text供頁首使用
                let msg = null
                try {
                    await wtd(kpBase, fpT, `${fd}/key-${seq}.docx`)
                }
                catch (err) {
                    msg = String(err && err.message)
                }
                assert.ok(msg !== null, `${label}: 應reject`)
                assert.ok(msg.startsWith(`invalid kpData.${exp}: must be provided `), `${label}: 訊息不符: ${JSON.stringify(msg)}`)
            }
        })

        it('空字串\'\'為合法空白, 數字0、false照常輸出為其文字: 文件內不出現字面\'undefined\', 且文字內容逐字為預期', async function() {
            //textOf, 文件本文與頁首之純文字(去標籤)
            let textOf = (buff) => {
                let z = new PizZip(buff)
                return ['word/document.xml', 'word/header1.xml'].map((part) => z.file(part).asText().replace(/<[^>]+>/g, '')).join('|')
            }
            //以text='ZZ'取得基準, 其值出現之處即為text之輸出位置
            let base = textOf((await run({ ...kpBase, text: 'ZZ' }, {})).buff)
            assert.ok(base.includes('ZZ'), '前提: text之值須出現在文件內')
            let seen = new Set()
            for (let v of ['', 0, false]) {
                let t = textOf((await run({ ...kpBase, text: v }, {})).buff)
                assert.ok(!t.includes('undefined'), `${String(v)}: 不得出現字面undefined`)
                assert.strictEqual(t, base.split('ZZ').join(String(v)), `${JSON.stringify(v)}: 文字須為其字串形式`)
                seen.add(t)
            }
            assert.strictEqual(seen.size, 3, '前提: 三種值之輸出互異(使上列比對有鑑別力)')
        })

        it('迴圈鍵缺鍵視為不迭代、圖鍵缺鍵不產生圖: 不reject', async function() {
            let data = { ...kpBase }
            delete data.rows //迴圈缺鍵
            delete data.hdr //頁首圖缺鍵
            let { buff } = await run(data, {})
            assert.deepStrictEqual(extents(buff), expDefault.slice(0, 4)) //迴圈內r1、r2不產生
            let sum = summarizeDocx(buff, labelBySha)
            assert.ok(!sum.drawings['word/header1.xml'])
            let z = new PizZip(buff)
            assert.ok(!z.file('word/document.xml').asText().includes('undefined'))
        })

    })

})
