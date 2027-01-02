import fs from 'fs'
import path from 'path'
import assert from 'assert/strict'
import { spawnSync } from 'child_process'
import { pathToFileURL } from 'url'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import wtd from '../src/WTmperDocx.mjs'
import { makePng } from './tools/imageFixture.mjs'
import { para, buildDocx, readBody } from './tools/docxFixture.mjs'


//輸入之檢測、讀取時點與提示. 規格來源(各案註解以[C?]標明), 皆為src/WTmperDocx.mjs之JSDoc與sgud/rule/rulebook.md:
//  [C1] INP-06: kpData須為一般物件, 否則先於任何讀檔reject 'invalid kpData: must be an object'
//  [C2] INP-07: 因輸入值無效而reject時, 該值為Promise(或具then者)者其後續之拒絕不再成為未處理之拒絕; 未讀到之鍵不走訪
//  [C3] INP-01: fpOut於入口轉為絕對路徑, Windows上名稱為其他程式無法開啟或刪除者先於讀取模板即reject
//  [C4] INP-03: kpWidthMax、kpHeightMax於入口逐鍵讀出, 其後被改寫不影響; 無效值於opt.debug為true時提示, 不論該圖是否輸出; 表內名為debug、funLog之鍵為圖鍵
//  [C5] INP-08: opt含未宣告之鍵, 於opt.debug為true時提示一次, 鍵名為英數字與底線組成之短名者含鍵名, 其餘不含; 皆不含值
//  [C6] INP-05: 只認資料自有之鍵; 訊息內之鍵名至多64字元且不切開代理對
//  [C7] INP-02: 圖鍵之函數值於每個標籤出現處各呼叫一次
//  [C8] INP-09: 讀取模板、套印與寫檔於呼叫當下同步完成; kpData不複製, 各值於套印至該標籤時才讀取


let fd = path.resolve('./test/_tmp/check')
let png = `${fd}/a.png` //200x100
let ext = (w, h) => `<wp:extent cx="${w * 9525}" cy="${h * 9525}"/>`
let seq = 0

function tpl(body) {
    let fp = `${fd}/t${seq++}.docx`
    fs.writeFileSync(fp, buildDocx(body))
    return fp
}

async function render(data, body, opt) {
    let fpOut = `${fd}/o${seq++}.docx`
    await wtd(data, tpl(body), fpOut, opt)
    return readBody(fpOut)
}

function extents(xml) {
    return xml.match(/<wp:extent [^>]*>/g) || []
}

//以子行程執行, 回傳{ msg, unhandled }, msg為拒絕之訊息(未拒絕為null), unhandled為未處理之拒絕之訊息陣列
function runChild(name, args) {
    let fpc = `${fd}/${name}.mjs`
    fs.writeFileSync(fpc, `
import wtd from ${JSON.stringify(pathToFileURL(path.resolve('./src/WTmperDocx.mjs')).href)}
let unhandled = []
process.on('unhandledRejection', (e) => unhandled.push(e.message))
let msg = null
try {
    await wtd(${args})
}
catch (err) {
    msg = err.message
}
await new Promise((resolve) => setTimeout(resolve, 20))
console.log(JSON.stringify({ msg, unhandled }))
`)
    let r = spawnSync(process.execPath, [fpc], { windowsHide: true, timeout: 60000 })
    assert.equal(r.status, 0, r.stderr.toString())
    return JSON.parse(r.stdout.toString())
}


describe('unit-check', function() {

    before(function() {
        fs.rmSync(fd, { recursive: true, force: true })
        fs.mkdirSync(fd, { recursive: true })
        fs.writeFileSync(png, makePng(200, 100))
    })

    after(function() {
        fs.rmSync(fd, { recursive: true, force: true })
        try {
            fs.rmdirSync('./test/_tmp') //僅在已空時移除, 其他測試仍使用則保留
        }
        catch (err) {}
    })


    describe('kpData須為一般物件[C1]', function() {

        class Row {
            constructor() {
                this.text = 'x'
            }
        }
        let bads = {
            undefined,
            null: null,
            陣列: [{ text: 'x' }],
            字串: 'text',
            數字: 1,
            布林: true,
            函數: () => ({ text: 'x' }),
            Map: new Map([['text', 'x']]),
            類別實例: new Row(),
            Promise: Promise.resolve({ text: 'x' }),
        }

        for (let [label, v] of Object.entries(bads)) {
            it(`${label}: 先於讀取模板即reject 'invalid kpData: must be an object', 不寫出檔案`, async function() {
                let fpOut = `${fd}/bad${seq++}.docx`
                await assert.rejects(wtd(v, tpl(para('no tags')), fpOut), { message: 'invalid kpData: must be an object' })
                await assert.rejects(wtd(v, `${fd}/none.docx`, fpOut), { message: 'invalid kpData: must be an object' })
                assert.equal(fs.existsSync(fpOut), false)
            })
        }

        it('空物件與無原型之物件為有效', async function() {
            assert.ok((await render({}, para('no tags'))).includes('no tags'))
            assert.ok((await render(Object.assign(Object.create(null), { text: 'ZZ' }), para('[[text]]'))).includes('ZZ'))
        })

    })


    describe('因輸入值無效而reject時, 該值為Promise者不留下未處理之拒絕[C2]', function() {

        let msgIm = 'invalid kpData.im: must be a non-empty string'
        let cases = [
            ['圖鍵之值為被拒之Promise', () => [`{ im: Promise.reject(new Error('E1')) }`], msgIm],
            ['圖鍵之值為回傳被拒Promise之函數', () => [`{ im: async () => { throw new Error('E1') } }`], msgIm],
            ['圖鍵之值為稍後才被拒之Promise', () => [`{ im: new Promise((resolve, reject) => setTimeout(() => reject(new Error('E1')), 5)) }`], msgIm],
            ['kpData為被拒之Promise', () => [`Promise.reject(new Error('E1'))`], 'invalid kpData: must be an object'],
            ['fpTmp為被拒之Promise', () => ['{}', `Promise.reject(new Error('E1'))`], 'invalid fpTmp: must be a non-empty string'],
            ['fpOut為被拒之Promise', () => ['{}', null, `Promise.reject(new Error('E1'))`], 'invalid fpOut: must be a non-empty string'],
        ]
        for (let [label, getArgs, msg] of cases) {
            it(label, function() {
                let [data, fpTmp, fpOut] = getArgs()
                let n = seq++
                let r = runChild(`c${n}`, [data, fpTmp || JSON.stringify(tpl(para('[[%im]]'))), fpOut || JSON.stringify(`${fd}/c${n}.docx`)].join(', '))
                assert.deepEqual(r, { msg, unhandled: [] })
            })
        }

        it('被拒之值為只有then之物件(如查詢建構器): 不呼叫其then', async function() {
            let n = 0
            class Query { //類別實例, 故亦不是有效之kpData
                then() {
                    n++
                }
            }
            let q = new Query()
            let fpTmp = tpl(para('[[%im]]'))
            let fpOut = `${fd}/o${seq++}.docx`
            for (let [args, message] of [
                [[q, fpTmp, fpOut], 'invalid kpData: must be a'],
                [[{}, q, fpOut], 'invalid fpTmp: must be a'],
                [[{}, fpTmp, q], 'invalid fpOut: must be a'],
                [[{ im: q }, fpTmp, fpOut], msgIm],
            ]) {
                await assert.rejects(wtd(...args), (err) => err.message.startsWith(message))
            }
            await new Promise((resolve) => setImmediate(resolve))
            assert.equal(n, 0)
        })

        it('尚未讀到之鍵不走訪: 其Promise之拒絕仍由呼叫端處理', function() {
            let n = seq++
            let r = runChild(`c${n}`, `{ im: Promise.reject(new Error('E1')), im2: Promise.reject(new Error('E2')) }, ${JSON.stringify(tpl(para('[[%im]]') + para('[[%im2]]')))}, ${JSON.stringify(`${fd}/c${n}.docx`)}`)
            assert.deepEqual(r, { msg: msgIm, unhandled: ['E2'] })
        })

    })


    describe('fpOut於入口解析與檢查[C3]', function() {

        for (let name of ['NUL', 'aux', 'sub/CON', 'tail.', 'tail ', 'seg./o.docx', '   ']) {
            it(`Windows: 名稱'${name}'先於讀取模板即reject`, async function() {
                if (process.platform !== 'win32') {
                    this.skip()
                }
                //模板不存在, 故未先檢查者得到ENOENT而不會真的寫出該名稱之檔
                await assert.rejects(wtd({}, `${fd}/none.docx`, `${fd}/${name}`), { message: 'invalid fpOut: must not contain a name that is reserved on Windows or ends with a dot or space' })
            })
        }

        it('以分隔字元結尾, 或末段為.、..者指資料夾: 先於讀取模板即reject, 不寫出檔案', async function() {
            let f = `${fd}/dir${seq++}`
            fs.mkdirSync(f)
            let seps = path.sep === '\\' ? ['/', '\\'] : ['/']
            let tails = seps.flatMap((s) => [`${s}o.docx${s}`, `${s}${s}`, `${s}.`, `${s}..`, `${s}o.docx${s}.`])
            for (let fpOut of [...tails.map((t) => `${f}${t}`), '.', '..', './']) {
                //模板不存在, 故未先檢查者得到ENOENT
                await assert.rejects(wtd({}, `${fd}/none.docx`, fpOut), { message: 'invalid fpOut: must be a file path' }, fpOut)
            }
            assert.deepEqual(fs.readdirSync(f), [])
        })

        it('檔名含.或..而不是該兩者本身, 或路徑中段為.、..者照常寫出', async function() {
            let f = `${fd}/dir${seq++}`
            fs.mkdirSync(`${f}/sub`, { recursive: true })
            let fpTmp = tpl(para('[[text]]'))
            for (let [fpOut, name] of [[`${f}/..a.docx`, '..a.docx'], [`${f}/./b.docx`, 'b.docx'], [`${f}/sub/../c`, 'c'], [`${f}//d.docx`, 'd.docx']]) {
                await wtd({ text: 'x' }, fpTmp, fpOut)
                assert.ok(fs.statSync(`${f}/${name}`).isFile(), name)
            }
        })

        it('相對路徑於入口解析: 套印期間改變工作目錄不影響寫出位置', async function() {
            let cwd = process.cwd()
            let fpTmp = tpl(para('[[text]]'))
            let rel = `rel${seq++}.docx`
            fs.mkdirSync(`${fd}/other`)
            try {
                process.chdir(fd)
                await wtd({
                    get text() {
                        process.chdir(`${fd}/other`)
                        return 'ZZ'
                    }
                }, fpTmp, rel)
            }
            finally {
                process.chdir(cwd)
            }
            assert.equal(fs.existsSync(`${fd}/other/${rel}`), false)
            assert.ok(readBody(`${fd}/${rel}`).includes('ZZ'))
        })

    })


    describe('kpWidthMax、kpHeightMax於入口逐鍵讀出[C4]', function() {

        let msgOf = (k, d) => `[w-tmper-docx] invalid opt.${k}: must be an object whose values are numbers greater than 0, using default opt.${d}`

        it('套印期間改寫表內之值不影響本次: 各出現處同一上限', async function() {
            for (let [k, want] of [['kpWidthMax', ext(100, 50)], ['kpHeightMax', ext(200, 100)]]) {
                let opt = { [k]: { im: 100 } }
                let xml = await render({
                    im: () => {
                        opt[k].im = 20
                        return png
                    }
                }, para('[[%im]]') + para('[[%im]]'), opt)
                assert.deepEqual(extents(xml), [want, want], k)
            }
        })

        it('圖鍵名為debug、funLog者照一般圖鍵讀取上限', async function() {
            let xml = await render({ debug: png, funLog: png }, para('[[%debug]]') + para('[[%funLog]]'), { kpWidthMax: { debug: 100, funLog: 50 }, kpHeightMax: { funLog: 10 } })
            assert.deepEqual(extents(xml), [ext(100, 50), ext(20, 10)])
        })

        it('表內之debug、funLog不是提示之開關與出口: opt.debug未給時不提示, 給了則只經opt.funLog', async function() {
            let inner = []
            let outer = []
            let warns = []
            let org = console.warn
            console.warn = (...args) => warns.push(args)
            try {
                getOptReader.resetWarned()
                let kp = { debug: true, funLog: (msg) => inner.push(msg), im: 0 }
                let xml = await render({ im: png }, para('[[%im]]'), { kpWidthMax: kp, kpHeightMax: kp })
                assert.deepEqual(extents(xml), [ext(200, 100)])
                assert.deepEqual([inner, warns], [[], []])
                await render({ im: png }, para('[[%im]]'), { kpWidthMax: kp, kpHeightMax: kp, debug: true, funLog: (msg) => outer.push(msg) })
            }
            finally {
                console.warn = org
            }
            assert.deepEqual([inner, warns], [[], []])
            assert.deepEqual(outer, [msgOf('kpWidthMax', 'widthMaxDef'), msgOf('kpHeightMax', 'heightMaxDef')])
        })

        it('無效值不論該圖是否輸出皆提示一次: 空值、缺鍵、模板無此鍵; 值為null、undefined者視為未給而不提示', async function() {
            for (let data of [{ im: '' }, { im: null }, {}]) {
                for (let key of ['im', 'notInTemplate']) {
                    getOptReader.resetWarned()
                    let msgs = []
                    let opt = { debug: true, funLog: (msg) => msgs.push(msg), kpWidthMax: { [key]: -1, x: 'abc' }, kpHeightMax: { [key]: 0 } }
                    assert.deepEqual(extents(await render(data, para('[[%im]]'), opt)), [])
                    assert.deepEqual(msgs, [msgOf('kpWidthMax', 'widthMaxDef'), msgOf('kpHeightMax', 'heightMaxDef')])
                }
            }
            getOptReader.resetWarned()
            let msgs = []
            await render({}, para('[[%im]]'), { debug: true, funLog: (msg) => msgs.push(msg), kpWidthMax: { im: null, b: undefined, c: 10 }, kpHeightMax: {} })
            assert.deepEqual(msgs, [])
        })

        it('表內讀取即拋錯之鍵取預設上限, 不使套印失敗', async function() {
            let kp = {
                get im() {
                    throw new Error('getter')
                }
            }
            assert.deepEqual(extents(await render({ im: png }, para('[[%im]]'), { kpWidthMax: kp, widthMaxDef: 100 })), [ext(100, 50)])
        })

    })


    describe('opt與尺寸表無法列舉鍵[C4][C5]', function() {

        let noKeys = (o) => new Proxy(o, {
            ownKeys: () => {
                throw new Error('ownKeys')
            }
        })

        it('opt無法列舉鍵: 各鍵照常讀取, 不提示亦不使套印失敗', async function() {
            getOptReader.resetWarned()
            let msgs = []
            let xml = await render({ im: png }, para('[[%im]]'), noKeys({ widthMaxDef: 100, debug: true, funLog: (msg) => msgs.push(msg) }))
            assert.deepEqual(extents(xml), [ext(100, 50)])
            assert.deepEqual(msgs, [])
        })

        it('尺寸表無法列舉鍵: 取預設上限, 不使套印失敗', async function() {
            let xml = await render({ im: png }, para('[[%im]]'), { widthMaxDef: 100, kpWidthMax: noKeys({ im: 20 }), kpHeightMax: noKeys({ im: 5 }) })
            assert.deepEqual(extents(xml), [ext(100, 50)])
        })

    })


    describe('opt之未宣告鍵[C5]', function() {

        let msgUnknown = (key) => `[w-tmper-docx] invalid opt.${key}: unknown option, ignored`

        it('opt.debug為true時各提示一次該鍵名, 不含值; 其餘照常套印', async function() {
            getOptReader.resetWarned()
            let msgs = []
            let xml = await render({ im: png }, para('[[%im]]'), { widthMaxdef: 77, kpWidthMaxs: { im: 88 }, debug: true, funLog: (msg) => msgs.push(msg) })
            assert.deepEqual(extents(xml), [ext(200, 100)])
            assert.deepEqual(msgs, [msgUnknown('widthMaxdef'), msgUnknown('kpWidthMaxs')])
        })

        it('只有宣告過之鍵, 或opt.debug非true者不提示', async function() {
            let msgs = []
            let funLog = (msg) => msgs.push(msg)
            getOptReader.resetWarned()
            await render({}, para('x'), { widthMaxDef: 10, heightMaxDef: 10, kpWidthMax: {}, kpHeightMax: {}, debug: true, funLog })
            await render({}, para('x'), { widthMaxdef: 77, funLog })
            await render({}, para('x'), { widthMaxdef: 77, debug: false, funLog })
            assert.deepEqual(msgs, [])
        })

    })


    describe('kpData之讀取[C6][C7][C8]', function() {

        it('呼叫返回時已寫出檔案, 其後改動kpData與opt不影響結果', async function() {
            let fpOut = `${fd}/o${seq++}.docx`
            let data = { text: 'ZZ', im: png }
            let opt = { widthMaxDef: 100 }
            let pm = wtd(data, tpl(para('[[text]]') + para('[[%im]]')), fpOut, opt)
            assert.equal(fs.existsSync(fpOut), true)
            data.text = 'YY'
            opt.widthMaxDef = 50
            await pm
            assert.ok(readBody(fpOut).includes('>ZZ<'))
            assert.deepEqual(extents(readBody(fpOut)), [ext(100, 50)])
        })

        it('各值於套印至該標籤時才讀取: 前面標籤之函數值改動kpData, 後面之標籤取得改後之值', async function() {
            let data = {
                a: () => {
                    data.b = 'NEW'
                    return 'x'
                },
                b: 'OLD',
            }
            let xml = await render(data, para('[[b]]') + para('[[a]]') + para('[[b]]'))
            assert.deepEqual((xml.match(/>[A-Za-z]+<\/w:t>/g) || []).map((s) => s.slice(1, -6)), ['OLD', 'x', 'NEW'])
        })

        for (let key of ['toString', 'constructor', 'valueOf', 'hasOwnProperty', '__proto__']) {
            it(`未給之鍵名為'${key}': 文字鍵reject, 圖鍵不產生圖, 迴圈鍵不迭代`, async function() {
                await assert.rejects(render({}, para(`[[${key}]]`)), { message: `invalid kpData.${key}: must be provided (not undefined or null, use an empty string for blank)` })
                await assert.rejects(render({ rows: [{}] }, para('[[#rows]]') + para(`[[${key}]]`) + para('[[/rows]]')), { message: `invalid kpData.${key}: must be provided (not undefined or null, use an empty string for blank)` })
                assert.deepEqual(extents(await render({}, para(`[[%${key}]]`))), [])
                assert.equal(await render({}, para(`[[#${key}]]`) + para('in') + para(`[[/${key}]]`)), '')
            })
        }

        it('自有之鍵名為toString者照常取值; [[.]]、巢狀範圍取上層之值不變', async function() {
            assert.ok((await render({ toString: 'ZZ' }, para('[[toString]]'))).includes('>ZZ<'))
            let xml = await render({ up: 'U', rows: ['a', 'b'], objs: [{ v: 1 }, { v: 2, up: 'V' }] }, para('[[#rows]]') + para('[[.]][[up]]') + para('[[/rows]]') + para('[[#objs]]') + para('[[v]][[up]]') + para('[[/objs]]'))
            assert.deepEqual((xml.match(/<w:t[ >][\s\S]*?<\/w:p>/g) || []).map((s) => s.replace(/<[^>]*>/g, '')), ['aU', 'bU', '1U', '2V'])
        })

        it('缺鍵訊息之鍵名於64字元處不切開代理對', async function() {
            let emoji = String.fromCodePoint(0x1f600)
            let msgOf = (k) => ({ message: `invalid kpData.${k}: must be provided (not undefined or null, use an empty string for blank)` })
            await assert.rejects(render({}, para(`[[${'k'.repeat(63)}${emoji}]]`)), msgOf('k'.repeat(63)))
            await assert.rejects(render({}, para(`[[${'k'.repeat(62)}${emoji}z]]`)), msgOf('k'.repeat(62) + emoji))
        })

        it('圖鍵之函數值於每個標籤出現處(含迴圈每一列)各呼叫一次', async function() {
            let n = 0
            let xml = await render({
                rows: [{}, {}],
                im: () => {
                    n++
                    return png
                }
            }, para('[[%im]]') + para('[[%im]]') + para('[[#rows]]') + para('[[%im]]') + para('[[/rows]]'))
            assert.equal(extents(xml).length, 4)
            assert.equal(n, 4)
        })

        it('套印不替換console.warn, 亦不輸出警告', async function() {
            let desc = Object.getOwnPropertyDescriptor(console, 'warn')
            let calls = []
            let sets = 0
            let fun = (...args) => calls.push(args)
            Object.defineProperty(console, 'warn', {
                configurable: true,
                enumerable: true,
                get: () => fun,
                set: () => {
                    sets++
                }
            })
            try {
                await render({ text: 'x', im: png }, para('[[text]]') + para('[[%im]]'))
            }
            finally {
                Object.defineProperty(console, 'warn', desc)
            }
            assert.deepEqual([sets, calls], [0, []])
        })

    })

})
