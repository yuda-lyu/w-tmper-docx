import fs from 'fs'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import isPlainObj from 'wsemi/src/isPlainObj.mjs'
import chkPath from 'wsemi/src/chkPath.mjs'
import PizZip from 'pizzip'
import Docxtemplater from 'docxtemplater'
import ImageModule from './imageModule/index.mjs'
import sizeOf from 'image-size'


function silenceConsoleWarn(fn) {
    let originalWarn = console.warn
    console.warn = () => {}
    try {
        return fn()
    }
    finally {
        console.warn = originalWarn
    }
}

/**
 * Docx模板取代器
 *
 * 文字鍵：模板內每個[[keyText]]，kpData須給有值(含空字串''，空白請給'')；缺鍵、undefined或null會reject(錯誤訊息'invalid kpData.<鍵>: must be provided …')，不再於文件內輸出字面'undefined'。迴圈鍵[[#keyList]]缺鍵視為不迭代
 * 圖鍵：值須為圖檔路徑字串(非空、不含NUL字元)，空值('', null, undefined, 缺鍵)不產生圖；給物件、陣列、數字(含0、NaN)、布林(含false)等非字串會reject並指出鍵名
 * 輸入檢查：fpTmp與fpOut為必須參數，須為非空字串且不含NUL字元，否則於讀寫任何檔案前reject(訊息'invalid fpTmp: must be …'、'invalid fpOut: must be …')，數字不再被fs當成檔案描述符(fd)而讀寫stdin或stdout
 * 圖檔命名：套印後之圖檔存為word/media/image_generated_N.png，N自1起遞增，模板內已有同名檔(如以本函數輸出再套印)時跳過該號，不會出現副檔名為.png(1)之圖檔
 *
 * @param {Object} kpData 輸入轉換物件，模板內取代用鍵需用中括號包住，若鍵為keyText，模板內須須取代文字給予[[keyText]]，若鍵為keyImage，模板內須須取代文字須多給予%，也就是給予[[%keyImage]]
 * @param {String} fpTmp 輸入docx模板檔案路徑字串，須為非空字串且不含NUL字元，僅支援docx，非docx(如pptx)模板會reject
 * @param {String} fpOut 輸入取代後輸出檔案路徑字串，須為非空字串且不含NUL字元
 * @param {Object} [opt={}] 輸入設定物件，須為一般物件(原型為Object.prototype或null)，只讀其自有屬性，預設{}
 * @param {Number} [opt.widthMaxDef=1000] 輸入預設圖最大寬度數字，須大於0(數字字串亦可)，單位px，無效(0、負數、非數字、Infinity等)取預設，預設1000
 * @param {Number} [opt.heightMaxDef=1000] 輸入預設圖最大高度數字，須大於0(數字字串亦可)，單位px，無效取預設，預設1000
 * @param {Object} [opt.kpWidthMax={}] 輸入指定圖鍵之最大圖寬物件，須為一般物件，鍵為模板圖鍵之完整字串(如[[%a.b]]之鍵為'a.b'，不當成路徑)，各值須大於0，單位px，無效之值取opt.widthMaxDef，預設{}
 * @param {Object} [opt.kpHeightMax={}] 輸入指定圖鍵之最大圖高物件，須為一般物件，鍵為模板圖鍵之完整字串，各值須大於0，單位px，無效之值取opt.heightMaxDef，預設{}
 * @param {Boolean} [opt.debug=false] 輸入是否於opt之值無效時輸出警告，須恰為true才生效；kpWidthMax與kpHeightMax內之無效值亦提示，但訊息只指出kpWidthMax或kpHeightMax(同一訊息每個行程一次，不含圖鍵與輸入值)，預設false
 * @param {Function} [opt.funLog=null] 輸入警告輸出函數，僅opt.debug為true時才讀，未給或非函數則用console.warn，預設null
 * @returns {Promise} 回傳Promise，resolve代表成功，reject代表執行失敗
 * @example
 *
 * import wtd from './src/WTmperDocx.mjs'
 *
 * let kpData = {
 *     text: 'abc測試中文',
 *     image: './test/image.png',
 * }
 * console.log('kpData', kpData)
 *
 * let fpTmp = './test/tmp.docx'
 * let fpOut = `./test/report.docx`
 * await wtd(kpData, fpTmp, fpOut)
 *
 */
let WTmpertmerx = async(kpData, fpTmp, fpOut, opt = {}) => {

    //fpTmp, fpOut, 必須參數, 須為非空字串且不含NUL(chkPath), 先於任何讀寫; 數字會被fs當成檔案描述符(fd)而讀寫stdin或stdout
    let msgTmp = chkPath(fpTmp, 'fpTmp')
    if (msgTmp !== '') {
        throw new Error(msgTmp)
    }
    let msgOut = chkPath(fpOut, 'fpOut')
    if (msgOut !== '') {
        throw new Error(msgOut)
    }

    //rd, opt須為一般物件且只讀自有屬性, 無效之值視為未給而取預設(opt.debug為true時提示)
    let rd = getOptReader('w-tmper-docx', opt)

    //widthMaxDef, heightMaxDef, 須大於0之有效數字, 0、負數、'0x10'、Infinity等取預設1000
    let specSize = { gt: 0 }
    let descSize = 'a number greater than 0'
    let widthMaxDef = rd.num('widthMaxDef', 1000, specSize, descSize)
    let heightMaxDef = rd.num('heightMaxDef', 1000, specSize, descSize)

    //kpWidthMax, kpHeightMax, 須為一般物件; 鍵為模板圖鍵之完整字串(如'a.b'不當成路徑), 只讀自有屬性
    let kpWidthMax = rd('kpWidthMax', {}, isPlainObj, 'an object', '{}')
    let kpHeightMax = rd('kpHeightMax', {}, isPlainObj, 'an object', '{}')
    let rdWidthMax = getOptReader('w-tmper-docx kpWidthMax', kpWidthMax)
    let rdHeightMax = getOptReader('w-tmper-docx kpHeightMax', kpHeightMax)

    //readMax, 取圖鍵之上限: 有效取其值, 未給取def; 值給了而無效(0、負數、非數字等)時取def, 並於opt.debug為true時經opt之提示出口(opt.funLog或console.warn)提示(內層讀取器之debug取自kpWidthMax自身, 故改由外層rd.warn提示; 訊息只含程式常數, 不含圖鍵與輸入值)
    let readMax = (rdMax, nameMax, tagName, def, nameDef) => {
        let v = rdMax.num(tagName, undefined, specSize, descSize)
        if (v !== undefined) {
            return v
        }
        if (rdMax.status(tagName) !== 'absent') {
            rd.warn(nameMax, 'an object whose values are numbers greater than 0', nameDef)
        }
        return def
    }

    //buffIn, 讀入 Word 檔為二進位
    let buffIn = fs.readFileSync(fpTmp)

    //zip, 使用pizzip解壓縮
    let zip = new PizZip(buffIn)

    //imageModule, 取代圖模組, 記得模板內的key已改用中括號且key前面要添加百分比: [[%key]]
    let optIm = {
        centered: false, //是否置中
        fileType: 'tmerx',
        getImage: function (tagValue, tagName) {
            // console.log('getImage', tagValue, tagName)

            //tagValue須為圖檔路徑字串(非空、不含NUL), 數字會被readFileSync當成檔案描述符(fd)
            let msg = chkPath(tagValue, `kpData.${tagName}`)
            if (msg !== '') {
                throw new Error(msg)
            }

            let buff = fs.readFileSync(tagValue)

            return buff

        },
        getSize: function (img, tagValue, tagName) {
            // console.log('getSize', tagValue, tagName)

            //widthMax, 取opt.kpWidthMax[tagName], 無效取widthMaxDef
            let widthMax = readMax(rdWidthMax, 'kpWidthMax', tagName, widthMaxDef, 'opt.widthMaxDef')

            //heightMax, 取opt.kpHeightMax[tagName], 無效取heightMaxDef
            let heightMax = readMax(rdHeightMax, 'kpHeightMax', tagName, heightMaxDef, 'opt.heightMaxDef')

            //width, height
            let dimensions = sizeOf(img)
            let { width, height } = dimensions

            //ratio
            let ratio = 1
            if (width > widthMax || height > heightMax) {
                //圖片寬高按比例縮放
                ratio = Math.min(widthMax / width, heightMax / height)
                width *= ratio
                height *= ratio
            }

            return [width, height]
        }
    }
    let imageModule = new ImageModule(optIm)

    //圖欄位之值須為字串(圖檔路徑)或空值(undefined、null; 空字串不產生圖): 上游圖模組對假值(0、false、NaN等)一律不產生圖而不經getImage, 對物件(含陣列)視為async resolve之預解析結果{rId,sizePixel}而直接取其欄位(本套件不走該路徑, 得到難解之TypeError或指向既有關聯之壞圖); 此處先拒絕非字串之值並指出鍵名
    //值只取一次: 函數或存取器之值於getValue時執行, 故以取得之值包成scopeManager交給上游render, 不讓其再取一次
    let moduleName = imageModule.parse('%').module //圖模組之part.module識別字
    let renderOrg = imageModule.render
    imageModule.render = function (part, options) {
        if (part.type === 'placeholder' && part.module === moduleName) {
            let v = options.scopeManager.getValue(part.value, { part })
            if (v !== undefined && v !== null && typeof v !== 'string') {
                throw new Error(chkPath(v, `kpData.${part.value}`)) //非字串, 得'invalid kpData.<鍵>: must be a non-empty string'
            }
            options = Object.assign({}, options, { scopeManager: { getValue: () => v } })
        }
        return renderOrg.call(this, part, options)
    }

    //nullGetter, 文字鍵取不到值(缺鍵、undefined、null)時reject, 不使用docxtemplater預設之字面'undefined'; 迴圈、圖模組等之part(part.module有值)維持預設之空字串
    let nullGetter = function (part) {
        if (part.module) {
            return ''
        }
        let key = Array.from(String(part.value)).map((c) => (c.charCodeAt(0) < 32 || c.charCodeAt(0) === 127 ? '?' : c)).join('').slice(0, 64) //控制字元換成?, 至多64字元
        throw new Error(`invalid kpData.${key}: must be provided (not undefined or null, use an empty string for blank)`)
    }

    //tmer, 建立docxtemplater實體
    let tmer = new Docxtemplater(zip, {
        modules: [imageModule], //加載imageModule
        paragraphLoop: true, //模板內迴圈將沿用段落樣式
        linebreaks: true, //文字內\n可被視為換行符號
        delimiters: { start: '[[', end: ']]' }, //預設{{key}}會無法使用, xml內被分拆儲存導致無法解析, 故改用[[key]]
        nullGetter, //缺鍵reject
    })

    //setData
    let originalWarn = console.warn
    console.warn = () => {}
    try {
        tmer.setData(kpData) //內部會顯示Deprecated method ".setData", 執行時暫時禁用console.warn
    }
    finally {
        console.warn = originalWarn
    }

    //render, 不能攔錯, 否則tmer轉二進位數據與writeFileSync無法發現render內部錯誤
    tmer.render()
    // console.log('tmer', tmer)

    //buffOut, 轉出新二進位數據
    let buffOut = tmer
        .getZip()
        .generate({ type: 'nodebuffer' })
    // console.log('buffOut', buffOut)

    //writeFileSync
    fs.writeFileSync(fpOut, buffOut)

}


export default WTmpertmerx
