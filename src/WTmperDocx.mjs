import fs from 'fs'
import path from 'path'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import isPlainObj from 'wsemi/src/isPlainObj.mjs'
import isestr from 'wsemi/src/isestr.mjs'
import strTruncate from 'wsemi/src/strTruncate.mjs'
import maskDiagCtrl from 'wsemi/src/maskDiagCtrl.mjs'
import getDiagBriefErr from 'wsemi/src/getDiagBriefErr.mjs'
import pm2resolve from 'wsemi/src/pm2resolve.mjs'
import chkPath from 'wsemi/src/chkPath.mjs'
import fsGetAbsPath from 'wsemi/src/fsGetAbsPath.mjs'
import fsWriteBufferAtomic from 'wsemi/src/fsWriteBufferAtomic.mjs'
import PizZip from 'pizzip'
import Docxtemplater from 'docxtemplater'
import ImageModule from './imageModule/index.mjs'
import fixDocPrIds from './fixDocPrIds.mjs'
import sizeOf from 'image-size'


//rejectValue, 因輸入值無效而拋錯: 該值為Promise時先以pm2resolve收下, 使其後續之拒絕不成為未處理之拒絕(呼叫端已由本函數之reject得知該值無效); 只有then之物件不啟動
let rejectValue = (v, msg) => {
    pm2resolve(() => v)()
    throw new Error(msg)
}


//cleanKey, 訊息內之鍵名: 控制字元、零寬與方向控制字元、行與段分隔字元換成?, 至多64字元(不切開代理對)
let cleanKey = (key) => strTruncate(maskDiagCtrl(String(key)), 64, { ellipsis: '' })


//isSize, 圖片之寬或高是否有效
let isSize = (v) => Number.isFinite(v) && v > 0


//ownKeys, 一般物件之自有字串鍵(含不可列舉者), 無法列舉(Proxy拋錯)時為空
let ownKeys = (o) => {
    try {
        return Object.getOwnPropertyNames(o)
    }
    catch (err) {
        return []
    }
}


//readFile, 讀入檔案, name為訊息內之名稱; 失敗時訊息不含路徑, 系統錯誤碼附於code, 原錯誤(其訊息含路徑)於cause
let readFile = (fp, name) => {
    try {
        return fs.readFileSync(fp)
    }
    catch (cause) {
        let { message } = getDiagBriefErr(cause, { format: 'error' })
        throw Object.assign(new Error(`failed to read ${name}: ${message}`, { cause }), { code: cause.code })
    }
}


//isFdPath, 路徑是否指資料夾: 以分隔字元結尾, 或末段為'.'、'..'; 轉為絕對路徑時可能去掉末段之'.'、'..', 故須以原值判定
let regSep = path.sep === '\\' ? /[\\/]/ : /\//
let isFdPath = (fp) => ['', '.', '..'].includes(fp.split(regSep).pop())


//writeOut, 先完整寫入同資料夾之暫存檔再取代fpOut, 失敗時既有之fpOut不變; 上層資料夾不自動建立; fpOut為連結時寫入其所指(連結保留, 所指尚不存在者亦同)
//  訊息以fpOut稱之且不含路徑; 有系統錯誤碼者附於code, 暫存檔清除不了者附於leftovers(含路徑)
let writeOut = (fpOut, buff) => {
    let { error, leftovers } = fsWriteBufferAtomic(fpOut, buff, { createParent: false, followLink: true, name: 'fpOut' })
    if (error) {
        let msg = isestr(error) ? error : error.message
        let err = new Error(msg.startsWith('invalid fpOut: ') ? msg : `failed to write fpOut: ${msg}`)
        if (error.code !== undefined) {
            err.code = error.code
        }
        if (leftovers !== undefined) {
            err.leftovers = leftovers
        }
        throw err
    }
}


/**
 * Docx模板取代器
 *
 * 文字鍵：模板內每個[[keyText]]，kpData須給有值(含空字串''，空白請給'')；缺鍵、undefined或null會reject(錯誤訊息'invalid kpData.<鍵>: must be provided …')，不再於文件內輸出字面'undefined'。迴圈鍵[[#keyList]]缺鍵視為不迭代
 * 圖鍵：值須為圖檔路徑字串(非空、不含NUL字元)，空值('', null, undefined, 缺鍵)不產生圖；給物件、陣列、數字(含0、NaN)、布林(含false)等非字串會reject並指出鍵名；圖片之寬高須為大於0之有限數，否則reject(訊息'invalid kpData.<鍵>: must be an image with valid dimensions')。值為函數時，於模板內每個標籤出現處(含迴圈之每一列)各呼叫一次
 * 置中圖：[[%%keyImage]]以一個置中之圖片段落取代標籤所在之整個段落，標籤須獨立成段；同段只可另有空白、定位字元、書籤、可編輯範圍、校對標記與段落及文字之格式(含格式之修訂)，標籤本身可為插入之修訂，有其他內容(文字、標籤、圖片、分頁符號、註腳、欄位、超連結、註解、刪除之修訂、內容控制項等)時，不論該鍵有無值皆reject(訊息'invalid fpTmp: must have the centered image tag [[%%<鍵>]] alone in its paragraph')；空值不產生圖而保留原段落
 * 輸入檢查：kpData、fpTmp與fpOut為必須參數，於讀寫任何檔案前檢查；kpData須為一般物件，否則reject(訊息'invalid kpData: must be an object')；fpTmp與fpOut須為非空字串且不含NUL字元，否則reject(訊息'invalid fpTmp: must be …'、'invalid fpOut: must be …')，數字不再被fs當成檔案描述符(fd)而讀寫stdin或stdout；fpOut以路徑分隔字元結尾，或末段為'.'、'..'者指資料夾，reject 'invalid fpOut: must be a file path'；於Windows，fpOut之路徑不得含NUL、AUX等保留名稱(不帶副檔名者)或以點、空白結尾之名稱
 * 執行時點：讀取模板、套印與寫檔皆於呼叫當下同步完成，回傳之Promise只用於告知成敗；opt於入口讀取一次；kpData不複製，各值於套印至該標籤時才讀取，故kpData內之函數與存取器不可於執行期間改動kpData
 * 讀檔：模板或圖檔讀取失敗時reject，訊息為'failed to read fpTmp: …'或'failed to read kpData.<鍵>: …'，不含路徑；系統錯誤碼附於code，原錯誤(其訊息含路徑)附於cause
 * 寫檔：先完整寫入同資料夾之暫存檔再取代fpOut，失敗時reject(訊息不含路徑，有系統錯誤碼者附於code)且既有之fpOut不變；暫存檔無法清除時，錯誤另帶leftovers，為[{ fp, error }]陣列，fp為殘留檔之路徑，沒有殘留時無此屬性。所在資料夾須已存在且可寫，只有既有之fpOut本身可寫而資料夾不可寫者會reject。取代後之fpOut為新檔，擁有者、存取控制清單與建立時間依新檔；Linux、macOS沿用原檔之讀、寫、執行權限。fpOut可與fpTmp為同一檔(以結果取代模板)，為檔案之符號連結時寫入其所指之檔，為硬連結時只取代fpOut這個名稱
 * 圖形編號：產出之文件內全部圖形物件(wp:docPr)之id為1至2147483647之整數且不重複；重複或不合範圍者改為最小之未使用號，第一次出現者不變，含模板自己之圖形(如放在迴圈內而被複製者)
 * 圖檔命名：套印後之圖檔存為word/media/image_generated_N.png，N自1起遞增，模板內已有同名檔(如以本函數輸出再套印)時跳過該號，不會出現副檔名為.png(1)之圖檔
 *
 * @param {Object} kpData 輸入轉換物件，須為一般物件(原型為Object.prototype或null；陣列、Map、類別實例等會reject)，模板內取代用鍵需用中括號包住，若鍵為keyText，模板內須須取代文字給予[[keyText]]，若鍵為keyImage，模板內須須取代文字須多給予%，也就是給予[[%keyImage]]，圖片須置中成段者給予[[%%keyImage]]
 * @param {String} fpTmp 輸入docx模板檔案路徑字串，須為非空字串且不含NUL字元，僅支援docx，非docx(如pptx)模板會reject
 * @param {String} fpOut 輸入取代後輸出檔案路徑字串，須為非空字串且不含NUL字元，相對路徑於呼叫當下依工作目錄解析(Linux、macOS上連結之後之'..'為其所指處之上層，同系統之解析)，所在資料夾須已存在且可寫
 * @param {Object} [opt={}] 輸入設定物件，須為一般物件(原型為Object.prototype或null)，只讀其自有屬性，預設{}
 * @param {Number} [opt.widthMaxDef=1000] 輸入預設圖最大寬度數字，須大於0(數字字串亦可)，單位px，無效(0、負數、非數字、Infinity等)取預設，預設1000
 * @param {Number} [opt.heightMaxDef=1000] 輸入預設圖最大高度數字，須大於0(數字字串亦可)，單位px，無效取預設，預設1000
 * @param {Object} [opt.kpWidthMax={}] 輸入指定圖鍵之最大圖寬物件，須為一般物件，鍵為模板圖鍵之完整字串(如[[%a.b]]之鍵為'a.b'，不當成路徑)，各值須大於0，單位px，無效之值取opt.widthMaxDef，預設{}
 * @param {Object} [opt.kpHeightMax={}] 輸入指定圖鍵之最大圖高物件，須為一般物件，鍵為模板圖鍵之完整字串，各值須大於0，單位px，無效之值取opt.heightMaxDef，預設{}
 * @param {Boolean} [opt.debug=false] 輸入是否於opt之值無效時輸出警告，須恰為true才生效(寫在kpWidthMax或kpHeightMax內者為圖鍵，不是本開關)；kpWidthMax與kpHeightMax內之無效值亦提示(不論該圖是否輸出)，但訊息只指出kpWidthMax或kpHeightMax；opt含未宣告之鍵時亦提示，鍵名為英數字與底線組成之短名(不以數字起首，至多32字元)者列出鍵名，其餘(如含'-'、'.'、中文者)只提示有未宣告之鍵(同一訊息每個行程一次，不含圖鍵與輸入值)，預設false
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

    //kpData, 必須參數, 須為一般物件, 先於任何讀寫; 其餘種類(陣列、Map、類別實例等)之欄位會被當成缺鍵或取到非預期之屬性
    if (!isPlainObj(kpData)) {
        rejectValue(kpData, 'invalid kpData: must be an object')
    }

    //fpTmp, fpOut, 必須參數, 須為非空字串且不含NUL(chkPath), 先於任何讀寫; 數字會被fs當成檔案描述符(fd)而讀寫stdin或stdout
    let msgTmp = chkPath(fpTmp, 'fpTmp')
    if (msgTmp !== '') {
        rejectValue(fpTmp, msgTmp)
    }
    let msgOut = chkPath(fpOut, 'fpOut')
    if (msgOut !== '') {
        rejectValue(fpOut, msgOut)
    }

    if (isFdPath(fpOut)) {
        throw new Error('invalid fpOut: must be a file path')
    }

    //fpOutAbs, 於入口轉為絕對路徑(kpData內之函數值於套印時執行, 其改變工作目錄不影響寫出位置); Windows上其他程式無法開啟或刪除之名稱先於讀取模板即拒
    let fpOutAbs = fsGetAbsPath(fpOut)
    let msgName = chkPath(fpOutAbs, 'fpOut', { winName: true })
    if (msgName !== '') {
        throw new Error(msgName)
    }

    //rd, opt須為一般物件且只讀自有屬性, 無效之值視為未給而取預設(opt.debug為true時提示)
    let rd = getOptReader('w-tmper-docx', opt, { known: ['widthMaxDef', 'heightMaxDef', 'kpWidthMax', 'kpHeightMax'] }) //known: 未宣告之鍵(如拼錯)於opt.debug為true時提示其鍵名, 不含值

    //widthMaxDef, heightMaxDef, 須大於0之有效數字, 0、負數、'0x10'、Infinity等取預設1000
    let specSize = { gt: 0 }
    let descSize = 'a number greater than 0'
    let widthMaxDef = rd.num('widthMaxDef', 1000, specSize, descSize)
    let heightMaxDef = rd.num('heightMaxDef', 1000, specSize, descSize)

    //readSizes, 於入口將kpWidthMax或kpHeightMax逐鍵讀成Map(各鍵只讀一次, 其後該物件被改寫不影響本次): 須為一般物件, 鍵為模板圖鍵之完整字串(如'a.b'不當成路徑), 只讀自有屬性
    //  值給了而無效(0、負數、非數字、讀取拋錯等)者不收入(取預設上限), 並於opt.debug為true時經opt之提示出口提示, 不論該圖是否輸出; 訊息只含程式常數, 不含圖鍵與輸入值
    //  nested: 表內名為debug、funLog之鍵為圖鍵, 不是提示之開關與出口
    let readSizes = (name, nameDef) => {
        let kp = rd(name, {}, isPlainObj, 'an object', '{}')
        let rdKp = getOptReader('w-tmper-docx', kp, { nested: true })
        let sizes = new Map()
        for (let key of ownKeys(kp)) {
            let v = rdKp.num(key, null, specSize)
            if (v !== null) {
                sizes.set(key, v)
            }
            else if (rdKp.status(key) !== 'absent') {
                rd.warn(name, 'an object whose values are numbers greater than 0', nameDef)
            }
        }
        return sizes
    }
    let widthMaxs = readSizes('kpWidthMax', 'opt.widthMaxDef')
    let heightMaxs = readSizes('kpHeightMax', 'opt.heightMaxDef')

    //buffIn, 讀入 Word 檔為二進位
    let buffIn = readFile(fpTmp, 'fpTmp')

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

            let buff = readFile(tagValue, `kpData.${cleanKey(tagName)}`)

            return buff

        },
        getSize: function (img, tagValue, tagName) {
            // console.log('getSize', tagValue, tagName)

            //widthMax, 取opt.kpWidthMax[tagName], 未給或無效取widthMaxDef
            let widthMax = widthMaxs.get(tagName) ?? widthMaxDef

            //heightMax, 取opt.kpHeightMax[tagName], 未給或無效取heightMaxDef
            let heightMax = heightMaxs.get(tagName) ?? heightMaxDef

            //width, height, 須為大於0之有限數(如svg之viewBox非數字得NaN), 否則寫出之尺寸使文件無法開啟或圖不可見
            let dimensions = sizeOf(img)
            let { width, height } = dimensions
            if (!isSize(width) || !isSize(height)) {
                throw new Error(`invalid kpData.${cleanKey(tagName)}: must be an image with valid dimensions`)
            }

            //ratio
            let ratio = 1
            if (width > widthMax || height > heightMax) {
                //圖片寬高按比例縮放
                ratio = Math.min(widthMax / width, heightMax / height)
                width *= ratio
                height *= ratio
            }

            return [width, height]
        },
        notAlone: function (tagName) {
            //[[%%key]]以整段取代其所在之段落, 同段另有內容者會遺失, 故拒絕
            throw new Error(`invalid fpTmp: must have the centered image tag [[%%${cleanKey(tagName)}]] alone in its paragraph`)
        },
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
                rejectValue(v, chkPath(v, `kpData.${part.value}`)) //非字串, 得'invalid kpData.<鍵>: must be a non-empty string'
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
        throw new Error(`invalid kpData.${cleanKey(part.value)}: must be provided (not undefined or null, use an empty string for blank)`)
    }

    //tmer, 建立docxtemplater實體
    let tmer = new Docxtemplater(zip, {
        modules: [imageModule], //加載imageModule
        paragraphLoop: true, //模板內迴圈將沿用段落樣式
        linebreaks: true, //文字內\n可被視為換行符號
        delimiters: { start: '[[', end: ']]' }, //預設{{key}}會無法使用, xml內被分拆儲存導致無法解析, 故改用[[key]]
        nullGetter, //缺鍵reject
    })

    //render, 不能攔錯, 否則tmer轉二進位數據與寫檔無法發現render內部錯誤
    tmer.render(kpData)
    // console.log('tmer', tmer)

    //fixDocPrIds, 圖模組之圖為固定編號, 迴圈內之圖形亦隨之複製, 故於套印完成後使全部圖形之編號不重複
    let zipOut = tmer.getZip()
    fixDocPrIds(zipOut)

    //buffOut, 轉出新二進位數據
    let buffOut = zipOut.generate({ type: 'nodebuffer' })
    // console.log('buffOut', buffOut)

    //writeOut
    writeOut(fpOutAbs, buffOut)

}


export default WTmpertmerx
