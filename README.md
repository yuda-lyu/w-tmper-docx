# w-tmper-docx
A replacer for template of docx.

![language](https://img.shields.io/badge/language-JavaScript-orange.svg) 
[![npm version](http://img.shields.io/npm/v/w-tmper-docx.svg?style=flat)](https://npmjs.org/package/w-tmper-docx) 
[![license](https://img.shields.io/npm/l/w-tmper-docx.svg?style=flat)](https://npmjs.org/package/w-tmper-docx) 
[![npm download](https://img.shields.io/npm/dt/w-tmper-docx.svg)](https://npmjs.org/package/w-tmper-docx) 
[![npm download](https://img.shields.io/npm/dm/w-tmper-docx.svg)](https://npmjs.org/package/w-tmper-docx) 
[![jsdelivr download](https://img.shields.io/jsdelivr/npm/hm/w-tmper-docx.svg)](https://www.jsdelivr.com/package/npm/w-tmper-docx)

## 定位
以docx模板套印文字、清單與圖片產生文件之工具

## 何時用 / 不適用
- 適用:以既有之 docx 模板,把資料套入 `[[key]]` 文字、`[[#list]]…[[/list]]` 迴圈與 `[[%key]]` 圖片後另存 docx,不需安裝 Word
- 適用:批次產出版面固定之報表、通知、證明書
- 不適用:pptx、xlsx 模板(非 docx 之模板會 reject)
- 不適用:由 Markdown 或 html 產出 docx 請用 w-md2docx、w-html2docx;分割 docx 請用 w-docx-split

## API 一覽
<!-- wpt:api:start -->

| 名稱 | 參數 | 說明 |
| --- | --- | --- |
| WTmpertmerx | kpData, fpTmp, fpOut, [opt], [opt.widthMaxDef], [opt.heightMaxDef], [opt.kpWidthMax], [opt.kpHeightMax], [opt.debug], [opt.funLog] | Docx模板取代器 |

<!-- wpt:api:end -->

## Installation

### Using npm(ES6 module):
```alias
npm i w-tmper-docx
```

#### Example:
> **Link:** [[dev source code](https://github.com/yuda-lyu/w-tmper-docx/blob/master/g.mjs)]
```alias
import wtd from './src/WTmperDocx.mjs'

let kpData = {
    text: 'abc測試中文',
    image: './test/image.png',
}
console.log('kpData', kpData)

let fpTmp = './test/tmp.docx'
let fpOut = `./test/report.docx`
await wtd(kpData, fpTmp, fpOut)
```

## 用法
模板 `./template.docx` 內以 `[[text]]` 標文字、`[[%image]]` 標圖片(模板之圖片標籤須加 `%`,`kpData` 之鍵不加).圖片標籤請單獨成一段,與它相連之同段文字可能被圖片取代而消失.圖片要置中時改用 `[[%%image]]`,標籤所在之整個段落會換成置中之圖片段落,故必須單獨成段,同段另有內容會 reject.`kpData` 須為一般物件,每個文字鍵都要給值(空白請給 `''`).

```js
import wtd from 'w-tmper-docx'

async function test() {

    let kpData = {
        text: 'abc測試中文',
        image: './image.png',
    }
    await wtd(kpData, './template.docx', './report.docx', { kpWidthMax: { image: 300 } })
    console.log('ok')

}
test()
    .catch((err) => {
        console.log('catch', err)
    })
```

- **同步執行**:讀取模板、套印與寫檔都在呼叫當下完成,回傳之 Promise 只告知成敗,大量文件請自行分批.`opt` 於入口讀取一次;`kpData` 不複製,各值於套印到該標籤時才讀取,故 `kpData` 內之函數不要改動 `kpData`.
- **函數值**:圖鍵之值可為函數,模板內每個標籤出現處(含迴圈之每一列)各呼叫一次.
- **寫檔**:先完整寫入同資料夾之暫存檔再取代 `fpOut`,失敗時 reject 且既有之 `fpOut` 不變.所在資料夾須先存在(不會自動建立)且可寫:只有既有之 `fpOut` 本身可寫而資料夾不可寫者會 reject.取代後之 `fpOut` 為新檔,擁有者、存取控制清單與建立時間依新檔;Linux、macOS 沿用原檔之讀、寫、執行權限.暫存檔無法清除時,錯誤另帶 `leftovers`(`[{ fp, error }]`,`fp` 為殘留檔之路徑),沒有殘留時無此屬性.
- **`fpOut` 與 `fpTmp` 為同一檔**(同路徑,或在不分大小寫之檔案系統只差大小寫):以套印結果取代模板,檔名大小寫依 `fpOut` 之寫法.`fpOut` 為檔案之符號連結時,寫入其所指之檔而保留連結;為模板之硬連結時,只取代 `fpOut` 這個名稱,模板內容不變.
- **讀寫檔之錯誤**:訊息不含路徑,以 `err.code` 取系統錯誤碼(如 `ENOENT`);模板或圖檔讀取失敗者,原錯誤在 `err.cause`,其訊息含路徑.
- **圖形編號**:產出之文件內全部圖形(`wp:docPr`)之 `id` 不重複,含模板自己放在迴圈內而被複製者.

## Breaking changes

### After 1.0.103
| 改前 | 改後 | 使用端怎麼改 |
| --- | --- | --- |
| 模板或圖檔讀取失敗時,訊息為系統之原文並含路徑 | 訊息改為 `failed to read fpTmp: …` 或 `failed to read kpData.<鍵>: …`,不含路徑;`err.code` 不變 | 以訊息文字判斷者改用 `err.code`;要路徑者取 `err.cause` |
| Linux、macOS 上 `fpOut` 之 `..` 於解析連結之前先消去:`連結/../o.docx` 寫到連結自己所在之資料夾,`不存在之資料夾/../o.docx` 照樣寫出 | 依系統之解析:前者寫到連結所指處之上層,後者 reject(`code` 為 `ENOENT`).Windows 不變 | 給不含 `..` 之路徑 |
| 圖片之 `wp:docPr` 之 `id` 固定(行內圖 2,置中圖 0),有兩張以上或模板已有圖形時重複 | 整份文件內皆為 1 至 2147483647 之整數且不重複:第一次出現者不變,其餘改為最小之未使用號 | 不必改;以固定之 `id` 找圖者改用其他依據 |

另修正:`[[%%key]]` 同段只另有以字元參照寫成之空白(如 `&#x20;`、`&#160;`)時不再 reject;與圖檔同一資料夾(`word/media`)之部件,其內之圖可正常顯示;錯誤訊息內之鍵名,除原有之控制字元外,零寬、方向控制與行分隔等看不見之字元亦換成 `?`.

### After 1.0.102
| 改前 | 改後 | 使用端怎麼改 |
| --- | --- | --- |
| 置中圖 `[[%%key]]` 與欄位標記、超連結、註解、刪除之修訂、內容控制項、不斷行連字號等同段時,只留下圖片 | reject `invalid fpTmp: must have the centered image tag [[%%key]] alone in its paragraph`,不論該鍵有無值.同段只可另有空白、定位字元、書籤、可編輯範圍、校對標記與段落及文字之格式(含格式之修訂);標籤本身可為插入之修訂 | 模板內把 `[[%%key]]` 移到自己的段落 |
| `fpOut` 以路徑分隔字元結尾,或末段為 `.`、`..` 時,去掉後當成檔名寫出 | 先於讀取模板 reject `invalid fpOut: must be a file path` | 給含檔名之路徑 |

### After 1.0.101
| 改前 | 改後 | 使用端怎麼改 |
| --- | --- | --- |
| `kpData` 給 `null`、陣列、`Map`、類別實例等,模板無文字標籤時照樣輸出,有標籤時得到指向某個鍵之錯誤 | 一律先於讀取模板 reject `invalid kpData: must be an object` | 給一般物件;類別實例以 `{ ...obj }` 取出自有屬性後傳入 |
| 置中圖 `[[%%key]]` 與文字、其他標籤、圖片、分頁符號等同段時,產出結構不合規之 docx | reject `invalid fpTmp: must have the centered image tag [[%%key]] alone in its paragraph`,不論該鍵有無值;單獨成段者整段換成置中之圖片段落 | 模板內把 `[[%%key]]` 移到自己的段落 |
| 置中圖 `[[%%key]]` 之下方會多出一個空白段落(Word 開啟結構不合規之內容時所補) | 只有圖片段落,每張置中圖少一行空白,其後之內容隨之上移 | 需要空行者,於模板內自行加一個空段落 |
| 圖片之寬高為 0 或讀不出數字(如 svg 之 `viewBox` 不合法)時,輸出尺寸為 0 或 `NaN` 之圖 | reject `invalid kpData.<鍵>: must be an image with valid dimensions` | 更換圖檔,不要圖時給 `''` |
| `fpOut` 直接覆寫,寫到一半失敗會留下毀損之檔 | 寫完同資料夾之暫存檔才取代 `fpOut`,故所在資料夾須可寫(原本只須 `fpOut` 可寫),取代後為新檔(擁有者、存取控制清單與建立時間依新檔);失敗訊息改為 `invalid fpOut: …` 或 `failed to write fpOut: …`,不含路徑,`code` 仍為系統錯誤碼 | 以訊息文字判斷者改用 `err.code`;原本靠硬連結同時更新兩個檔名者,改為自行複製;資料夾不可寫者開放其寫入權限,或先寫到他處再自行複製 |
| Windows 上 `fpOut` 之路徑含 `NUL`、`AUX` 等保留名稱(不帶副檔名),或以點、空白結尾之名稱時,寫出其他程式無法開啟或刪除之檔 | 先於讀取模板 reject `invalid fpOut: must not contain a name that is reserved on Windows or ends with a dot or space` | 改用一般檔名 |
| `kpWidthMax`、`kpHeightMax` 內之 `debug`、`funLog` 會開啟該表自己之警告 | 兩者只當成圖鍵;警告只由 `opt.debug`、`opt.funLog` 決定 | 改寫在 `opt` 最外層 |
| 套印期間改寫 `kpWidthMax`、`kpHeightMax` 會影響其後之圖 | 於入口讀取一次,其後改寫不影響本次 | 呼叫前就把上限定好 |

另修正:頁首、頁尾等檔名含 `_`、`-`、`.`、非英數字,或位於子資料夾時,圖片關聯會寫到錯誤之檔案而不顯示,現依檔案各自之位置寫入.`opt.debug: true` 時,`kpWidthMax`、`kpHeightMax` 之無效值不論該圖是否輸出皆提示,`opt` 含未宣告之鍵(如拼錯)者亦提示(鍵名為英數字與底線組成之短名者列出鍵名,其餘只提示有未宣告之鍵),各一次.圖片多時套印較快,輸出不變.

### After 1.0.81
- **Missing text keys reject**: every text tag `[[key]]` of the template needs a value in `kpData`. A missing key, `undefined` or `null` now rejects with `invalid kpData.<key>: must be provided (not undefined or null, use an empty string for blank)` and writes no file; previously the document got the literal text `undefined`. Give `''` for a blank. Unchanged: a missing or empty image key `[[%key]]` produces no image, and a missing list key `[[#list]]` renders nothing.
- **`fpTmp` and `fpOut` are checked**: both must be non-empty strings without NUL characters, otherwise it rejects with `invalid fpTmp: must be a non-empty string` (or `invalid fpOut: ...`) before any file is read or written. Numbers are no longer taken as file descriptors (`fpOut = 1` used to write the docx to stdout and succeed), and `Buffer` or `URL` paths are no longer accepted.
- **Image values are checked**: the value of an image key must be a path string (non-empty, no NUL character); `''`, `null`, `undefined` or a missing key still produce no image. Any other value rejects with `invalid kpData.<key>: must be a non-empty string` and writes no file: a number (including `0` and `NaN`), a boolean (including `false`), an object or an array. Previously an object failed with a hard to read `TypeError` (an object shaped `{ rId, sizePixel }` was taken as a pre-resolved image and produced a document pointing at an existing relationship), a number was read as a file descriptor, and `0`, `NaN` or `false` silently produced no image. A function value is called once for every place its tag appears (including each row of a loop) and each result is checked.
- **Size limits must be greater than 0**: `widthMaxDef`, `heightMaxDef`, `kpWidthMax[key]` and `kpHeightMax[key]` accept only a number or numeric string greater than 0. `0`, negative numbers, `'0x10'`, `Infinity`, `NaN` and other values are ignored and the default is used (`kpWidthMax[key]` falls back to `widthMaxDef`, `kpHeightMax[key]` to `heightMaxDef`, and those to 1000); previously `0` and negative values produced zero or negative image sizes, `'0x10'` was read as 16, and `Infinity` meant no limit. To allow larger images, give a larger finite number.
- **`kpWidthMax` and `kpHeightMax` keys are the tag text**: the key is looked up as a whole, so for the tag `[[%a.b]]` use `kpWidthMax['a.b']`. The nested form `{ a: { b: 300 } }` is no longer read as a path. `opt`, `kpWidthMax` and `kpHeightMax` must be plain objects and only own properties are read; anything else is treated as not given. With `opt.debug: true` an ignored value prints a warning (each message once per process, through `opt.funLog` when given); for an invalid value inside `kpWidthMax` or `kpHeightMax` the warning names the object (`invalid opt.kpWidthMax: must be an object whose values are numbers greater than 0, using default opt.widthMaxDef`), not the image key or the value.
- **Image file names**: when the template already holds `word/media/image_generated_N.png` (for example a docx produced by this tool and edited again), new images skip the used numbers (`image_generated_8.png`, ...). Previously they were stored as `image_generated_1.png(1)` and the content type `image/png(1)` was registered.

## Documentation
To view documentation or get support, visit [docs](https://yuda-lyu.github.io/w-tmper-docx/global.html).
