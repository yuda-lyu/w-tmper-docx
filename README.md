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
模板 `./template.docx` 內以 `[[text]]` 標文字、`[[%image]]` 標圖片(模板之圖片標籤須加 `%`,`kpData` 之鍵不加).圖片標籤請單獨成一段,與它相連之同段文字可能被圖片取代而消失.`kpData` 之每個文字鍵都要給值(空白請給 `''`).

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

## Breaking changes

### After 1.0.81
- **Missing text keys reject**: every text tag `[[key]]` of the template needs a value in `kpData`. A missing key, `undefined` or `null` now rejects with `invalid kpData.<key>: must be provided (not undefined or null, use an empty string for blank)` and writes no file; previously the document got the literal text `undefined`. Give `''` for a blank. Unchanged: a missing or empty image key `[[%key]]` produces no image, and a missing list key `[[#list]]` renders nothing.
- **`fpTmp` and `fpOut` are checked**: both must be non-empty strings without NUL characters, otherwise it rejects with `invalid fpTmp: must be a non-empty string` (or `invalid fpOut: ...`) before any file is read or written. Numbers are no longer taken as file descriptors (`fpOut = 1` used to write the docx to stdout and succeed), and `Buffer` or `URL` paths are no longer accepted.
- **Image values are checked**: the value of an image key must be a path string (non-empty, no NUL character); `''`, `null`, `undefined` or a missing key still produce no image. Any other value rejects with `invalid kpData.<key>: must be a non-empty string` and writes no file: a number (including `0` and `NaN`), a boolean (including `false`), an object or an array. Previously an object failed with a hard to read `TypeError` (an object shaped `{ rId, sizePixel }` was taken as a pre-resolved image and produced a document pointing at an existing relationship), a number was read as a file descriptor, and `0`, `NaN` or `false` silently produced no image. A function value is called once and its result is checked.
- **Size limits must be greater than 0**: `widthMaxDef`, `heightMaxDef`, `kpWidthMax[key]` and `kpHeightMax[key]` accept only a number or numeric string greater than 0. `0`, negative numbers, `'0x10'`, `Infinity`, `NaN` and other values are ignored and the default is used (`kpWidthMax[key]` falls back to `widthMaxDef`, `kpHeightMax[key]` to `heightMaxDef`, and those to 1000); previously `0` and negative values produced zero or negative image sizes, `'0x10'` was read as 16, and `Infinity` meant no limit. To allow larger images, give a larger finite number.
- **`kpWidthMax` and `kpHeightMax` keys are the tag text**: the key is looked up as a whole, so for the tag `[[%a.b]]` use `kpWidthMax['a.b']`. The nested form `{ a: { b: 300 } }` is no longer read as a path. `opt`, `kpWidthMax` and `kpHeightMax` must be plain objects and only own properties are read; anything else is treated as not given. With `opt.debug: true` an ignored value prints a warning (each message once per process, through `opt.funLog` when given); for an invalid value inside `kpWidthMax` or `kpHeightMax` the warning names the object (`invalid opt.kpWidthMax: must be an object whose values are numbers greater than 0, using default opt.widthMaxDef`), not the image key or the value.
- **Image file names**: when the template already holds `word/media/image_generated_N.png` (for example a docx produced by this tool and edited again), new images skip the used numbers (`image_generated_8.png`, ...). Previously they were stored as `image_generated_1.png(1)` and the content type `image/png(1)` was registered.

## Documentation
To view documentation or get support, visit [docs](https://yuda-lyu.github.io/w-tmper-docx/global.html).
