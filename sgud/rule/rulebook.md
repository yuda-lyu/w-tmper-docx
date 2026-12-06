# 規則帳本

本檔為套件設計與開發階段之規則帳本(藍圖),為要求程式碼須長成什麼樣,或由規格產出之測試(項目/說明/流程)有哪些,包含軸、單一擁有者、已知限制、破壞性變更紀錄,以及對應是哪些測試檔案或指令等,由agent自行編列、擴充與維護.當前已做到哪些記於`sgud/state/state.md`.過長時依類型拆為`rulebook_<類型>.md`,本檔只留索引.

> 狀態欄:已套＝程式與測試皆到位;未做/部分須寫明缺什麼.測試一律 `npm test`(= `mocha --parallel "test/*.test.mjs"`),單檔自行以 `npx mocha --no-parallel <檔> --timeout 180000` 執行;本套件無瀏覽器 e2e,故無「改動範圍 → e2e 檔」對照,改到 `src/` 即跑全部 unit(約 1 秒).

## 規則總表

| 編號 | 規則(程式碼須長成什麼樣) | 測試/驗證 | 狀態 |
|---|---|---|---|
| DEP-01 | 套件不依賴 `xmldom`(已棄用,多數漏洞無修補版)與 npm 套件 `docxtemplater-image-module-free`:`package.json`、`package-lock.json`、已安裝之 `node_modules` 與 `src/` 皆不得出現(`@xmldom/xmldom` 為 docxtemplater 自有相依,不在此限) | `test/unit-dep.test.mjs`(前 4 案);`npm ls xmldom` 須為 `(empty)` | 已套 |
| IMG-01 | 圖片模組以 MIT 授權之程式納入 `src/imageModule/`(4 檔:`index.mjs`、`imgManager.mjs`、`templates.mjs`、`docUtils.mjs`),**只支援 docx**,pptx 路徑已刪除;保留之程式與上游 `docxtemplater-image-module-free` 1.1.1 `js/` 之差異僅限:CommonJS→ES module、移除 pptx 與 xmldom、docx 守門(見 IMG-03)、IMG-02 命名修正(`index.mjs` 之 `getNextImageName` 跳過 zip 內已存在之號,`imgManager.mjs` 未改);其餘一律不改(上游自寫 `isNaN`、`_typeof`、rId 正則等維持原樣,與上游可逐行比對) | `test/unit-dep.test.mjs`(pptx 路徑已刪除案);上游差異清單見 `盤點`欄 | 已套 |
| IMG-02 | 插圖輸出契約(升版前後不得改變):模板 `[[%key]]` 行內圖、`[[%%key]]` 置中圖(整段);`getImage(tagValue, tagName)` 以 `tagValue` 為檔案路徑讀入;`getSize` 依 `opt.widthMaxDef`/`heightMaxDef`(預設 1000)與 `opt.kpWidthMax[key]`/`kpHeightMax[key]`(取值規則見 INP-03、INP-04),寬或高超過上限時按比例縮放(`ratio=min(widthMax/w,heightMax/h)`),否則維持原尺寸;EMU＝`round(px*9525)`;空值(`''`/null/undefined/缺鍵)不產生圖;新圖關聯 Id＝該 rels 內現有最大 `rIdN` + 1;圖檔存為 `word/media/image_generated_N.png`(**副檔名一律 png,即使內容為 JPEG**,上游行為,維持;**N 自 1 起遞增並跳過 zip 內已存在之 `image_generated_N.png`**,以本工具之輸出再套印時不得出現 `….png(1)` 型檔名與 `image/png(1)` 內容類型);`[Content_Types].xml` 登錄 `png→image/png`;頁首/頁尾等無獨立 rels 之 part 另建 rels(僅含自己的圖關聯) | `test/unit-image.test.mjs`(語意斷言 14 案 + golden 1 案);golden＝`test/unit-image.golden.json`(修改前實作之輸出摘要);`test/unit-input.test.mjs`〈以本函數之輸出再套印時〉2 案(連續既有號 `_1~_7`;不連續既有號 `_1`、`_3`) | 已套 |
| IMG-03 | 非 docx 模板(pptx 等)明確拒絕:`optionsTransformer` 於 `docxtemplater.fileType !== 'docx'` 時拋 `ImageModule only supports docx templates, got fileType: <型別>`,`wtd()` 隨之 reject 且不寫出檔案(不得悄悄改走 docx 路徑產出壞檔) | `test/unit-image.test.mjs`(pptx 被明確拒絕案) | 已套 |
| LIC-01 | 納入之第三方程式須保留授權聲明:`src/imageModule/*.mjs` 檔頭註明來源(`index.mjs` 載原作者 Edgar HIPP、Dk Saha 與 MIT 聲明及修改清單),根目錄 `LICENSE` 附第三方段落與 MIT 全文(上游為 MIT/GPLv3 雙授權,本套件採 MIT) | `test/unit-dep.test.mjs`(授權案) | 已套 |
| INP-01 | 必須參數 `fpTmp`、`fpOut` 以 wsemi `chkPath` 檢查(非空字串、不含 NUL),於**任何讀寫之前**拒絕,訊息 `invalid fpTmp: must …`／`invalid fpOut: must …`;不得把數字交給 `fs` 當檔案描述符(fd),`Buffer`、`URL` 路徑亦拒收 | `test/unit-input.test.mjs`〈fpTmp、fpOut必須參數〉(21 案) | 已套 |
| INP-02 | 圖鍵之值須為圖檔路徑字串:`getImage` 以 `chkPath(tagValue, 'kpData.<鍵>')` 檢查;**非字串且非 undefined/null 之值**(物件、陣列——上游視為 async resolve 之預解析結果 `{ rId, sizePixel }`,本套件不走該路徑;以及上游一律不經 `getImage` 即不產生圖之假值 `0`、`-0`、`NaN`、`false`、`0n`)於 `WTmperDocx` 內包裝圖模組之 `render` 先拒絕,訊息同為 `invalid kpData.<鍵>: must be a non-empty string`;空值(`''`/null/undefined/缺鍵)不產生圖(IMG-02,不變);函數值由 `getValue` 執行,**只取一次**(包裝取值後以 `{ getValue: () => v }` 取代 `options.scopeManager` 交給上游 `render`,上游 `render` 只用 `options.scopeManager.getValue` 與 `options.filePath`) | `test/unit-input.test.mjs`〈圖鍵之值〉(5 案) | 已套 |
| INP-03 | 尺寸上限 `opt.widthMaxDef`、`heightMaxDef`、`kpWidthMax[鍵]`、`kpHeightMax[鍵]` 以 `getOptReader` 之 `rd.num(…, { gt: 0 })` 讀取:須為大於 0 之有效數字(數字字串亦可),0、負數、`'0x10'`、`Infinity`、`NaN` 等視為未給(依跨套件規格〈輸入參數之檢測機制〉K3、V5:非預期之輸入視為未給;`Infinity` 非有效數字,不作「不限」);`kpWidthMax[鍵]` 無效取 `widthMaxDef`,`kpHeightMax[鍵]` 無效取 `heightMaxDef`,兩者無效取 1000;`opt`、`kpWidthMax`、`kpHeightMax` 須為一般物件(`isPlainObj`)且只讀自有屬性,否則視為未給;`opt.debug === true` 時經 `opt.funLog`(未給用 `console.warn`)提示;`kpWidthMax[鍵]`、`kpHeightMax[鍵]` 之無效值(給了而不合,null 視為未給不提示)因內層讀取器之 `debug` 取自該物件自身,改由外層 `rd.warn('kpWidthMax' 或 'kpHeightMax', 'an object whose values are numbers greater than 0', 'opt.widthMaxDef' 或 'opt.heightMaxDef')` 提示,訊息只含程式常數(不含圖鍵與輸入值),每個行程每則一次 | `test/unit-input.test.mjs`〈尺寸上限須大於0之有效數字〉(11 案,含 0.8px 之小值、高圖之預設高度上限與圖鍵內之無效值提示) | 已套 |
| INP-04 | `kpWidthMax`、`kpHeightMax` 之鍵為模板圖鍵(`part.value`)之**完整字串**,不當成路徑(`[[%a.b]]` 取 `kpWidthMax['a.b']`;docxtemplater 預設解析器亦把 `a.b` 當 `kpData['a.b']` 之字面鍵);巢狀 `{ a: { b: 300 } }` 不讀 | `test/unit-input.test.mjs`〈kpWidthMax、kpHeightMax之鍵為圖鍵完整字串〉(3 案,含圖鍵名為 `debug`、`funLog` 時仍為寬度上限) | 已套 |
| INP-05 | 文字鍵缺值(缺鍵、`undefined`、`null`)reject,訊息 `invalid kpData.<鍵>: must be provided (not undefined or null, use an empty string for blank)`,不寫出檔案;以 docxtemplater 之 `nullGetter` 實作:`part.module` 有值者(迴圈 `[[#k]]`、圖模組 `[[%k]]` 等)維持預設之 `''`(迴圈缺鍵＝不迭代、圖鍵缺鍵＝不產生圖);`''`、`0`、`false` 為合法值;訊息內之鍵名取自模板標籤,其中控制字元(小於 32 與 127)換成 `?`、至多取 64 字元(避免模板內之字元污染日誌或造成過長訊息)。**處置之取捨與「範本刻意選填」之判定方式**(缺鍵之處置有三:甲 reject、乙 輸出空字串、丙 維持輸出字面 `undefined`;依「預設拒絕、遇歧義收嚴」採甲,但範本若有刻意之選填欄位則改採乙):以證據判定——①本倉內全部範本(`test/tmp.docx`、夾具模板)與全部既有測試對每個文字鍵皆給值,刻意留空者只有圖鍵 `missing: ''`(屬 IMG-02,不受影響);②README、JSDoc 無「文字鍵可省略」之說明;③無已知之自有套件使用端依賴缺鍵之輸出(2026-12-05 查證);④本套件無法於模板內宣告選填,使用端要空白可給 `''`。四項皆不支持「刻意選填」,故採甲;日後出現刻意選填之使用端時,以 issue 提出,再議乙(如新增選項),不回復輸出字面 `undefined` | `test/unit-input.test.mjs`〈文字鍵缺值〉(6 案,含鍵名之控制字元與長度處理) | 已套 |
| TST-01 | 圖片測試之夾具與摘要工具集中於 `test/tools/imageFixture.mjs`(產圖、產多欄位模板、摘要 docx);測試臨時檔放 `test/_tmp/image/`、`test/_tmp/input/` 並由測試 `after` 刪除;不使用 `./tmp/` | 目視/Grep:`test/` 內無 `./tmp` | 已套 |

## 盤點指令

- DEP-01:`npm ls xmldom`(期望 `(empty)`);Grep `xmldom|docxtemplater-image-module-free` 於 `src/`、`package.json`、`package-lock.json`(`src/imageModule/` 檔頭註解與 `LICENSE` 之文字說明可出現,模組指定符不可).
- IMG-01 上游差異:`npm pack docxtemplater-image-module-free@1.1.1 --pack-destination <暫存夾>` 解開後,以 `git diff --no-index <上游>/js/<檔>.js src/imageModule/<檔>.mjs` 逐檔比對;2026-10-30 之差異僅:檔頭、`require`→`import`/`module.exports`→`export default`、`getInnerPptx`/`getRenderedPartPptx`/`getPptxImageXml` 刪除、`ImgManager` 去 `fileType` 參數(`ppt`/`../media` 分支刪除)、`optionsTransformer` 加守門;2026-12-07 增:`index.mjs` 之 `getNextImageName` 加一個 `while` 迴圈(跳過 zip 內已存在之 `word/media/image_generated_N.png`,函式內增 6 行含 2 行註解),檔頭修改清單同步新增一條(2 行).
- IMG-02:輸出等價以「同一模板分別以修改前/後實作套印,逐一比對 zip 內全部項目之 sha256」證明(2026-10-30 run01:4 個情境,全部項目相同;整檔 byte 不同僅因 zip 項目時間戳;2026-12-07:12 個情境對拍,以名稱清單加各項目解壓後 sha256 比對,另含輸出資料夾之檔案清單,全部相同,且與 `test/report_ans.docx` 逐項相同).
- INP-01～INP-05:Grep `chkPath|getOptReader|nullGetter|isPlainObj` 於 `src/WTmperDocx.mjs`(期望:`fpTmp`、`fpOut`、`getImage` 三處 `chkPath`,四個尺寸鍵經 `rd.num`,`nullGetter` 一處);Grep `lodash-es|isnum|cdbl` 於 `src/WTmperDocx.mjs` 期望無(尺寸之讀取不得退回路徑式 `get`);`npx mocha --no-parallel test/unit-input.test.mjs --timeout 180000`.

## 已知限制

- 圖片副檔名固定 `.png`(內容為 JPEG 亦然),Word 仍能顯示,但屬上游行為,未修.
- `src/imageModule/` 為上游 babel 編譯產物之 ESM 化,保留其樣式(tab、分號、`_createClass`),以 `/* eslint-disable */` 排除專案 lint,目的是與上游可逐行比對;不為「好看」而改寫.
- `DocUtils.convertPixelsToEmus` 掛在 docxtemplater 共用之 `DocUtils` 物件上(上游副作用,維持).

## 破壞性變更紀錄

- 2026-12-07(待發布,`package.json` version 由主控決定;使用端須留意者見 README〈Breaking changes〉〈After 1.0.81〉):
  1. 文字鍵缺鍵、`undefined`、`null` 由輸出字面 `undefined` 改為 reject(INP-05);要空白給 `''`.
  2. `fpTmp`、`fpOut` 須為非空字串(INP-01);數字(原被當 fd,`fpOut = 1` 寫到 stdout 而成功)、`Buffer`、`URL` 改為 reject.
  3. 圖鍵之值為數字(含 `0`、`NaN`)、布林(含 `false`)、物件、陣列改為 reject(INP-02);原為讀 fd、難解之 `TypeError`,或(`0`、`NaN`、`false`、`{ rId, sizePixel }` 形狀)靜默不產生圖或產生指向既有關聯之壞圖.
  4. 尺寸上限須大於 0(INP-03):`0`、負數原得 0 或負尺寸,`'0x10'` 原被讀為 16,`Infinity` 原等同不限(現取 1000);皆改為視為未給;`opt` 與 `kpWidthMax`、`kpHeightMax` 須為一般物件(類別實例、陣列、`Map` 原可讀其屬性,現視為未給).
  5. `kpWidthMax`、`kpHeightMax` 之鍵取完整字串(INP-04):巢狀 `{ a: { b: 300 } }` 原可被 `[[%a.b]]` 以路徑讀到,現不讀;`kpWidthMax['a.b']` 原讀不到,現可.
  6. 以本工具輸出再套印時,新圖檔名跳過模板內已被占用之號(原為 `image_generated_1.png(1)` 且內容類型登錄 `image/png(1)`,IMG-02).
  合法輸入之套印結果不變(12 情境對拍相同、既有 golden 與 `test/report_ans.docx` 相同).

- 2026-10-30(待發布,`package.json` version 由主控決定):圖片模組由 npm 套件改為內建,pptx 路徑刪除.本套件原即只套印 docx(`WTmperDocx` 之 JSDoc、README 皆為 docx),此前傳入 pptx 模板雖可能跑出結果,但從未是支援用法;現改為明確 reject.使用端 API(`wtd(kpData, fpTmp, fpOut, opt)`、`[[%key]]` 語法、`getImage`/`getSize` 行為)不變.
