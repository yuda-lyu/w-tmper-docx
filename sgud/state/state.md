# 狀態(現況)

本檔記載當前已開發功能之最新狀態:各功能做到哪裡、對應之規則帳本條目(`sgud/rule/rulebook.md`)與測試檔、已知缺口與待辦、最近一次驗證或發布之版本.只記現況,過程寫入 `sgud/exp/experience.md`.

## 功能

| 功能 | 做到哪裡 | 規則帳本 | 測試檔 |
|---|---|---|---|
| 文字取代 `[[key]]`(含中文、換行 `\n`、迴圈 `[[#k]]…[[/k]]`) | 已完成;委由 docxtemplater(`paragraphLoop`、`linebreaks`、定界符 `[[ ]]`);文字鍵缺鍵、`undefined`、`null` 一律 reject(2026-12-07 起,原為輸出字面 `undefined`) | INP-05 | `test/replace.test.mjs`(僅比輸出檔大小)、`test/unit-image.test.mjs`(文字欄位取代案)、`test/unit-input.test.mjs`(文字鍵缺值 6 案) |
| 圖片取代 `[[%key]]`、`[[%%key]]` | 已完成;圖片模組內建於 `src/imageModule/`(2026-10-30 起,原為 npm 套件 `docxtemplater-image-module-free`),只支援 docx;圖鍵之值須為路徑字串,物件、陣列、數字(含 0、NaN)、布林(含 false)reject,函數值只取一次(2026-12-07 起);以本工具輸出再套印時圖檔命名跳過既有之號(2026-12-07 起) | IMG-01、IMG-02、IMG-03、INP-02 | `test/unit-image.test.mjs`(15 案)、`test/replace.test.mjs`、`test/unit-input.test.mjs`(圖鍵之值 5 案、再套印 2 案) |
| 圖寬高上限 `widthMaxDef`/`heightMaxDef`/`kpWidthMax`/`kpHeightMax` | 已完成(`src/WTmperDocx.mjs` 之 `getSize`);2026-12-07 起須大於 0,無效取預設,鍵取完整字串,`opt.debug` 時圖鍵內之無效值亦提示 | IMG-02、INP-03、INP-04 | `test/unit-image.test.mjs`、`test/unit-input.test.mjs`(尺寸上限 11 案、鍵為完整字串 3 案) |
| 入口檢查 `fpTmp`、`fpOut` | 已完成(2026-12-07 起):非空字串、不含 NUL,先於任何讀寫;數字不再被當 fd | INP-01 | `test/unit-input.test.mjs`(21 案) |
| 相依與授權守門 | 已完成 | DEP-01、LIC-01 | `test/unit-dep.test.mjs`(6 案) |

## 最近一次驗證

- 2026-10-30 run01(修正輪,對應 Gitea issue #28):`npm ls xmldom` 為 `(empty)`;`npm test` 22 passing(`replace` 1 + `unit-image` 15 + `unit-dep` 6);變異 11 個皆被測試攔下;修改前後套印同一模板(4 情境)zip 內全部項目 sha256 相同.**尚未發布**(發布由主控/使用者處理,`package.json` version 維持 1.0.28).

- 2026-12-07(修正輪,輸入檢查與缺陷修正,INP-01～INP-05、IMG-02 命名):`npm test` 70 passing(`replace` 1 + `unit-image` 15 + `unit-dep` 6 + `unit-input` 48);`unit-input` 起初 40 案對修改前之程式 35 案紅、5 案綠(行為保持案),其後依變異檢測存活項補 3 案(小值 0.8px、預設高度上限、缺鍵訊息之鍵名處理)並擴充 1 案之斷言,再依外審補 5 案(假值圖鍵、函數值只取一次、圖鍵內無效值之除錯提示、圖鍵名為 `debug`/`funLog`、不連續既有號)並強化 1 案之斷言(其中假值、函數值、除錯提示 3 案對外審前之程式為紅);機械式變異檢測首輪 56 個變異 36 殺、18 存活、2 逾時(同步無窮迴圈＝偵測得到),補案後第 2 輪 20 列 16 殺、2 項附等價證據;外審後對最終程式整套重跑(第 3 輪)68 個變異 64 殺、2 項等價(證據對最終程式重跑)、2 項逾時(同步無窮迴圈＝偵測得到)(見經驗檔);發布包解開之目錄、單檔逐一、UMD 打包各驗證一次;合法輸入之輸出與修改前逐項相同(12 情境對拍、golden、`test/report_ans.docx`);本輪尚未發布(version 維持 1.0.81,由主控決定);使用端須留意之行為改變見 README〈Breaking changes〉〈After 1.0.81〉.

## 已知缺口與待辦

- `src/WTmperDocx.mjs` 之 `silenceConsoleWarn` 為既有未使用函式(死碼,依規定只提出不刪);`eslint --ext .mjs src` 因此回報 1 個 `no-unused-vars`.
- `test/replace.test.mjs` 只比對輸出檔大小(弱斷言,屬現狀指紋);語意斷言由 `unit-image.test.mjs` 補強,未改動該檔.
- `test/replace.test.mjs` 會覆寫 git 追蹤中之 `test/report.docx`(zip 時間戳不同),跑完測試後該檔會呈修改狀態,屬既有行為.
- `package-lock.json` 根項目 `version`(1.0.80)落後 `package.json`(1.0.81),屬既有狀況(版本與發布由主控處理),未動.
- `dist/` 與 `docs/` 不手動重建(發布流程自動產製);run01 已另以暫存目錄驗證新程式可被 rollup 打包為 UMD,且打包結果套印與修改前一致.
