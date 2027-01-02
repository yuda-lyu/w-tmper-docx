# 狀態(現況)

本檔記載當前已開發功能之最新狀態:各功能做到哪裡、對應之規則帳本條目(`sgud/rule/rulebook.md`)與測試檔、已知缺口與待辦、最近一次驗證或發布之版本.只記現況,過程寫入 `sgud/exp/experience.md`.

## 功能

| 功能 | 做到哪裡 | 規則帳本 | 測試檔 |
|---|---|---|---|
| 文字取代 `[[key]]`(含中文、換行 `\n`、迴圈 `[[#k]]…[[/k]]`) | 已完成;委由 docxtemplater(`paragraphLoop`、`linebreaks`、定界符 `[[ ]]`);文字鍵缺鍵、`undefined`、`null` 一律 reject(2026-12-07 起,原為輸出字面 `undefined`) | INP-05、INP-09 | `test/replace.test.mjs`(僅比輸出檔大小)、`test/unit-image.test.mjs`(文字欄位取代案)、`test/unit-input.test.mjs`(文字鍵缺值 6 案)、`test/unit-check.test.mjs`(kpData 之讀取) |
| 圖片取代 `[[%key]]`、`[[%%key]]` | 已完成;圖片模組內建於 `src/imageModule/`(2026-10-30 起,原為 npm 套件 `docxtemplater-image-module-free`),只支援 docx;圖鍵之值須為路徑字串,物件、陣列、數字(含 0、NaN)、布林(含 false)reject,函數值每個標籤出現處只取一次;以本工具輸出再套印時圖檔命名跳過既有之號;置中圖整段取代、同段另有內容者 reject,圖關聯依 part 之位置存放,寬高非大於 0 者 reject,多圖時不逐張重掃關聯檔(晚於 1.0.101);同段是否另有內容以允許清單判定,有無值皆同(晚於 1.0.102),以字元參照寫成之空白亦視為空白;整份文件之圖形編號不重複,含迴圈複製之模板圖形;與圖同夾之 part 其圖關聯為檔名本身(晚於 1.0.103) | IMG-01～IMG-08、INP-02 | `test/unit-image.test.mjs`(15 案)、`test/replace.test.mjs`、`test/unit-input.test.mjs`(圖鍵之值 5 案、再套印 2 案)、`test/unit-output.test.mjs`(關聯檔 11 案、尺寸 8 案、置中圖 42 案、非同步套印 2 案、關聯編號 1 案、圖形編號 11 案) |
| 圖寬高上限 `widthMaxDef`/`heightMaxDef`/`kpWidthMax`/`kpHeightMax` | 已完成(`src/WTmperDocx.mjs` 之 `getSize`);2026-12-07 起須大於 0,無效取預設,鍵取完整字串;兩表於入口逐鍵讀出,`opt.debug` 時無效值與 `opt` 未宣告之鍵皆提示(晚於 1.0.101) | IMG-02、INP-03、INP-04、INP-08 | `test/unit-image.test.mjs`、`test/unit-input.test.mjs`(尺寸上限 11 案、鍵為完整字串 3 案)、`test/unit-check.test.mjs`(尺寸表 5 案、無法列舉鍵 2 案、未宣告鍵 2 案) |
| 入口檢查 `kpData`、`fpTmp`、`fpOut` | 已完成:路徑為非空字串、不含 NUL,先於任何讀寫;`kpData` 須為一般物件,`fpOut` 於入口轉絕對路徑並拒絕 Windows 上不能使用之名稱,被拒之值為 Promise 者不留下未處理之拒絕(晚於 1.0.101);指資料夾之 `fpOut` 拒絕(晚於 1.0.102);`fpOut` 之 `..` 於 Linux、macOS 依系統解析,被拒之值只有 `then` 者不啟動(晚於 1.0.103) | INP-01、INP-06、INP-07 | `test/unit-input.test.mjs`(21 案)、`test/unit-check.test.mjs`(29 案) |
| 讀檔 | 已完成(晚於 1.0.103):模板與圖檔讀取失敗之訊息不含路徑,帶 `code` 與 `cause` | INP-10 | `test/unit-output.test.mjs`(1 案) |
| 寫檔 | 已完成(晚於 1.0.101):原子寫入,失敗時既有輸出檔不變;連結寫入其所指;清不掉之暫存檔附於 `leftovers`(晚於 1.0.103) | OUT-01 | `test/unit-output.test.mjs`(13 案,其中 2 案只在 Linux、macOS 執行) |
| 相依、授權與測試用 docx 屬性之守門 | 已完成 | DEP-01、LIC-01、TST-02 | `test/unit-dep.test.mjs`(7 案) |

## 最近一次驗證

### 2027-01-02(程式為晚於 1.0.103 之內容)

- `npm test` 207 案,Windows 為 204 過、3 略過(檔案之符號連結須有建立權限;連結之後之 `..` 與權限 2 案只在 Linux、macOS 有意義);Linux 容器為 200 過、7 略過(Windows 保留名稱).
- 新舊比對 1,150 組隨機模板與資料:整檔逐位元組相同 284,只有圖形編號不同 829,同訊息拒絕 37,其他不同 0.圖形編號另以 xml 剖析器對照 6,000 份,不符 0;OpenXML 驗證多圖輸出無錯誤(1.0.103 有 2 個編號重複).
- 機械變異檢查(改動行)232 個:殺 227(含補案後轉殺 1)、等價 5、逾時 0.
- 未以 Word 開啟;macOS 未執行.

### fc1928(2026-12-31,程式為晚於 1.0.102 之內容)

- `npm test` 185 案,184 過、1 略過(檔案之符號連結,須有建立權限之環境才執行).機械變異檢查(改動行)96 個變異:殺 95(含補案後轉殺 8)、等價 1、逾時 0.
- `test/` 之全部範本與 w-md2docx 內附範本各實際套印一次,無一因允許清單轉為拒絕.標籤所在段落有追蹤之格式變更(其內另有成對之 `w:rPr`、`w:pPr`)或標籤本身為追蹤插入者,新舊版皆可套印.

### 2026-12-29

- 2026-12-29(程式為晚於 1.0.101 之內容):`npm test` 167 案,166 過、1 略過(檔案之符號連結,須有建立權限之環境才執行).
- 有效輸入之輸出:60 組隨機模板與資料新舊逐 zip 項目相同,`test/report_ans.docx` 15 項目相同.
- 變異檢查:改動行 273 個變異,266 個被測試攔下,其餘 7 個為等價.
- 打包為 UMD 後套印結果相同;文件可產生.
- 2026-12-29 主控以本機 Word 開啟新舊兩版之輸出(置中圖於本文、迴圈、表格內,行內圖,`word/header_1.xml` 頁首圖)並逐圖比對:新版頁首圖正常顯示(1.0.101 為破圖),置中圖下方不再多一個空白段落.`docxtemplater` 下限提高為 `^3.71.3`(INP-05 以此版驗證).

## 已知缺口與待辦

- 主文件不是 `word/document.xml` 之模板(如 `word/document2.xml`),其頁首、頁尾等無關聯檔而含圖片時 reject(`Could not copy from empty relsdoc`):`imgManager.mjs` 之 `createEmptyRelsDoc` 固定以 `word/_rels/document.xml.rels` 為底;屬既有限制,不會產出錯誤之檔.
- `[[%key]]` 與文字在同一個 `w:t` 內時,該文字會被圖片取代而消失(README 已載明須單獨成段;置中圖則已改為 reject).
- `test/replace.test.mjs` 只比對輸出檔大小(弱斷言,屬現狀指紋);語意斷言由 `unit-image.test.mjs` 補強,未改動該檔.
- `test/replace.test.mjs` 會覆寫 git 追蹤中之 `test/report.docx`(zip 時間戳不同),跑完測試後該檔會呈修改狀態,屬既有行為.
- `dist/` 與 `docs/` 不手動重建(發布流程自動產製).
