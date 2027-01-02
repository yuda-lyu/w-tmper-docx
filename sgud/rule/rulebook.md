# 規則帳本

本檔為套件設計與開發階段之規則帳本(藍圖),為要求程式碼須長成什麼樣,或由規格產出之測試(項目/說明/流程)有哪些,包含軸、單一擁有者、已知限制、破壞性變更紀錄,以及對應是哪些測試檔案或指令等,由agent自行編列、擴充與維護.當前已做到哪些記於`sgud/state/state.md`.過長時依類型拆為`rulebook_<類型>.md`,本檔只留索引.

> 狀態欄:已套＝程式與測試皆到位;未做/部分須寫明缺什麼.測試一律 `npm test`(= `mocha --parallel "test/*.test.mjs"`),單檔自行以 `npx mocha --no-parallel <檔> --timeout 180000` 執行;本套件無瀏覽器 e2e,故無「改動範圍 → e2e 檔」對照,改到 `src/` 即跑全部 unit(約 1 秒).

## 規則總表

| 編號 | 規則(程式碼須長成什麼樣) | 測試/驗證 | 狀態 |
|---|---|---|---|
| DEP-01 | 套件不依賴 `xmldom`(已棄用,多數漏洞無修補版)與 npm 套件 `docxtemplater-image-module-free`:`package.json`、`package-lock.json`、已安裝之 `node_modules` 與 `src/` 皆不得出現(`@xmldom/xmldom` 為 docxtemplater 自有相依,不在此限) | `test/unit-dep.test.mjs`(前 4 案);`npm ls xmldom` 須為 `(empty)` | 已套 |
| IMG-01 | 圖片模組以 MIT 授權之程式納入 `src/imageModule/`(4 檔:`index.mjs`、`imgManager.mjs`、`templates.mjs`、`docUtils.mjs`),**只支援 docx**,pptx 路徑已刪除;保留之程式與上游 `docxtemplater-image-module-free` 1.1.1 `js/` 之差異僅限:CommonJS→ES module、移除 pptx 與 xmldom、docx 守門(見 IMG-03)、IMG-02 命名修正(`index.mjs` 之 `getNextImageName` 跳過 zip 內已存在之號)、IMG-04 關聯檔位置與 IMG-07 編號(`imgManager.mjs`;`index.mjs` 每個 xml 檔共用一個管理器)、IMG-06 置中圖(`index.mjs` 之 `parse`、`postparse`、`render`);圖形編號(IMG-08)不在圖片模組內處理,範本之固定編號照上游;差異逐項寫於檔頭,其餘一律不改(上游自寫 `isNaN`、`_typeof`、rId 正則等維持原樣,與上游可逐行比對) | `test/unit-dep.test.mjs`(pptx 路徑已刪除案);上游差異清單見 `盤點`欄 | 已套 |
| IMG-02 | 插圖輸出契約(升版前後不得改變):模板 `[[%key]]` 行內圖、`[[%%key]]` 置中圖(整段,見 IMG-06);`getImage(tagValue, tagName)` 以 `tagValue` 為檔案路徑讀入;`getSize` 依 `opt.widthMaxDef`/`heightMaxDef`(預設 1000)與 `opt.kpWidthMax[key]`/`kpHeightMax[key]`(取值規則見 INP-03、INP-04),寬或高超過上限時按比例縮放(`ratio=min(widthMax/w,heightMax/h)`),否則維持原尺寸;EMU＝`round(px*9525)`;空值(`''`/null/undefined/缺鍵)不產生圖;新圖關聯 Id＝該 rels 內現有最大 `rIdN` + 1(見 IMG-07);圖檔存為 `word/media/image_generated_N.png`(**副檔名一律 png,即使內容為 JPEG**,上游行為,維持;**N 自 1 起遞增並跳過 zip 內已存在之 `image_generated_N.png`**,以本工具之輸出再套印時不得出現 `….png(1)` 型檔名與 `image/png(1)` 內容類型);`[Content_Types].xml` 登錄 `png→image/png`;頁首/頁尾等無獨立 rels 之 part 另建 rels(僅含自己的圖關聯) | `test/unit-image.test.mjs`(語意斷言 14 案 + golden 1 案);golden＝`test/unit-image.golden.json`(修改前實作之輸出摘要);`test/unit-input.test.mjs`〈以本函數之輸出再套印時〉2 案(連續既有號 `_1~_7`;不連續既有號 `_1`、`_3`) | 已套 |
| IMG-03 | 非 docx 模板(pptx 等)明確拒絕:`optionsTransformer` 於 `docxtemplater.fileType !== 'docx'` 時拋 `ImageModule only supports docx templates, got fileType: <型別>`,`wtd()` 隨之 reject 且不寫出檔案(不得悄悄改走 docx 路徑產出壞檔) | `test/unit-image.test.mjs`(pptx 被明確拒絕案) | 已套 |
| IMG-04 | 圖關聯依 OPC 之位置存放:part `<夾>/<名>.xml` 之關聯檔為 `<夾>/_rels/<名>.xml.rels`(名稱可含 `_`、`-`、`.`、非英數字,夾不限 `word`),圖之 `Target` 為自該夾至 `word/media/` 之相對路徑(`word/` 下為 `media/…`,子夾為 `../media/…`,與圖同夾者為檔名本身,不得以 `/` 開頭:該寫法指套件根);既有關聯檔沿用並保留其原有關聯.上游只取檔名尾端之英數字且夾固定為 `word/_rels`,會寫到他檔或不存在之檔 | `test/unit-output.test.mjs`〈part之關聯檔〉(11 案) | 已套 |
| IMG-05 | 圖片寬高(`image-size` 之結果)須為大於 0 之有限數,否則拒絕 `invalid kpData.<鍵>: must be an image with valid dimensions`,不寫出檔案;`image-size` 自身之拋錯(不支援之格式、內容截斷)照原訊息拒絕,該訊息不含路徑 | `test/unit-output.test.mjs`〈圖片尺寸〉(8 案) | 已套 |
| IMG-06 | `[[%%key]]` 以置中之圖片段落取代標籤所在之**整個** `w:p`(`parse` 給 `expandTo: "w:p"`),輸出不得有位於 `w:r` 內之 `w:p`.同段另有內容或標籤不在段落內(迴圈標籤同段)者拒絕 `invalid fpTmp: must have the centered image tag [[%%<鍵>]] alone in its paragraph`,於剖析模板時判定,故與該鍵有無值無關;迴圈標籤同段而迴圈範圍為整列者,展開後該段只剩置中圖,為有效.空值只移除標籤所在之 `w:t`(段落保留,輸出同 `[[%key]]` 之空值).**是否另有內容以允許清單判定**(`index.mjs` 之 `hasContent`、`emptyElements`),不列舉會遺失者:只有 `w:p`、`w:r`、`w:t`(文字為空白;十進位與十六進位之字元參照先還原,不成立之參照與預定義實體不還原而視為內容)、`w:tab`、`w:ptab`、`w:bookmarkStart`、`w:bookmarkEnd`、`w:permStart`、`w:permEnd`、`w:lastRenderedPageBreak`、`w:proofErr`、`w:ins`(只指外殼,其內照常判定)、`w:pPr` 與 `w:rPr` 之內容(`w:sectPr` 除外;格式之修訂 `w:pPrChange`、`w:rPrChange` 其內另有一層同名元素,以層數計至外層結束)、xml 註解與處理指令不算內容;其餘任何元素(超連結、欄位、刪除之修訂、註解、內容控制項、換行、符號、圖片等,含日後新增者)皆算.非同步套印(`resolve`)之空值交由 `render` 處理,兩者同一結果 | `test/unit-output.test.mjs`〈置中圖[[%%key]]〉(42 案;各拒絕案以有值、`''`、`null`、未給四種各驗)、〈圖片模組之非同步套印〉(2 案) | 已套 |
| IMG-07 | 圖數多時不得逐張重掃關聯檔:每個 xml 檔共用一個 `ImgManager`(`index.mjs` 之 `getImgManager`,`render` 與 `resolve` 皆經此),其 `Relationships` 元素與最大編號只查一次,其後遞增;編號與內容同 IMG-02 | `test/unit-output.test.mjs`〈多圖之關聯編號〉(查找次數不隨圖數增加) | 已套 |
| IMG-08 | 產出之文件內全部 `wp:docPr` 之 `id` 為 1 至 2147483647 之整數且整份文件(全部 xml 部件)不重複.於套印完成後由 `src/fixDocPrIds.mjs` 一次處理,不在圖片模組內配號:迴圈會複製模板自己之圖形,只管圖片模組之圖仍會重複.依部件於 zip 內之順序,第一次出現者不變,已出現過或不合範圍者(`0`、負數、非十進位數字、逾上限)改為最小之未使用號;須先看完全部部件才配號.以命名空間(Transitional、Strict)判定而不以前綴 `wp` 判定(前綴於該部件任一處宣告為該命名空間即算;完全未宣告之 `wp` 亦算),註解、CDATA、處理指令內之同樣字樣不算;沒有 `id` 屬性者不補.只改該屬性值,其餘位元組不變.正則對不成立之 xml(未結束之標籤、註解等)須為線性,不得自每個起點重複掃至結尾(模板可能來自使用者上傳) | `test/unit-output.test.mjs`〈圖形編號〉(11 案) | 已套 |
| LIC-01 | 納入之第三方程式須保留授權聲明:`src/imageModule/*.mjs` 檔頭註明來源(`index.mjs` 載原作者 Edgar HIPP、Dk Saha 與 MIT 聲明及修改清單),根目錄 `LICENSE` 附第三方段落與 MIT 全文(上游為 MIT/GPLv3 雙授權,本套件採 MIT) | `test/unit-dep.test.mjs`(授權案) | 已套 |
| INP-01 | 必須參數 `fpTmp`、`fpOut` 以 wsemi `chkPath` 檢查(非空字串、不含 NUL),於**任何讀寫之前**拒絕,訊息 `invalid fpTmp: must …`／`invalid fpOut: must …`;不得把數字交給 `fs` 當檔案描述符(fd),`Buffer`、`URL` 路徑亦拒收.`fpOut` 以原值判定是否指資料夾(`isFdPath`:以分隔字元結尾,或末段為 `.`、`..`),是者拒絕 `invalid fpOut: must be a file path`;不用 `chkPath` 之 `file`,因其另拒收 `NUL.docx` 等帶副檔名者.其後於入口以 wsemi `fsGetAbsPath` 轉為絕對路徑(不用 `path.resolve`:它依字面消去 `..`,於 Linux、macOS 之 `連結/..` 會指到另一個資料夾),再以 `chkPath(…, { winName: true })` 於讀取模板前拒絕 Windows 上其他程式無法開啟或刪除之名稱(不帶副檔名之保留名稱、以點或空白結尾者;`NUL.docx` 等帶副檔名者放行) | `test/unit-input.test.mjs`〈fpTmp、fpOut必須參數〉(21 案);`test/unit-check.test.mjs`〈fpOut於入口解析與檢查〉(10 案) | 已套 |
| INP-02 | 圖鍵之值須為圖檔路徑字串:`getImage` 以 `chkPath(tagValue, 'kpData.<鍵>')` 檢查;**非字串且非 undefined/null 之值**(物件、陣列——上游視為 async resolve 之預解析結果 `{ rId, sizePixel }`,本套件不走該路徑;以及上游一律不經 `getImage` 即不產生圖之假值 `0`、`-0`、`NaN`、`false`、`0n`)於 `WTmperDocx` 內包裝圖模組之 `render` 先拒絕,訊息同為 `invalid kpData.<鍵>: must be a non-empty string`;空值(`''`/null/undefined/缺鍵)不產生圖(IMG-02,不變);函數值由 `getValue` 執行,**每個標籤出現處(含迴圈之每一列)只取一次**(包裝取值後以 `{ getValue: () => v }` 取代 `options.scopeManager` 交給上游 `render`,上游 `render` 只用 `options.scopeManager.getValue` 與 `options.filePath`) | `test/unit-input.test.mjs`〈圖鍵之值〉(5 案);`test/unit-check.test.mjs`〈kpData之讀取〉(呼叫次數) | 已套 |
| INP-03 | 尺寸上限 `opt.widthMaxDef`、`heightMaxDef`、`kpWidthMax[鍵]`、`kpHeightMax[鍵]` 以 `getOptReader` 之 `rd.num(…, { gt: 0 })` 讀取:須為大於 0 之有效數字(數字字串亦可),0、負數、`'0x10'`、`Infinity`、`NaN` 等視為未給(依跨套件規格〈輸入參數之檢測機制〉K3、V5:非預期之輸入視為未給;`Infinity` 非有效數字,不作「不限」);`kpWidthMax[鍵]` 無效取 `widthMaxDef`,`kpHeightMax[鍵]` 無效取 `heightMaxDef`,兩者無效取 1000;`opt`、`kpWidthMax`、`kpHeightMax` 須為一般物件(`isPlainObj`)且只讀自有屬性,否則視為未給;`opt.debug === true` 時經 `opt.funLog`(未給用 `console.warn`)提示;`kpWidthMax`、`kpHeightMax` 於入口由 `readSizes` 逐鍵讀成 `Map`(各鍵只讀一次,其後改寫不影響本次;讀取拋錯之鍵視為無效,無法列舉鍵者視為空表),內層讀取器給 `{ nested: true }`,表內名為 `debug`、`funLog` 之鍵為圖鍵而非提示之開關與出口;無效值(給了而不合,null 視為未給不提示)不論該圖是否輸出,皆由外層 `rd.warn('kpWidthMax' 或 'kpHeightMax', 'an object whose values are numbers greater than 0', 'opt.widthMaxDef' 或 'opt.heightMaxDef')` 提示,訊息只含程式常數(不含圖鍵與輸入值),每個行程每則一次 | `test/unit-input.test.mjs`〈尺寸上限須大於0之有效數字〉(11 案,含 0.8px 之小值、高圖之預設高度上限與圖鍵內之無效值提示);`test/unit-check.test.mjs`〈kpWidthMax、kpHeightMax於入口逐鍵讀出〉(5 案) | 已套 |
| INP-04 | `kpWidthMax`、`kpHeightMax` 之鍵為模板圖鍵(`part.value`)之**完整字串**,不當成路徑(`[[%a.b]]` 取 `kpWidthMax['a.b']`;docxtemplater 預設解析器亦把 `a.b` 當 `kpData['a.b']` 之字面鍵);巢狀 `{ a: { b: 300 } }` 不讀 | `test/unit-input.test.mjs`〈kpWidthMax、kpHeightMax之鍵為圖鍵完整字串〉(3 案,含圖鍵名為 `debug`、`funLog` 時仍為寬度上限) | 已套 |
| INP-05 | 文字鍵缺值(缺鍵、`undefined`、`null`)reject,訊息 `invalid kpData.<鍵>: must be provided (not undefined or null, use an empty string for blank)`,不寫出檔案;以 docxtemplater 之 `nullGetter` 實作:`part.module` 有值者(迴圈 `[[#k]]`、圖模組 `[[%k]]` 等)維持預設之 `''`(迴圈缺鍵＝不迭代、圖鍵缺鍵＝不產生圖);`''`、`0`、`false` 為合法值;訊息內之鍵名取自模板標籤,一律經 `cleanKey`:以 wsemi `maskDiagCtrl` 把控制字元(含 C1)、零寬與方向控制字元、行與段分隔字元換成 `?`,再以 `strTruncate` 至多取 64 字元且不切開代理對(IMG-05、IMG-06、INP-10 之訊息同用;`chkPath` 之訊息由其自行處理,結果相同).只認資料自有之鍵:未給之 `toString`、`constructor` 等名稱視為缺鍵(docxtemplater 3.71.3 之預設解析器即如此,本套件不另給 `parser`)。**處置之取捨與「範本刻意選填」之判定方式**(缺鍵之處置有三:甲 reject、乙 輸出空字串、丙 維持輸出字面 `undefined`;依「預設拒絕、遇歧義收嚴」採甲,但範本若有刻意之選填欄位則改採乙):以證據判定——①本倉內全部範本(`test/tmp.docx`、夾具模板)與全部既有測試對每個文字鍵皆給值,刻意留空者只有圖鍵 `missing: ''`(屬 IMG-02,不受影響);②README、JSDoc 無「文字鍵可省略」之說明;③無已知之自有套件使用端依賴缺鍵之輸出(2026-12-05 查證);④本套件無法於模板內宣告選填,使用端要空白可給 `''`。四項皆不支持「刻意選填」,故採甲;日後出現刻意選填之使用端時,以 issue 提出,再議乙(如新增選項),不回復輸出字面 `undefined` | `test/unit-input.test.mjs`〈文字鍵缺值〉(6 案,含鍵名之控制字元、不可見字元與長度處理);`test/unit-check.test.mjs`〈kpData之讀取〉(繼承之鍵名 5 案、代理對 1 案) | 已套 |
| INP-06 | `kpData` 須為一般物件(`isPlainObj`:原型為 `Object.prototype` 或 `null`),否則先於讀取任何檔案拒絕 `invalid kpData: must be an object`;類別實例一律拒(README 無此用法) | `test/unit-check.test.mjs`〈kpData須為一般物件〉(11 案) | 已套 |
| INP-07 | 因輸入值無效而拒絕之站點一律經 `rejectValue(值, 訊息)`:該值為 Promise 時先以 wsemi `pm2resolve` 收下再拋錯,不留下未處理之拒絕;只有 `then` 之物件(如資料庫之查詢建構器)不呼叫其 `then`,否則會啟動該查詢.不自寫 `Promise.resolve(v).catch(…)`.站點:`kpData`、`fpTmp`、`fpOut`、圖鍵之值.刻意不套:未讀到之鍵(不走訪 `kpData`)、文字鍵(不拒絕,照輸出其字串)、`opt` 內之值(視為未給而不拒絕),其 Promise 仍由呼叫端處理 | `test/unit-check.test.mjs`〈因輸入值無效而reject時…〉(8 案,以子行程計未處理之拒絕) | 已套 |
| INP-08 | `opt` 含未宣告之鍵(如拼錯)而 `opt.debug === true` 時提示一次,不含值:鍵名為英數字與底線組成之短名(不以數字起首,至多 32 字元)者列出鍵名,其餘只提示有未宣告之鍵(`getOptReader` 之規則,避免把使用者資料寫入日誌);用 `getOptReader` 之 `known`,與其他自有套件一致(2026-12-29 主控定;`debug`、`funLog` 由其自動視為宣告過).新增 `opt` 之鍵時須同步加入 `known` | `test/unit-check.test.mjs`〈opt之未宣告鍵〉(2 案) | 已套 |
| INP-09 | 讀取模板、套印與寫檔於呼叫當下同步完成;`opt` 於入口讀取一次,`kpData` 不複製而於套印至該標籤時讀取(README 寫明其內之函數不要改動 `kpData`);不得暫時替換 `console.warn`(以 `tmer.render(kpData)` 給資料,不經已棄用之 `setData`) | `test/unit-check.test.mjs`〈kpData之讀取〉(同步完成、讀取時點、console.warn 各 1 案) | 已套 |
| INP-10 | 模板與圖檔一律經 `readFile(路徑, 名稱)` 讀入:失敗時拒絕 `failed to read fpTmp: …` 或 `failed to read kpData.<鍵>: …`,訊息不含路徑,系統錯誤碼附於 `code`,原錯誤(其訊息含路徑)附於 `cause`,不寫出檔案 | `test/unit-output.test.mjs`〈讀檔失敗〉(1 案,5 種情形) | 已套 |
| OUT-01 | 寫檔經 `writeOut`(wsemi `fsWriteBufferAtomic`,`createParent: false`、`followLink: true`、`name: 'fpOut'`):先完整寫入同資料夾之暫存檔再取代 `fpOut`,任何失敗皆保留既有之 `fpOut` 且不留暫存檔;以 `Error` 拒絕,訊息為 `invalid fpOut: …` 或 `failed to write fpOut: …`(不含路徑),系統錯誤碼附於 `code`,暫存檔清除不了者附於 `leftovers`(沒有殘留時不給此屬性).所在資料夾須可寫;取代後為新檔,Linux、macOS 沿用原檔之讀、寫、執行權限(由 `fsWriteBufferAtomic` 處理).`fpOut` 為連結時寫入其所指(含尚不存在者、多層者),連結保留;與 `fpTmp` 為同一檔者以結果取代模板;硬連結只取代 `fpOut` 這個名稱 | `test/unit-output.test.mjs`〈寫檔〉(13 案;檔案符號連結之案於無權限建立連結之環境略過,連結之後之 `..` 與權限 2 案於 Windows 略過,須另於 Linux 執行) | 已套 |
| TST-01 | 圖片測試之夾具與摘要工具集中於 `test/tools/imageFixture.mjs`(產圖、產多欄位模板、摘要 docx),指定本文與附加 part 之模板及輸出結構之取出集中於 `test/tools/docxFixture.mjs`;測試臨時檔放 `test/_tmp/<案名>/` 並由測試 `after` 刪除;不使用 `./tmp/` | 目視/Grep:`test/` 內無 `./tmp` | 已套 |
| TST-02 | 版控內之 docx 不帶作者與最後修改者(`docProps/core.xml` 之 `dc:creator`、`cp:lastModifiedBy` 為空).以 Word 改過範本者須再清除:只改 `docProps/core.xml` 而其餘部件不變,並重產 `test/report_ans.docx`(`replace.test.mjs` 比對其大小) | `test/unit-dep.test.mjs`(版控內之docx皆不帶作者與最後修改者) | 已套 |

## 盤點指令

- DEP-01:`npm ls xmldom`(期望 `(empty)`);Grep `xmldom|docxtemplater-image-module-free` 於 `src/`、`package.json`、`package-lock.json`(`src/imageModule/` 檔頭註解與 `LICENSE` 之文字說明可出現,模組指定符不可).
- IMG-01 上游差異:`npm pack docxtemplater-image-module-free@1.1.1 --pack-destination <暫存夾>` 解開後,以 `git diff --no-index <上游>/js/<檔>.js src/imageModule/<檔>.mjs` 逐檔比對;2026-10-30 之差異僅:檔頭、`require`→`import`/`module.exports`→`export default`、`getInnerPptx`/`getRenderedPartPptx`/`getPptxImageXml` 刪除、`ImgManager` 去 `fileType` 參數(`ppt`/`../media` 分支刪除)、`optionsTransformer` 加守門;2026-12-07 增:`index.mjs` 之 `getNextImageName` 加一個 `while` 迴圈(跳過 zip 內已存在之 `word/media/image_generated_N.png`,函式內增 6 行含 2 行註解),檔頭修改清單同步新增一條(2 行);2026-12-29 增:`imgManager.mjs` 之 `getRelsFileName`、`getRelsFilePath` 改寫,新增 `getMediaPrefix`,建構時查一次 `Relationships` 元素與最大編號;`index.mjs` 之 `%%` 加 `expandTo`,`getInnerDocx` 併入 `postparse` 並加同段內容之判定,`render` 改用共用之管理器與空值段落;皆列於檔頭;2027-01-02 增:`index.mjs` 加 `readCharRefs`(字元參照之還原)並用於 `hasContent`;`imgManager.mjs` 之 `Target` 改以 `path.posix.join` 組成.
- IMG-02:輸出等價以「同一模板分別以修改前/後實作套印,逐一比對 zip 內全部項目之 sha256」證明(2026-10-30 run01:4 個情境,全部項目相同;整檔 byte 不同僅因 zip 項目時間戳;2026-12-07:12 個情境對拍,以名稱清單加各項目解壓後 sha256 比對,另含輸出資料夾之檔案清單,全部相同,且與 `test/report_ans.docx` 逐項相同).自 IMG-08 起,有重複編號之輸出只有 `wp:docPr` 之 `id` 不同,比對時須先排除該屬性.
- IMG-08:Grep `docPr` 於 `src/`(期望:`fixDocPrIds.mjs`,`WTmperDocx.mjs` 之匯入、呼叫與說明,`imageModule/templates.mjs` 之兩個範本).
- INP-01～INP-10:Grep `chkPath\(|rejectValue\(|throw new Error` 於 `src/WTmperDocx.mjs`(期望:`chkPath(` 5 處——`fpTmp`、`fpOut`、`fpOutAbs`、`getImage`、圖鍵非字串;`rejectValue(` 4 處呼叫;`throw new Error` 7 處——`rejectValue` 內、指資料夾之 `fpOut`、保留名稱、`getImage`、圖片尺寸、置中圖、缺鍵,各值皆已確定為字串或不涉及輸入值);另有 `readFile`、`writeOut` 各一處帶 `code` 之拋錯;於同檔 Grep `readFileSync` 期望只在 `readFile` 內 1 處(另 1 處為註解),Grep `path\.resolve|Promise\.resolve` 期望無;`npx mocha --no-parallel test/unit-check.test.mjs --timeout 180000`;Grep `lodash-es|isnum|cdbl` 於 `src/WTmperDocx.mjs` 期望無(尺寸之讀取不得退回路徑式 `get`);`npx mocha --no-parallel test/unit-input.test.mjs --timeout 180000`.

## 已知限制

- 圖片副檔名固定 `.png`(內容為 JPEG 亦然),Word 仍能顯示,但屬上游行為,未修.
- `src/imageModule/` 為上游 babel 編譯產物之 ESM 化,保留其樣式(tab、分號、`_createClass`),以 `/* eslint-disable */` 排除專案 lint,目的是與上游可逐行比對;不為「好看」而改寫.
- `DocUtils.convertPixelsToEmus` 掛在 docxtemplater 共用之 `DocUtils` 物件上(上游副作用,維持).

## 破壞性變更紀錄

- 2027-01-02(晚於 1.0.103;使用端之改法見 README〈After 1.0.103〉):
  1. 模板與圖檔讀取失敗之訊息不含路徑(INP-10);`code` 不變.
  2. Linux、macOS 之 `fpOut` 依系統解析 `..`(INP-01):`連結/..` 之寫出位置改變,`不存在之資料夾/..` 改為拒絕.
  3. 重複或為 0 之 `wp:docPr` 之 `id` 改號(IMG-08).
  其餘有效輸入之套印結果不變(1,150 組隨機模板與資料新舊逐部件比對,只有 `wp:docPr` 之 `id` 不同).

- 2026-12-31(晚於 1.0.102;使用端之改法見 README〈After 1.0.102〉):
  1. `[[%%key]]` 同段有允許清單以外之元素者拒絕(IMG-06),不論該鍵有無值;原只拒絕列舉之元素,其餘靜默遺失.
  2. 指資料夾之 `fpOut` 拒絕(INP-01);原去掉結尾之分隔字元後寫出.

- 2026-12-29(晚於 1.0.101;使用端之改法見 README〈After 1.0.101〉):
  1. `kpData` 非一般物件者拒絕(INP-06);原於無文字標籤之模板照樣輸出.
  2. `[[%%key]]` 同段另有內容者拒絕(IMG-06);原產出 `w:r` 內含 `w:p` 之不合規結構.
  3. 圖片寬高非大於 0 之有限數者拒絕(IMG-05);原輸出 0 或 `NaN` 之尺寸.
  4. `fpOut` 改為原子寫入(OUT-01):失敗訊息改變而 `code` 不變;硬連結之另一名稱不再隨之更新.
  5. Windows 上不能使用之 `fpOut` 名稱拒絕(INP-01).
  6. `kpWidthMax`、`kpHeightMax` 內之 `debug`、`funLog` 只當圖鍵,表於入口讀取一次(INP-03).
  其餘有效輸入之套印結果不變(60 組隨機模板與資料新舊逐項目對拍相同、既有 golden 與 `test/report_ans.docx` 相同).

- 2026-12-07(待發布,`package.json` version 由主控決定;使用端須留意者見 README〈Breaking changes〉〈After 1.0.81〉):
  1. 文字鍵缺鍵、`undefined`、`null` 由輸出字面 `undefined` 改為 reject(INP-05);要空白給 `''`.
  2. `fpTmp`、`fpOut` 須為非空字串(INP-01);數字(原被當 fd,`fpOut = 1` 寫到 stdout 而成功)、`Buffer`、`URL` 改為 reject.
  3. 圖鍵之值為數字(含 `0`、`NaN`)、布林(含 `false`)、物件、陣列改為 reject(INP-02);原為讀 fd、難解之 `TypeError`,或(`0`、`NaN`、`false`、`{ rId, sizePixel }` 形狀)靜默不產生圖或產生指向既有關聯之壞圖.
  4. 尺寸上限須大於 0(INP-03):`0`、負數原得 0 或負尺寸,`'0x10'` 原被讀為 16,`Infinity` 原等同不限(現取 1000);皆改為視為未給;`opt` 與 `kpWidthMax`、`kpHeightMax` 須為一般物件(類別實例、陣列、`Map` 原可讀其屬性,現視為未給).
  5. `kpWidthMax`、`kpHeightMax` 之鍵取完整字串(INP-04):巢狀 `{ a: { b: 300 } }` 原可被 `[[%a.b]]` 以路徑讀到,現不讀;`kpWidthMax['a.b']` 原讀不到,現可.
  6. 以本工具輸出再套印時,新圖檔名跳過模板內已被占用之號(原為 `image_generated_1.png(1)` 且內容類型登錄 `image/png(1)`,IMG-02).
  合法輸入之套印結果不變(12 情境對拍相同、既有 golden 與 `test/report_ans.docx` 相同).

- 2026-10-30(待發布,`package.json` version 由主控決定):圖片模組由 npm 套件改為內建,pptx 路徑刪除.本套件原即只套印 docx(`WTmperDocx` 之 JSDoc、README 皆為 docx),此前傳入 pptx 模板雖可能跑出結果,但從未是支援用法;現改為明確 reject.使用端 API(`wtd(kpData, fpTmp, fpOut, opt)`、`[[%key]]` 語法、`getImage`/`getSize` 行為)不變.
