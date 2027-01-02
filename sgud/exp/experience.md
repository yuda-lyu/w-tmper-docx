# 累積經驗

本檔為執行工作時特有之累積經驗,留給後續之嘗試、執行與判斷,由agent自行編列、擴充與維護.過長時抽出舊者為`experience_<年月日>.md`,並於本檔註明何時抽出.

## 2026-10-30 納入圖片模組、移除 xmldom(run01)

- **`npm uninstall` 會把鎖檔弄髒**(npm 12.1.0,registry 設為私有 Verdaccio):它刪光全部 `resolved` 欄位(1117 處)並把鎖檔根 `version` 改成 package.json 的值,diff 達千行.處置:不用 npm 產出之鎖檔,改以 HEAD 之鎖檔為底只移除目標套件(用腳本做,並以 `assert.deepStrictEqual` 驗證與 npm 結果「忽略 resolved 與根 version」後完全一致),diff 只剩 20 行.同理 `package.json` 會被補結尾換行,HEAD 原無,手動還原.
- **babel 編譯產物納入 src 時**:`module.exports = function(){…}()` 轉 ESM 須寫 `export default (function(){…})()`,漏括號會被當成函式宣告而語法錯誤.保留上游樣式(tab、分號、`_createClass`)與檔案切分,才能與上游 `git diff --no-index` 逐檔比對出「只差預期修改」.
- **docxtemplater 的 `supportedFileTypes` 會靜默丟棄模組**(`dropUnsupportedFileTypesModules`),不能拿來擋 pptx(會悄悄不處理 `[[%key]]`);改在模組 `optionsTransformer` 拋錯.docxtemplater 於 `compile()` 先決定 `fileType` 再呼叫 `optionsTransformer`,故該處可用 `docxtemplater.fileType`.
- **`DocUtils.convertPixelsToEmus` 是上游掛在 docxtemplater 共用 `DocUtils` 上的副作用**(`docUtils.mjs`),保留之;`import Docxtemplater from 'docxtemplater'` 後取 `Docxtemplater.DocUtils`(CJS 無具名匯出).
- **image-size 2.0.2 讀 JPEG 的最小可解析結構**:`FFD8` + 一個帶長度的 `FFE0`(APP0)段 + `FFC0`(SOF0,含高、寬)+ `FFD9`;只有 `FFD8` 緊接 SOF 會回 `Invalid JPG, no size found`(它以第一段長度定位下一標記).
- **圖片模組一律把圖存成 `image_generated_N.png`**,連 JPEG 內容也是;`N` 為模組實例內遞增、跨 part 共用(頁首先於 document.xml 被處理時,頁首圖為 `_1`).新圖 rId＝該 rels 檔現有最大 `rIdN`+1,故範本含 `rId100` 時圖為 `rId101` 起.
- **頁首無獨立 rels 時**,模組以 `document.xml.rels` 複製後清空關聯另建 `word/_rels/header1.xml.rels`;此分支(`createEmptyRelsDoc`)須由含頁首圖片之範本才會走到,`test/tmp.docx` 不涵蓋,故 `test/tools/imageFixture.mjs` 自建含頁首之模板.
- **「輸出不變」的證明法**:同一模板、同一輸入,舊實作(複製舊 `WTmperDocx.mjs` 與舊模組到 `./tmp/…/old/node_modules/`,使其不受 uninstall 影響)與新實作各套印,逐一比對 zip 內全部項目 sha256;整檔 byte 不同僅因 zip 項目時間戳.固化進測試的是「語意斷言 + 修改前輸出之摘要 golden」,golden 內以來源圖鍵標籤代替壓縮後位元組,避免綁定 zlib 版本.
- **docxtemplater 預設解析器不拆路徑**(2026-12-07,3.71.1):標籤 `[[%a.b]]` 取的是 `kpData['a.b']`(字面鍵),不是 `kpData.a.b`;故 `kpWidthMax`、`kpHeightMax` 亦以標籤全文為鍵,舊寫法 `lodash get(opt, 'kpWidthMax.' + tag)` 會把 `.` 當路徑而讀不到.
- **docxtemplater 之 `nullGetter` 只在三處被呼叫**:文字標籤(`part.module` 為空,預設回字面 `'undefined'`)、迴圈與條件(`part.module` 為 `loop`,預設回 `''`)、rawxml;圖模組之 `render` 自己用 `scopeManager.getValue`,取不到值即回空圖,不經 `nullGetter`.自訂 `nullGetter` 對 `part.module` 有值者須回 `''`,否則迴圈缺鍵(＝不迭代)會被誤拒.
- **圖鍵之值為物件時,上游走 async resolve 之預解析路徑**:`typeof tagValue === 'object'` 即取 `tagValue.rId`、`tagValue.sizePixel`,不呼叫 `getImage`,故給一般物件得到 `Cannot read properties of undefined (reading '0')`.本套件只走同步 `render`,在 `WTmperDocx` 內包裝實例之 `render`(以 `imageModule.parse('%').module` 取得圖模組之 `part.module` 識別字)先拒絕,不改 vendored 之 `render`.
- **`….png(1)` 圖檔名之成因**:`imgManager.addImageRels` 遇同名檔即遞迴加 `(i)`,再以 `/[^.]+\.([^.]+)/` 取副檔名而得 `png(1)`,連 `[Content_Types].xml` 都登錄 `Extension="png(1)"`.根因是 `getNextImageName` 之序號只在模組實例內遞增、不看 zip 內既有檔(模板為本工具之輸出時 `_1` 必撞);修在 `getNextImageName`(IMG-02).
- **對 `mocha` 於非套件根之鏡像夾(無 `package.json`)跑測試**:不用 `npx mocha`(找不到本地 bin 時會去網路取);以絕對路徑 `node <套件根>/node_modules/mocha/bin/mocha.js`,鏡像夾內之 `node_modules` 向上解析到套件根(此處即本套件自身,非他專案).
- **`getOptReader` 之 `rd.num` 讀以標籤名為鍵之物件**(`kpWidthMax`):物件內名為 `debug`、`funLog` 之鍵會被當成除錯設定讀取(僅值恰為 `true` 才生效,而尺寸之有效值為數字,實務上不碰撞);內層讀取器之 `debug` 取自該物件自身而非外層 `opt`,故圖鍵內之無效值**不會**提示(外審發現,初版 README 誤寫為會提示);改由外層讀取器之 `rd.warn(表名, 說明, 預設說明)` 補提示(`readMax`),訊息只含程式常數、每行程每則一次.
- **`test/replace.test.mjs` 會覆寫被追蹤之 `test/report.docx`**,跑完測試要還原該檔內容(不用 git 還原指令時,以 `git show HEAD:test/report.docx` 取出位元組寫回).
- **變異檢測(2026-12-07)之存活項處置**:對本輪改動行跑機械式變異(56 個)首輪 36 殺、18 存活、2 逾時;存活者多在「訊息內鍵名之控制字元與長度處理」、小值(0 與 1 之間)、預設高度上限與除錯提示字串,補 3 案後除 2 項等價外皆殺.等價與逾時之判讀:①圖模組 `render` 包裝內判斷 part 之 `&&` 改 `||` 為等價——docxtemplater 3.71.1 之內建 loop、rawxml、文字 render 模組排在自訂模組之前且先回傳者勝,實際到達包裝者只有 `content`、`tag` 與圖模組之 `placeholder` 三種 part(包裝首行加追蹤即可印出),升版後模組順序若變須重驗;②`nullGetter` 對 `part.module` 有值者回 `''` 或 `undefined` 輸出相同(`scope-manager` 之 `loopOverValue` 先以 `isValueFalsy` 判,rawxml 以 `value ? value : ""` 取用,本套件只走同步 render 不經 async resolve 之取用處);③`getNextImageName` 之 while 條件被變異時成為**同步無窮迴圈**,mocha 內建逾時無法觸發,工具以外層逾時中止而列為「逾時」(非存活),用外層 `timeout` 跑最小套印即可重現(原程式秒結束、變異離開碼 124).
- **測試內要製造含控制字元之模板標籤時**,以 `String.fromCharCode(n)` 產生,不在測試檔寫字面控制字元,也不寫 `\uXXXX`(編輯工具會把後者先解碼成字元);docxtemplater 之詞法掃描不檢查 XML 字元合法性,標籤名內可含 31 與 127 之字元而照常被取為鍵名.
- **上游圖模組 `render` 對假值先判 `!tagValue`**(`index.mjs:128`):`0`、`-0`、`NaN`、`false`、`0n` 於抵達 `getImage` 之前即被當成空值,靜默不產生圖,故「數字會 reject」只對真值成立;須於 `WTmperDocx` 之 `render` 包裝以「非字串且非 undefined/null 即拒」處理(外審發現,初版只擋 `typeof === 'object'`).同一包裝亦須**只取一次值**:函數與存取器之值於 `scopeManager.getValue` 時執行,包裝先取一次再交給上游 `render` 會取兩次;作法是包裝取值後以 `{ getValue: () => v }` 取代 `options.scopeManager` 再轉呼叫(上游 `render` 只用 `options.scopeManager.getValue` 與 `options.filePath`,升版 vendored 碼後須重核).
- **外審(2026-12-07,Console 免費額度已用盡,改走 Go `opencode-go/deepseek-v4.1-flash`、variant high,約 13 分)提 7 條,屬實 6、部分屬實 1(對舊錯誤型別之敘述與實測不符:給 `{}`、`{a:1}`、`[]` 於修前得 `TypeError … (reading '0')`,非審查者所稱之 `rId is NaN`)**;其中 2 條為實質缺陷(假值不拒、圖鍵內無效值不提示)、1 條為副作用加倍之邊界、3 條為測試鑑別力與過時敘述.教訓:README 寫「X 會 reject」時須逐值各配一案;再次跑變異檢測時對外審後之最終程式整套重跑(第 3 輪 68 個變異:殺 64、2 等價、2 逾時),等價與逾時之證據須對最終程式重跑,不沿用舊輪之輸出.審查者提示詞須明禁 shell(本輪仍有 2 次 `bash (echo …)` 被自動拒絕,以 `continueLoopOnDeny` 繼續).

## 2027-01-02 外審發現與共用函數之改用(晚於 1.0.103)

- **圖形編號須在套印完成後處理**:只在圖片模組內逐張配號,迴圈複製之模板圖形仍會重複,也看不到尚未套印之部件內既有之號.改為對輸出之全部 xml 部件掃描一次:先記下各號之第一次出現,再為其餘配最小之未使用號.沒有重複之文件輸出逐位元組不變,既有之標準輸出不必重產.
- **改 xml 內之一個屬性值不必剖析再序列化**:以 latin1 讀成字串(一位元組一字元),以正則定位後只換該值,其餘位元組(含 BOM、不成立之 UTF-8)原樣寫回.正則須同時吃掉註解、CDATA、處理指令,屬性以帶引號之值為單位,`descr="… id='9' >"` 才不會誤判.
- **正則對不成立之輸入可能為平方耗時**:`<!--[\s\S]*?-->` 遇大量未結束之 `<!--` 時,每個起點都掃到結尾(2 萬個約 0.8 秒,未結束之標籤約 9 秒).改為未結束者視為至結尾(`(?:-->|$)`),標籤內不收 `<`,屬性名之前須為空白,即為線性.
- **命名空間前綴不一定是 `wp`**:以 xmlns 宣告之網址判定;docxtemplater 之範本與部分模板沒有宣告 `wp`,未宣告之 `wp` 仍視為圖形.同一前綴可於內層元素改宣告(`<inline xmlns="…wordprocessingDrawing"><docPr/><graphic xmlns="…main">`),以最後之宣告為準會漏掉圖形,故取[曾宣告為該命名空間]者.
- **以正則處理 xml 者,另以 xml 剖析器作對照**:隨機組出含註解、CDATA、處理指令、巢狀宣告、各種引號之文件,處理後重新剖析驗證編號與其他屬性;對照工具先以改壞之版本證明看得出差異.
- **`path.resolve` 會先消去 `..` 才解析連結**:Linux、macOS 上 `連結/../o.docx` 因此寫到另一個資料夾而不報錯.Windows 之系統本身即依字面消去,兩者沒有差別,故此類缺陷在 Windows 上測不出來,須於 Linux 容器執行.
- **以 `Promise.resolve(v)` 收下被拒之值會啟動只有 `then` 之物件**(如資料庫之查詢建構器):拒絕一個值卻執行了它.改用 wsemi `pm2resolve`.
- **驗「錯誤帶出殘留檔」須使改名與刪除都失敗**:只使改名失敗者,暫存檔會被清掉而沒有殘留;兩者皆以替身換掉才走得到.
- **以 Word 另存範本會寫入作者與最後修改者**:`docProps/core.xml` 隨範本入版控即公開,且套印後原樣帶入輸出.以測試守住.
- **`xml:space` 之外,空白也可能寫成字元參照**(`&#x20;`、`&#160;`):Word 自己不這樣寫,其他產檔工具會.判定空白之前須先還原,但 `&#0;`、`&nbsp;` 等不成立者照留而視為內容.

## 2026-12-31 外審發現之修正(fc1928,晚於 1.0.102)

- **「會遺失者」列不完,改列「不算內容者」**:整段取代時,原以清單列舉會遺失之元素,欄位標記、超連結、註解、修訂、不斷行連字號皆漏列而靜默遺失.改為只列不算內容之元素,其餘一律拒絕,日後 Word 新增之元素亦落在拒絕一側.
- **docxtemplater 3.71.3 之 `renderAsync` 走模組之 `resolve`**:`resolve` 不處理者回假值,處理者須回 Promise.原寫法於空值時直接回物件 `{ value }`,docxtemplater 對其呼叫 `.then` 而失敗;在迴圈內得到 `moduleResolved.then is not a function`,在文件頂層則只看得到其後續之 `Cannot read properties of undefined (reading 'length')`(原錯誤不是陣列,被略過).空值改以 Promise 原樣交回、由 `render` 處理,兩條路徑才同一結果.
- **標籤可被 Word 拆成數段文字(`w:r`)**:前後之 `w:r` 空殼不算內容,空值案須另以拆開之標籤驗,只用單一 `w:t` 之範本驗不到.
- **名稱為空之標籤(`[[]]`、`[[ ]]`)docxtemplater 照收**,其 part 之 `value` 為空字串,只看文字內容會當成沒有內容;判斷同段有無其他標籤須看 part 之種類.
- **範本之 xml 註解內含 `<` 者,docxtemplater 於詞法分析即拒收**(`An XML file has invalid xml`),測試樣本之註解只能含 `>`.
- **模組之 `resolve` 回假值時,docxtemplater 改走預設解析並詢問 `nullGetter`**:預設之 `nullGetter` 對模組之標籤回空字串,看不出差別;測試須帶會拋錯之 `nullGetter` 才分辨得出.
- **判定路徑是否指資料夾須用原值**:`path.resolve` 會去掉結尾之分隔字元與 `.`,轉絕對路徑後即分不出.
- **`getOptReader` 之 `known` 只列短識別字之鍵名**:不以數字起首、英數字與底線、至多 32 字元;其餘只提示有未宣告之鍵,為避免把使用者資料寫入日誌之設計,不是缺陷.

## 2026-12-29 四份外審之修正(晚於 1.0.101)

- **`expandTo` 可由各 part 自帶**(docxtemplater 3.71.3 之 `traits.expandToOne`:`part.expandTo || options.expandTo`):`[[%%key]]` 之範本為整個 `w:p`,卻與行內圖同用 `w:t`,輸出成為 `w:r` 內含 `w:p`.於 `parse` 給 `expandTo: "w:p"` 即整段取代.
- **`expandToOne` 之拋錯時機**:`getInner` 拋出之一般 `Error` 會直接外拋;`onError`(找不到 `w:p` 時呼叫)內拋錯則被收集成 "Multi error" 而看不到訊息,故 `onError` 只記下該 part,待 `expandToOne` 返回後才拋.
- **整段取代會丟掉同段之其他內容**,且 docxtemplater 對同一範圍內之第二個標籤是靜默略過,故須先檢查 `leftParts`、`rightParts`.圖片、分頁等不在詞法標籤清單內之元素為 `content` 類之 part,只能以其 `value` 之 xml 比對.迴圈標籤與置中圖同段而範圍為整列之常見寫法不受影響:展開內層時迴圈標籤已不在 parts 內.
- **空值之輸出**由 `part.expanded`(`expandToOne` 自動附上之左右 parts)取回段落,`render` 回傳之 `value` 為陣列時逐項輸出,與原輸出逐位元組相同.
- **`getElementsByTagName` 於 @xmldom 每次整樹掃描**:只把最大編號記住仍為 O(N²),`Relationships` 元素亦須只查一次,且每個 xml 檔只建一個管理器.2,000 張圖由 1,536 ms 降為 373 ms,關聯檔與本文之雜湊不變.
- **外審所稱[文字鍵會取到繼承之屬性]不成立**:docxtemplater 3.71.3 之預設解析器只認自有鍵;只加守門測試(`toString` 等 5 個名稱),不另給 `parser`.
- **`cloneData` 不適於取尺寸表之副本**:讀取即拋錯之鍵會使整個複製拋錯,原本該鍵只是取預設上限;改為於入口逐鍵讀成 `Map`,效果同副本而容錯不變.
- **Windows 不須權限之連結測試**:檔案之符號連結須有權限,懸空之 junction 不須,故以後者驗[寫入連結所指之檔而保留連結].
- **以異常檔名試寫**(`NUL`、`tail.` 等)會真的產生一般工具刪不掉之檔;測試一律搭配不存在之模板,檢查若失效得到 `ENOENT` 而不會寫出.
- **變異檢查抓到之缺口**:以 `while` 逐格往回找標籤者,判定函數被改壞即成無窮迴圈(測試逾時而非紅案),改用 `lastIndexOf`、`findIndex` 後可直接判定;`postparse` 不回傳結果時套印照樣成功(docxtemplater 沿用就地改過之陣列),只有模板錯誤會消失,故須有一案斷言模板錯誤仍被回報.
- **計數型守門**:驗[不隨圖數增加]以計算 `getElementsByTagName` 對關聯元素之呼叫次數(3 張與 40 張相同),不量耗時;驗[不替換 `console.warn`]以存取器計其被指派之次數.

## 較早之驗證紀錄(2026-12-29 自狀態檔移入)

- 2026-10-30 run01(修正輪,對應 Gitea issue #28):`npm ls xmldom` 為 `(empty)`;`npm test` 22 passing(`replace` 1 + `unit-image` 15 + `unit-dep` 6);變異 11 個皆被測試攔下;修改前後套印同一模板(4 情境)zip 內全部項目 sha256 相同.**尚未發布**(發布由主控/使用者處理,`package.json` version 維持 1.0.28).

- 2026-12-07(修正輪,輸入檢查與缺陷修正,INP-01～INP-05、IMG-02 命名):`npm test` 70 passing(`replace` 1 + `unit-image` 15 + `unit-dep` 6 + `unit-input` 48);`unit-input` 起初 40 案對修改前之程式 35 案紅、5 案綠(行為保持案),其後依變異檢測存活項補 3 案(小值 0.8px、預設高度上限、缺鍵訊息之鍵名處理)並擴充 1 案之斷言,再依外審補 5 案(假值圖鍵、函數值只取一次、圖鍵內無效值之除錯提示、圖鍵名為 `debug`/`funLog`、不連續既有號)並強化 1 案之斷言(其中假值、函數值、除錯提示 3 案對外審前之程式為紅);機械式變異檢測首輪 56 個變異 36 殺、18 存活、2 逾時(同步無窮迴圈＝偵測得到),補案後第 2 輪 20 列 16 殺、2 項附等價證據;外審後對最終程式整套重跑(第 3 輪)68 個變異 64 殺、2 項等價(證據對最終程式重跑)、2 項逾時(同步無窮迴圈＝偵測得到)(見經驗檔);發布包解開之目錄、單檔逐一、UMD 打包各驗證一次;合法輸入之輸出與修改前逐項相同(12 情境對拍、golden、`test/report_ans.docx`);本輪尚未發布(version 維持 1.0.81,由主控決定);使用端須留意之行為改變見 README〈Breaking changes〉〈After 1.0.81〉.
