# 回饋

本檔記錄任務中發現之自有套件、全域技能、全域設定之調整與抽提提案,只增不改;處置結果(已通報、已修、不採納)另記一列並寫明承接哪一列.回饋只是紀錄與提案,實際修改依通報管道處理.

| 日期 | 類別 | 對象 | 內容 | 依據 |
|---|---|---|---|---|
| 2026-12-07 | 自有套件 | wsemi `getOptReader` | 以「標籤名/任意名稱為鍵之數值表」(本套件之 `kpWidthMax`、`kpHeightMax`:`{ 圖鍵: 上限 }`)讀值時,只能以表本身當 opt 另建一個讀取器;表內名為 `debug`、`funLog` 之鍵會與該讀取器之除錯設定相撞,且內層無法沿用外層之 `rd.debug`、`rd.funLog`(無傳入除錯設定之參數).建議評估是否提供「讀鍵表」之專用入口(傳入外層除錯設定、表鍵不與 `debug` 相撞),或於文件寫明此限制;本套件現以內層讀取器、不沿用外層除錯,未發 issue(尚有其他套件有此需求才收,依 wsemi 收錄原則) | `src/WTmperDocx.mjs` 之 `rdWidthMax`、`rdHeightMax`;`sgud/exp/experience.md` 末條前之 `getOptReader` 一條 |
| 2026-12-07 | 自有套件 | wsemi `getOptReader` | 承接上一列:外審指出「內層讀取器不沿用外層除錯」之實際後果——`opt.debug: true` 時 `kpWidthMax[鍵]` 之無效值完全不提示(內層讀取器之 `debug` 取自表自身),已於本套件以外層 `rd.warn(表名, 說明, 預設說明)` 補上(訊息只含程式常數,不含圖鍵;代價:同一訊息每行程一次,無法逐鍵區分).仍建議評估「讀鍵表」入口(沿用外層 `debug`/`funLog`、鍵不與 `debug` 相撞、可逐鍵提示)以免各套件各自補丁 | `src/WTmperDocx.mjs` 之 `readMax`;`test/unit-input.test.mjs`〈opt.debug為true時, kpWidthMax[圖鍵]…〉 |
| 2026-12-07 | 全域技能 | role-coder-for-validate(Step 1 輸入空間表之軸) | 建議於「輸入檢查類」改動之值軸加「假值之非預期型別」(`0`、`-0`、`NaN`、`false`、`0n`):上游以 `if (!value)` 先判者,這些值於抵達本層之檢查前即被當成空值靜默略過,「數字拒收」只對真值數字成立;本輪自述「數字會 reject」時未涵蓋此軸,至外審才發現(`test/unit-input.test.mjs`〈值為假值之非字串〉)。亦建議於 README/JSDoc 寫「X 會 reject」時,逐個列舉之值各配一案,不以代表值概括 | `src/imageModule/index.mjs:128`(`!tagValue` 先判);外審 go-deepseek 第 2 條 |
| 2026-12-29 | 自有套件 | wsemi 寫檔 | #5 各套件以 `fsWriteBufferAtomic` 寫使用端指定之 `fpOut` 時,都要自寫三件事:連結改寫入其所指(`fsGetEntryKind` 加 `fsRealPath`)、訊息之 `fp` 換成參數名、結果物件轉為帶 `code` 之 `Error`.w-image-proc 已有相同之一份.建議評估於寫檔函數加選項(參數名、是否跟隨連結)或抽成一個函數 | `src/WTmperDocx.mjs` 之 `toTarget`、`writeOut`;w-image-proc 之 `src/writeOut.mjs` |
| 2026-12-29 | 自有套件 | wsemi | #6 因輸入無效而拒絕時須先對該值掛忽略之拒絕處理,wsemi 之對應實作(`_pmMarkHandled`)為內部函數而不對外.建議評估對外提供,免各套件自寫 `Promise.resolve(v).catch(() => {})` | `src/WTmperDocx.mjs` 之 `rejectValue` |
| 2027-01-02 | 自有套件 | wsemi 寫檔 | 承接 #5:已由 wsemi 提供(`fsWriteBufferAtomic` 之 `followLink` 與 `name`).本套件改用 `followLink: true`、`name: 'fpOut'` 並移除自寫之 `toTarget`:一般檔、硬連結、單層與多層連結、懸空連結、連結循環、指向資料夾之連結,結果與訊息逐案與改前相同.「結果物件轉為帶 `code` 之 `Error`」仍由各套件自寫,該部分不再提 | `src/WTmperDocx.mjs` 之 `writeOut`;`test/unit-output.test.mjs`〈寫檔〉 |
| 2027-01-02 | 自有套件 | wsemi | 承接 #6:已有對外之 `pm2resolve`,`pm2resolve(() => v)()` 即收下該值.本套件改用並移除自寫之 `Promise.resolve(v).catch(…)`;只有 `then` 之物件由被呼叫一次改為不呼叫 | `src/WTmperDocx.mjs` 之 `rejectValue`;`test/unit-check.test.mjs`〈被拒之值為只有then之物件〉 |
| 2027-01-02 | 自有套件 | wsemi 讀檔 | #7 讀取使用端指定之檔(二進位)時,各套件自寫同一段:攔下錯誤,以參數名稱之而不含路徑,附 `code` 與 `cause`(本套件之 `readFile` 與 w-image-proc 之 `readInp` 幾乎相同).寫檔已有 `fsWriteBufferAtomic` 之 `name`,讀檔只有讀文字與 JSON 者.建議評估提供對應之讀取函數 | `src/WTmperDocx.mjs` 之 `readFile`;w-image-proc 之 `src/readInp.mjs` |
| 2027-01-02 | 自有套件 | wsemi 讀檔 | 承接 #7:已列入主控之共用函數候選.目前只有兩個套件各一份而各約 6 行,暫不新增;第三個套件出現同寫法時再提 | 主控之盤點 |
