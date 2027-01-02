# 規則帳本:欄位與執行環境之名稱

本檔為`rulebook.md`之分冊.

## R-FIELD 欄位只用文件自身內容者才更新

來源:使用端(w-md2docx)之欄位規則移入本套件(2027-01-02),使直接使用本套件者得同樣處理;w-md2docx 改自本套件之`src/`取用,不另存一份.

| 規則 | 內容 | 站點 | 測試 |
| --- | --- | --- | --- |
| R-FIELD-01 | **docx 內之欄位**:只用文件自身內容之欄位才由 Word 更新,其餘保有原文字.以允許清單判定(`namesFree`;`INFO`、`DOCPROPERTY`另看參數,`propsFree`),不在清單內、不認得、讀不出者一律不更新.四類:`free`可更新;`keep`、`load`、`odd`不更新,後二類另於代碼前加記號使 Word 不當成任何一種欄位.清單依 ECMA-376 Part 1 §17.16.5 與 Word 之欄位清單;新增可更新者須先確認其不用文件以外之內容.①以命名空間辨認(過渡與嚴格兩種命名),前綴不拘;②名稱不分大小寫,其後須為空白、引號、反斜線或結尾,分散於多段文字者相接後判定;③名稱由其他欄位組成、其前或其中有文字以外之內容、含已刪除之修訂、各段之隱藏設定不一致、沒有結束者皆為讀不出;④其他欄位之內者各自判定;⑤全部部件皆處理.`lockFields`加鎖定與記號,`unlockFields`還原(記號可能被拆到兩段文字,故於各段相接後查找),原已鎖定者維持鎖定,日後於 Word 內可照常更新 | `src/docxFields.mjs` | `unit-docxFields` |
| R-FIELD-02 | **html 內之欄位**:html 可經`style`宣告欄位(`mso-element`、`mso-field-code`),於`free`以外者之代碼前加記號;寫法無法確定者移除該屬性值;樣式表(`style`元素)內之宣告改為不認得之名稱.須於 html 端處理:待產出 docx 後已來不及.標籤之切分依 Word 匯入時之實際作法(引號只於等號後才算,重複之屬性取最後一個,條件註解之內容為一般內容),不依 html 標準.**代碼區內之標籤**:Word 不把隱藏之文字當成代碼,故①只有`namesPlain`之標籤且樣式皆在`rePropPlain`者不影響判定(兩份清單只列經真 Word 量測者,Word 另存之 html 之語言、字型等標示屬之);②同類標籤而有其他樣式或屬性、樣式表以元素名稱設定其他樣式(`isPlainSheet`)、或無法確定所結束者為何者,可能使部分文字隱藏,視為讀不出,但文字只有一段且其內沒有其他欄位者隱藏與否必為一致,仍可判定;③其餘標籤一律視為讀不出.**改寫不改變其餘位元組**:一個字元對應原檔之一個位元組或一個 UTF-16 單位,只插入或取代 ASCII 字元;BOM 為 UTF-16 者以其為單位,其餘逐位元組(UTF-8、Big5 等);宣告為 utf-7 者轉為帶 BOM 之 UTF-8;iso-2022 系列與 hz 之雙位元組文字遮蔽後判讀.判不出編碼者(沒有 BOM 之 UTF-16、不含 ASCII 之編碼)視為沒有欄位,照原檔交給轉檔器 | `src/htmlFields.mjs` | `unit-htmlFields` |
| R-FIELD-03 | **接線**:`prepInputs`於啟動轉檔器前處理模板與 html,`finishDocx`於轉檔後、就位前還原暫存檔.①只有含須處理之欄位者才寫副本,沒有者直接用原檔;原檔一律不變;②html 之副本與原檔同資料夾(`wh2d-<genID(10)>`加原副檔名),其內之相對路徑才解析得到,無法寫出者 reject`can not create a temporary copy of fpInHtml: <錯誤碼>`而不啟動轉檔器;模板之副本於系統暫存夾;③副本於寫出之前即登錄於`fpsTmp`,由`clearTmp`於任何返回路徑(成功、失敗、逾時)刪除;④模板讀不出者(損壞、加密、逾`fs.readFileSync`可讀上限)照原檔交給轉檔器,由其回報;⑤無法還原者 reject`can not restore the fields: …`,不交付產物 | `src/wordFiles.mjs`;`src/WHtml2docx.mjs`(`prepInputs`、`finishDocx`各 1 處,`clearTmp`) | `api-wordFiles`;`WHtml2docx.test`〈R-FIELD-01~03〉(真 Word) |

## R-AUTHOR 產物不留執行環境之名稱

| 規則 | 內容 | 站點 | 測試 |
| --- | --- | --- | --- |
| R-AUTHOR-01 | 產物之最後修改者(`cp:lastModifiedBy`)為空字串;作者(`dc:creator`)為模板自帶之值,模板沒有或為空者為空字串.不提供選項.Word 存檔時會寫入執行者之名稱,故於轉檔後處理;只改摘要資訊(`docProps/core.xml`)一個部件,其餘部件壓縮後之位元組亦不變(只重寫檔尾,不讀入圖片).模板讀不出者,作者與最後修改者相同時才清空作者.產物不是 docx 者(如 Word 依組織設定加密)照原樣交付,`opt.debug`為 true 時警告`author not cleared: properties`;寫入失敗者 reject`can not write fpOutDocx` | `src/docxAuthors.mjs`之`readAuthors`、`clearAuthors`;`src/wordFiles.mjs` | `unit-docxAuthors`;`api-wordFiles`〈使用者名稱〉;`WHtml2docx.test`〈R-AUTHOR-01, 02〉(真 Word) |
| R-AUTHOR-02 | 模板開啟追蹤修訂(`w:trackRevisions`)者,Word 把執行者之名稱另寫成各筆修訂之作者與人員清單(`word/people.xml`)之一項.本次所記者(作者同最後修改者,且時刻不早於轉檔開始之分鐘)之作者改為空字串,其人員不再有修訂者一併移除;模板與 html 原有之修訂不動 | `src/docxAuthors.mjs`之`dropRevAuthors` | 同上 |
| R-AUTHOR-03 | 版控內之 docx(內建模板)之作者與最後修改者皆為空字串;以 Word 另存模板後須再清空 | `src/tmp.docx` | `unit-docxInRepo` |

盤點指令:

```
git grep --untracked -n -e "lockFields(" -e "unlockFields(" -e "markHtmlBuf(" -e "clearAuthors(" -e "dropRevAuthors(" -e "prepInputs(" -e "finishDocx(" -- src
```

判準:`lockFields`、`unlockFields`、`markHtmlBuf`、`clearAuthors`、`dropRevAuthors`之呼叫只在`wordFiles.mjs`各 1 處,`prepInputs`、`finishDocx`之呼叫只在`WHtml2docx.mjs`各 1 處.新增交給 Word 之內容者須套用 R-FIELD,新增由 Word 存檔之產物者須套用 R-AUTHOR.

`dropFields`(移除欄位而保留文字)、`hasBannedFields`(是否含`load`、`odd`)與`docxXml.mjs`之各函數本套件不呼叫,供 w-md2docx 自`w-html2docx/src/<檔>.mjs`取用:更名、移除或改變其結果前須一併改該套件.

改動範圍 → 測試:改`docxFields.mjs`→`unit-docxFields`、`unit-htmlFields`、`api-wordFiles`與 w-md2docx 之`api-rmApiServerTemplate`、`unit-addDocxToc`;改`htmlFields.mjs`→`unit-htmlFields`、`api-wordFiles`;改`docxAuthors.mjs`、`wordFiles.mjs`→`unit-docxAuthors`、`api-wordFiles`;四檔任一改動皆另以真 Word 跑`WHtml2docx.test`〈fields and authors〉.

已知限制:

- html 所連結之外部樣式表(`link`、`@import`)之內容不在處理範圍;不受信任之 html 應由呼叫端先行限制.
- html 逾 JavaScript 字串上限(約 512 MB)者不處理,照原檔交給轉檔器.
- 追蹤修訂之清除以分鐘為單位判定:同一使用者於轉檔開始之同一分鐘內另行記入模板之修訂,亦視為本次所記.
