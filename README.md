# w-html2docx
A tool for html2docx.

![language](https://img.shields.io/badge/language-JavaScript-orange.svg) 
[![npm version](http://img.shields.io/npm/v/w-html2docx.svg?style=flat)](https://npmjs.org/package/w-html2docx) 
[![license](https://img.shields.io/npm/l/w-html2docx.svg?style=flat)](https://npmjs.org/package/w-html2docx) 
[![npm download](https://img.shields.io/npm/dt/w-html2docx.svg)](https://npmjs.org/package/w-html2docx) 
[![npm download](https://img.shields.io/npm/dm/w-html2docx.svg)](https://npmjs.org/package/w-html2docx) 
[![jsdelivr download](https://img.shields.io/jsdelivr/npm/hm/w-html2docx.svg)](https://www.jsdelivr.com/package/npm/w-html2docx)

## 定位
以Word把html檔套用docx模板轉成docx之Windows工具

## 何時用 / 不適用
- 適用:把 html 檔轉成 docx,html 內之本機、`data:` 與網址圖片皆內嵌
- 適用:以自訂之 docx 模板(`opt.fpInTemp`)決定紙張大小與邊界
- 適用:指定轉出之字型(`opt.fontFamilies`,未給時為標楷體與 Times New Roman),以版心比例限制圖片之最大寬高(`opt.imgRatioWidthMax`、`opt.imgRatioHeightMax`)
- 不適用:非 Windows,或未安裝 Microsoft Word 之機器
- 不適用:由 Markdown 產出 docx 請用 w-md2docx(其以本套件完成 docx 階段);以模板套印資料產出 docx 請用 w-tmper-docx

## API 一覽
<!-- wpt:api:start files=WHtml2docx.mjs,ensureBins.mjs -->

| 名稱 | 參數 | 說明 |
| --- | --- | --- |
| WHtml2docx | fpInHtml, fpOutDocx, [opt], [opt.fpInTemp], [opt.fontFamilies], [opt.imgRatioWidthMax], [opt.imgRatioHeightMax], [opt.imgHeightReserveLines], [opt.saveRetryCount], [opt.saveRetryInterval], [opt.timeout] | Html檔轉Docx檔 |
| ensureBins | [opt] | 取得本套件之外部執行檔: 首次使用時下載(或自鏡像取得)並以bin/manifest.json之SHA-256與大小校驗, 之後自快取取得(亦校驗) |

<!-- wpt:api:end -->

## Core
> `w-html2docx` is based on the `win32com` in `python`, and only run in `Windows`.

## Installation

### Using npm(ES6 module):
```alias
npm i w-html2docx
```

#### Example:
> **Link:** [[dev source code](https://github.com/yuda-lyu/w-html2docx/blob/master/g.mjs)]
```alias
import w from 'wsemi'
import WHtml2docx from './src/WHtml2docx.mjs'
//import WHtml2docx from 'w-html2docx/src/WHtml2docx.mjs'
//import WHtml2docx from 'w-html2docx'

async function test() {

    let fpIn = `./test/ztmp.html`
    let fpOut = `./test/ztmp.docx`
    let opt = {
        imgRatioWidthMax: 0.5,
    }

    let r = await WHtml2docx(fpIn, fpOut, opt)
    console.log(r)
    // => ok

    w.fsDeleteFile(fpOut)

}
test()
    .catch((err) => {
        console.log('catch', err)
    })
```

### 外部提供docx模板要點

轉檔時以docx模板為基底產出文件，可透過`opt.fpInTemp`指定外部模板；未指定時依序使用`./src/tmp.docx`或`./node_modules/w-html2docx/src/tmp.docx`(套件內建模板)。

外部提供模板時須注意：

1. **內容附加於模板文末**：轉檔係將html內容(含格式)插入至模板既有內容之後再另存，故模板一般提供空白文件；模板內既有內容會保留於輸出文件開頭，惟字型、對齊等處理亦作用於其上，見第6點。
2. **頁面設定由模板決定**：輸出文件之紙張大小、邊界等頁面設定沿用模板；圖片縮放上限(滿版寬高)亦依圖片所在節之版心計算：紙張大小扣除邊界與裝訂邊，裝訂邊在側邊者扣寬，在上方者扣高；設為兩頁併一張或書籍摺頁者，以單頁計算。設有分欄之節仍以整個版心寬計算，不是欄寬：要使圖片不超出欄寬，以`opt.imgRatioWidthMax`調小，例如版心寬415.3點分兩欄、每欄196.4點時給0.47(`196.4÷415.3`捨去)。
3. **模板settings會帶入輸出文件**：模板`word/settings.xml`內之文件層級設定，轉檔後會保留於輸出docx。
4. **建議帶入停用影像壓縮旗標**：模板`word/settings.xml`須含`<w:doNotAutoCompressPictures/>`，否則Word轉檔時會將寬圖(約超過1270px)自動降採樣至220ppi並轉存JPEG，導致圖內文字模糊。套件內建模板已含此旗標；外部模板可於Word開啟模板後，勾選[檔案 > 選項 > 進階 > 影像大小和品質 > 不壓縮檔案中的影像]再存檔，或直接編輯`word/settings.xml`加入該元素。
5. **行格線模板之圖名預留**：模板設有文件格線(如[版面配置 > 版面設定 > 文件格線 > 只指定行的格線])時，Word會把每段之高度進位為行距之整數倍，整頁高之圖片進位後常擠掉其下之圖名。此時可給`opt.imgHeightReserveLines`(預留格數)，圖片最大高度改為`(每頁格數－預留格數)×行距－0.5點`，行距取模板文件格線之行距，每頁格數為版心高÷行距之整數部分。例如行距18點、A4上下邊界各72點之模板每頁38格，圖區塊間有1行間隔段、圖名至多2行時至少給3，建議給4多留1格餘裕；14pt之標楷體每行佔2格，須依實際所佔格數加計。模板無文件格線時此設定不生效，圖片最大高度維持版心高×0.937043054427296×`opt.imgRatioHeightMax`。
6. **處理作用於整份內文，含模板既有內容**：插入html內容後，下列處理對整份內文進行，模板既有之段落、表格、清單與圖片同受影響；頁首與頁尾不受影響。

   | 處理 | 對模板既有內容之作用 | 欲保留模板原樣者 |
   |---|---|---|
   | 字型 | 全部文字(含標題、表格)改為`opt.fontFamilies`之字型；未給時為標楷體與Times New Roman，無法關閉 | `opt.fontFamilies`給模板所用之字型；模板用多種字型者無法各自保留 |
   | 段落對齊 | 靠左、靠右之本文段落改為左右對齊，無法關閉 | 標題、置中之段落與表格內之段落不更動，可改用此類排法 |
   | 清單間距 | 項目符號與編號段落之段前段後改為0.5行，無法關閉 | 無 |
   | 圖片縮放 | 與文字排列之圖片超過最大寬高者等比例縮小；模板自有之浮動圖片(如整頁之封面底圖)、圖形與文字方塊不更動 | 圖片不超過最大寬高，或設為浮動圖片 |
   | 零寬空格 | 只由零寬空格(U+200B)組成之段落清除該字元，成為空段落；其他段落不更動 | 於該段落加入其他文字 |

   須完全保留原樣之內容(如機關名稱、文件編號)宜置於頁首或頁尾。
7. **不執行巨集**：開啟模板與html時一律停用巨集，模板內之自動巨集(如`AutoOpen`)不執行。
8. **模板內文勿含鎖定內容之內容控制項**：含此類控制項時，控制項內之內容維持原樣，且`opt.fontFamilies`對整份內文(含轉入之內容)皆不套用；仍產出檔案，見〈後處理之警告〉。

## 用法
前置條件:Windows 且已安裝 Microsoft Word;`htmlToDocx.exe` 於首次轉檔時自動下載,離線部署見〈外部執行檔〉.未給 `opt.fpInTemp` 時,依序取工作目錄之 `./src/tmp.docx`、`./node_modules/w-html2docx/src/tmp.docx` 為模板,故須於含 `node_modules/w-html2docx` 之專案根目錄執行.

```js
import WHtml2docx from 'w-html2docx'

async function test() {

    let r = await WHtml2docx('./in.html', './out.docx', { imgRatioWidthMax: 0.5 })
    console.log(r)
    // => ok

}
test()
    .catch((err) => {
        console.log('catch', err)
    })
```

## 圖片

html內的圖片皆內嵌於輸出docx，轉出的docx不依賴原圖(移至他處或刪除原圖後仍可顯示)：

- `data:`網址(base64)之圖片：照舊內嵌。
- 本機圖片(`<img src>`指向本機檔案)：Word匯入html時本機圖片為連結圖，轉檔時逐一斷開連結並將圖片存入docx。png、jpg維持原格式與位元組，svg以向量(svg)加點陣預覽(png)內嵌。
- 網址圖片(`http://`、`https://`)：由Word於轉檔時取回後內嵌，故轉檔當下須連得到。
- 浮動圖片(如引用圖檔之`<img align="right">`，Word匯入後為浮動圖片)：同樣內嵌，並套用與其他圖片相同之最大寬高(`opt.imgRatioWidthMax`、`opt.imgRatioHeightMax`、`opt.imgHeightReserveLines`)，超過者等比例縮小。
- 本機之svg檔：於內嵌前檢查內容，須為格式正確之XML，且根元素為SVG命名空間之`svg`(即`<svg xmlns="http://www.w3.org/2000/svg">`，可帶命名空間前綴)。內容損壞、空白或不是SVG者，比照下列解析不到來源之圖片。`data:`與網址之svg不檢查。
- 解析不到來源之圖片：不產生輸出檔，`WHtml2docx()`以字串reject，每行列出一個無法內嵌之來源，例如：

```alias
code[1]:
unresolved linked picture: C://專案/圖 資料夾/圖 A2.png
error: LinkedPictureError: 1 linked picture(s) can not be embedded since Word can not resolve their source(see stderr)
```

本機路徑之寫法依Word決定(Word 16實測，路徑可含中文與空白)，須用下表**可解析**之寫法：

| 寫法 | 範例 | 結果 |
|---|---|---|
| 反斜線絕對路徑 | `C:\專案\圖 資料夾\a.png` | 可解析 |
| 相對路徑(原字，相對於html檔所在資料夾) | `../圖 資料夾/a.png` | 可解析 |
| `file:///`網址(原字，不做百分比編碼) | `file:///C:/專案/圖 資料夾/a.png` | 可解析 |
| 正斜線絕對路徑 | `C:/專案/圖 資料夾/a.png` | **不可解析**(Word改寫為`C://專案/...`) |
| 百分比編碼之相對路徑 | `../%E5%9C%96%20.../a.png` | **不可解析** |
| 百分比編碼之`file:///`網址(如`pathToFileURL()`之結果) | `file:///C:/%E5%B0%88.../a.png` | **不可解析** |

不可解析之寫法在Word內成為24×24之破圖連結；亦可改用`data:`網址避開路徑問題。

## 並行轉檔與另存重試

轉檔器每次另起獨立之Word實例並只結束自己所開者，故多個轉檔可並行。Word有一項已知限制：兩個實例**同時另存至同一資料夾**時，其一偶會於數十毫秒內失敗並回報`Word 無法儲存或建立此檔案`(com_error，scode`-2146823132`)，少數為`發生檔案錯誤`(scode`-2146822828`)；此與機器負載、防毒掃描無關(實測：兩實例約定同刻另存至同一資料夾，不重試時最高三至六成之輪次有一方失敗，文件愈大愈少；另存至不同資料夾則0次；實際轉檔因另存時刻不會恰好重疊，故偶發)。轉檔器因此對**此二碼**於同一份文件有界重試另存(實測重試一次即成功)：

- `opt.saveRetryCount`：重試次數(不含首次)，非負整數，預設5，給0即不重試，無效值沿用預設。
- `opt.saveRetryInterval`：重試之基準間隔(毫秒)，0至2147483647(計時上限)之數，預設300，無效或超出範圍者沿用預設；每次實際等待為基準間隔乘以[1,2)之隨機倍率，避免多個失敗者同刻再撞。
- 只對此二碼重試；其他錯誤(圖片無法解析、路徑無效等)立即失敗。`-2146823132`亦見於磁碟已滿、資料夾唯讀等持續性原因，此時重試用盡(預設約1.5至3秒)後照常失敗。
- 重試用盡仍失敗者照常reject(fail-closed，不回成功)；reject字串於Word之原錯誤前逐行列出各次重試，例如：

```alias
code[1]:
save retry 1/2 after 312 ms since SaveAs2 failed with -2146823132
save retry 2/2 after 508 ms since SaveAs2 failed with -2146823132
error: com_error: (-2147352567, '發生例外狀況。', (0, 'Microsoft Word', 'Word 無法儲存或建立此檔案。…', 'wdmain11.chm', 24636, -2146823132), None)
```

- 欲根本避開此衝突，可令並行轉檔之輸出分屬不同資料夾。

## 輸出檔之寫出

轉檔器先寫出至輸出資料夾內之暫存檔(`wh2d-<10字元>.docx`，每次呼叫各一個)，確認已產出且非空後，才以改名取代`fpOutDocx`：

- **失敗時原有之輸出檔不變**，暫存檔刪除；成功時輸出檔為完整之檔，不會出現寫到一半之內容。
- **失敗而暫存檔刪不掉者留在輸出資料夾**：該檔一直被其他程式占用時(例如〈逾時〉所述予以保留之Word)，重試約0.3秒後即不再刪除，檔名為`wh2d-<10字元>.docx`，解除占用後可自行刪除。reject之訊息不因此改變；須得知時給`opt.debug`為`true`，會輸出一則警告，出口同〈後處理之警告〉，`key`為`temporary-file`，內容只有檔名而不含資料夾：`[w-html2docx WHtml2docx] can not delete temporary file: wh2d-<10字元>.docx`。
- **輸出檔無法取代時reject `can not write fpOutDocx`**：該檔正被其他程式開著(只是讀取亦同)或為唯讀檔。暫時被占用者自動重試，合計約0.3秒。
- **同一`fpOutDocx`之並行呼叫**：各寫各的暫存檔，皆可回`ok`，輸出檔為最後就位者之完整產出，其餘呼叫之產出被取代。各呼叫之結果皆須保留者，請給不同之`fpOutDocx`。
- `fpOutDocx`為檔案符號連結者，取代其目標檔案而連結不變；有其他硬連結者，只取代`fpOutDocx`，其他硬連結維持舊內容。
- 輸出資料夾不存在時，於取得轉檔器後自動建立；其後轉檔失敗者不刪除該資料夾。

## 逾時

`opt.timeout`為一次轉檔之時限(毫秒)，未給時為1800000(30分鐘)，給0為不限時。自轉檔器啟動起算，不含首次使用時下載轉檔器之時間。

到時由轉檔器結束自己所起之Word，`WHtml2docx()`以字串reject；原有之輸出檔不變，暫存檔刪除，同一模板與html可立即再轉檔：

```alias
code[1]:
Word instance is terminated
error: TimeoutError: conversion exceeded 60000 ms
```

判斷是否為逾時，以字串內有無`error: TimeoutError:`為準。無法確定可安全結束該Word時予以保留，並於字串內以`Word instance is kept since …`一行寫明理由：

| 理由 | 情形 | 處置 |
|---|---|---|
| `1 document(s) opened by another client` | 其他程式在同一個Word內開了文件，結束會使其未存內容遺失 | 於該程式關閉其文件後，自工作管理員結束該Word |
| 其他理由 | 無法確認該行程為轉檔器所起 | 確認無人使用後，自工作管理員結束該Word |

轉檔器到時仍未自行結束者，由`WHtml2docx()`之後備時限結束轉檔器，reject字串以`timeout[<毫秒>ms]`起首。後備時限較`opt.timeout`多60秒，但不超過計時器之上限2147483647毫秒，故`opt.timeout`大於2147423647者，多出之時間不足60秒。

轉檔器(`htmlToDocx.exe`)由後備時限或外部強制結束時，其所起之Word會留下，亦須自工作管理員結束。

轉檔之成敗已定而Word關不掉(停在訊息視窗或沒有回應)者，不論`opt.timeout`，至多約30秒即由轉檔器結束所起之Word，回傳值或reject之原因維持該次轉檔原來者；其他程式在同一個Word內開了文件，或無法確認該Word為轉檔器所起者保留。

## 後處理之警告

插入html內容後之五項處理(字型、圖片縮放、清單間距、對齊、零寬空格)未能全部套用時，仍產出檔案並回`ok`。須得知時給`opt.debug`為`true`，每項至多輸出一則警告；有給`opt.funLog`者以`funLog(msg, { fn, reason, key })`輸出，未給者以`console.warn`輸出：

```alias
[w-html2docx WHtml2docx] font not fully applied: 1
```

- `reason`為`warning`，`key`為`font`、`image-size`、`list-spacing`、`alignment`或`zero-width-space`。
- 末尾為未套用之處數，或使該項處理中止之例外類別；不含文件內容與路徑。
- 常見成因為模板內文含鎖定內容之內容控制項：`font`計其個數，只要有一個，整份內文之字型即皆不套用；其餘各項計控制項內未能更動之處，控制項以外者照常處理。

## 欄位

模板與html內之欄位(如目錄、頁碼)，轉檔時只有只用文件自身內容者可由Word更新：目錄與交互參照、編號、頁碼與節、日期、統計、標題等文件摘要、運算與條件等。其餘欄位保有原文字，欄位本身仍在，日後於Word內可照常更新。

- **可更新者是否更新由Word決定**：本套件不另行要求更新。例如模板內之公式，已標示為須更新者於轉檔時更新；html內之公式匯入後保有原文字。須為最新值者，請於Word內開啟產出之docx後更新。
- **html內之欄位**：指Word另存之html所用之形式(`mso-element:field-begin`等樣式)，宣告於標籤之`style`者依上述處理；宣告於該html之`<style>`者不成為欄位，其內容成為一般文字。
- **原檔不變**：有須保有原文字之欄位者，以處理後之暫存副本交給轉檔器，副本不論成敗皆刪除；一直被其他程式占用而刪不掉者，同〈輸出檔之寫出〉所述。沒有此類欄位者不另寫檔。
- **html含此類欄位時，其所在資料夾須可寫入**：副本(`wh2d-<10字元>`加原副檔名)與原檔同資料夾，其內之相對路徑才解析得到。寫不出者reject `can not create a temporary copy of fpInHtml: <錯誤碼>`，不產生輸出檔；請將html與其圖片移至可寫入之資料夾後再轉檔。

## 作者與最後修改者

輸出docx不含執行轉檔者之名稱：

| 項目 | 輸出docx之值 |
|---|---|
| 最後修改者 | 空字串 |
| 作者 | 模板自帶者，模板沒有者為空字串 |
| 修訂之作者 | 模板開啟追蹤修訂時，轉檔所記之修訂為空字串；模板原有之修訂不變 |

- 須有作者者，於模板填入(Word之[檔案 > 資訊])，或於轉檔後另行寫入。
- 輸出檔不是一般docx而未能清除者(如依組織設定於存檔時加密)仍回`ok`；`opt.debug`為`true`時輸出一則警告，出口同〈後處理之警告〉，`key`為`author`：`[w-html2docx WHtml2docx] author not cleared: properties`。

## 已知限制

- **零寬空格(U+200B，html之`&#8203;`)只清除一種情形**：整段只由該字元組成者清除，成為空段落；夾有文字、圖片或連結之段落維持原樣，該字元仍在其中。
- **浮動圖片縮小後略窄於版心者，同段文字會擠在圖片旁之窄欄**(Word之文繞圖)：多見於直式之大圖，受最大高度限制而寬度略小於版心。請移除html之`align`或`float`使其成為行內圖片，或將圖片寬度設小，留出足夠之文字寬度。
- **分欄之節以整個版心寬為圖片最大寬度**，見〈外部提供docx模板要點〉第2點。
- **同時設有右側裝訂邊與上方裝訂邊之模板**(`w:rtlGutter`與`w:gutterAtTop`並用)：Word回報之裝訂邊位置與實際不符，圖片最大寬度會多扣、最大高度會少扣裝訂邊。請只設其一。
- **上邊界為負值(固定位置)之模板**：圖片最大高度偏大，為該值之兩倍。請改用正值，或以`opt.imgRatioHeightMax`調小。
- **UTF-16編碼之svg檔**：Word匯入後顯示為破圖，而轉檔仍回`ok`。請存為UTF-8。
- **字型、圖片縮放、清單間距、對齊、零寬空格之處理未能全部套用時仍回`ok`**，見〈後處理之警告〉。
- **Word可能留下之情形**：該Word另有他人之文件，無法確認其為轉檔器所起，或轉檔器由後備時限或外部強制結束，見〈逾時〉。
- **轉檔器由後備時限結束時**，系統暫存夾內會留下一個`_MEI`起首之資料夾，可自行刪除。
- **輸出資料夾之完整路徑至多234字元**：Word之完整路徑上限為255字元，暫存檔名占20字元。
- **html與模板之完整路徑至多259字元**：超過者Word無法開啟而reject，不產生輸出檔。恰為260字元時，訊息為Word之「找不到您的檔案」；更長時為`error: WordOpenError: Word returned no document and no reason, …`。請改用較短之路徑。
- **html含須保有原文字之欄位者，其資料夾之完整路徑至多238字元**：交給Word者為同資料夾之副本，檔名占20字元(副檔名為`.html`者)，見〈欄位〉。

## Breaking changes

本次調整(`1.0.39`之後的版本)：

1. **本機圖片與網址圖片改為內嵌**：改前Word匯入html之本機圖片存為外部連結(`TargetMode="External"`，`<a:blip>`只有`r:link`)，docx須與原圖同處才顯示，移走即空框；改後存入docx(`word/media/`，`r:embed`)，docx不再依賴原圖，檔案隨圖片增大。網址圖片(`http://`、`https://`)改前亦存為連結，改後由Word取回內嵌。
2. **解析不到之圖片改為轉檔失敗**：改前此類圖片悄悄存為24×24之破圖連結且轉檔成功；改後`WHtml2docx()`reject並列出來源，不產生輸出檔。html若含正斜線絕對路徑、百分比編碼之路徑或網址，須改用上表可解析之寫法(或`data:`網址)。
3. **轉檔器`htmlToDocx.exe`更新**：以上行為由轉檔器實作；建置輸出改至`bin/htmlToDocx.exe`(`srcPython/build.bat`)，`src/htmlToDocx.exe`為舊版相容保留檔，不再更新。

本次調整(`1.0.93`之後的版本)：入口檢測。以下皆於轉檔前(建資料夾、取轉檔器、起轉檔器之前)以固定說明字串reject，訊息只含參數名與規則、**不含傳入之值**；合法輸入之轉檔結果不變。

1. **輸出路徑`fpOutDocx`須為可寫入之檔案路徑形式**：須為非空白字串、不以分隔字元結尾、最末段為合法之Windows檔名(不為`.`、`..`，不含`<>:"|?*`，尾端非點或空白，非`CON`、`NUL`等保留裝置名，不為`x.docx::$DATA`之資料流寫法)、非`\\.\`裝置命名空間或磁碟區GUID等寫法，且已存在時不得為資料夾。改前完全不檢：`undefined`以`TypeError`物件reject(非字串)，`''`被解析為目前工作目錄。reject之字串例：`invalid fpOutDocx: must be a non-empty string`、`invalid fpOutDocx: must be a file path`。
2. **輸出不得毀輸入**：`fpOutDocx`不得為輸入`fpInHtml`或模板(`opt.fpInTemp`，未給時為套件內建模板)之同一檔，違者reject `invalid fpOutDocx: must not be the same file as fpInHtml`(模板則為`fpInTemp`)。先比路徑字串(大小寫、分隔字元與`\\?\`寫法視為同一檔)，`fpOutDocx`已存在者再比檔案身分(跟隨連結之磁碟區序號與檔案索引)：UNC管理分享(`\\localhost\C$\...`)、8.3短名、經junction或符號連結到達者、硬連結皆拒；`fpOutDocx`不存在或檔案系統不提供檔案索引時只有路徑字串可判。實測改前(Word 16)：`fpOutDocx`與`fpInHtml`同一路徑、8.3短名、硬連結時Word自行拒絕另存而不毀html，經UNC管理分享時回`ok`而輸出檔實為未變之原html(假成功)，與模板同一檔時模板被覆寫(此例改為拒收，**以輸出覆寫模板不再可行**，須另給輸出路徑)。檢測發生於轉檔之前：檢測通過後、轉檔器另存前，若他行程才把`fpOutDocx`換成指向輸入之連結，不在檢測範圍(檢測當下之狀態才算)。
3. **`opt.imgRatioWidthMax`、`opt.imgRatioHeightMax`須大於0且至多1**(數字或數字字串)：改前`5`、`1.5`、`'0x10'`(當16)原樣交轉檔器，`Infinity`夾成最大浮點數；改後超出範圍或非數字取預設`1`。
4. **`opt.imgHeightReserveLines`、`opt.saveRetryCount`須為非負安全整數，`opt.saveRetryInterval`須為非負有限數**(數字或十進位數字字串)：改前`'0x10'`、`'0b11'`被當成16、3，`2**53`以上之值被接受；改後視為未給(`imgHeightReserveLines`不啟用，其餘由轉檔器採其預設)。
5. **`opt.fontFamilies`須為非空字串，或元素皆為非空字串之非空陣列**：改前`[123]`、`['A', 123]`、`['A', '']`原樣交轉檔器；改後任一元素非字串或為空字串者整個取預設`['標楷體', 'Times New Roman']`。
6. **`opt`須為一般物件，只讀其自有屬性**：陣列、函式、類別實例、帶繼承鍵者(如`Object.create({ imgRatioWidthMax: 0.5 })`)視為各鍵皆未給；屬性之存取器拋錯視為未給(改前以拋出之錯誤物件reject)。

本次調整(`1.0.104`之後的版本)：連結之跟隨、失敗訊息不回顯路徑、改用wsemi之檔案檢測函數。轉檔成功時之輸出與函式簽章不變。

1. **指向資料夾或檔案之連結改為跟隨**：輸出資料夾為junction(指向既有資料夾)者改前reject `can not create folder[…] for fpOutDocx`，改後照常轉檔；`fpInHtml`、`opt.fpInTemp`與內建模板為檔案符號連結者改前回「不存在」，改後跟隨連結。懸空連結仍拒。
2. **輸出路徑`fpOutDocx`之判定改用wsemi`fsChkFileTarget`**：改前通過入口之下列路徑，改後於入口reject：`\\srv\pipe\…`、`\\?\UNC\srv\pipe\…`之類之具名管道路徑與只有伺服器名或分享根之UNC(`\\srv`、`\\srv\share`；`\\report.docx`之類只有一段者亦屬此類，改前經路徑正規化落至目前磁碟根之`report.docx`)為`invalid fpOutDocx: must be a file path`；檔名超過255字元為`invalid fpOutDocx: file name too long`。上層為檔案、懸空或指向檔案之junction、或不存在之磁碟機或分享者，reject `invalid fpOutDocx: must be under a folder`(改前為`can not create folder[…] for fpOutDocx`)。`fpOutDocx`本身為既存資料夾(含指向資料夾之junction)者，reject `invalid fpOutDocx: must be a file or not exist`(改前為`invalid fpOutDocx: must not be an existing folder`)；為懸空連結者同此訊息(改前通過入口)。輸出路徑之上述檢測先於模板之檢查，故兩者皆不合時回輸出路徑之訊息(改前既存資料夾之檢查在模板之後)。
3. **`\\?\`起首之`fpOutDocx`**：上層只有磁碟根(`\\?\C:\x.docx`)或須由磁碟根起新建資料夾(`\\?\C:\新資料夾\x.docx`)者，改後於入口reject `invalid fpOutDocx: must be under a folder`(Node無法`stat` `\\?\C:\`)；其餘`\\?\`寫法通過入口。另實測(Word 16)：上層資料夾已存在之`\\?\<磁碟>:\…`路徑，Word另存亦失敗(轉檔器回`指令失敗`)，改前亦然，故輸出路徑請勿加此前綴。
4. **失敗訊息不再回顯路徑**(依訊息字樣判斷者須改)：

   | 情形 | 改前 | 改後 |
   |---|---|---|
   | html檔不存在或非檔案 | `fpInHtml[<路徑>] does not exist` | `invalid fpInHtml: must be an existing file` |
   | 模板不存在或非檔案 | `fpInTemp[<路徑>] does not exist` | `invalid fpInTemp: must be an existing file` |
   | 無法建立輸出資料夾 | `can not create folder[<資料夾>] for fpOutDocx` | `can not create folder for fpOutDocx` |
   | 轉檔器結束而未產出檔案 | `fpOutDocx[<路徑>] was not generated: <轉檔器輸出>` | `fpOutDocx was not generated`(轉檔器輸出不再附於訊息) |

   套件內建模板缺檔之訊息(`can not find folder for tmp.docx`)不變。轉檔器以非0離開碼結束時，reject字串仍為其輸出原文(其中可能含路徑，例如無法解析之圖片來源)。

5. **取不到執行檔之reject字串改用wsemi之`rejectText`**：格式仍為`[<錯誤代碼>] <說明>`；離線缺檔之說明改為`[E_OFFLINE_MISSING] htmlToDocx.exe: missing from the cache and the mirror while offline; for offline preparation call ensureBins() and read err.missing[] (cachePath, mirrorPath) to get where to put it`(仍含錯誤代碼與檔名、不含路徑與sha256)。
6. **`opt.fontFamilies`之陣列判定改用wsemi之`isarr`**：自帶`Symbol.toStringTag`之陣列(標籤非`Array`者)改後視為非陣列而取預設。

本次調整(`1.0.112`之後的版本)：輸出檔先寫為暫存檔再就位，見〈輸出檔之寫出〉。轉檔成功時之docx內容與函式簽章不變。

1. **轉檔器未產出檔案時，不因輸出位置已有舊檔而回`ok`**：改前輸出位置原有非空之檔，轉檔器未寫檔仍回`ok`而內容為舊檔；改後reject `fpOutDocx was not generated`，舊檔不變。使用端不必改；曾為此而於轉檔前先刪除輸出檔者，可不再刪除。
2. **輸出檔無法取代時之訊息改為`can not write fpOutDocx`**：改前為Word之錯誤原文(`code[1]:`起首)。依訊息字樣判斷者須改。
3. **輸出檔正被其他程式開著時一律reject**：改前該程式以允許共用寫入之方式開著者，Word可直接覆寫；改後取代不了而reject。使用端須先關閉輸出檔再轉檔，或改給新的輸出路徑。
4. **同一`fpOutDocx`之並行呼叫**：改前各轉檔直接寫同一檔，可能彼此衝突；改後以最後就位者為準。使用端須保留各次結果者，給不同之輸出路徑。
5. **輸出資料夾改於取得轉檔器之後才建立**：改前取不到轉檔器時仍留下新建之空資料夾；改後不建立。資料夾無法建立且轉檔器亦取不到時，改為先回取不到轉檔器之訊息。
6. **`fpOutDocx`無副檔名者依所給檔名寫出並回`ok`**：改前Word自行加上`.docx`，故reject `fpOutDocx was not generated`而留下`<檔名>.docx`。
7. **輸出資料夾之完整路徑至多234字元**：改前之限制為`fpOutDocx`整個路徑至多255字元，資料夾較長而檔名很短者可轉檔；改後資料夾逾234字元者reject(轉檔器回`字串超過 255 個字元`)。使用端須改用較短之輸出資料夾。

本次調整(`1.0.113`之後的版本)：時限與逾時、圖片大小、零寬空格、svg檔之檢查。函式簽章與成功時之回傳值不變。

1. **`opt.timeout`未給時之時限改為30分鐘**：改前未給、給`null`或無效值者不限時；改後為1800000毫秒。單次轉檔可能超過30分鐘者，給較大之值，或給`0`(不限時，與改前相同)。
2. **逾時之訊息改變，且不再留下Word**：改前為`timeout[<毫秒>ms]`起首，轉檔器所起之Word仍在執行；改後由轉檔器結束該Word，字串為`code[1]:`起首並含`error: TimeoutError: conversion exceeded <毫秒> ms`。依字樣判斷逾時者須改；曾為此另行清除Word者可不再清除。轉檔器未能自行結束時，另有後備時限(較`opt.timeout`多60秒，但不超過2147483647毫秒)，其訊息仍為`timeout[<毫秒>ms]`起首。
3. **html帶入之浮動圖片套用最大寬高**：改前維持html所定之大小，可能超出版心；改後與其他圖片相同，超過者縮小。要維持較大之圖片者，置於模板內。
4. **圖片最大寬高扣除裝訂邊，兩頁併一張與書籍摺頁以單頁計算**：改前未扣除裝訂邊，並以整張紙計算；改後此類模板之圖片較小而不超出版心。曾為此調小`opt.imgRatioWidthMax`或`opt.imgRatioHeightMax`者改回原值。沒有這些設定之模板不受影響。
5. **零寬空格(U+200B)只清除整段只由該字元組成之段落**：改前凡含該字元之段落皆改寫為純文字，同段之粗體、連結與圖片遺失；改後此類段落原樣保留，該字元亦留在其中。不要該字元者，於html內先移除。
6. **內容不是有效SVG之本機`.svg`檔改為轉檔失敗**：改前損壞或空白者存為破圖而回`ok`；改後reject並列出來源，見〈圖片〉。根元素未宣告`xmlns="http://www.w3.org/2000/svg"`者，與內容實為png等格式而副檔名為`.svg`者，改前可顯示，改後亦reject；前者補上該宣告，後者改用正確之副檔名。
7. **不列入Word之最近使用清單**：改前每次轉檔列入html、模板與輸出檔；改後皆不列入，使用者自己之項目不會被擠掉。使用端不必改。
8. **不執行模板內之巨集**：改前依Word之設定而定；改後一律停用。須執行巨集者，於轉檔前後另行處理。
9. **輸出路徑之上層資料夾名含控制字元或`<>:"|?*`者於入口拒收**：改前為`can not create folder for fpOutDocx`；改後為`invalid fpOutDocx: must not contain a parent folder name with control characters or <>:"|?*`。依訊息字樣判斷者須改。

本次調整(`1.0.114`之後的版本)：兩則訊息。函式簽章、轉檔結果與成功時之回傳值不變。

1. **html或模板之完整路徑達261字元以上者，reject字串含`error: WordOpenError: Word returned no document and no reason, …`**，不再含`AttributeError`。仍不產生輸出檔；依訊息字樣判斷者須改。長度之限制見〈已知限制〉。
2. **`opt.debug`為`true`時，失敗而暫存檔刪不掉者輸出一則警告**(`key`為`temporary-file`)，見〈輸出檔之寫出〉。以`opt.funLog`依`key`分別處理警告者，須納入此值。

本次調整(`1.0.115`之後的版本)：轉檔失敗後之Word。函式簽章、轉檔結果與成功時之回傳值不變。

1. **轉檔失敗後不再留下Word**：改前於兩種情形會留下轉檔器所起之Word——Word停在訊息視窗而關不掉，以及Word開啟html或模板時回報錯誤而檔案其實已開啟(如字級極大者)；改後由轉檔器關閉該檔並結束Word，reject之原因不變。曾自行清除殘留之Word者可移除該步驟。
2. **其他程式先前已在轉檔器所起之Word內開啟同名之文件者**：改前若為同一個檔，會把它改為唯讀並於結束時關閉，若為同名之他檔，Word會跳出視窗而停住；改後reject，原因為`a document with the same file name has already been opened in this Word instance by another client`，該文件不動，重試即可。

本次調整(`1.0.116`之後的版本)：欄位、作者與最後修改者。函式簽章與成功時之回傳值不變。

1. **模板與html內之欄位只更新只用文件自身內容者，其餘保有原文字**：改前依Word之設定而定，可能換成轉檔當下之值。須更新其餘欄位者，於Word內開啟輸出檔後更新(全選後按F9)。
2. **html含須保有原文字之欄位時，其所在資料夾須可寫入**：改前不寫入html所在之資料夾；改後寫不出副本者reject `can not create a temporary copy of fpInHtml: <錯誤碼>`。html沒有此類欄位者不受影響，見〈欄位〉。
3. **宣告於html之`<style>`之欄位不成為欄位**：改後其內容成為一般文字。須為欄位者，改宣告於標籤之`style`。
4. **作者與最後修改者不再是執行者之名稱**：改前最後修改者為執行者，模板沒有作者者亦填入執行者；改後最後修改者為空字串，作者為模板自帶者，沒有者為空字串。模板開啟追蹤修訂者，轉檔所記之修訂之作者亦為空字串。據此辨識執行者之使用端須改以其他方式記錄。
5. **`opt.debug`為`true`時之警告多一個`key`**：`author`，見〈作者與最後修改者〉。以`opt.funLog`依`key`分別處理警告者，須納入此值。

## 外部執行檔

本套件轉檔時需要下列外部執行檔，不含於npm包：

| 檔名 | 用途 | 來源 |
|---|---|---|
| htmlToDocx.exe | 調用本機Microsoft Word(win32com)將Html轉為Docx | 本套件GitHub repo之`bin/`(釘選提交) |

- 首次轉檔時自動下載(或預先呼叫本套件匯出之`ensureBins()`)，以`bin/manifest.json`所載之SHA-256與大小校驗後存於`<套件根>/bin-cache/`；之後自快取取得(亦校驗)。安裝時不下載。
- 環境變數：
  - `W_BIN_CACHE=<資料夾>`：快取改放`<資料夾>/w-html2docx/`(套件所在之`node_modules`唯讀時使用，多套件可共用同一資料夾)。
  - `W_BIN_MIRROR=<資料夾或http(s)網址>`：內網鏡像，先找鏡像再連GitHub；結構為`<鏡像>/w-html2docx/<sha256>/htmlToDocx.exe`。鏡像之檔同樣以清單校驗，不符即不用。
  - `W_BIN_OFFLINE=1`：不連 GitHub，只用快取與鏡像（鏡像為網址時仍會連到該鏡像）；缺檔時錯誤(`E_OFFLINE_MISSING`)之訊息只列缺哪些檔與準備方法(不含sha256與路徑)；sha256、大小與應放之完整路徑(`cachePath`、有設鏡像時之`mirrorPath`)見該錯誤之`err.missing[]`。
- 離線部署：
  1. 在可連網之電腦設`W_BIN_CACHE=<空資料夾>`，呼叫本套件之`ensureBins()`一次(或轉檔一次)。
  2. 把該資料夾整個帶到內網電腦，設`W_BIN_MIRROR=<該資料夾>`(全離線時另設`W_BIN_OFFLINE=1`)。
- `WHtml2docx()`取不到執行檔時reject字串(wsemi之`rejectText`，含錯誤代碼，如`[E_OFFLINE_MISSING]`、`[E_HASH_MISMATCH]`)；離線缺檔之字串(`[E_OFFLINE_MISSING] …`)只含檔名與固定說明，**不含路徑與sha256**(字串無結構欄位)；直接呼叫`ensureBins()`(`WHtml2docx.ensureBins`或`w-html2docx/src/ensureBins.mjs`)則reject帶`code`之Error。
- 離線缺檔時之放置位置：`ensureBins()`之Error的`code`為`E_OFFLINE_MISSING`時，`err.missing[]`逐檔載明`name`、`sha256`、`size`、`cachePath`(應放入快取之完整路徑)、`mirrorPath`(有設鏡像時應放入鏡像之完整路徑，否則為`null`)、`url`等，**請自`cachePath`／`mirrorPath`讀取**；`WHtml2docx()`收到`[E_OFFLINE_MISSING]`字串時，於同環境呼叫`ensureBins()`即得。

```alias
import WHtml2docx from 'w-html2docx'

//部署前預先取得, 回傳{ 'htmlToDocx.exe': 絕對路徑 }
let bins = await WHtml2docx.ensureBins()
console.log(bins['htmlToDocx.exe'])
```

離線缺檔時，自`err.missing[]`讀取應放之位置：

```alias
import WHtml2docx from 'w-html2docx'

//W_BIN_OFFLINE=1且快取與鏡像皆無htmlToDocx.exe時
try {
    await WHtml2docx.ensureBins()
}
catch (err) {
    if (err.code === 'E_OFFLINE_MISSING') {
        console.log(err.missing)
        // => [ { name: 'htmlToDocx.exe', sha256: '…', size: …, cachePath: 'D:\\xxx\\…\\<sha256>\\htmlToDocx.exe', mirrorPath: null, url: '…', … } ]
    }
}
```

## Documentation
To view documentation or get support, visit [docs](https://yuda-lyu.github.io/w-html2docx/global.html).
