# 規則帳本(藍圖)

本檔以規則為單位記程式碼須長成什麼樣,附盤點指令與判準.與`sgud/state/state.md`(現況)比對即知尚未做到者.分冊:`rulebook_converter.md`(轉檔器之共通規則與後處理,R-WORD-08 起、R-POST),`rulebook_fields.md`(欄位之更新與執行環境之名稱,R-FIELD、R-AUTHOR).

## R-BIN 外部執行檔之存放、下載、校驗與離線

制式規格:主控之〈外部執行檔之存放下載校驗與離線〉(dspec;本套件為 B 類改造,釘選模式,2026-10-28 bin-html2docx).**本節只摘要,細節以規格為準,不重述**;主控帳本 G10 登記站點全集.

| 規則 | 內容 | 規格條 | 測試 |
| --- | --- | --- | --- |
| R-BIN-01 | npm 包只含`bin/manifest.json`:`.npmignore`列`/bin/*`,`!/bin/manifest.json`,`/bin-cache/`,`src/htmlToDocx.exe`;`.gitignore`列`/bin-cache/`;`.gitattributes`設`bin/** binary` | S1,S5,F12 | `unit-binManifest`(T1) |
| R-BIN-02 | `bin/manifest.json`(`mode: pinned`,`commit`為含`bin/`實檔之 40 碼提交)由`toolg/genBinManifest.mjs --commit <提交>`依實檔產生,不手寫;清單與`bin/`實檔之 sha256/大小一致 | M1,M2,M4,U1 | `unit-binManifest`(T2) |
| R-BIN-03 | 取得`htmlToDocx.exe`之路徑只經`src/ensureBins.mjs`(轉呼叫 wsemi`fsEnsureBins`);**不得**自寫下載,快取,鏡像,校驗;不得在`postinstall`下載;`WHtml2docx`於轉檔前取路徑,取不到以字串 reject(含`[code]`);**離線缺檔(`E_OFFLINE_MISSING`)之訊息不帶路徑與 sha256**(輸入參數檢測 V20,2026-11-18):`ensureBins()`/`autoDownloadFiles()` 之 Error 訊息只含檔名與準備方法,sha256、大小、`cachePath`、`mirrorPath`、`url` 見`err.missing[]`;`WHtml2docx`(字串無結構欄位)取不到時之字串一律為 wsemi 之`err.rejectText`(`[CODE] message` 單行;非非空字串者退固定字串`can not get htmlToDocx.exe`),不自組 | D1,D2,E2,E3,O3,T6,V20 | `api-ensureBins`(T6 兩案斷言`err.missing[]`欄位且訊息不含 sha256 與路徑),`WHtml2docx.test`(input checks;離線缺檔字串案另以`WHtml2docx.ensureBins()`之`err.missing[]`驗放置位置),`api-inputChecks`〈R-INPUT-07 轉檔器取不到之拒絕字串〉 |
| R-BIN-04 | 環境變數`W_BIN_CACHE`,`W_BIN_MIRROR`,`W_BIN_OFFLINE`由 wsemi 統一讀取,套件端不另解析;快取預設`<套件根>/bin-cache/<sha256>/<name>`,命中亦校驗,竄改拒用 | D3,D4,O1~O3 | `api-ensureBins`(T3~T7) |
| R-BIN-05 | 舊版相容:`src/htmlToDocx.exe`保留於 repo(舊版自主幹該路徑下載;不入 npm 包),至舊版淘汰後另案移除;`src/autoDownloadFiles.mjs`保留為薄包裝(回傳`{ fpExe }`,經`ensureBins`),供舊深層匯入 | S2 | `unit-binManifest`,`api-ensureBins` |
| R-BIN-06 | 匯出`ensureBins`以靜態屬性`WHtml2docx.ensureBins`提供,**不加具名匯出**(UMD 打包後 default 形態須不變) | E2 | `api-ensureBins` |
| R-BIN-07 | README 須有〈外部執行檔〉一節(檔,首次使用下載,三個環境變數,離線部署步驟) | O5 | — |
| R-BIN-08 | 更新執行檔:替換`bin/`內檔 → 提交並推 GitHub(得提交雜湊)→`node toolg/genBinManifest.mjs --commit <該提交>` → 測試 → 發布新版;兩步提交,執行檔之提交在前 | U1 | `unit-binManifest` |

盤點指令:

```
主控工具 scan-bins(--only w-html2docx)
git grep -n "fsDownloadFile\b\|fsDownloadFileVerify\|postinstall" -- src package.json
```

判準:`src/`內除`ensureBins.mjs`外不得出現下載/校驗/快取邏輯;`package.json`之`scripts`不得有`postinstall`;`npm pack --dry-run`之`bin/`下只有`manifest.json`.

## R-IMG 圖片內嵌與轉檔器建置

來源:Gitea semi/opensrcOper #20 之審計 md2docx-run01(2026-10-29,路徑方案:w-md2html 改以本機路徑引用圖,由本套件之轉檔器讀檔內嵌;三套件 w-html2docx,w-md2html 先發,w-md2docx 最後).

| 規則 | 內容 | 站點 | 測試 |
| --- | --- | --- | --- |
| R-IMG-01 | `FormattedText`複製進模板後,對`InlineShapes`與`Shapes`(浮動圖片)之連結圖設`LinkFormat.SavePictureWithDocument=True`並`BreakLink()`.輸出 docx 之圖片關聯**無**`TargetMode="External"`,`<a:blip>`/`<asvg:svgBlip>`為`r:embed`(無`r:link`),`word/media/`有對應圖(png/jpg 位元組同來源;svg 為向量加 png 預覽,Word 會重寫 svg 內容) | `srcPython/htmlToDocx.py`之`embedLinkedPictures`(唯一調用`BreakLink`處) | `WHtml2docx.test`〈local pictures〉 |
| R-IMG-02 | 斷開後仍可讀`LinkFormat.SourceFullName`者(Word 解析不到之來源:圖檔不存在,網址取不到,正斜線絕對路徑,百分比編碼之相對路徑與 file 網址)→ 在另存前拋`LinkedPictureError`:stderr 每個來源一行`unresolved linked picture: <SourceFullName>`,stdout`error: LinkedPictureError: N linked picture(s) ...`,離開碼 1,不產生輸出檔;`WHtml2docx`沿用`code[1]:\n...`字串 reject(含清單),不改 JS 行為 | `htmlToDocx.py`之`htmlToDocxCore`、`core` | 同 |
| R-IMG-03 | 判斷[仍為連結圖]**只能**以`LinkFormat.SourceFullName`可讀為準:非連結圖取`s.LinkFormat`亦回物件不拋例外(曾因此 10 案全誤判);不以`Type`值判斷(審計實測 SVG 之連結圖 Type 為 18 而非 4,斷開後為 17) | `getLinkedPictures` | 變異 M2,M5(見報告) |
| R-IMG-04 | data URI 圖片行為不變(圖數,顯示尺寸:320×180 px PNG→240×135 pt,240×120 px JPEG→180×90 pt) | — | 同 |
| R-IMG-05 | 本機路徑 Word 可解析:反斜線絕對路徑,相對路徑原字(相對 html 所在資料夾),`file:///`原字;不可:正斜線絕對路徑,百分比編碼之相對路徑,百分比編碼之 file 網址.http(s)網址由 Word 取回內嵌.寫於 README〈圖片〉 | README | 同 |
| R-IMG-06 | 浮動圖片(`doc.Shapes`之 Type 為 13、11、28、29,即內嵌圖、連結圖、SVG、連結之 SVG)套用與行內圖片相同之最大寬高,節取錨點所在節;**只處理來源 html 帶入者**(錨點不早於插入起點`posIns`),模板自有之浮動圖片、文字方塊、圖形、頁首頁尾之圖不處理.行內圖片之範圍維持整份內文(R-SCOPE-01) | `fitImages`,`htmlToDocxCore`(`posIns`) | `WHtml2docx.test`〈converter output〉;`unit-htmlToDocx` |
| R-IMG-07 | 最大寬高以**扣除裝訂邊後**之單頁版心計算:裝訂邊預設扣寬,`GutterPos`為上方者扣高;對稱邊界不改變寬高;兩頁併一張、書籍摺頁者 `PageWidth`、`PageHeight`為整張紙,紙橫放者每頁為寬之半(裝訂邊同上),紙直放者每頁為高之半且裝訂邊一律扣高;整張紙邊長逾 1638.35 點時該屬性溢位為負,須加回 3276.8(皆為 Word 16 實測).**不處理**(寫於 README〈已知限制〉):`w:rtlGutter`與`w:gutterAtTop`並用(COM 回報為右側而實際在上方,分不出)、上邊界為負值;分欄之節以整個版心寬計(行為不改,寫於 README) | `getContentSize`,`getImgSizeMax` | 同上 |
| R-IMG-08 | 本機`.svg`來源於斷開連結前檢查內容:格式正確之 XML 且根元素為 SVG 命名空間之`svg`;不合者不斷開連結,與解析不到之來源以同一形式列出(R-IMG-02).不讀取外部實體與外部 DTD;expat 不支援之多位元組編碼(big5 等)依宣告先解碼.why:Word 對損壞之 SVG 照樣能斷開連結,存為破圖而不報錯(實測).`data:`與網址之 SVG 不檢查;UTF-16 之 SVG 為有效 XML 而 Word 顯示為破圖,維持不變,寫於 README〈已知限制〉 | `isSvgRoot`,`isSvgFile`,`isBadSvg`,`embedLinkedPictures` | 同上 |
| R-EXE-01 | 轉檔器建置輸出為`bin/htmlToDocx.exe`(`srcPython/build.bat`:`python -m PyInstaller htmlToDocx.spec --noconfirm --clean --distpath ..\bin`);`src/htmlToDocx.exe`(S2 過渡舊路徑檔)不更新.改 python 後須重建 exe,並依 R-BIN-08 兩步提交更新清單 | `srcPython/build.bat` | `unit-binManifest`(T2) |

盤點指令:

```
git grep -n "BreakLink\|SavePictureWithDocument" -- srcPython
git grep -n "LinkFormat" -- srcPython
git grep -n -e "isBadSvg(" -e "getContentSize(" -e "doc.Shapes" -- srcPython
```

判準:輸出 docx 之`word/_rels/document.xml.rels`中類型為 image 之關聯無`TargetMode="External"`;`BreakLink`只出現在`embedLinkedPictures`.

改動範圍 → 測試:改`srcPython/*.py`→ 先跑`unit-htmlToDocx`與`unit-wordGuard`(以 python 直接執行原始碼,不需 Word,合計約 7 秒)→ 重建 exe → 清單同步後跑`WHtml2docx.test`(含〈local pictures〉〈Word instance isolation〉〈converter output〉)與`unit-binManifest`;本套件無瀏覽器 e2e.

## R-WORD Word 實例須自行建立、只結束自己者

來源:主控排程第 408 項(hd408,2026-11-10;源自下游 w-md2docx 之調查:兩行程同時轉檔互相關掉對方文件).同形站點另有 w-docx2html、w-docx-split、w-docx2pdf,由主控另派,本節之規則與驗證法為其範本.

| 規則 | 內容 | 站點 | 測試 |
| --- | --- | --- | --- |
| R-WORD-01 | 取得 Word 一律`win32com.client.DispatchEx('Word.Application')`(CoCreateInstanceEx,每次另起 WINWORD;實測已有其他 Word 時亦另起).**不得**用`Dispatch`:pywin32 之`Dispatch`內部先`pythoncom.connect`(GetActiveObject)連上已在執行之 Word(他行程之轉檔或使用者開啟者),轉完`Quit(0)`即以不儲存結束對方 | `htmlToDocx.py`之`htmlToDocx` | 〈Word instance isolation〉①②④ |
| R-WORD-02 | 只結束自己之實例,且收尾後不留下它:收尾一律經`closeOwnWord(app, docs, guard)`,次序與判準見`rulebook_converter.md`〈收尾〉.why:`DispatchEx`所建之實例仍登錄於 ROT,他行程之`Dispatch`可連上並於其中開文件(實測),此時`Quit`會不儲存而關掉對方之文件;寧可留下實例,不關他人之文件(原則 3).限制:盤點與 Quit 之間他人仍可連入;他人取用本行程已開之同一文件物件時,本行程之 Close 仍會關掉它(須對方改用`DispatchEx`) |`closeOwnWord`,`countOtherDocs`;`WordGuard.recover`、`conclude`、`_watch`、`_recoverSafely`| ④⑮;`unit-wordGuard`、`unit-htmlToDocx`〈R-WORD-02〉各案 |
| R-WORD-03 | 例外路徑不殘留:隱藏等設定(`guard.attach`)、開檔、轉換、另存同在`htmlToDocx`之`try`內;任何例外(含開檔失敗、`LinkedPictureError`)先取為單行之結果文字(`getErrorState`,不留例外物件),再經`closeOwnWord`收尾;收尾之情形不改變結果文字.逾時者另由監看回收(R-WORD-08～11) |`htmlToDocx`,`getErrorState`| ③(a)(b)(c)⑮;`unit-htmlToDocx`|
| R-WORD-04 | 模板與來源以唯讀開啟`WordGuard.openDoc(app, fp, not isSamePath(fp, fpOut))`(其內為`Documents.Open(fp, False, readOnly, False)`,位置參數依序為 FileName,ConfirmConversions,ReadOnly,AddToRecentFiles);轉檔器只`SaveAs2`至`fpOut`.why:各轉檔各一個實例,兩轉檔以可寫方式同開同一檔(如內建模板)時,後開者跳出「檔案使用中」對話框(可見)而停住(實測).**例外**:`fpOut`即該輸入檔(如以輸出覆寫模板)時可寫開啟——唯讀開啟則 Word 拒絕另存回原路徑(「這是唯讀檔案,無法儲存」,實測),轉檔器之行為不變;**但 2026-12 起`WHtml2docx`入口對`fpOutDocx`為`fpInHtml`或模板者拒收(R-INPUT-02),此例外只在直接起動轉檔器時成立**(晚於 1.0.112 起`WHtml2docx`交給轉檔器之`fpOut`為暫存檔,更不可能與輸入同檔).限制:唯讀只解此鎖檔情境,編碼、密碼、修復、安全警告等互動仍可能出現(改前即有) | `htmlToDocxCore`,`isSamePath` | ②(同時,錯開 1.5 秒,交錯,同模板同 html);⑤b(直接起動轉檔器,輸出即模板);⑤(經`WHtml2docx`則入口拒收,見 R-INPUT-02) |
| R-WORD-05 | 不開可見視窗:`app.Visible = False`,`app.DisplayAlerts = False`;測試中扮演他行程之 Word 亦一律隱藏 | `htmlToDocx`,`test/tools/wordInstance.mjs` | 全組 |
| R-WORD-06 | 另存遇暫時性衝突有界重試(主控排程第 439 項,2026-11-27):`SaveAs2`一律經`saveAs2WithRetry`,**只對**Word 回報之 scode `-2146823132`(`com_error.excepinfo[5]`,「Word 無法儲存或建立此檔案」)與`-2146822828`(「發生檔案錯誤」,同一情境之少數,2026-12-30 增)於同一份文件重試,最多`saveRetryCount`次(預設 5,0 即不重試,無效值用預設),每次等待`saveRetryInterval`毫秒(預設 300)乘以[1,2)之隨機倍率(多個失敗者不同刻再撞);每次重試於 stderr 印`save retry k/n after N ms since SaveAs2 failed with <當次之碼>`;**重試用盡或他種錯誤(含他種 scode,如輸出檔使用中`-2146822935`)即拋出原例外**(fail-closed,離開碼 1,不產生輸出檔,不得回成功).`WHtml2docx`之`opt.saveRetryCount`(非負整數),`opt.saveRetryInterval`(非負數)傳至轉檔器,無效值送 null(由轉檔器用預設);轉檔器對間隔另判範圍 0~2147483647(計時上限,超出視為未給用預設,規格〈輸入參數之檢測機制〉K3);舊版呼叫端不送此二鍵時轉檔器用預設.why:兩個 Word 實例同時另存至同一資料夾時其一偶於十餘毫秒內失敗,與負載,防毒無關(實證見 experience〈另存暫時性衝突〉);重試一次(0.2 秒)即成功.限制:此碼亦見於磁碟已滿,資料夾唯讀,屆時重試用盡(預設多等約 1.5~3 秒)後照常失敗;不屬此碼之失敗不重試 | `srcPython/htmlToDocx.py`之`saveAs2WithRetry`,`isSaveConflict`,`core`(解析二鍵);`src/WHtml2docx.mjs`(`opt`解析與送出) | ⑥⑦⑧⑨;〈save retry〉5 案 |
| R-WORD-07 | 〈不開可見視窗〉之測試判準(2026-12-22,自 w-docx2pdf 之 R-WORD-07 移植;屬測試規則,產品不變;編號與同族套件一致):**可見視窗看門狗不得在「首次見到」即結束自動化實例**.看門狗(`startVisibleWordWatch`)首次見到視窗只記 `VISIBLE`;同一視窗連續可見達 `killAfterMs`(預設 5 秒)才記 `STUCK`,屬自動化實例(命令列含 `/Automation`)者此時才結束並記 `KILLED`;`visibleSince` 只回報「Word 主視窗(類別 `OpusApp`)一出現即算」與「`STUCK`／`KILLED`」.why:Word 轉檔時偶發閃出約 13～223 毫秒即自行消失之訊息框(類別 `NUIDialog`),輪詢恰看見即結束正在轉檔之實例,使轉檔失敗或轉檔器停住;閃現是否被看見取決於輪詢相位與負載,不可作斷言依據 | `test/tools/wordInstance.mjs` 之 `startVisibleWordWatch` | 〈Word instance isolation〉全組(皆經看門狗) |

盤點指令:

```
git grep -n "Dispatch(\|DispatchEx(\|GetActiveObject\|\.Quit(" -- srcPython
git grep -n "Documents.Open(" -- srcPython
git grep -n "SaveAs2" -- srcPython
```

判準:`srcPython/`取得 Word 只有`wc.DispatchEx('Word.Application')`一處,無`Dispatch(`;`.Quit(`只在`closeOwnWord`;`Documents.Open(`只在`wordGuard.py`之`openDoc`,呼叫端之唯讀引數皆為`not isSamePath(fp, fpOut)`;`SaveAs2(`只在`wordGuard.py`之`saveDocAs`,而`saveDocAs(`只由`saveAs2WithRetry`呼叫.

驗證法(可移植):`test/tools/wordInstance.mjs`不含本套件之轉檔呼叫,他套件可原檔複製(前提寫於檔頭:Windows PowerShell 5.1、Word 2016 以後、Node 18.2 以後、於 Word 測試閘內執行)——`wordPids`,`isAutomationWord`,`waitWordGone`,`killNewAutomationWords`(只結束本組開始後新出現且命令列含`/Automation`者;無法區分他人於期間另起者,故須在測試閘內),`listDisabledItems`、`listStartupItems`、`listRecoveryItems`/`clearDisabledItems`(三處皆清,回傳實際刪除與刪除失敗者),`startHeldWord`(以 PowerShell 經 COM 另起隱藏 Word 並持有一份含未存文字之文件,扮演他行程或使用者之 Word;給`fpRead`者另以唯讀開啟該既有檔並持有,因未命名之文件沒有文件復原紀錄),`startBorrower`(以 GetActiveObject 連上隱藏之 Word、新增文件並寫入唯一未存文字,扮演舊寫法之他行程;可見之 Word 不碰;Word 忙碌時以`InvokeMember`讀寫並重試),`startVisibleWordWatch`(每 200 ms 列 WINWORD 之可見頂層視窗,自動化實例出現可見視窗即結束之;各案以`visibleSince`斷言 0 筆;短於一輪之閃現可能漏看),`startHoldServer`(扣住 http 取圖之回應,作「轉檔進行中」之確定時點).各套件仿〈Word instance isolation〉寫其轉檔呼叫;輸入無法引用 http 資源者,改以轉檔期間取樣 WINWORD 判定「另起實例」,其餘斷言(他人 Word 存活且文件不變、無殘留、無可見視窗)不依賴時點.

R-WORD-08～14、16(時限、行程認定、他人文件、強制結束後之清理、最近使用清單、結束方式、巨集、開檔拋錯或回傳空值)、收尾之次序與 R-POST(後處理之警告、零寬空格)見`rulebook_converter.md`.

## R-INPUT 入口檢測(輸出路徑,輸出不得毀輸入,opt 之值)

來源:主控排程第 951 項⑤(每日 wsemi 下游盤查 12-06 批之 H3,H4,H5,H7,低嚴重度 A 類)與同族 docx 套件(第 916 項)已定之「輸出不得毀輸入」作法;制式規格:主控之〈輸入參數之檢測機制〉(dspec;K3 寬鬆讀取,K9 訊息不含傳入之值,V4 opt 須為一般物件,V19 訊息格式).**全部檢查先於任何副作用**(建資料夾,取轉檔器,起轉檔器).

| 規則 | 內容 | 站點 | 測試 |
| --- | --- | --- | --- |
| R-INPUT-01 | `fpOutDocx`之路徑形式與既存狀態一律由 wsemi`fsChkFileTarget(fpOutDocx, 'fpOutDocx')`判定(只做唯讀查詢,不建立任何檔案或資料夾):非空白字串,不以分隔字元結尾,最末段為合法 Windows 檔名(拒`.`,`..`,尾端點或空白,保留裝置名,含`<>:"\|?*`者如資料流寫法`x.docx::$DATA`)且不超過 255 字元,非根、非`\\.\`裝置命名空間或具名管道、非只有伺服器名或分享根之 UNC;既存之一般檔(含指向一般檔之連結)可;既存資料夾、指向資料夾之連結、懸空連結、取不到狀態者不可;不存在者其最近之既存上層(跟隨連結)須為資料夾(junction 上層放行);上層資料夾名含控制字元或`<>:"\|?*`者不可(wsemi 1.9.130 起).不合以 wsemi 之**固定說明字串**reject(`invalid fpOutDocx: must be …`/`file name too long`),**不含傳入之值**,不建資料夾,不啟動轉檔器;通過後才`path.resolve`.已知落差:`\\?\C:\<檔名>`與`\\?\C:\<不存在之資料夾>\…`被判`must be under a folder`(Node 之`statSync('\\?\C:\')`回`EISDIR`,`fsChkFileTarget`視為取不到狀態;上層已存在之`\\?\`寫法與非`\\?\`寫法不受影響);屬 wsemi,見 feedback,套件端不繞道.另實測(2026-12-18,Word 16):上層已存在之`\\?\<磁碟>:\…`輸出路徑,Word 另存亦失敗(轉檔器回`指令失敗`),改前亦然,故上述落差不減少實際可用範圍;入口仍不拒收其餘`\\?\`寫法 | `src/chkInput.mjs`之`chkOutFp`;`src/WHtml2docx.mjs`(呼叫點,先於 opt 之讀取) | `api-inputChecks`〈R-INPUT-01〉(形式案含遠端具名管道與只有伺服器/分享根之 UNC、檔名過長,已存在之資料夾,上層為檔案或不存在之磁碟機,懸空與指向檔案之 junction,合法路徑,`\\?\`長路徑寫法) |
| R-INPUT-02 | **輸出不得毀輸入**:`fpOutDocx`不得為`fpInHtml`或模板(`opt.fpInTemp`,未給時為套件內建模板)之同一檔,違者 reject`invalid fpOutDocx: must not be the same file as fpInHtml`(模板為`fpInTemp`).兩層:①路徑字串(`path.toNamespacedPath`後`isPathInside(…, { includeSelf: true })`,大小寫,分隔字元與`\\?\`寫法視為同一檔);②`fpOutDocx`已存在者再比檔案身分(wsemi`fsIsSameFile`:跟隨連結之`dev`/`ino`,以 bigint 取值;ino 為 0 或取不到者回 false 不判)——UNC 管理分享,8.3 短名,經 junction 或符號連結之資料夾,硬連結皆同一檔而拒.限制:不存在之`fpOutDocx`或不提供 ino 之檔案系統只有路徑字串可判;磁碟區層級之複本(陰影複本)可能識別碼相同而被視為同一檔;**檢測與轉檔之間(檢查時間與使用時間之競態)**他行程才把`fpOutDocx`換成指向輸入之連結者不在檢測範圍(檢測當下之狀態才算;要防須由呼叫端避免並行改動輸出路徑);**檔案型符號連結**需特權才能建立(測試機建立時`EPERM`),無專屬案,判定與硬連結,junction 同走`statSync`跟隨(讀碼,未實測).**實測(修前,Word 16,複本)**:同一路徑,8.3 短名,硬連結時 Word 自行拒絕另存而 html 未毀;**UNC 管理分享時回`ok`而輸出檔實為未變之原 html(假成功)**;與模板同一檔時模板被覆寫(R-WORD-04 例外,2026-12 起於入口拒收,**不再可經`WHtml2docx`以輸出覆寫模板**);junction 之輸出資料夾於修前即因`fsIsFolder`(lstat)判不存在而 reject(2026-12-18 改為跟隨,見 R-INPUT-07) | `src/chkInput.mjs`之`chkOutTarget`;`src/WHtml2docx.mjs`(解析模板後,取轉檔器前) | `api-inputChecks`〈R-INPUT-02〉(同一路徑 6 種寫法,硬連結,junction,UNC 管理分享與 8.3 短檔名〔環境無則略過〕,模板,內建模板,對照;替身設`W_FAKE_OVERWRITE=1`使入口檢測失效時輸入檔確實被毀,雜湊斷言才有鑑別力),〈chkOutTarget〉3 案(以**不存在之路徑**單測路徑字串層:8 種寫法與對照——檔案身分層對不存在者無從判定,拿掉字串層時只有此案轉紅),〈chkOutTarget(檔案身分層)〉2 案;`WHtml2docx.test`⑤(模板同一檔,真實轉檔器路徑下不起 Word) |
| R-INPUT-03 | `opt.imgRatioWidthMax`,`opt.imgRatioHeightMax`以`rd.num(k, 1, { gt: 0, max: 1 }, …)`讀:大於 0 且至多 1 之數字或數字字串(去頭尾空白,十進位寫法),其餘取預設 1.改前`ispnum`+`cdbl`,`5`,`1.5`,`'0x10'`(16)原樣放行,`Infinity`夾成`Number.MAX_VALUE` | `src/WHtml2docx.mjs` | `api-inputChecks`〈R-INPUT-03〉 |
| R-INPUT-04 | `opt.imgHeightReserveLines`,`opt.saveRetryCount`以`rd.int(k, null, { min: 0 }, …)`讀(非負安全整數,數字或十進位數字字串),`opt.saveRetryInterval`以`rd.num(k, null, { min: 0 }, …)`讀(非負有限數);其餘為 null(不啟用,或由轉檔器採其預設).上限(間隔 0~2147483647)仍由轉檔器判.改前`'0x10'`(16),`'0b11'`(3),`2**53`以上被接受 | `src/WHtml2docx.mjs` | `api-inputChecks`〈R-INPUT-04〉;`WHtml2docx.test`⑧ |
| R-INPUT-05 | `opt.fontFamilies`為非空字串或元素皆為非空字串(`isestr`)之非空陣列;任一元素非字串或為空字串,空陣列,非字串非陣列者整個取預設`['標楷體', 'Times New Roman']`;字串視為單一元素;於檢測當下取副本(`[...v]`),其後只用該副本(getOptReader 規則 9) | `src/WHtml2docx.mjs` | `api-inputChecks`〈R-INPUT-05〉 |
| R-INPUT-06 | `opt`之讀取一律經`getOptReader('w-html2docx WHtml2docx', opt)`:opt 須為一般物件(陣列,函式,類別實例,帶繼承鍵者各鍵視為未給),只讀自有屬性且每鍵只取一次,存取器拋錯視為未給(不以拋出之錯誤物件 reject).`opt.fpInTemp`以`isestr`讀(有給須存在,訊息`invalid fpInTemp: must be an existing file`),`opt.timeout`以`rd.num`讀(0～2147483647,其餘取預設 1800000,見 R-WORD-08).診斷:`opt.debug === true`時,無效值或讀取拋錯經`opt.funLog(msg, { fn, reason, key })`(未給則`console.warn`)輸出一則警告(wsemi getOptReader 規則 7),內容只含程式常數:`invalid opt.<鍵>: must be <要求>, using default <預設值描述>`,**不含傳入之值**;要求與預設值描述(`rd`之第 4,5 引數)為本套件之常數,須與實際預設一致 | `src/WHtml2docx.mjs` | `api-inputChecks`〈R-INPUT-06〉(含已撤銷之 Proxy 與元素讀取拋錯之陣列取預設,8 個鍵皆只取一次,診斷警告之鍵,要求,預設值描述,不回顯值) |
| R-INPUT-07 | **連結跟隨、懸空拒絕**(本套件輸入為單一檔案與輸出位置,檔案連結與指向資料夾之輸出位置連結跟隨):`fpInHtml`、`opt.fpInTemp`、內建模板之存在判定一律`fsIsFile(…, { followLink: true })`;輸出資料夾判定`fsIsFolder(…, { followLink: true })`;產出判定之對象為暫存檔(R-OUT-01).**失敗訊息為固定字串、不回顯路徑**:`invalid fpInHtml: must be an existing file`,`invalid fpInTemp: must be an existing file`,`can not create folder for fpOutDocx`,`fpOutDocx was not generated`(轉檔器輸出不附於此訊息),`can not write fpOutDocx`(R-OUT-02).`fontFamilies`之陣列判定`isarr`;取不到執行檔之字串取`err.rejectText`(R-BIN-03).H1,H6,H10,H11 為 D 類(使用者裁定保留) | `src/WHtml2docx.mjs` | `api-inputChecks`〈R-INPUT-07 連結之跟隨〉〈R-INPUT-07 失敗訊息不回顯路徑〉〈R-INPUT-07 轉檔器取不到之拒絕字串〉,〈R-INPUT-05 fontFamilies之陣列判定(isarr)〉;`WHtml2docx.test`之兩個不存在案 |

盤點指令:

```
git grep -n "chkOutFp\|chkOutTarget\|getOptReader\|rd\.\(num\|int\)\|rd(" -- src
git grep -n "get(opt" -- src
git grep -n "fsIsFile(\|fsIsFolder(\|fsIsSameFile(\|fsChkFileTarget(\|\[\${" -- src
```

判準:`WHtml2docx`之 opt 讀取只經`rd`(`get(opt`不得再出現,`get(err, …)`除外);`fpOutDocx`於`chkOutFp`(內部`fsChkFileTarget`只做唯讀查詢)通過前不得被`path.resolve`或用於寫入;`chkOutTarget`先於`fsCreateFolder`與`ensureBins`;`src/`之`fsIsFile(`(5 處,其中 1 處為暫存檔之產出判定而不帶,見 R-OUT-01)與`fsIsFolder(`(2 處)皆帶`followLink: true`,`fsChkFileTarget(`、`fsIsSameFile(`各 1 處(只在`chkInput.mjs`);拒絕字串不得以`[${路徑}]`回顯傳入之路徑.

改動範圍 → 測試:改`src/WHtml2docx.mjs`之入口檢測或`src/chkInput.mjs`→ 跑`api-inputChecks`(不需 Word,以替身轉檔器`test/tools/fakeHtml2docx.mjs`,約 40 秒)與`unit-binManifest`,`api-ensureBins`;改到轉檔流程再加跑`WHtml2docx.test`(須 Word 測試閘,全機一次一個).

## R-OUT 輸出檔之寫出與就位

來源:外審(hx1761,2026-12-29).轉檔器不直接寫輸出位置,使[有檔案]只能由這一次轉檔造成.

| 規則 | 內容 | 站點 | 測試 |
| --- | --- | --- | --- |
| R-OUT-01 | 交給轉檔器之`fpOut`一律為就位處同資料夾之專屬暫存檔`wh2d-<genID(10)>.docx`(副檔名恆為`.docx`,每次呼叫一個).轉檔器結束後以`fsIsFile(fpGen, { minSize: 1 })`確認有產出且非空,才就位;未產出或空檔 reject`fpOutDocx was not generated`.**任何失敗(含逾時)原有之輸出檔不變**,並以`fsDeleteFileSafe`清掉暫存檔(逾時者由轉檔器先結束 Word,見 R-WORD-08);重試後仍刪不掉者(一直被占用,如保留未結束之 Word)留下,reject 之訊息不變,`opt.debug`為 true 時經`reportWarning`輸出一則警告,內容只有固定文字與檔名(`key`為`temporary-file`),README 與 JSDoc 寫明檔名樣式.名稱取短:Word 之完整路徑上限為 255 字元(實測 256 起失敗),暫存檔名 20 字元,故輸出資料夾路徑至多 234 字元.轉檔器之輸出以`codeCmd: 'auto'`解碼:現行者印 utf-8,快取中之舊版者印系統字碼頁,兩者之失敗訊息皆須可讀 | `src/WHtml2docx.mjs` | `api-inputChecks`〈R-OUT-01〉8 案 |
| R-OUT-02 | 就位只經 wsemi`fsRenameFileSafe(fpGen, fpFinal, { overwrite: true })`,占用類錯誤依其預設重試;仍失敗 reject 固定字串`can not write fpOutDocx`(不帶路徑).**不得**改為刪除後改名、直接覆寫或複製(讀取端會讀到半截,失敗時舊檔不存).不開`useBackupFallback`:它會連唯讀檔一併取代 | 同 | 〈R-OUT-02〉2 案 |
| R-OUT-03 | 輸出位置為檔案連結者,就位處為其目標(`fsRealPath`),連結不變,暫存檔與目標同資料夾;取不到目標者沿用輸出位置而於就位時被拒.非連結者**不換算實際路徑**,沿用呼叫端所給之寫法(junction、對應磁碟機).輸出檔有其他硬連結者只取代輸出位置(與改前 Word 另存之結果相同) | 同 | 〈R-OUT-03〉4 案(實際符號連結案於無建立權限時略過) |
| R-OUT-04 | 同一`fpOutDocx`之並行呼叫不加鎖、不拒收:各寫各的暫存檔,以最後就位者為準,內容為完整之一份 | 同 | 〈R-OUT-04〉 |
| R-OUT-05 | 建立輸出資料夾在取得轉檔器之後;其後轉檔失敗者不刪除資料夾(可能為使用者所有) | 同 | 〈R-OUT-05〉 |

盤點指令:

```
git grep -n "fpOutDocx\|fpGen\|fpFinal" -- src/WHtml2docx.mjs
git grep --untracked -n -e "fsRename" -e "fsDelete" -e "fsCreateFolder(" -e "writeFile" -e "openSync" -e "copyFile" -e "fsWrite" -e "fsCopy" -- src
```

判準:`inp`之`fpOut`只能是`fpGen`;`src/`內寫入輸出位置只有`fsRenameFileSafe(`一處,刪除只有`clearTmp`內之`fsDeleteFileSafe(`一處(對象為`fpsTmp`所登錄之暫存檔),建立資料夾只有`fsCreateFolder(`一處且在`ensureBins`之後;無`copyFile`.其餘寫檔只作用於暫存檔:`wordFiles.mjs`之`writeFileSync(`2 處(模板與 html 之副本,以`wx`建立;`fpGen`之改寫)與`docxAuthors.mjs`之`openSync(`1 處(`fpGen`之就地改寫),皆於就位之前(R-FIELD-03,R-AUTHOR-01).

改動範圍 → 測試:同 R-INPUT;動到此節者另須以真 Word 跑`WHtml2docx.test`.

## R-SCOPE 刻意之界限

| 規則 | 內容 | 出處 |
| --- | --- | --- |
| R-SCOPE-01 | 字型、段落對齊、清單間距、圖片縮放、零寬空格之處理作用於**整份內文**,含模板內文原有之內容;頁首與頁尾不受影響(Word 實測).唯一例外為浮動圖片:只處理來源帶入者(R-IMG-06).行為不改,於 README〈外部提供docx模板要點〉第 6 點與 JSDoc `opt.fpInTemp`寫明,附保留原樣之作法 | hx1761 |
| R-SCOPE-02 | `lodash-es`由 wsemi 帶入,免於`package.json`宣告(自有套件之共用依賴宣告) | 既定規則 |
| R-SCOPE-03 | `sgud/`隨 npm 包發布,`.npmignore`不列(自有套件之 npm 發布範圍) | 既定規則 |

## R-TEST 測試

- 需實際`htmlToDocx.exe`之功能測試(`WHtml2docx.test`)以`test/tools/binEnv.mjs`之`setBinEnv(tag)`取得:將`bin/`實檔放入`test/_tmp/<tag>/mirror/`,設`W_BIN_MIRROR`,`W_BIN_CACHE`,`W_BIN_OFFLINE=1`,測完還原並刪除,**不連外網,不寫`bin-cache/`**.
- R-INPUT 之測試`api-inputChecks`以替身轉檔器(`test/tools/fakeHtml2docx.mjs`:以 Windows 內建 .NET Framework 之`csc.exe`編譯,配合模擬安裝夾與本機鏡像,走完整之真實取得流程〔ensureBins 校驗,實際起行程〕,收到之 JSON 記於`runs.log`;**替身預設不覆寫既有檔且只寫於夾具資料夾之內**〔寫到夾具之外者印`error: outside the fixture folder`〕,故入口檢測被拿掉之變異與修前版亦不致毀損 repo 內檔案或在工作目錄留下雜檔;環境變數`W_FAKE_OVERWRITE=1`使替身覆寫夾具內之既存檔(只供 R-INPUT-02 之案,使「輸入檔確實被毀」可觀察,雜湊斷言才有鑑別力);`W_FAKE_MODE`(`none`、`empty`、`one`、`partial`、`slow`、`hang`)扮演沒寫檔、空檔、1 位元組、寫一半即失敗、寫一半後至`timeLimit`以逾時結束、不理會`timeLimit`而停住,`W_FAKE_STDERR`為其原樣寫至 stderr 之內容,`W_FAKE_ECHO=1`使輸出內容為來源 html,供 R-OUT 之案;多個替身並行時附加寫`runs.log`遇占用即重試)驗證,不需 Word;環境變數`W_HTML2DOCX_TEST_SRC`可令模擬安裝夾改取他處之`src/*.mjs`(修前紅,新舊對拍),預設工作目錄之`src`.替身之.NET Framework 不收`\\?\`寫法(自行失敗,與入口檢測無關),故該案只斷言入口不拒收.
- `api-ensureBins`以本機 HTTP 伺服器(port 8937)扮`raw.githubusercontent.com`(注入`fetch`改指本機,其餘網址一律拒絕),不連外網.
- 轉檔器程式之單元測試以 python 直接執行原始碼,不需 Word,本機無 python 或 pywin32 時略過:`unit-wordGuard`(`test/tools/wordGuardProbe.py`:行程與視窗以替身子行程扮演,登錄以假物件扮演,不讀寫真實登錄),`unit-htmlToDocx`(`test/tools/converterProbe.py`:以假 Word 物件走完整流程).真 Word 之輸出驗證集中於`WHtml2docx.test`〈converter output〉,模板夾具由`test/tools/tplFixture.mjs`改寫內建模板產生.⑬以`test/tools/saveTimeoutProbe.py`等到另存暫存檔出現才令時限到,不以耗時猜測.
- R-WORD-06 之測試:〈Word instance isolation〉⑥⑦⑧⑨(Word 測試閘內)與〈save retry〉6 案(以假 Word 物件,不啟動 Word,`test/tools/saveRetryProbe.py`).**無法以檔案鎖扮演**此衝突(實測:占住輸出檔得另兩種 scode `-2146822935`,`-2146822932`,占住暫存檔名`~WRD0000.tmp`等 Word 改用他名而成功),故 ⑥⑦⑧ 以`wordInstance.mjs`之`denyCreateIn`(`icacls /deny`使輸出夾暫時無法建立檔案,Word 回報同碼同訊息)扮演:⑥ 等轉檔器 stderr 之第 1 行重試行(事件同步)後`release()`,⑦ 一直擋至轉檔器結束,⑧ 經`WHtml2docx`之`opt`;⑨ 以`test/tools/saveRaceProbe.py`起兩個獨立行程各一個真實 Word 實例於約定時刻同刻另存(30 輪;`retried >= 1`為鑑別力前提,Word 日後若修正此衝突須重審);⑨ 與〈save retry〉須本機有 python 與 pywin32(建置轉檔器之相依),否則略過並印出原因.python 之呼叫一律`-I -B`(不寫`srcPython/__pycache__`).
- 〈Word instance isolation〉(16 案:①③②a②b④⑤⑤b⑥⑦⑧⑨⑩⑪⑫⑬⑭)須在**無其他 WINWORD**時執行(有則整組略過並印出原因:修前之轉檔器會借用並結束之,且④無法確定連上本行程之實例);略過或初始化前失敗時`after`不結束任何 WINWORD.扣住點伺服器以作業系統配發埠(`listen(0)`).收尾以`killNewAutomationWords`只結束本組新出現之自動化 Word;以`clearDisabledItems`清除指向 repo 內檔案之 Word 停用項目(before 於略過判定之後一次;after 只在有強制結束時)——強制結束開著文件之 Word 後,Word 將該文件列入`HKCU\Software\Microsoft\Office\16.0\Word\Resiliency\DisabledItems`,之後開該檔即跳出可見訊息框而停住(實測);開檔中被結束者先留於同層之`StartupItems`,已開啟文件而被結束者另留於`DocumentRecovery`(R-WORD-11),故三處皆清.測試是否可自動刪除使用者登錄中指向 repo 之停用項目,待主控裁示(hd408 報告〈需裁示〉).
