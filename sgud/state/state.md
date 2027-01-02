# 狀態

本檔記載當前已開發功能之最新狀態(只記現況,過程寫入`sgud/exp/experience.md`),與`sgud/rule/rulebook.md`(藍圖)比對即知尚未做到者.接續工作時先讀本檔.

最近更新:2027-01-02(欄位之處理自 w-md2docx 移入;產物不留執行 Word 之使用者名稱).`package.json`之`version`為`1.0.116`,本次改動晚於該版,`dependencies`為`fflate` `^0.8.4`(原為`devDependencies`,`src/`起用而移入)與`wsemi` `^1.9.137`.最近一次全套驗證:2027-01-02 `npm test`為 320 passing、2 pending、0 failing(略過者為檔案符號連結之案,本機無建立權限).

## 輸出檔之寫出與就位(規則 R-OUT-01~05)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 暫存檔 | 轉檔器寫至輸出資料夾內之`wh2d-<10字元>.docx`,確認非空才就位;任何失敗皆不動原有之輸出檔並清掉暫存檔;重試後仍刪不掉者(一直被占用)留下,`opt.debug`為`true`時輸出一則警告(`key`為`temporary-file`,只有檔名),reject 之訊息不變 | R-OUT-01 | `api-inputChecks`〈R-OUT-01〉 |
| 就位 | `fsRenameFileSafe`(overwrite);被占用者重試後仍失敗,reject`can not write fpOutDocx` | R-OUT-02 | 〈R-OUT-02〉 |
| 連結 | 檔案連結取代其目標;junction 沿用所給寫法;其他硬連結維持舊內容 | R-OUT-03 | 〈R-OUT-03〉(實際符號連結案於本機無建立權限而略過) |
| 並行同一輸出 | 以最後就位者為準,不加鎖 | R-OUT-04 | 〈R-OUT-04〉 |
| 輸出資料夾 | 取得轉檔器之後才建立;轉檔失敗不刪除 | R-OUT-05 | 〈R-OUT-05〉 |

## 欄位與執行環境之名稱(規則 R-FIELD-01~03、R-AUTHOR-01~03,`rulebook_fields.md`;晚於 1.0.116)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 欄位之判定與處理 | 模板與 html 所帶之欄位,只有只用文件自身內容者可由 Word 更新(是否更新由 Word 決定,本套件不另行要求),其餘保有原文字;於啟動轉檔器前處理,轉檔後還原為一般欄位;不提供選項 | R-FIELD-01、02 | `unit-docxFields`,`unit-htmlFields` |
| 接線與暫存副本 | 只有含須處理之欄位者才寫副本(html 之副本與原檔同資料夾,模板之副本於系統暫存夾),成功、失敗、逾時皆清除;來源資料夾不可寫入而須改寫者以固定字串 reject;模板讀不出者照原檔交給轉檔器 | R-FIELD-03 | `api-wordFiles`,`WHtml2docx.test`〈fields and authors〉 |
| html 之編碼 | 改寫處以外之位元組不變;UTF-8、Big5 等逐位元組,UTF-16 依 BOM,utf-7 轉為帶 BOM 之 UTF-8 | R-FIELD-02 | `unit-htmlFields`〈markHtmlBuf〉 |
| 作者與最後修改者 | 最後修改者為空字串,作者為模板自帶者或空字串;只改`docProps/core.xml`;模板開啟追蹤修訂者,本次所記之修訂亦不留名稱 | R-AUTHOR-01、02 | `unit-docxAuthors`,`api-wordFiles`,`WHtml2docx.test`〈fields and authors〉 |
| 內建模板 | 作者與最後修改者已清空 | R-AUTHOR-03 | `unit-docxInRepo` |
| 供下游取用 | `docxFields`、`htmlFields`、`docxXml`、`docxAuthors`由 w-md2docx 以`w-html2docx/src/<檔>.mjs`取用 | — | — |

## 入口檢測(規則 R-INPUT-01~07,hd951、hd1325)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 輸出路徑形式 | `src/chkInput.mjs`之`chkOutFp`轉呼叫 wsemi`fsChkFileTarget`(含既存資料夾、懸空連結、上層非資料夾、具名管道/伺服器或分享根之 UNC、檔名過長之拒收),一律固定字串 reject,不回顯傳入之值 | R-INPUT-01 | `api-inputChecks`〈R-INPUT-01〉 |
| 輸出不得毀輸入 | `chkOutTarget`:路徑字串層(`isPathInside` includeSelf,`path.toNamespacedPath` 正規化)與檔案身分層(wsemi`fsIsSameFile`,涵蓋硬連結,junction,UNC 管理分享,8.3 短名)皆拒;輸入含`fpInHtml`與模板(`opt.fpInTemp`或內建`src/tmp.docx`).改前輸出即模板時模板被覆寫(R-WORD-04 之例外已改為入口拒收) | R-INPUT-02 | `api-inputChecks`〈R-INPUT-02〉;`WHtml2docx.test`⑤,⑤b |
| 連結與失敗訊息 | `fpInHtml`/`fpInTemp`/內建模板/輸出資料夾之存在判定皆跟隨連結(懸空拒收);五則失敗訊息(兩個「不存在」、`can not create folder`、`was not generated`、`can not write`)為固定字串不含路徑;取不到執行檔之字串用`err.rejectText` | R-INPUT-07 | `api-inputChecks`〈R-INPUT-07 *〉、〈R-INPUT-05 isarr〉;`WHtml2docx.test`兩案 |
| 比例與數值鍵 | `imgRatioWidthMax`/`imgRatioHeightMax`以`rd.num(k,1,{gt:0,max:1})`,`imgHeightReserveLines`/`saveRetryCount`以`rd.int(k,null,{min:0})`,`saveRetryInterval`以`rd.num(k,null,{min:0})`;無效取預設,不拋錯 | R-INPUT-03,04 | 同上 |
| 字型清單 | `fontFamilies`逐元素`isestr`,任一不合整個取預設;檢測當下取副本 | R-INPUT-05 | 同上 |
| opt 讀取 | `getOptReader`:非一般物件各鍵視為未給,只讀自有屬性,每鍵一次,存取器拋錯視為未給 | R-INPUT-06 | 同上 |
| 轉檔時限 | `timeout`未給、`null`或無效者取`1800000`(30 分鐘),`0`為不限時;以`timeLimit`鍵交轉檔器自行計時,JS 端另加 60 秒緩衝作後備(至多 2147483647 毫秒,即計時器之上限) | R-INPUT-06,R-WORD-08 | `api-inputChecks`(以替身讀回所送之`timeLimit`) |
| D 類保留 | H1,H6,H10,H11(使用者裁定保留現行寫法) | R-INPUT-07 | — |
| 測試替身 | `test/tools/fakeHtml2docx.mjs`以.NET Framework 內建`csc.exe`編譯替身轉檔器(不需 Word):記錄收到之 JSON,**只在夾具資料夾內寫檔**(寫到夾具外者印`error: outside the fixture folder`),預設不覆寫既有檔;`W_FAKE_OVERWRITE=1`時於夾具內覆寫既有檔(R-INPUT-02 之案啟用,使「輸入未被毀」之雜湊斷言有鑑別力);`W_FAKE_MODE`、`W_FAKE_ECHO`供 R-OUT 之案 | R-INPUT-01~06,R-OUT-01~05 | 同上 |

## Word 實例(規則 R-WORD-01~14、16;08 起在`rulebook_converter.md`)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 取得 Word | `srcPython/htmlToDocx.py`之`htmlToDocx`以`wc.DispatchEx('Word.Application')`另起實例(原`Dispatch`會連上已在執行之 Word) | R-WORD-01 | 〈Word instance isolation〉① |
| 收尾 |`closeOwnWord`只關本行程之文件(含開檔拋錯而其實已開啟者);`countOtherDocs`盤點他人文件(含受保護檢視),有他人文件時不 Quit 亦不結束;文件關不掉、Quit 拋錯、讀不到文件或實例失聯者由`WordGuard.recover`確認其結束,逾 30 秒未收尾完者由監看回收;正常者不另等 Word 之行程消失 | R-WORD-02,03,16 | ③④⑮,`unit-wordGuard`,`unit-htmlToDocx`|
| 開檔 | 模板與來源唯讀開啟;`fpOut`即該輸入檔時可寫開啟(`isSamePath`;轉檔器本身行為未改,但`WHtml2docx`入口自 hd951 起已拒收輸出即輸入,見 R-INPUT-02,故此路徑只在直接執行轉檔器時可達) | R-WORD-04 | ②(同時,錯開 1.5 秒,交錯),⑤ |
| 另存 | `saveAs2WithRetry`(h439):只對 scode `-2146823132`、`-2146822828`(兩個 Word 實例同時另存至同一資料夾之衝突)於同一份文件重試,預設 5 次,基準 300 毫秒乘[1,2)隨機倍率;用盡或他種錯誤拋出原例外(fail-closed).`WHtml2docx`之`opt.saveRetryCount`,`opt.saveRetryInterval`傳至轉檔器 | R-WORD-06 | ⑥⑦⑧⑨,〈save retry〉6 案 |
| 時限 | 轉檔器依`timeLimit`自行計時(監看執行緒),到時結束自己所起之 Word,離開碼 1,stdout`error: TimeoutError: conversion exceeded <n> ms` | R-WORD-08 | 〈Word instance isolation〉⑩⑪⑬,`unit-wordGuard` |
| 結束 Word 之前提 | 映像名、命令列含`/Automation`、建立晚於轉檔器三項皆合,且無他人文件視窗才結束;不合者不結束並於 stderr 寫明 | R-WORD-09,10 | ⑫,`unit-wordGuard` |
| 強制結束後之清理 | `DisabledItems`、`StartupItems`與`DocumentRecovery`只刪本次所造成而指向本次三個檔之值並回讀,已空之`DocumentRecovery`子機碼一併移除;`~$`檔只刪本次產生者;輸出夾內 Word 自行命名之暫存檔(`~WR*.tmp`、`mso<16 進位>.tmp`)只刪結束前使用中而結束後不再使用者 | R-WORD-11 | ⑩⑪⑬,`unit-wordGuard` |
| 開檔拋錯或回傳空值 | 回傳空值(完整路徑 261 字元以上)時拋出`WordOpenError`,訊息寫明路徑過長為常見原因,不含路徑;260 字元者為 Word 之「找不到您的檔案」.拋錯而檔案其實已開啟者(實測字級 1638 點)由收尾關閉,原錯誤不變;他人先前已於同一實例開同名文件者不開檔 | R-WORD-10,16 | ③(d)⑮,`unit-wordGuard`,`unit-htmlToDocx`|
| 最近使用清單 | `Documents.Open`、`SaveAs2`皆不列入 | R-WORD-12 | ⑭,`unit-htmlToDocx` |
| 行程結束 | 釋放 COM 參照、沖出輸出後`os._exit`;另有 10 秒離開守衛 | R-WORD-13 | `unit-wordGuard` |
| 巨集 | 開檔前`AutomationSecurity=3`,一律不執行 | R-WORD-14 | `unit-wordGuard`,`unit-htmlToDocx` |
| 執行檔 |`bin/htmlToDocx.exe`(sha256`1050fbcc24683e895df94dce04fd128db9cf3c86172b264a921397a63ec904b4`,9893138 位元組,2027-01-01 重建);前版`eaa8e42dfd8f…`(9891342,提交`bf637ef`) | R-EXE-01 |`unit-binManifest`|
| 驗證法 | `test/tools/wordInstance.mjs`(可移植輔助)+`WHtml2docx.test`〈Word instance isolation〉與〈converter output〉(真 Word)+〈save retry〉、`unit-wordGuard`、`unit-htmlToDocx`(以假 Word 物件執行 python 原始碼,不需 Word) | — | 逐項改回皆轉紅 |

## 後處理(規則 R-POST-01、02)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 各步失敗 | 不中止轉檔;stderr 每步至多一行`warning: <步驟>: <處數或例外類別>`,不含內容與路徑;成功時由`WHtml2docx`於`opt.debug`為`true`時輸出,回傳值仍為`ok` | R-POST-01 | `unit-htmlToDocx`,`api-inputChecks`,〈converter output〉 |
| 零寬空格 | 只清除整段只由 U+200B 組成之段落(含儲存格);其他段落原樣保留 | R-POST-02 | 同上 |

## 圖片(規則 R-IMG-01~08,R-EXE-01)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 本機圖與網址圖內嵌 | `srcPython/htmlToDocx.py`之`embedLinkedPictures`於`FormattedText`複製後對`InlineShapes`與`Shapes`之連結圖設`SavePictureWithDocument=True`+`BreakLink()`;輸出 docx 無 External 圖片關聯,`a:blip`為`r:embed` | R-IMG-01 | `WHtml2docx.test`〈local pictures〉 |
| 解析不到即失敗 | 斷開後仍可讀`SourceFullName`者→`LinkedPictureError`,stderr 每來源一行,stdout`error: ...`,離開碼 1,不另存;`WHtml2docx`以`code[1]:\n...`字串 reject(JS 行為未改,僅補 JSDoc) | R-IMG-02,03 | 同 |
| data URI 圖 | 行為不變(圖數,尺寸) | R-IMG-04 | 同 |
| 路徑寫法 | README〈圖片〉與〈Breaking changes〉已寫(反斜線絕對,相對原字,`file:///`原字可;正斜線絕對,百分比編碼不可) | R-IMG-05 | — |
| 浮動圖片 | 來源帶入之浮動圖套用與行內圖相同之最大寬高與預留格數;模板自有之浮動圖、文字方塊、圖形不處理 | R-IMG-06 | 〈converter output〉,`unit-htmlToDocx` |
| 裝訂邊 | 最大寬高以扣除裝訂邊後之單頁版心計算;多欄者仍以整個版心計(README〈已知限制〉) | R-IMG-07 | 同 |
| SVG 檔 | 內嵌前檢查為格式正確且根元素為 SVG 命名空間之`svg`,不合者與解析不到之圖同一形式拒絕 | R-IMG-08 | 同 |
| 轉檔器建置 | `srcPython/build.bat`輸出`..\bin\htmlToDocx.exe`;`srcPython/說明.txt`已更新;`src/htmlToDocx.exe`不更新 | R-EXE-01 | `unit-binManifest` |

## 外部執行檔(規則 R-BIN-01~08)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 執行檔存放 | `bin/htmlToDocx.exe`為 dp2039c 重建者(sha256`eaa8e42dfd8f3cb5…`,9891342 位元組);前版`63cd8c147b39…`(9888207,時限與回收,提交`89bb4bd`)、`93151395ab40…`(9521895,另存重試,提交`b899f0a`)、`8bc802a9fb57…`(9521857,Word 實例隔離,提交`f0a400e`)、`b9d244e2ef64…`(9520499,圖片內嵌,提交`c9e7ea3`);`src/htmlToDocx.exe`保留舊版(舊版自主幹下載,不入 npm 包,不更新,sha256`9c763ac5…`) | R-BIN-05 | `unit-binManifest` |
| 清單 | `bin/manifest.json`,pinned,1 檔(sha256`1050fbcc2468…`,9893138),與`bin/htmlToDocx.exe`一致;`commit`欄為含該執行檔之提交,換版時於執行檔提交並推出後重產 | R-BIN-02 | `unit-binManifest`(T2) |
| 取得 | `src/ensureBins.mjs`轉呼叫 wsemi`fsEnsureBins`;`WHtml2docx`轉檔前經它取路徑;`WHtml2docx.ensureBins`供部署前預先取得;`autoDownloadFiles.mjs`為薄包裝 | R-BIN-03,06 | `api-ensureBins`,`WHtml2docx.test` |
| 已移除 | `src/downloadFiles.mjs`(`fsDownloadFile`直連),`scripts/install.mjs`及`package.json`之`postinstall` | R-BIN-03 | `unit-binManifest`(無 postinstall) |
| 忽略規則 | `.npmignore`:`/bin/*`,`!/bin/manifest.json`,`/bin-cache/`;不列`sgud`,`sgud/`隨 npm 包發布(R-SCOPE-03);`.gitignore`:`/bin-cache/` | R-BIN-01 | `unit-binManifest`(T1,S1/S5) |
| 環境變數與離線 | `W_BIN_CACHE`,`W_BIN_MIRROR`,`W_BIN_OFFLINE`;README〈外部執行檔〉已寫 | R-BIN-04,07 | `api-ensureBins`(T3~T7) |

## 驗證紀錄

- 2027-01-02(欄位與作者):全套`npm test` 320 passing、2 pending、0 failing;改前之`src`跑`api-wordFiles` 11 案皆紅;機械變異 自 1,377 項抽樣 492 項而涵蓋每一可變異行,473 項由測試看出(含使程式不終止者 10 項),其餘 19 項為等價.新舊對拍(真 Word,4 份 html,含 Word 另存者):扣除 Word 每次存檔重新產生之識別碼後,只有作者欄不同.模板 100 MB 與 html 50 MB 之處理時間與記憶體:模板 100 MB 至多約 1 秒、371 MB;html 50 MB 至多約 1.6 秒、436 MB.

- 2026-12-31(dp2039c,共通檔一併清除`DocumentRecovery`):全套`npm test` 231 passing、2 pending(實際檔案符號連結,本機無建立權限)、0 failing.共通檔逐項改回 15 式,皆轉紅;改前之程式跑新案皆紅(`unit-wordGuard`新增之 6 案、真 Word 之⑩⑫⑬).新舊執行檔對拍 8 個樣本(同下):去除逐次識別碼與字型表之次序後 0 部件相異(字型表之次序於同一執行檔連轉兩次亦會不同).

- 2026-12-31(dp2039b,共通檔兩項與失敗清理之警告):全套`npm test` 225 passing、2 pending(實際檔案符號連結,本機無建立權限)、0 failing;機械變異 31 項全被殺.共通檔逐項改回 18 式,17 式轉紅,其餘 1 式等價(結束後不再核對是否仍使用中:仍使用中者本來就刪不掉).改前之程式跑新案皆紅.新舊執行檔對拍 8 個樣本(含格線、浮動圖、裝訂邊、鎖定內容、字型):去除逐次識別碼後 0 部件相異.

- 2026-12-30(hw1792,轉檔器修正輪):全套`npm test` 220 passing、2 pending(實際檔案符號連結,本機無建立權限)、0 failing;機械變異 52 項全被殺(4 項補案後).全套首次曾紅 1 案(⑨):兩個 Word 同刻另存之第二個錯誤碼`-2146822828`,已納入 R-WORD-06 之重試.改前之`src`跑`api-inputChecks`7 案紅;轉檔器與 JS 端共 34 處逐項改回,皆有案轉紅(python 端以直接執行原始碼驗證,不重建執行檔).新舊執行檔對拍 20 個樣本:11 個全同,其餘為浮動圖片、裝訂邊、零寬空格與 SVG 檢查之預期差異.連續轉檔 150 次與三行程同時轉檔 30 次皆成功,0 次未結束,無殘留 WINWORD 與解壓夾.下游 w-md2docx 四個測試檔以本工作樹跑 176 passing、1 pending、0 failing.

- 2026-12-29(hx1761,外審四件之修正):輸出檔改為暫存檔就位(R-OUT-01~05),新增 14 案;改前之`src`跑新案 13 紅、1 略過(實際檔案符號連結),逐項改回皆有案轉紅.新舊對拍 8 組(含格線模板、模板有內容、junction、UNC、`.doc`、無副檔名)以真 Word 進行:7 組之`document.xml`去除逐次識別碼後全同,其餘部件之差異只有 Word 逐次配號與次序;無副檔名者改前 reject、改後成功.並行案曾偶發紅(7/145 輪),為替身附加寫記錄檔互撞,修替身後 0/135 輪.全套`npm test` 176 passing、2 pending(實際檔案符號連結,本機無建立權限)、0 failing;機械變異 47 項,44 項被殺,3 項等價.輸出資料夾長度上限以真 Word 確認:234 字元成功,235 字元 reject(改前成功).

- 2026-12-18(hd1325):`npm test`(本機鏡像離線,起 Word)160 passing、1 pending(真實檔案符號連結案,本機無建立權限)、0 failing;機械變異 63 個,存活者補案後重跑全殺、其餘 3 個等價;未改版、未發布.

- 2026-12-07(hd951,入口檢測):新測試檔`api-inputChecks`(69 案,以替身轉檔器,不需 Word)修後 69 passing;修前版(`W_HTML2DOCX_TEST_SRC`指向改前之`src`複本)15 passing,52 failing(51 案紅,1 個`before`鉤失敗致〈chkOutTarget〉3 案未執行):〈R-INPUT-01〉31 案紅(30 形式案＋已存在之資料夾),〈R-INPUT-02〉8 案中 7 紅(對照案修前亦綠),〈getFileId〉2,〈R-INPUT-03〉2,〈R-INPUT-04〉4,〈R-INPUT-05〉1,〈R-INPUT-06〉4.全套`test/*.test.mjs` 4 檔(`WHtml2docx.test`,`api-ensureBins`,`api-inputChecks`,`unit-binManifest`,Word 測試閘內)138 passing,0 failing,0 pending.機械變異(`mutcheck`,`--test-files test/api-inputChecks.test.mjs`)共 74 個:第 1 輪(62 案)70/74,存活 4 皆為 wsemi 診斷警告文字(`opt.debug`),補案;最終輪(69 案)`killed 74/74 survived 0`.機械運算子只改單行,另以手動「整層移除」變異於複本驗證(`W_HTML2DOCX_TEST_SRC`):拿掉路徑字串層→1 案紅,拿掉檔案身分層→4 案紅,拿掉整個拒收→8 案紅(字串層與身分層互為冗餘,單行變異殺不到整層失效).外審 go-deepseek 9 條(屬實 7,部分屬實 2)與 4 項無法判定(皆查證為非缺陷或補案),oc-deepseek 額度用盡.替身以`W_FAKE_OVERWRITE=1`於夾具內覆寫既有檔,使「輸入未被毀」之雜湊斷言有鑑別力(拿掉入口檢測之變異＋旗標→輸入確被毀).修前實測(Word 16,複本)見 R-INPUT-02 與 feedback 第 8 列.eslint 改動檔 0 錯誤;private-guard CLEAN.未實跑 w-md2docx 之測試(只讀盤點下游).

- 2026-11-27(h439,另存暫時性衝突重試):成因為兩個 Word 實例同時另存至同一資料夾之毫秒級衝突(scode `-2146823132`),非防毒,非輸出檔被占用,非負載(實證見 experience〈另存暫時性衝突〉).`WHtml2docx.test`新增〈Word instance isolation〉⑥⑦⑧⑨ 與〈save retry〉5 案(合計 68 案);於[清單重產後]之模擬夾(新 exe+重算清單)全套 `mocha --parallel "test/*.test.mjs"` 68 passing / 0 failing / 0 pending;repo 內`npm test`在清單重產前有預期之紅(T2 與依清單取得 exe 之案,同 hd408 第一段).修前(HEAD 之 exe 與 py)新案全紅(⑥⑦⑧⑨ 與〈save retry〉before 鉤子,5 failing);19 項變異(py 14 項:不重試,多重試一次,用盡回成功,任何錯誤皆重試,無隨機倍率,不等待,負次數被採用,預設次數,預設間隔,呼叫點改回直接另存,錯誤碼不符,忽略次數,忽略間隔,間隔不判上限;JS 5 項:不送次數,不送間隔,次數不轉型,間隔 0 視為無效,次數 0 視為無效)全被殺;`saveRaceProbe.py`連跑 20 次(各 30 輪)修後 0 失敗,每次經重試成功 2~17 次(鑑別力前提成立),無重試之變異版每次 1~19 次失敗;eslint 0;private-guard CLEAN.

- 2026-11-18(跟跑 wsemi 1.9.64,V20):離線缺檔(`E_OFFLINE_MISSING`)之訊息不再含 sha256、大小與路徑,`api-ensureBins` T6 兩案改驗`err.missing[]`欄位(`name`、`sha256`、`size`、`cachePath`、`mirrorPath`),`WHtml2docx()`之字串改為只含檔名與「呼叫`ensureBins()`讀`err.missing[]`」之固定說明,README〈外部執行檔〉已補放置位置之讀法;全套 `npm test` 59 passing / 0 failing(修前 57 passing + 2 failing;另一次全套曾見〈Word instance isolation〉之「②兩行程並行轉檔」1 案偶發紅〔Word 回報無法儲存〕,與離線缺檔無關,同組重跑 5 次 5/5 綠、全套重跑 1 次全綠);包裝之 2 式變異(字串夾帶快取路徑、改回透傳)皆被 `WHtml2docx.test` 之離線缺檔字串案殺.

- 2026-10-28:`unit-binManifest`(7),`api-ensureBins`(11)新增;`WHtml2docx.test`(20,含新增 1 案,以本機鏡像供檔,實際調用 Word 轉檔)全綠.T8(主幹模式)不適用.
- 2026-10-29(html2docx-run01):`WHtml2docx.test`新增〈local pictures〉15 案(`api-ensureBins`11,`unit-binManifest`7,`WHtml2docx.test`35,合計 53).於[清單重產後]之模擬夾(新 exe+清單改為其 sha256/size)全套 53 passing;repo 內`npm test`在清單重產前為 12 passing,31 failing,31 項皆為清單與`bin/`不符所致(T2、依清單取 exe 之`WHtml2docx.test`與`api-ensureBins`各案),重產清單後應轉綠.修前(舊 exe)跑〈local pictures〉為 13 failing;變異 M1~M7 除等價之 M4(省略`SavePictureWithDocument=True`)外皆被殺.
- 現況(2026-12-15,wsemi 1.9.114;未發布): `src/ensureBins.mjs` 只把使用端之 `opt` 以 `callerOpt` 交給 wsemi `fsEnsureBins`,由 wsemi 一處檢測(非一般物件或不可讀即以 `E_ARG` 拒收,只取自有屬性、每鍵讀一次,不收 `pkgRoot`、`floatingManifestUrl`),本套件不自行解構.測試 `test/unit-ensureBinsOpt.test.mjs`(4 案).

- 2026-11-10(hd408 第一段):`WHtml2docx.test`新增〈Word instance isolation〉6 案(合計 59).修前 exe:①③②a④ 4 failing,②b 懸住並跳出可見「檔案使用中」;新 exe(`8bc802a9…`)於[清單重產後]之模擬夾全套 59 passing;repo 內`npm test`在清單重產前為 12 passing,32 failing(皆清單與`bin/`不符).新舊輸出 docx 比對差異在 Word 逐次雜訊內.外審 terra 22 條(屬實 16,部分屬實 6).

## 已知缺口與待辦

- html 所連結之外部樣式表(`link`、`@import`)之內容不在欄位處理之範圍(R-FIELD〈已知限制〉).
- JS 端後備時限結束轉檔器時,系統暫存夾內留下一個`_MEI*`(README〈已知限制〉);`execProcess`之`useTmpFolder`不採用(2027-01-01 裁定),因 Word 繼承轉檔器之`TEMP`,其自身之暫存檔會落入該專用夾並隨之被刪(feedback #32).
- `\\?\C:\<檔名>`與`\\?\C:\<不存在之資料夾>\…`之`fpOutDocx`於入口被拒(`must be under a folder`):wsemi`fsChkFileTarget`之限制(`statSync('\\?\C:\')`回`EISDIR`),套件端(實測 Word 另存`\\?\<磁碟>:\`路徑本即失敗,實際可用範圍未減)不繞道,待 wsemi 處理(feedback).
- `errTemp`(轉檔器 stdout/stderr)照舊附轉檔器原文,其中可能含路徑(非本輪四則訊息).
- 模板內文含鎖定內容之內容控制項時(2026-12-30 裁定維持現狀:此類模板少見,逐段設定於段落多之文件會變慢,有使用端提出再做),字型對整份內文皆不套用(`Range.Font`設定不拋錯而無作用),現況為警告`font: 1`並寫入 README〈外部提供docx模板要點〉;改為逐段設定即可套用於控制項以外之文字(feedback #21).
- 版心計算不處理者(README〈已知限制〉):多欄者以整個版心計而非欄寬;右側與上方裝訂邊並用(`w:rtlGutter`與`w:gutterAtTop`);上邊界為負值(固定位置)者.
- 以 UTF-16 儲存之 SVG 通過檢查而於 Word 顯示為破圖(改前即如此).
- 沒有`xmlns`之 svg,與內容為 png 而副檔名為`.svg`者一律拒絕(2026-12-30 裁定維持):Word 原可顯示,但瀏覽器以圖片載入同一檔時亦不顯示,且補一個屬性或改副檔名即可.
- 轉檔器行程被外部強制結束時(工作管理員、`taskkill`、JS 端後備時限),Word、`StartupItems`與`DocumentRecovery`之登錄值與單檔 exe 之解壓夾會留下,本套件不回收.
- 任一 Word 啟動時會接手登錄`Word\Resiliency\DocumentRecovery`內行程已不在之項,隱藏之自動化實例隨即將其移除(Word 自身之行為,以沒有自動復原檔之項目實測).故使用者之 Word 曾異常結束而尚未重開時,其間若有轉檔,那些項目會先被移除;有自動復原檔(`*.asd`)者是否亦然未驗.
- 到時結束後未見自動復原檔:6 種時點與 2 種「他行程之 Word 亦在」之情境,`%APPDATA%\Microsoft\Word`皆沒有新增`*.asd`(每次開檔至結束約數秒,短於 Word 預設之自動儲存間隔 10 分鐘).時限設得較長而 Word 已自動儲存過者未驗;若有留下,本套件不刪除.
- 轉檔器偶不結束(hx1761 見 1 次:輸出已寫好、Word 已結束而轉檔器仍在,約 75 次中 1 次):成因未明.現以`os._exit`與 10 秒離開守衛處理(R-WORD-13),重建後之執行檔連續轉檔 150 次中 0 次未結束.
- 另存重試(h439)之限制:只對 scode `-2146823132`、`-2146822828` 重試;衝突機轉(兩實例同夾建立暫存檔之競態)為推論,無系統層(Procmon 類)證據;根本避開法為令並行轉檔之輸出分屬不同資料夾(README〈並行轉檔與另存重試〉).⑨ 與〈save retry〉須本機有 python 與 pywin32(無則略過並印出原因,不略過即全綠之前提).他三個 Word 套件(w-docx2html,w-docx-split,w-docx2pdf)之同形風險未實測(見 feedback 第 7 列).
- Word 實例隔離之未實測格:使用者開著可見之互動 Word 時(不得開可見視窗,依 R-WORD-01 之機轉推論不受影響);轉檔中使用者自檔案總管開 docx 是否經 DDE 進入本行程之隱藏實例(若進入,R-WORD-02 見外來文件即不 Quit);`countOtherDocs`讀不到文件者改以視窗判定,以替身驗過而未以真 Word 注入.
- Word 實例隔離之已知限制(外審 hd408):他行程(舊寫法)先 Quit 本行程之實例,或取用本行程已開之同一文件物件時,本行程仍會失敗或關掉該文件,須對方改用`DispatchEx`(w-docx2html,w-docx-split,w-docx2pdf 由主控另派);盤點與 Quit 之間他人仍可連入;保留實例時之 stderr 提示 JS 端不轉出(`WHtml2docx`成功只回`ok`);`DispatchEx`本身於取得控制代碼前失敗時無從收尾.
- `dist/w-html2docx.umd.js`仍是舊建置,發布時自動重新產製.
- `docs/`(JSDoc 靜態站)未重新產製,屬發布流程.
- 下游 w-md2docx 的`src/utils.mjs`之`exeFound`診斷以 cwd 的`src/htmlToDocx.exe`查找,本改造後執行檔在`bin-cache/`,該診斷將恆為 false(僅診斷顯示,不影響轉檔);由 w-md2docx 主責處理.w-md2html(關閉 base64 時改以絕對路徑引用圖)與 w-md2docx 為路徑方案之下游,見審計 md2docx-run01.
- 範圍外未處理:html 之表格儲存格`background`屬性之圖不在`InlineShapes`/`Shapes`內,本輪未驗證其轉檔後是否內嵌;模板本身若帶有解析不到之連結圖,現會使轉檔失敗(整份文件的連結圖皆檢查).
- 發布與清單之提交由使用者/主控進行.
