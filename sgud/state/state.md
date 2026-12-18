# 狀態

本檔記載當前已開發功能之最新狀態(只記現況,過程寫入`sgud/exp/experience.md`),與`sgud/rule/rulebook.md`(藍圖)比對即知尚未做到者.接續工作時先讀本檔.

最近更新:2026-12-18(hd1325:連結之跟隨、失敗訊息不回顯路徑、改用 wsemi 之檢測函數).`package.json`之`version`為`1.0.104`(本輪未動);`dependencies.wsemi`為`^1.9.116`(本輪未動),`devDependencies.w-package-tools`為`^1.1.41`.本輪之程式與測試尚未提交,由主控提交.

## 入口檢測(規則 R-INPUT-01~07,hd951、hd1325)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 輸出路徑形式 | `src/chkInput.mjs`之`chkOutFp`轉呼叫 wsemi`fsChkFileTarget`(含既存資料夾、懸空連結、上層非資料夾、具名管道/伺服器或分享根之 UNC、檔名過長之拒收),一律固定字串 reject,不回顯傳入之值 | R-INPUT-01 | `api-inputChecks`〈R-INPUT-01〉 |
| 輸出不得毀輸入 | `chkOutTarget`:路徑字串層(`isPathInside` includeSelf,`path.toNamespacedPath` 正規化)與檔案身分層(wsemi`fsIsSameFile`,涵蓋硬連結,junction,UNC 管理分享,8.3 短名)皆拒;輸入含`fpInHtml`與模板(`opt.fpInTemp`或內建`src/tmp.docx`).改前輸出即模板時模板被覆寫(R-WORD-04 之例外已改為入口拒收) | R-INPUT-02 | `api-inputChecks`〈R-INPUT-02〉;`WHtml2docx.test`⑤,⑤b |
| 連結與失敗訊息 | `fpInHtml`/`fpInTemp`/內建模板/輸出資料夾/產出之存在判定皆跟隨連結(懸空拒收),產出須非空;四則失敗訊息(兩個「不存在」、`can not create folder`、`was not generated`)為固定字串不含路徑;取不到執行檔之字串用`err.rejectText` | R-INPUT-07 | `api-inputChecks`〈R-INPUT-07 *〉、〈R-INPUT-05 isarr〉;`WHtml2docx.test`兩案 |
| 比例與數值鍵 | `imgRatioWidthMax`/`imgRatioHeightMax`以`rd.num(k,1,{gt:0,max:1})`,`imgHeightReserveLines`/`saveRetryCount`以`rd.int(k,null,{min:0})`,`saveRetryInterval`以`rd.num(k,null,{min:0})`;無效取預設,不拋錯 | R-INPUT-03,04 | 同上 |
| 字型清單 | `fontFamilies`逐元素`isestr`,任一不合整個取預設;檢測當下取副本 | R-INPUT-05 | 同上 |
| opt 讀取 | `getOptReader`:非一般物件各鍵視為未給,只讀自有屬性,每鍵一次,存取器拋錯視為未給 | R-INPUT-06 | 同上 |
| D 類保留 | H1,H6,H10,H11(使用者裁定保留現行寫法) | R-INPUT-07 | — |
| 測試替身 | `test/tools/fakeHtml2docx.mjs`以.NET Framework 內建`csc.exe`編譯替身轉檔器(不需 Word):記錄收到之 JSON,**只在夾具資料夾內寫檔**(寫到夾具外者印`error: outside the fixture folder`),預設不覆寫既有檔;`W_FAKE_OVERWRITE=1`時於夾具內覆寫既有檔(R-INPUT-02 之案啟用,使「輸入未被毀」之雜湊斷言有鑑別力) | R-INPUT-01~06 | 同上 |

## Word 實例(規則 R-WORD-01~06)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 取得 Word | `srcPython/htmlToDocx.py`之`htmlToDocx`以`wc.DispatchEx('Word.Application')`另起實例(原`Dispatch`會連上已在執行之 Word) | R-WORD-01 | 〈Word instance isolation〉① |
| 收尾 | `closeOwnWord`:只關本行程之文件;`countOtherDocs`以物件身分盤點他人文件(含受保護檢視);有他人文件或無法判定時不 Quit;`Visible`/`DisplayAlerts`已移入`try` | R-WORD-02,03 | ③④ |
| 開檔 | 模板與來源唯讀開啟;`fpOut`即該輸入檔時可寫開啟(`isSamePath`;轉檔器本身行為未改,但`WHtml2docx`入口自 hd951 起已拒收輸出即輸入,見 R-INPUT-02,故此路徑只在直接執行轉檔器時可達) | R-WORD-04 | ②(同時,錯開 1.5 秒,交錯),⑤ |
| 另存 | `saveAs2WithRetry`(h439):只對 scode `-2146823132`(兩個 Word 實例同時另存至同一資料夾之衝突)於同一份文件重試,預設 5 次,基準 300 毫秒乘[1,2)隨機倍率;用盡或他種錯誤拋出原例外(fail-closed).`WHtml2docx`之`opt.saveRetryCount`,`opt.saveRetryInterval`傳至轉檔器 | R-WORD-06 | ⑥⑦⑧⑨,〈save retry〉5 案 |
| 執行檔 | `bin/htmlToDocx.exe`為 h439 重建者(含另存重試;sha256`93151395ab40dba2f2bfbf274141695b8e93e395dd640fef0657ffcdbe0fbf77`,9521895 位元組),**待主控提交**;前版`8bc802a9fb57…`(9521857,hd408 之 Word 實例隔離,提交`f0a400e`) | R-EXE-01 | 模擬夾全套 |
| 驗證法 | `test/tools/wordInstance.mjs`(可移植輔助,含可見視窗監看,`denyCreateIn`)+`WHtml2docx.test`〈Word instance isolation〉10 案+〈save retry〉5 案(`test/tools/saveRetryProbe.py`,`saveRaceProbe.py`) | — | 修前 exe 紅,新 exe 綠 |

## 圖片內嵌(規則 R-IMG-01~05,R-EXE-01)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 本機圖與網址圖內嵌 | `srcPython/htmlToDocx.py`之`embedLinkedPictures`於`FormattedText`複製後對`InlineShapes`與`Shapes`之連結圖設`SavePictureWithDocument=True`+`BreakLink()`;輸出 docx 無 External 圖片關聯,`a:blip`為`r:embed` | R-IMG-01 | `WHtml2docx.test`〈local pictures〉 |
| 解析不到即失敗 | 斷開後仍可讀`SourceFullName`者→`LinkedPictureError`,stderr 每來源一行,stdout`error: ...`,離開碼 1,不另存;`WHtml2docx`以`code[1]:\n...`字串 reject(JS 行為未改,僅補 JSDoc) | R-IMG-02,03 | 同 |
| data URI 圖 | 行為不變(圖數,尺寸) | R-IMG-04 | 同 |
| 路徑寫法 | README〈圖片〉與〈Breaking changes〉已寫(反斜線絕對,相對原字,`file:///`原字可;正斜線絕對,百分比編碼不可) | R-IMG-05 | — |
| 轉檔器建置 | `srcPython/build.bat`輸出`..\bin\htmlToDocx.exe`;`srcPython/說明.txt`已更新;`src/htmlToDocx.exe`不更新 | R-EXE-01 | `unit-binManifest` |

## 外部執行檔(規則 R-BIN-01~08)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 執行檔存放 | `bin/htmlToDocx.exe`為 h439 重建者(另存重試;sha256`93151395ab40dba2…`,9521895 位元組),待主控提交;前版`8bc802a9fb57…`(9521857,hd408 Word 實例隔離,提交`f0a400e`);更前版`b9d244e2ef64…`(9520499,圖片內嵌,提交`c9e7ea3`);`src/htmlToDocx.exe`保留舊版(舊版自主幹下載,不入 npm 包,不更新,sha256`9c763ac5…`) | R-BIN-05 | `unit-binManifest` |
| 清單 | `bin/manifest.json`,pinned,commit`f0a400e1b362ad2da2073a5f045330201db0d6d7`,1 檔(sha256`8bc802a9fb57…`,9521857)——**與`bin/htmlToDocx.exe`現不一致**(兩段式第一段:執行檔先提交,清單由主控以`genBinManifest --commit <新提交>`重產) | R-BIN-02 | `unit-binManifest`(T2) |
| 取得 | `src/ensureBins.mjs`轉呼叫 wsemi`fsEnsureBins`;`WHtml2docx`轉檔前經它取路徑;`WHtml2docx.ensureBins`供部署前預先取得;`autoDownloadFiles.mjs`為薄包裝 | R-BIN-03,06 | `api-ensureBins`,`WHtml2docx.test` |
| 已移除 | `src/downloadFiles.mjs`(`fsDownloadFile`直連),`scripts/install.mjs`及`package.json`之`postinstall` | R-BIN-03 | `unit-binManifest`(無 postinstall) |
| 忽略規則 | `.npmignore`:`/bin/*`,`!/bin/manifest.json`,`/bin-cache/`,`sgud`;`.gitignore`:`/bin-cache/` | R-BIN-01 | `unit-binManifest`(T1,S1/S5) |
| 環境變數與離線 | `W_BIN_CACHE`,`W_BIN_MIRROR`,`W_BIN_OFFLINE`;README〈外部執行檔〉已寫 | R-BIN-04,07 | `api-ensureBins`(T3~T7) |

## 驗證紀錄

- 2026-12-18(hd1325):`npm test`(本機鏡像離線,起 Word)160 passing、1 pending(真實檔案符號連結案,本機無建立權限)、0 failing;機械變異 63 個,存活者補案後重跑全殺、其餘 3 個等價;未改版、未發布.

- 2026-12-07(hd951,入口檢測):新測試檔`api-inputChecks`(69 案,以替身轉檔器,不需 Word)修後 69 passing;修前版(`W_HTML2DOCX_TEST_SRC`指向改前之`src`複本)15 passing,52 failing(51 案紅,1 個`before`鉤失敗致〈chkOutTarget〉3 案未執行):〈R-INPUT-01〉31 案紅(30 形式案＋已存在之資料夾),〈R-INPUT-02〉8 案中 7 紅(對照案修前亦綠),〈getFileId〉2,〈R-INPUT-03〉2,〈R-INPUT-04〉4,〈R-INPUT-05〉1,〈R-INPUT-06〉4.全套`test/*.test.mjs` 4 檔(`WHtml2docx.test`,`api-ensureBins`,`api-inputChecks`,`unit-binManifest`,Word 測試閘內)138 passing,0 failing,0 pending.機械變異(`mutcheck`,`--test-files test/api-inputChecks.test.mjs`)共 74 個:第 1 輪(62 案)70/74,存活 4 皆為 wsemi 診斷警告文字(`opt.debug`),補案;最終輪(69 案)`killed 74/74 survived 0`.機械運算子只改單行,另以手動「整層移除」變異於複本驗證(`W_HTML2DOCX_TEST_SRC`):拿掉路徑字串層→1 案紅,拿掉檔案身分層→4 案紅,拿掉整個拒收→8 案紅(字串層與身分層互為冗餘,單行變異殺不到整層失效).外審 go-deepseek 9 條(屬實 7,部分屬實 2)與 4 項無法判定(皆查證為非缺陷或補案),oc-deepseek 額度用盡.替身以`W_FAKE_OVERWRITE=1`於夾具內覆寫既有檔,使「輸入未被毀」之雜湊斷言有鑑別力(拿掉入口檢測之變異＋旗標→輸入確被毀).修前實測(Word 16,複本)見 R-INPUT-02 與 feedback 第 8 列.eslint 改動檔 0 錯誤;private-guard CLEAN.未實跑 w-md2docx 之測試(只讀盤點下游).

- 2026-11-27(h439,另存暫時性衝突重試):成因為兩個 Word 實例同時另存至同一資料夾之毫秒級衝突(scode `-2146823132`),非防毒,非輸出檔被占用,非負載(實證見 experience〈另存暫時性衝突〉).`WHtml2docx.test`新增〈Word instance isolation〉⑥⑦⑧⑨ 與〈save retry〉5 案(合計 68 案);於[清單重產後]之模擬夾(新 exe+重算清單)全套 `mocha --parallel "test/*.test.mjs"` 68 passing / 0 failing / 0 pending;repo 內`npm test`在清單重產前有預期之紅(T2 與依清單取得 exe 之案,同 hd408 第一段).修前(HEAD 之 exe 與 py)新案全紅(⑥⑦⑧⑨ 與〈save retry〉before 鉤子,5 failing);19 項變異(py 14 項:不重試,多重試一次,用盡回成功,任何錯誤皆重試,無隨機倍率,不等待,負次數被採用,預設次數,預設間隔,呼叫點改回直接另存,錯誤碼不符,忽略次數,忽略間隔,間隔不判上限;JS 5 項:不送次數,不送間隔,次數不轉型,間隔 0 視為無效,次數 0 視為無效)全被殺;`saveRaceProbe.py`連跑 20 次(各 30 輪)修後 0 失敗,每次經重試成功 2~17 次(鑑別力前提成立),無重試之變異版每次 1~19 次失敗;eslint 0;private-guard CLEAN.

- 2026-11-18(跟跑 wsemi 1.9.64,V20):離線缺檔(`E_OFFLINE_MISSING`)之訊息不再含 sha256、大小與路徑,`api-ensureBins` T6 兩案改驗`err.missing[]`欄位(`name`、`sha256`、`size`、`cachePath`、`mirrorPath`),`WHtml2docx()`之字串改為只含檔名與「呼叫`ensureBins()`讀`err.missing[]`」之固定說明,README〈外部執行檔〉已補放置位置之讀法;全套 `npm test` 59 passing / 0 failing(修前 57 passing + 2 failing;另一次全套曾見〈Word instance isolation〉之「②兩行程並行轉檔」1 案偶發紅〔Word 回報無法儲存〕,與離線缺檔無關,同組重跑 5 次 5/5 綠、全套重跑 1 次全綠);包裝之 2 式變異(字串夾帶快取路徑、改回透傳)皆被 `WHtml2docx.test` 之離線缺檔字串案殺.

- 2026-10-28:`unit-binManifest`(7),`api-ensureBins`(11)新增;`WHtml2docx.test`(20,含新增 1 案,以本機鏡像供檔,實際調用 Word 轉檔)全綠.T8(主幹模式)不適用.
- 2026-10-29(html2docx-run01):`WHtml2docx.test`新增〈local pictures〉15 案(`api-ensureBins`11,`unit-binManifest`7,`WHtml2docx.test`35,合計 53).於[清單重產後]之模擬夾(新 exe+清單改為其 sha256/size)全套 53 passing;repo 內`npm test`在清單重產前為 12 passing,31 failing,31 項皆為清單與`bin/`不符所致(T2、依清單取 exe 之`WHtml2docx.test`與`api-ensureBins`各案),重產清單後應轉綠.修前(舊 exe)跑〈local pictures〉為 13 failing;變異 M1~M7 除等價之 M4(省略`SavePictureWithDocument=True`)外皆被殺.
- 現況(2026-12-15,wsemi 1.9.114;未發布): `src/ensureBins.mjs` 只把使用端之 `opt` 以 `callerOpt` 交給 wsemi `fsEnsureBins`,由 wsemi 一處檢測(非一般物件或不可讀即以 `E_ARG` 拒收,只取自有屬性、每鍵讀一次,不收 `pkgRoot`、`floatingManifestUrl`),本套件不自行解構.測試 `test/unit-ensureBinsOpt.test.mjs`(4 案).

- 2026-11-10(hd408 第一段):`WHtml2docx.test`新增〈Word instance isolation〉6 案(合計 59).修前 exe:①③②a④ 4 failing,②b 懸住並跳出可見「檔案使用中」;新 exe(`8bc802a9…`)於[清單重產後]之模擬夾全套 59 passing;repo 內`npm test`在清單重產前為 12 passing,32 failing(皆清單與`bin/`不符).新舊輸出 docx 比對差異在 Word 逐次雜訊內.外審 terra 22 條(屬實 16,部分屬實 6).

## 已知缺口與待辦

- `\\?\C:\<檔名>`與`\\?\C:\<不存在之資料夾>\…`之`fpOutDocx`於入口被拒(`must be under a folder`):wsemi`fsChkFileTarget`之限制(`statSync('\\?\C:\')`回`EISDIR`),套件端(實測 Word 另存`\\?\<磁碟>:\`路徑本即失敗,實際可用範圍未減)不繞道,待 wsemi 處理(feedback).
- `errTemp`(轉檔器 stdout/stderr)照舊附轉檔器原文,其中可能含路徑(非本輪四則訊息).
- **清單待重產(h439 第二段)**:主控提交並推送新`bin/htmlToDocx.exe`(與`srcPython/htmlToDocx.py`,`src/WHtml2docx.mjs`,測試,README,sgud)後,執行`node toolg/genBinManifest.mjs --commit <新提交>`重產`bin/manifest.json`,再跑全套(R-BIN-08).重產前`npm test`有預期之紅(T2,及依清單取得 exe 之案).
- 另存重試(h439)之限制:只對 scode `-2146823132` 重試;衝突機轉(兩實例同夾建立暫存檔之競態)為推論,無系統層(Procmon 類)證據;根本避開法為令並行轉檔之輸出分屬不同資料夾(README〈並行轉檔與另存重試〉).⑨ 與〈save retry〉須本機有 python 與 pywin32(無則略過並印出原因,不略過即全綠之前提).他三個 Word 套件(w-docx2html,w-docx-split,w-docx2pdf)之同形風險未實測(見 feedback 第 7 列).
- Word 實例隔離之未實測格:使用者開著可見之互動 Word 時(不得開可見視窗,依 R-WORD-01 之機轉推論不受影響);轉檔中使用者自檔案總管開 docx 是否經 DDE 進入本行程之隱藏實例(若進入,R-WORD-02 見外來文件即不 Quit);`countOtherDocs`之「無法判定→保留實例」分支無法注入,只以讀碼驗證.
- Word 實例隔離之已知限制(外審 hd408):他行程(舊寫法)先 Quit 本行程之實例,或取用本行程已開之同一文件物件時,本行程仍會失敗或關掉該文件,須對方改用`DispatchEx`(w-docx2html,w-docx-split,w-docx2pdf 由主控另派);盤點與 Quit 之間他人仍可連入;保留實例時之 stderr 提示 JS 端不轉出(`WHtml2docx`成功只回`ok`);`DispatchEx`本身於取得控制代碼前失敗時無從收尾;轉檔器被`opt.timeout`強制結束時 WINWORD 不在其行程樹(JSDoc 已載);指定模板之巨集安全性(`AutomationSecurity`未設)屬改前既有設計,未處理.
- `dist/w-html2docx.umd.js`仍是舊建置,發布時自動重新產製.
- `docs/`(JSDoc 靜態站)未重新產製,屬發布流程.
- 下游 w-md2docx 的`src/utils.mjs`之`exeFound`診斷以 cwd 的`src/htmlToDocx.exe`查找,本改造後執行檔在`bin-cache/`,該診斷將恆為 false(僅診斷顯示,不影響轉檔);由 w-md2docx 主責處理.w-md2html(關閉 base64 時改以絕對路徑引用圖)與 w-md2docx 為路徑方案之下游,見審計 md2docx-run01.
- 範圍外未處理:html 之表格儲存格`background`屬性之圖不在`InlineShapes`/`Shapes`內,本輪未驗證其轉檔後是否內嵌;模板本身若帶有解析不到之連結圖,現會使轉檔失敗(整份文件的連結圖皆檢查).
- 發布與清單之提交由使用者/主控進行.
