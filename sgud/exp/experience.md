# 經驗

執行時之累積經驗,留給後續嘗試,執行,判斷.

## 外部執行檔改造(2026-10-28,bin-html2docx)

- 照 wsemi-run04 報告 §8 範本即可:`toolg/genBinManifest.mjs`,`src/ensureBins.mjs`原檔複製,B 類單一檔不需改設定段(`archives`,`vendors`皆空).`genBinManifest`須`--commit <含 bin/ 實檔之已推送提交>`且`bin/`須與該提交相同,否則拒絕.
- 套件主檔為 default 匯出且 rollup 打 UMD:加具名匯出會讓`require('w-html2docx')`變成`{ default, ensureBins }`(破壞既有 CJS 使用者).故以靜態屬性`WHtml2docx.ensureBins = ensureBins`匯出.
- UMD 中`import.meta.url`被 rollup 轉成`pathToFileURL(__filename)`(CJS 分支);`dist/`與`src/`同為套件根下一層,`ensureBins.mjs`之`path.resolve(dirname, '..')`在兩處皆為套件根,已以打包後的 UMD 在「`pkg/dist` + `pkg/bin/manifest.json`」配置下實跑驗證.
- 原`WHtml2docx`以字串 reject,故取得執行檔失敗時轉為`[code] message`字串;直接呼叫`ensureBins()`才是帶`code`之 Error.
- 功能測試要實際執行檔又不能連網:`test/tools/binEnv.mjs`以`bin/`實檔組本機鏡像並設三個環境變數(離線),測完還原.快取在`test/_tmp/`,不污染`bin-cache/`.
- 離線缺檔測試對 wsemi 的記憶(同行程已校驗且檔案識別未變者不重雜湊):竄改快取檔後須讓 mtime 改變(`fs.utimesSync`)才能穩定觸發重驗,測試已加.
- `npm i wsemi@1.9.27`(Verdaccio)後`package-lock.json`會大幅變動(去掉`resolved`欄位,`version`同步為 package.json 的 1.0.38),屬本機 npm 設定之副作用,非本輪邏輯變更.
- 測試鎖兩槽曾被他套件(wsemi)占用,`--lock --lock-wait`等約 20 秒即取得;等待期間不要改會被排隊中指令載入之檔案.

## 本機圖片內嵌(2026-10-29,html2docx-run01,審計 md2docx-run01 之路徑方案)

- Word 匯入 html 時本機圖與 http 圖一律成連結圖(`LinkFormat.SavePictureWithDocument=False`),`SaveAs2`存為`TargetMode="External"`且`<a:blip>`只有`r:link`;`word/media/`只有 data URI 的圖.改法:`FormattedText`複製後逐一`SavePictureWithDocument=True`+`BreakLink()`.
- **判斷[仍為連結圖]不能靠`s.LinkFormat`取得與否**:非連結圖取`s.LinkFormat`亦回物件不拋例外,只有讀`SourceFullName`才拋.首版以前者判斷,10 案全誤判為未內嵌(全部失敗,訊息來源皆(unknown)).改以`SourceFullName`可讀為準.
- `Shapes`(浮動圖片)與`InlineShapes`是兩個集合.實測 Word 匯入 html 時:`<img align="left|right">`(含`hspace`,`vspace`)成`Shapes`(Type 11 連結圖,斷開後 13,存成`wp:anchor`);`style="float:left|right"`,`position:absolute`(含包在 div 內,有無 DOCTYPE 皆同)仍是`InlineShapes`(Type 4);VML(`<v:imagedata src>`)成`Shapes`但 Type 13 且已內嵌,非連結圖.表格儲存格`background`屬性之圖不在兩集合內.**要驗`Shapes`分支須用`align`寫法**:本輪首版測試用`position:absolute`,變異驗證(只處理`InlineShapes`之變異版)竟存活,才發現該寫法根本不產生`Shapes`——測試通過但沒走到該分支.
- Word 對解析不到之來源:`BreakLink`不拋例外,圖仍為 24×24 之連結圖,`SourceFullName`為 Word 改寫後之字串(正斜線絕對路徑→`C://專案/...`,百分比編碼→`%E5%9C%96 R2.png`之類,檔名片段仍可辨識).http 圖:`BreakLink`時 Word 向伺服器取圖(單次轉檔對同一網址請求約 6 次),404 者仍為連結圖.
- Word 對內嵌圖:png,jpg 位元組不變;svg 會被 Word 重寫(320 位元組 vs 來源 284),故測試不比對 svg 位元組;位元組相同之圖(如同一 JPEG 一為檔案一為 data URI)Word 只存一份.
- **同一台機器上同時兩個調用 Word 之行程會互相干擾**(`com_error: 訊息篩選器顯示應用程式正在忙碌中`,`RPC 伺服器無法使用`,`AttributeError: Open.Range`,`Property 'Word.Application.Visible' can not be set`),因 Dispatch 共用實例、一方 Quit 殺掉另一方.`quiet-run --lock`以`--cwd`區分套件:對同一套件之探測與測試務必用**同一個 cwd(repo 根)**取鎖,在 repo 根以包裝腳本(`spawnSync(..., { cwd })`)切到他處執行;不同 cwd 之兩指令會同時取得鎖而互撞(本輪即因探測與測試以不同 cwd 取鎖而撞,結果全作廢重跑).
- 新增調用 Word 之測試併入既有`WHtml2docx.test.mjs`(檔內循序),不另開檔:mocha`--parallel`下不同檔案會同時調用 Word.
- 模擬[清單重產後]之驗證:`bin/manifest.json`之 sha256/size 在主控提交前不可改,故於`tmp/<任務>/rc/`複製`src/`,`test/`,設定檔與新 exe,清單改為新 exe 之 sha256/size 後在該夾跑 mocha(`node ../../../node_modules/mocha/bin/mocha.js`,模組自上層`node_modules`解析),repo 之清單與索引不動.
- PyInstaller 建置約 10 秒(`python -m PyInstaller htmlToDocx.spec --noconfirm --clean --distpath ..\bin`);每次建置之位元組不同(sha256 隨之不同),故測試與清單不可預期固定雜湊,每次重建 exe 後須依 R-BIN-08 重產清單.
- `LinkFormat.SavePictureWithDocument = True`在已測情境(png,jpg,svg,本機路徑,http,行內與浮動)下可有可無:變異版只呼叫`BreakLink()`(M4)全部測試仍過.依審計原型與建議檔仍保留該行(Word 文件以其為先存圖資料再斷開之語意);若日後要精簡,先以更多情境(超大圖,唯讀來源)實證再刪.
- 變異驗證:變異版 py 複製到`tmp/<任務>/mut/<名>/`連同 spec 單獨建置成 exe,以 rc 夾逐一換入跑[local pictures]測試.

## Word 實例隔離(2026-11-10,hd408)

- pywin32 之`Dispatch('Word.Application')`=`win32com/client/dynamic.py`之`_GetGoodDispatch`:先`pythoncom.connect`(GetActiveObject),失敗才`CoCreateInstance`.故已有登錄於 ROT 之 Word(他行程之轉檔、PowerShell 起之自動化實例;使用者開啟者於失焦後登錄)時連上其一,轉完`Quit(0)`把它結束.`DispatchEx`=`CoCreateInstanceEx`,Word 為 single-use 伺服器,實測已有隱藏 Word 時兩次皆另起 WINWORD 且看到 0 份文件.
- 修前之`Quit(0)`於他人仍持有參考時,實測對方之文件被關(H 之文件讀取變 null,借用者文件數 0)——資料遺失之形態是「文件被以不儲存關閉」,行程未必結束.
- **唯讀開啟之例外**:`fpOut`與模板同路徑(以輸出覆寫模板)時,唯讀開啟之模板`SaveAs2`回原路徑被 Word 拒絕(「這是唯讀檔案,無法儲存」),修前可寫開啟則成功覆寫;故以`isSamePath`(`realpath`+`normcase`)判定同檔時改可寫開啟.外審(terra)提出,探測證實.
- 收尾判定「仍屬本行程」改以 COM 物件身分(pywin32 之`CDispatch.__eq__`比`_oleobj_`,即 IUnknown 身分),不以`FullName`:他人可能於本行程關閉後重開同一路徑;受保護檢視之文件不在`Documents`而在`ProtectedViewWindows`.讀取失敗依`com_error.hresult`分:RPC 斷線類(`0x800706BA`,`0x800706BE`,`0x80010108`)視為實例已不存在,其餘有界重試後仍失敗則保留實例.
- 借用者(PowerShell 經 GetActiveObject)在 Word 匯入中:`Documents.Count`、`Documents.Add()`可用,但`$d.Content.Text = …`報「找不到屬性 'Text'」(PS 型別轉接器取不到型別資訊);改以`$o.GetType().InvokeMember(名, GetProperty/SetProperty, …)`直接經 IDispatch 讀寫仍持續被拒約 10 秒以上,故測試改為先回報 ADDED、放行後再重試寫入.Word 不忙時兩種寫法皆可.
- **`DispatchEx`所建之實例仍可被他行程之`Dispatch`連上**(ROT 登錄,有無文件皆然),所以只改`DispatchEx`不夠:收尾若實例內有他人文件就不 Quit(`closeOwnWord`).他人先 Quit 本實例則無法防止,須對方也改.
- **兩個獨立實例以可寫方式同開同一檔,後開者跳出「檔案使用中」對話框(`bosa_sdm_msword`,可見)而停住**:修前 exe 兩轉檔同時開始時(兩者皆 CoCreate)即發生.改`DispatchEx`後同模板之並行轉檔每次都會撞到,故模板與來源須唯讀開啟(`Documents.Open(fp, False, True)`).`DisplayAlerts=False`擋不住此對話框.
- 修前 exe 在共用實例之交錯情境(甲開檔中乙連上同一實例)曾使 Word 主視窗變為可見(`tmp.docx - Word`).
- **強制結束(taskkill)開著文件之 WINWORD 後,Word 將該文件列入`HKCU\Software\Microsoft\Office\16.0\Word\Resiliency\DisabledItems`**,此後任何 Word 開該檔即跳出可見之「上次開啟時發生嚴重錯誤」訊息框(`#32770`,標題 Microsoft Word)而停住.本輪為收掉懸住之 WINWORD 而強制結束,內建模板`src/tmp.docx`因此被列入,其後每次轉檔皆停住;刪除該值即恢復.值為 REG_BINARY:前 12 位元組標頭(第 5~8 位元組為路徑位元組數,含結尾空字元),其後 UTF-16LE 路徑.測試輔助`clearDisabledItems`只清指向 repo 內檔案者.另`Resiliency`下之`PotentialDataLossInfo2`於正常收尾後亦會變動,屬 Word 自行維護之標記,不動.
- 被強制結束之 Word 亦會在模板旁留下擁有者檔`~$tmp.docx`(本輪在`src/`出現,已刪除);唯讀開啟則不產生.
- **確定性「轉檔進行中」時點**:html 引用本機 http 伺服器之圖,伺服器扣住回應時 Word 停在匯入中,但仍受理他行程之 COM 呼叫(實測約 0.3 秒內可 GetActiveObject 並新增文件).以此寫出不靠固定等待之「借用」「交錯」測試.
- PowerShell 經`GetActiveObject`取得之 Word 物件,`foreach ($x in $w.Documents)`列不出文件、`Item(i).FullName`與新文件之`Name`讀回空字串;`Documents.Count`與`Documents.Add()`正常.`New-Object -ComObject`取得者屬性讀寫正常.
- Windows PowerShell 5.1 以`-File`執行無 BOM 之 UTF-8 腳本時以 cp950 解讀,首行中文註解可吞掉換行使`param(...)`失效(參數皆為 null);暫存之 ps1 只用 ASCII.
- 測試之看門狗:每 300 ms 列出全部 WINWORD 之可見頂層視窗,出現即記錄並結束該自動化實例;新 exe 之全部 Word 測試期間 0 筆,修前 exe 則出現「檔案使用中」與可見主視窗.
- mocha`--grep`之中文經 quiet-run 再經 shell 傳遞有轉碼之虞;以`./tmp/<任務>/runmocha.mjs`之參數陣列(`spawnSync`不經 shell)傳遞,並可指定執行目錄(模擬夾)而仍以 repo 根取 Word 鎖.
- `--grep "(?=.*Word instance isolation)(?!.*1\.5)"`可排除單案而不用中文.
- 新舊 exe 之輸出比對:去除`w:rsid*`,`w14:paraId/textId/anchorId`,`wp14:anchorId/editId`,`<w:rsid w:val>`,`<w:nsid>`,`<w:tmpl>`後,差異只在`word/numbering.xml`之未使用清單層與`fontTable.xml`之次序,同一 exe 連轉兩次亦有同型差異(Word 之逐次雜訊).
- wsemi 1.9.64 起`E_OFFLINE_MISSING`之訊息只列檔名並指向「this error 之`missing`欄位」,但`WHtml2docx()`以字串 reject、無此欄位,透傳會誤導,故該碼之字串由包裝自組(只含檔名與「呼叫`ensureBins()`讀`err.missing[]`」);測試改驗`err.missing[]`欄位與「訊息不含 sha256、路徑」,字串案另於同環境呼叫`WHtml2docx.ensureBins()`驗其`err.missing[0].cachePath`.

## 另存暫時性衝突(2026-11-27,h439,主控排程第 439 項)

- **症狀**:〈Word instance isolation〉「②兩行程並行轉檔」於全機忙碌時偶發`com_error: (-2147352567, …, 'Word 無法儲存或建立此檔案。請確定用來儲存檔案的磁碟未滿且沒有寫入保護或損毀。', …, -2146823132)`,各轉檔之輸出檔名不同(`race-0-0-a.docx`,`race-0-0-b.docx`),閒置單檔重跑全綠.起初之推測為防毒掃描或輸出檔被暫時鎖住,**實測皆不是**.
- **成因(實證)**:兩個 Word 實例**同時另存至同一資料夾**時,其一偶於十餘毫秒內失敗(正常另存約 45 毫秒;失敗者 9~19 毫秒即回報).依據:①閒置無任何負載下重現:兩個獨立行程各一個`DispatchEx`實例,於約定 epoch 時刻同刻`SaveAs2`至同一資料夾,不重試時 120 次中 23 次失敗(皆為同碼同訊息);②對照:兩實例同刻另存至**不同**資料夾 118 次 0 失敗;③失敗後同一份文件隔 0.2 秒重存,12/12 成功,重存之 docx 完整且 `word/document.xml` 長度與未重試者相同;④6 核低優先權 CPU 負載(獨佔鎖,170 秒)下 118 次另存 8 次失敗(閒置 19%,負載 7%,同量級),負載不提高失敗率,只增減兩實例錯開之機率.⑤閒置時 Word 於輸出夾內建暫存檔`~WRD0000.tmp`(兩個實例皆同名,數十毫秒後更名為輸出檔),推論衝突在兩實例於同夾建暫存檔之步驟(推論;未取得 Procmon 類之系統層證據).
- **第二碼(2026-12-30)**:⑨於全套中紅一次,失敗者為`-2146822828`(5460,「發生檔案錯誤」),不在重試之列.兩實例同刻另存三輪各 260 次:首次失敗之碼 5156 共 63 次、5460 共 1 次;對照(不同資料夾)260 次 0 次.5460 者耗時 1122 毫秒才回報,當下無輸出檔,隔 0.1 秒重存成功,故同列為暫時性衝突.教訓:以[實測皆為同一碼]訂出之允許清單,樣本數決定看得到多罕見之碼(h439 為 23 次失敗,本碼約占失敗之 2%).
- **為何偶發**:原案之兩轉檔雖同時開始,Word 啟動,匯入,另存之時刻各自漂移,另存視窗(約 45 毫秒)恰好重疊才撞;原案於 6 核負載下跑一輪(112 秒)仍綠;以扣住點伺服器使兩個真實轉檔之 Word 同刻取圖後放行,閒置 10 對 0 失敗.故以真實轉檔無法穩定重現,須以兩個真實實例於約定時刻同刻另存(`test/tools/saveRaceProbe.py`).
- **文件愈小愈易撞**(無重試,每次 30 輪共 60 次另存):模板原樣 11~19 次失敗,加 2000 字 8~16,加 4 萬字 1~6,加 40 萬字 0~1,加 200 萬字 0——另存愈久兩實例愈易錯開.故探針用最小文件.同一行程內之兩個執行緒(`threading.Barrier`)因 GIL 切換(5 毫秒)精準度不足,衝突率低且常 0(首版 20 輪之`retried>=1`前提 2/8 不成立),改為兩個獨立行程以 epoch 時刻自旋.
- **替身**:此衝突**無法以檔案鎖扮演**——占住輸出檔(`FileShare.None`/讀寫/唯讀/全共享)Word 回另兩種碼(`-2146822935`「檔案正被另一處理程序使用」,`-2146822932`),輸出路徑為資料夾回`-2146823136`,輸出檔唯讀回`-2146823133`,占住暫存檔名(`~WRD0000.tmp`~`~WRD0099.tmp`,含檔案占用,資料夾同名,刪除擱置中)Word 改用他名而成功.**唯一得同碼同訊息者**:對輸出夾加拒絕建立檔案之 ACL(`icacls <夾> /deny *S-1-1-0:(WD,AD)`),解除(`/remove:d *S-1-1-0`)後重存即成功;未修之 exe 於此替身下之失敗訊息與正式環境之失敗逐字相同(僅路徑不同).故測試 ⑥⑦⑧ 以此扮演(`wordInstance.mjs`之`denyCreateIn`,附「確已擋住」之驗證,避免空過).
- **修法之選擇**:重試(於同一份文件再`SaveAs2`)而非「寫暫存名再更名」:失敗發生在 Word 內部於輸出夾建暫存檔之步驟,寫到他名之檔仍須於同夾建暫存檔,避不開;私有暫存子夾可避開衝突,但改變輸出夾內之行為(⑤輸出覆寫模板之可寫開啟,更名後之`~$`擁有者檔,殘留清理),範圍大於重試.只對`-2146823132`重試,他碼(含輸出檔使用中)不重試,以免掩蓋真正之衝突(如兩轉檔寫同一輸出路徑);用盡即拋原例外.預設 5 次,基準 300 毫秒乘[1,2)隨機倍率(實測一次 0.2 秒即成功,5 次留餘裕;隨機倍率使多個失敗者不同刻再撞;持續性原因如磁碟已滿則多等約 1.5~3 秒).
- **`htmlToDocx.py`之`if True: run()`於模組載入時即執行**(無法 import 驗證其函數):改為`if __name__ == '__main__':`;PyInstaller 打包之主程式`__name__`為`__main__`,行為不變.測試以`importlib`載入,python 一律`-I -B`(不寫`srcPython/__pycache__`).
- **穩定性與變異**:修後`saveRaceProbe.py`連跑 20 次(各 30 輪共 60 次另存)0 失敗,每次經重試而成功 2~17 次(鑑別力前提`retried>=1`皆成立;P(0) 估 1e-4 以下);無重試之變異版每次 1~19 次失敗.19 項變異全被殺(py 14,JS 5;清單見 state 驗證紀錄).變異「間隔不判上限」使轉檔器於給`saveRetryInterval: 2147483648`時睡數十日,連帶使批次變異腳本之`spawnSync(mocha)`不返回(mocha 因子行程不結束而不離開):①測試每列加`opt.timeout`(150 秒)防懸置,逾時結束轉檔器(Word 實例由 after 鉤子收);②批次腳本之`spawnSync`須設逾時;③殺懸住之轉檔器前先以命令列/路徑確認屬本組(`tmp/` 下之模擬夾).
- **診斷用多行程追加寫之記錄檔會互相覆寫**(Windows 之`open(…,'a')`於兩行程並寫時非原子):兩行程之 jsonl 少 1~2 行,故各輪之 saves 欄為 118~120,失敗數為下界;`saveRaceProbe.py`改由子行程回傳結果、父行程彙整,無此問題.
- **失誤**:診斷腳本之`Documents.Open`因相對路徑失敗(Word 以自己之工作目錄解析,須絕對路徑)而於`Quit`之前拋例外,留下 1 個`/Automation`之 WINWORD(自己起者,以 PID 結束並回驗);其後診斷腳本一律`atexit`/`finally`收尾.

## 可見視窗看門狗改為連續可見才結束(2026-12-22)

- 全套曾紅 1 次:⑤b 等到 180 秒逾時,`after` 之清除再遇 EPERM(轉檔器仍在執行);當下轉檔器 CPU 幾乎為 0、其 WINWORD 已不在、輸出 docx 已存好,單獨重跑同組 11 案全過.推斷(未重現)為看門狗於首次見到閃現之訊息框即結束正在轉檔之 Word.同族 w-docx2pdf 已於 2026-12-07 改為連續可見 5 秒才結束(R-WORD-07),本套件未同步;本日移植(函數逐字相同).
- 同族套件共用之測試工具(`test/tools/wordInstance.mjs`)其一修正判準時,其餘各套件須一併移植,否則同一缺陷在他套件再出現.

## 輸出檔改為暫存檔就位(2026-12-29,hx1761)

- **以[輸出位置有檔案]判斷成功,只在輸出位置原本沒有檔案時成立**.既有測試把預先放好之檔案當成本次產出來驗[非空],正好把缺陷釘成規格;驗[有沒有產出]之案須另有[輸出位置已有舊檔]一格.
- Word 之完整路徑上限為 255 字元(256 起`字串超過 255 個字元`,scode`-2146819183`),非 Windows 之 260;暫存檔名須取短,否則深層資料夾之既有用法會失敗.
- `SaveAs2`另存為暫存名再改名,內容不受影響:`FILENAME`欄位於另存時不更新,相對連結存成來源 html 所在之絕對路徑.`fpOut`無副檔名時 Word 自行加`.docx`.
- 既有輸出檔:Word 另存亦是換掉目錄項(其他硬連結維持舊內容),與改名取代相同;差別只在[他行程以全共享開著]時 Word 可覆寫,改名取代不行.
- 外審之重現程式以`data:`圖加`align="right"`扮演浮動圖片,Word 匯入後仍為行內圖而重現不出;改引用圖檔才成`wp:anchor`.重現不出時先查夾具是否走到該情形,再下[不成立].
- 後處理例外被吞之重現:300 字之字型名、限制格式設定之保護皆不觸發例外;直接給轉檔器非字串之字型值才得`TypeError`.鎖定內容之內容控制項則是字型靜默未套用.
- **Word 之最近使用清單會被自動化測試填滿**:每次另存列入一筆,共 100 筆.查[有沒有使用者之項目]時只印計數,不印檔名;不自行清除.
- 替身轉檔器並行時,四個行程同時`File.AppendAllText`同一記錄檔,約 5% 之輪次有一方得`IOException`而不寫檔,看似產品偶發.分辨法:同一夾具不經被測函數直接並行起替身,比率相同即為替身之問題.
- 逐項改回時某一無關之案亦紅,不可當成[多殺一案]放過:本輪之替身互撞即由此發現.

## 轉檔器之時限、回收與輸出修正(2026-12-30,hw1792)

皆為 Word 16 實測;規則見`sgud/rule/rulebook_converter.md`與`rulebook.md`〈R-IMG〉.

- **強制結束開檔中之 Word,停用項目不會馬上出現**:先留在`Word\Resiliency\StartupItems`(值內第 5～8 位元組為行程代號),下一個 Word 啟動時才轉成`DisabledItems`.結束後立即查`DisabledItems`得 0 筆不代表沒有留下;兩處皆須清,且清後要再讀一次.
- 取得自己所起之 Word 之行程代號:COM 不提供;給實例唯一之標題列名稱(`app.Caption`),再以視窗清單(類別`OpusApp`,隱藏者亦列得到)找出.前後行程清單之差在他行程同時起 Word 時會認錯.
- 不經 COM 判斷有沒有他人之文件:每份文件一個標題含檔名之`OpusApp`視窗,沒有文件時留一個標題為`Word`者,另有一個標題為空之輔助視窗.
- COM 呼叫停住時 pywin32 會釋放直譯器之鎖,故另一執行緒之監看照常執行;監看內不可再經 COM.
- 時限於另存進行中到:另存之大檔須數秒,以[輸出夾出現`~WRD*.tmp`]為信號才令時限到,比猜測毫秒數可靠.此時留下`~WRD0001.tmp`與`~$…`;唯讀開檔不產生`~$`檔.
- 裝訂邊:`PageSetup.GutterPos`為上方時扣高,其餘扣寬.`w:rtlGutter`與`w:gutterAtTop`並用時 COM 回報右側而實際在上方,分不出.兩頁併一張與書籍摺頁之`PageWidth`、`PageHeight`為整張紙;邊長逾 1638.35 點者溢位為負,差 3276.8.
- 鎖定內容之內容控制項:縮放圖片、改段落格式、改文字皆拋錯;**字型例外**——整份範圍設定不拋錯而全無作用,控制項以外之文字亦不套用,逐段設定則控制項以外者可套用.
- 五份內容相同之 SVG,Word 只存一份媒體檔:以媒體檔數斷言者,夾具各用不同內容.
- 改寫`Range.Text`會連帶刪除錨定於該段之浮動圖片、欄位與書籤,而`Range.Text`看不出它們存在.
- 轉檔器被外部強制結束時,其 Word 與單檔 exe 之解壓夾(`_MEI*`)都會留下;正常結束、失敗、逾時三者皆不留.
- **測試工具未清除之計時器會拖慢每一次執行**:看門狗之`stop()`以`Promise.race`等待行程結束,未清除之 30 秒計時器使 node 延後 30 秒才結束,外觀像 Word 結束得慢.`Promise.race`搭配計時器者,結束後一律清除.
- 逐項改回時,被改壞之程式可能不再結束:起子行程之探測程式須自帶期限並結束自己之子行程,否則每次改回都留下一個行程,且鎖住其工作資料夾.

## 共通檔兩項與失敗清理之警告(2026-12-31,dp2039b)

- **開檔沒有開成有兩種樣子**(Word 16 逐一字元實測 258～262、300,docx 與 html 相同):完整路徑 259 字元可開;260 字元拋「找不到您的檔案」;261 字元以上**不拋錯而回傳空值**.後者若不檢查,要到其後取屬性才以`'NoneType' object has no attribute …`失敗,看不出原因.輸出路徑之上限另為 255 字元.
- **沒有開成時須取消「正在開啟」之登記**:監看以檔名認視窗,登記留著者,其後到時會把他人所開之同名文件當成本行程者.實測沒有開成之實例文件數為 0,沒有該檔之視窗,故取消不會漏認自己之文件.
- **Word 於輸出夾自行命名之暫存檔有兩種**:另存 docx 者`~WR*.tmp`,匯出 pdf 者`mso<16 進位>.tmp`;本套件只有前者,共通檔兩者皆認.
- **名稱樣式之測試須含「點換成他字元」一格**:`mso[0-9a-f]+\.tmp`之點漏了跳脫時,`msoffice.tmp`、`mso.tmp`、`mso12.tmp.docx`三個反例仍全過,補`mso12_tmp`才分得出.
- **以共用函數轉出警告**:失敗清理之警告沿用後處理警告之出口(`opt.funLog`或`console.warn`),內容只有檔名;資料夾路徑可能含使用者之資料,不印.
- 對拍以同一批樣本同時起三個轉檔:本機負載約八成時,95 KB 之`test/ztmp.html`單次可逾 60 秒(改前版亦同),時限須給足,否則改前與改後一起逾時而看不出差異.

## 文件復原之登錄紀錄(2026-12-31,dp2039c)

- **只看行程代號與路徑會誤刪他人之項**:新起之 Word 一啟動就接手`DocumentRecovery`內行程已不在之項,把行程代號改為自己,約 1 秒內移除.他人先前異常結束而恰為同一檔(如內建模板)者,在那 1 秒內看來就是本次所造成,故共通檔另記下認定行程當下(尚未開檔)已有之子機碼,一律不動(R-WORD-11).結構與出現之時點見`srcPython/說明.txt`第 13 條.
- **本套件一次轉檔最多兩筆**:模板與來源 html 各一筆;另存後模板那筆移除,改以新子機碼記輸出檔.故清除之對象含模板、來源、輸出三者.
- **要驗「他人之項不動」,他行程之 Word 須開著既有檔**:未命名之新文件(含未存文字者)全程沒有任何項目,只以它作對照等於沒驗.`startHeldWord`之`fpRead`即供此用,以唯讀開啟同一模板.
- **不可以「位元組數為奇數」判為形式不符**:真實之值總長皆為奇數(1547～1587).假登錄之形式不符案改用「路徑斷在半個字」.
- **⑫⑬ 之殘留檢查範圍須含`src/`**:兩案用內建模板`src/tmp.docx`,只查測試夾具之資料夾會漏掉模板那一筆.

## 開檔拋錯與暫存夾之繼承(2027-01-01)

- **`Documents.Open`拋錯不等於沒有開成**:字級 1638 點之 docx 與 html,Word 16 拋「Word 無法開始事件」(scode`-2146822286`),但`Documents.Count`為 1 且即該檔,亦有其視窗.此時對它`Close`與其後之`Quit`皆成功,Word 隨即自行結束.先前「沒有開成者實例內沒有該檔之視窗」只對路徑過長之兩種情形成立.字級至 1000 點者正常(1100 點時 html 可、docx 不可),皆未見對話框.
- **拋錯當下只能讀視窗清單**:初稿於`openDoc`拋錯時以 COM 列舉文件,遇 Word 無回應會停住,而結果未定之前沒有收尾上限(`timeout`為 0 者即永遠停住).定案為開檔前後各取一次同名視窗(不經 COM),新出現者登記為本行程之視窗;COM 盤點與關閉留到結果已定之後,路徑與視窗代號皆符才關.
- **同一實例內已有同名文件時不可呼叫`Open`**(真 Word 實測):同一檔者,`Open`把該文件由可寫改為唯讀並回傳它,已改動他人之文件;同名之他檔者,Word 跳出可見視窗而不返回(看門狗 5 秒後結束).初稿為[開檔後才核對是否他人者],即因此改為開檔前以視窗清單拒絕.
- **以子行程代表 Word 之替身,須等它開始執行**:行程剛起之數毫秒內查不到其命令列(100 個行程中 2 個,最晚於起始後 5.9 毫秒;其後 2 萬次皆成功),替身不等待各次重試,偶發得[命令列沒有 /Automation]而轉紅.子行程先印一行,讀到後才視為起動;真 Word 之`DispatchEx`返回時早已開始執行,不受影響.
- **「開檔成功、其後步驟失敗且停在對話框」之輸入未找到**:超大字級、字寬、字距、行距、極小頁面、70 欄過寬表格、模板放大皆敗在開檔.w-docx2html 那一案靠的是逐次放大字級之選項,本套件沒有這種步驟.
- **經 COM 起動之 Word 繼承起動者之環境變數**:以`TEMP`指向專用夾之行程執行`DispatchEx`,Word 之`Diagnostics`、`VBE`、`{GUID}`、`mso*.tmp`即落在該夾;`DispatchEx`之前把`TEMP`還原者則落在還原後之處(以 python 直接執行驗過,未以打包後之執行檔驗).「Word 不在轉檔器之程序樹內,故不受其環境影響」為誤.
- **故`execProcess`之`useTmpFolder`不能直接用於 Word 轉檔器**:正常結束與自行逾時者不留東西;後備時限到時 Word 仍在,專用夾因被占用而刪不掉,整夾留下(改前只留`_MEI*`).Word 因內有他人文件而保留時,其暫存夾會被刪掉,對方之文件受何影響未驗.
- **換暫存夾之選項會使「令全部檔案沒有識別鍵」之模擬失效**:wsemi 建立專用夾時須取得識別鍵,取不到即拒絕起動.w-docx-split 之該類案須把專用夾排除在模擬之外.

## 欄位與作者之處理移入(2027-01-02,R-FIELD、R-AUTHOR)

- html 之標籤切分須依 Word 匯入時之實際作法,不依 html 標準:以真 Word 逐種寫法量測後定案.初稿依 html 標準寫,有數種寫法漏判,皆由量測發現,讀碼與單元測試看不出.改`htmlFields.mjs`之切分者須重新量測.
- 要改寫 html 又不確定其編碼時,以「一個字元對應一個位元組」(latin1)或「一個 UTF-16 單位」之字串處理,只插入或取代 ASCII 字元,即可不必得知編碼而保證其餘位元組不變.例外為以 ASCII 位元組表示雙位元組文字之編碼(iso-2022 系列、hz),須遮蔽後判讀;utf-7 之標籤本身亦經編碼,只能解碼後改寫.
- html 之副本須與原檔同資料夾,相對路徑之圖才解析得到;代價為來源資料夾須可寫入,故只於有須處理之欄位時才寫,並以固定字串說明失敗原因.
- 只改 zip 內一個小檔時,重寫該檔起之檔尾即可:其前之內容不動,其後各檔原樣搬移,中央目錄之位移照改.100 MB 之 docx 不必整份讀入,其餘部件之位元組亦可證明不變.整份解開再壓回者,壓縮後之位元組必不同.
- 執行者之名稱不只在摘要資訊:模板開啟追蹤修訂時,另見於各筆修訂與`word/people.xml`.查名稱時以整份 docx 搜尋,並排除誤判(使用者名稱可為樣式表內某字之一部分).
- 修訂之作者改為空字串(`w:author=""`)者,Word 可正常開啟並再次轉檔(真 Word 驗過).
- 真 Word 量測時,被看門狗結束之模板會列入 Word 之停用項目,其後以同一檔轉檔即停在詢問視窗而誤判為該案之結果:各件用不同檔名之模板,量測後清除本次造成之停用項目.
- 測試內以 Windows 內建之`icacls`拒寫造出「來源資料夾唯讀」:資料夾之唯讀屬性不擋寫入.
- 新舊對拍須含 Word 自己另存之 html:其代碼區之文字間夾有語言、字型等標籤,初稿一律視為讀不出,使原可更新之頁碼參照與圖序號不更新.自行撰寫之單元案與示範文件皆無此寫法,只有對拍看得出.
- 驗 Word 匯入 html 後把欄位認成哪一種,以 COM 之`Field.Type`判定,不看產物之文字:文字相同者種類可能已不同.
- html 內之公式於匯入時不更新而保有原文字,本套件改動前即如此;寫「可更新者會更新」之斷言前,先以改前版實跑.
- 測試子行程要換掉`SystemRoot`者,於子行程啟動後才改`process.env`:由`spawn`之`env`給假值者 node 本身無法啟動,且與原有之`SYSTEMROOT`(大小寫不同)並存時不生效.
- 起`git`等子行程之案獨立成一個測試檔:與純函數之案同檔時,機械變異工具無法以單一行程執行該檔,每項由不足 1 秒變為數秒.
