# 規則帳本:轉檔器之共通規則與後處理

本檔為`rulebook.md`之分冊.取得與結束 Word 之基本規則(R-WORD-01～07)在主檔.

## R-WORD(08 起) 時限、回收與結束(共通部分,`srcPython/wordGuard.py`)

來源:外審 hx1761 與主控排程第 174 項(hw1792,2026-12-30).本檔不含個別轉檔器之內容,以 pywin32 驅動 Word 之他套件可原檔複製;呼叫次序寫於檔頭.測試`unit-wordGuard`與`test/tools/wordGuardProbe.py`同樣不含本套件之內容,一併複製.

| 規則 | 內容 | 站點 | 測試 |
| --- | --- | --- | --- |
| R-WORD-08 | 時限由轉檔器執行:呼叫端送`timeLimit`(毫秒,自轉檔器行程開始起算),大於 0 且至多 2147483647 之數才採用,其餘(省略、0)為不限時.監看在另一執行緒,全程不經 COM(此時 COM 可能無回應).到時回收 Word(R-WORD-09～11),stdout 印`error: TimeoutError: conversion exceeded <n> ms`,離開碼 1.轉檔完成而仍在關閉 Word 時到時者亦為逾時;到時與正常結束只有先到者算數.`WHtml2docx`:`opt.timeout`預設 1800000,0 為不限時,無效值(含`null`)取預設;`execProcess`之時限為該值加 60000(至多 2147483647,即計時器之上限),只作後備 | `WordGuard.begin`、`_watch`、`_claim`、`finish`;`src/WHtml2docx.mjs` | `unit-wordGuard`;`api-inputChecks`〈R-INPUT-06 opt.timeout〉〈R-WORD-08 JS端之後備時限〉;`WHtml2docx.test`⑩⑫⑬ |
| R-WORD-09 | 只結束能確認為自己所起之行程:起實例後隨即以唯一之標題列名稱認出其視窗而得行程代號,並持有該行程至結束(不受代號重用影響);結束前再核對映像名為`WINWORD.EXE`、命令列含`/Automation`、建立時刻晚於本轉檔器.任一項不符或取不到即不結束,stderr 印`Word instance is kept since <理由>`.**不得**以前後行程清單之差認定(他行程同時起 Word 時會認錯),不得以映像名結束全部 | `WordGuard.attach`、`_identify`、`_recover`,`judgeWordProcess` | 同上 |
| R-WORD-10 | 實例內有他人之文件者不結束:以視窗判定(類別`OpusApp`,含隱藏者;每份文件一個標題含檔名之視窗),扣除本行程所開文件之視窗與無文件之視窗後仍有者即是.正在開啟中而尚未登記之檔以標題之檔名認定,至多 1 個 | `countForeignWindows`,`WordGuard.openDoc` | `unit-wordGuard`;`WHtml2docx.test`⑪ |
| R-WORD-11 | 強制結束後只清自己造成者:登錄`Word\Resiliency`之`StartupItems`(行程代號與路徑皆符合者)與`DisabledItems`(本次開始後才有且路徑符合者),以及`DocumentRecovery`(行程代號與路徑皆符合,且其子機碼於認定行程當下尚不存在者;形式不符者不動),刪後回讀,至多 5 次;`DocumentRecovery`之子機碼於刪去本次之值後已空者一併移除,尚有他人之值者保留,`DocumentRecovery`本身不移除;清不掉者(值或子機碼)計入`resiliency item(s) can not be removed`;`~$`檔只刪另存前不存在者;Word 於輸出檔同夾自行命名之暫存檔(另存 docx 者`~WR*.tmp`,匯出 pdf 者`mso<16 進位>.tmp`,名稱由`isSaveTempName`認定)只刪結束前使用中而結束後不再使用者.其他值與檔不動.本套件只另存 docx,`mso`者供匯出 pdf 之套件(w-docx2pdf 以真 Word 驗).why:開檔中被強制結束者先留於`StartupItems`,**下一個 Word 啟動時才轉為`DisabledItems`**(實測),只清後者會漏;已開啟之每份文件於`DocumentRecovery`各留一筆,使用者下次開啟 Word 時據以列出可復原之文件;新起之 Word 會接手行程已不在者並把行程代號改為自己(實測),故另須排除認定行程當下已有之子機碼.各值之結構見`srcPython/說明.txt`第 13 條 | `class Resiliency`,`parseRecoveryItem`,`getOwnerFiles`,`isSaveTempName`,`listSaveTemps`,`WordGuard._identify`,`WordGuard._recover` | `unit-wordGuard`(以假登錄);`WHtml2docx.test`⑩(含他行程之 Word 開啟同一模板者之紀錄不動)⑫⑬ |
| R-WORD-12 | 不列入 Word 之最近使用清單:`Documents.Open`之第 4 位置引數與`SaveAs2`之第 5 位置引數(AddToRecentFiles)皆為`False`.why:清單共 100 筆,預設每次列入會擠掉使用者自己之項目 | `WordGuard.openDoc`,`saveDocAs` | `unit-wordGuard`,`unit-htmlToDocx`;`WHtml2docx.test`⑭ |
| R-WORD-13 | 結束方式:結果已定後先放掉全部 COM 參照(不保存例外物件,`gc.collect()`),印結果並沖出,再以`os._exit(離開碼)`結束,不經直譯器之終止程序;另由監看把關:結果已定且 Word 已不在而行程仍在者,10 秒後由監看代為輸出並結束.單檔 exe 之解壓夾由其外層行程清除,`os._exit`不影響(實測).why:曾見輸出已寫好、Word 已結束而轉檔器仍在,成因未明 | `run`,`getErrorState`,`WordGuard.exit`、`conclude` | `unit-wordGuard` |
| R-WORD-14 | 起實例後、開檔前設`Visible=False`、`DisplayAlerts=False`、`AutomationSecurity=3`(一律停用巨集).why:自動化起之 Word 預設允許巨集 | `WordGuard.attach` | `unit-wordGuard`,`unit-htmlToDocx`(開檔時已為 3) |
| R-WORD-16 | 開檔沒有開成者:`Documents.Open`回傳空值(`None`)時拋出`WordOpenError`,訊息為固定之單行英文,寫明完整路徑過長為常見原因,**不含路徑**;Word 拋錯者原樣拋出.兩者皆取消「正在開啟」之登記(`fpOpening`).why:完整路徑 261 字元以上時 Word 不拋錯而回傳空值(259 可開,260 拋「找不到您的檔案」,docx 與 html 相同,實測),不檢查即於其後以`'NoneType' object has no attribute …`失敗,看不出原因.取消登記之取捨:沒有開成者實例內不會有該檔之視窗(實測文件數 0,只有無文件之視窗與輔助視窗),登記留著反而會在其後到時把他人同名之文件當成本行程正在開啟者而結束該 Word(R-WORD-10) | `WordGuard.openDoc`,`class WordOpenError` | `unit-wordGuard`〈R-WORD-16〉〈R-WORD-10, 16〉;`WHtml2docx.test`③(d) |

R-WORD-15 不用:w-docx2pdf 以該號記另存重試(本套件為 R-WORD-06),兩套件之共通規則須同號,故空下.

盤點指令:

```
git grep -n --untracked -e "TerminateProcess(" -e "os._exit(" -e "DeleteValue(" -e "os.remove(" -- srcPython
git grep -n --untracked -e "AutomationSecurity" -e "Documents.Open(" -e "SaveAs2(" -- srcPython
```

判準:第一列命中 4 處(結束行程、`os._exit`、刪除登錄值、刪除檔案各一),皆在`wordGuard.py`;第二列命中 4 處(含常數宣告 1 處),亦皆在`wordGuard.py`.

## R-POST 後處理(插入內容後之調整)

| 規則 | 內容 | 站點 | 測試 |
| --- | --- | --- | --- |
| R-POST-01 | 五個步驟(`font`、`image-size`、`list-spacing`、`alignment`、`zero-width-space`)皆經`runStep`執行:失敗不影響轉檔與其餘步驟,每步驟於 stderr 至多一行`warning: <步驟>: <未套用處數或例外類別>`,**不含文件內容、路徑與例外訊息**(Word 之訊息可能帶檔名).`WHtml2docx`只收此固定格式之行,`opt.debug`為 true 時以`opt.funLog(msg, { fn, reason: 'warning', key })`或`console.warn`輸出(出口為`reportWarning`,失敗清理之警告亦用之,見 R-OUT-01);回傳值維持`ok`,出口拋錯不影響結果.處數之計法:文件內有鎖定內容之內容控制項時,整份設定字型不拋錯而全無作用(實測),故`font`計其個數,其餘各步驟計拋錯之處 | `runStep`,`applyFonts`等五函數;`reportWarnings` | `unit-wordGuard`,`unit-htmlToDocx`;`api-inputChecks`〈R-POST-01〉;`WHtml2docx.test`〈converter output〉 |
| R-POST-02 | 零寬空格(U+200B)只清除**整段只由該字元組成**之段落(含儲存格內),清為真正之空段落;夾有其他內容者一律不改寫.段內錨有浮動圖片、含欄位或書籤者亦不改寫(這些不計入段落文字而會隨改寫遺失,實測) | `clearZeroWidthSpace`,`isZeroWidthText` | `unit-htmlToDocx`;`WHtml2docx.test`〈converter output〉 |

盤點指令:

```
git grep -n --untracked "runStep(" -- srcPython
git grep -n --untracked "warning: " -- srcPython src
```

判準:`runStep(`之呼叫 5 處加定義 1 處;stderr 之`warning: `只由`runStep`印出.
