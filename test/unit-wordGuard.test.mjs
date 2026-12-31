import fs from 'fs'
import path from 'path'
import assert from 'assert/strict'
import { spawnSync } from 'child_process'


//srcPython/wordGuard.py(以COM驅動Word之轉檔器之共通部分), 規則見sgud/rule/rulebook.md〈轉檔器(Word COM)〉與〈後處理之警告〉
//  不啟動Word: 由test/tools/wordGuardProbe.py以停住之python子行程為Word之替身, 以記憶體內之替身為登錄, 跑出各情境之觀察值, 本檔逐項斷言; 真Word之案在WHtml2docx.test.mjs
//  本檔與該probe不含個別轉檔器之內容, 可隨wordGuard.py原檔複製
describe('wordGuard(轉檔器之共通部分, 不啟動Word)', function() {

    //check
    if (process.platform !== 'win32') {
        return
    }

    let fdW = path.resolve('./test/_tmp/unit-wordGuard')
    let o = null

    before(function() {
        this.timeout(120000)
        let chk = spawnSync('python', ['-I', '-c', 'import pythoncom, win32gui'], { encoding: 'utf8', windowsHide: true, timeout: 60000 })
        if (chk.status !== 0) {
            console.log('skip [wordGuard]: python with pywin32 is not available')
            this.skip()
        }
        fs.rmSync(fdW, { recursive: true, force: true })
        let r = spawnSync('python', ['-I', '-B', path.resolve('./test/tools/wordGuardProbe.py'), path.resolve('./srcPython/wordGuard.py'), fdW], { encoding: 'utf8', windowsHide: true, timeout: 100000 })
        assert.equal(r.status, 0, `${r.stdout} ${r.stderr}`)
        o = JSON.parse(String(r.stdout).trim().split(/\r?\n/).pop())
    })

    after(function() {
        fs.rmSync(fdW, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (err) {}
    })

    //timeoutOf, 到時之輸出與離開碼
    let timeoutOf = (ms, err, wordAlive, files = []) => {
        return { code: 1, out: [`error: TimeoutError: conversion exceeded ${ms} ms`], err, wordAlive, files }
    }

    it('R-WORD-08 時限值: 大於0且至多2147483647之數才採用, 其餘(未給, 0, 負數, 布林, 字串, 非有限值, 超出上限)為不限時', function() {
        assert.deepEqual(o.timeLimit, [0, 0, 0, 0, 0, 0, 0, 0, 0, 0.5, 5, 2147483647])
    })

    it('R-WORD-08 到時: 結束能確認為本行程所起之Word, stdout只有逾時訊息一行, 離開碼1', function() {
        assert.deepEqual(o.s_own, timeoutOf(700, ['Word instance is terminated'], false))
    })

    it('R-WORD-08 關閉文件與結束Word期間到時亦為逾時, 只輸出一行; Word已不在者不需結束', function() {
        assert.deepEqual(o['s_expired-while-closing'], timeoutOf(700, ['Word instance is terminated'], false))
        assert.deepEqual(o['s_hung-while-word-alive'], timeoutOf(1500, ['Word instance is terminated'], false))
        assert.deepEqual(o.s_gone, timeoutOf(700, [], false))
    })

    it('R-WORD-08 未到時者不受影響: 不限時, 於到時前已結束者照常輸出結果', function() {
        assert.deepEqual(o['s_no-limit'], { code: 0, out: ['success'], err: [], wordAlive: true, files: [] })
        assert.deepEqual(o['s_finished-before'], { code: 0, out: ['success'], err: [], wordAlive: true, files: [] })
        assert.deepEqual(o.s_failed, { code: 1, out: ['error: X: y'], err: [], wordAlive: true, files: [] })
    })

    //endOf, 收尾各情境之輸出與離開碼
    let endOf = (state, err, wordAlive, files = []) => {
        return { code: state === 'success' ? 0 : 1, out: [state], err, wordAlive, files }
    }

    it('R-WORD-02 收尾未能正常完成(文件關不掉, Quit拋錯)者: 結束本行程所起之Word並清其殘留, 結果文字與離開碼維持原來之成敗', function() {
        assert.deepEqual(o['s_close-failed'], endOf('error: X: y', ['Word instance is terminated'], false)) //含~$out.docx之清除
        assert.deepEqual(o['s_close-failed-success'], endOf('success', ['Word instance is terminated'], false))
        assert.deepEqual(o['s_close-gone'], endOf('error: X: y', [], false)) //Word已不在者不需結束
    })

    it('R-WORD-02 收尾未能正常完成而不得結束者(內有他人文件, 行程未認定, 判斷中出錯): Word保留, stderr寫明, 結果文字不變', function() {
        assert.deepEqual(o['s_close-foreign'], endOf('error: X: y', ['Word instance is kept since 1 document(s) opened by another client'], true))
        assert.deepEqual(o['s_close-unidentified'], endOf('error: X: y', ['Word instance is kept since its process is not identified'], true))
        assert.deepEqual(o['s_close-error'], endOf('error: X: y', ['Word instance can not be recovered: ZeroDivisionError'], true))
    })

    it('R-WORD-02 Quit已接受而仍有異狀者先等Word自行結束: 自行結束者隨即返回而不強制, 逾10秒仍在才結束; 行程未認定者不等待', function() {
        assert.deepEqual(o['s_quit-exits'], endOf('error: X: y', ['waited briefly'], false))
        assert.deepEqual(o['s_quit-stays'], endOf('error: X: y', ['Word instance is terminated', 'waited briefly'], false))
        assert.deepEqual(o['s_quit-unidentified'], endOf('error: X: y', ['waited briefly'], true))
        assert.deepEqual(o.closingDefaults, [10, 30])
    })

    it('R-WORD-02, 08 收尾之回收與到時合計只執行一次, 先到者算數: 回收中到時者照原結果, 到時在先者為逾時', function() {
        assert.deepEqual(o['s_close-then-limit'], endOf('error: X: y', ['recovering', 'Word instance is terminated', 'recovered'], false))
        assert.deepEqual(o['s_limit-then-close'], timeoutOf(300, ['recovering', 'Word instance is terminated', 'recovered'], false))
        assert.deepEqual(o['s_limit-while-waiting'].out, timeoutOf(700, [], false).out)
        assert.deepEqual(o['s_limit-while-waiting'].err.filter((v) => v !== 'waited briefly'), ['recovering', 'Word instance is terminated', 'recovered'])
    })

    it('R-WORD-02 收尾停住(Close, Quit或釋放COM物件不返回)者, 不論有無時限, 自結果已定起至多30秒即由監看回收並照原結果結束, 殘留清完才結束; 內有他人文件者保留; 上限內完成者不受影響', function() {
        assert.deepEqual(o['s_hung-closing'], endOf('success', ['Word instance is terminated'], false))
        assert.deepEqual(o['s_hung-closing-error'], endOf('error: X: y', ['Word instance is terminated'], false))
        assert.deepEqual(o['s_hung-release'], endOf('success', ['Word instance is terminated'], false))
        assert.deepEqual(o['s_hung-closing-foreign'], endOf('error: X: y', ['Word instance is kept since 1 document(s) opened by another client'], true))
        assert.deepEqual(o['s_closing-in-time'], endOf('success', [], true))
        assert.deepEqual(o['s_close-over'], endOf('error: X: y', ['recovering', 'Word instance is terminated', 'recovered'], false)) //收尾之回收進行中而逾上限者: 不重複回收, 亦不中斷它
    })

    it('R-WORD-09 行程之認定: 映像名為WINWORD.EXE, 命令列含/Automation, 建立時刻晚於本轉檔器, 三者皆符才成立, 任一取不到即不符', function() {
        assert.deepEqual(o.judge, [
            '',
            '',
            'its image name is not WINWORD.EXE',
            'its image name is not WINWORD.EXE',
            'its command line has no /Automation',
            'its command line has no /Automation',
            'it was not started after this converter',
            'it was not started after this converter',
            'it was not started after this converter',
            'it was not started after this converter',
        ])
        assert.deepEqual(o.process, { image: true, cmdline: true, later: true, exited: [false, true], invalid: ['', '', null] })
    })

    it('R-WORD-09 到時而認定不成立者(他種映像名, 無/Automation, 早於轉檔器, 未取得行程, 判斷中出錯)不結束該行程, 於stderr寫明理由, 仍以逾時結束', function() {
        assert.deepEqual(o.s_image, timeoutOf(700, ['Word instance is kept since its image name is not WINWORD.EXE'], true))
        assert.deepEqual(o.s_cmdline, timeoutOf(700, ['Word instance is kept since its command line has no /Automation'], true))
        assert.deepEqual(o.s_older, timeoutOf(700, ['Word instance is kept since it was not started after this converter'], true))
        assert.deepEqual(o.s_unidentified, timeoutOf(700, ['Word instance is kept since its process is not identified'], true))
        assert.deepEqual(o['s_recover-error'], timeoutOf(700, ['Word instance can not be recovered: ZeroDivisionError'], true))
    })

    it('R-WORD-10 他人文件之計數: 不計無文件之視窗, 輔助視窗與本行程所開者; 正在開啟之檔至多抵一個同名視窗', function() {
        assert.deepEqual(o.foreign, [0, 0, 0, 0, 1, 0, 1, 1, 1, 1, 2, 0, 0])
        assert.deepEqual([o.windows, o.windowsAll, o.windowsOtherPid], [[[true, true, 'title of probe']], true, 0])
    })

    it('R-WORD-10 到時而Word內有他人文件者不結束, 於stderr寫明', function() {
        assert.deepEqual(o.s_foreign, timeoutOf(700, ['Word instance is kept since 1 document(s) opened by another client'], true))
    })

    it('R-WORD-11 停用項目: 只刪除本次行程代號與本次之檔皆符者, 及本次開始後才有且路徑符合者, 其餘不動; 刪除後回讀, 期間被轉為他處者再刪; 刪不掉者回傳剩餘數', function() {
        let kept = ['s-otherfile', 's-otherpid']
        assert.deepEqual(o.regClean, [0, kept, ['d-before', 'd-otherfile']])
        assert.deepEqual(o.regConverted, [0, kept, ['d-before', 'd-otherfile'], 1])
        assert.deepEqual(o.regDenied, [1, kept, ['d-before', 'd-otherfile', 'd-own']])
        assert.deepEqual([o.regNoKey, o.regOtherVersion], [0, 0])
        assert.deepEqual(o.parseDisabled, ['C:\\a\\中.docx', '', '', '', '', ''])
        assert.deepEqual(o.parseStartup, [[4321, 'C:\\a\\b.docx'], [0, ''], [0, ''], [0, '']])
    })

    it('R-WORD-11 文件復原之紀錄(DocumentRecovery): 行程代號與路徑皆為本次者刪除, 其子機碼已空者一併移除; DocumentRecovery本身與他處之值不動', function() {
        assert.deepEqual(o.recOwn, [0, {}, true])
    })

    it('R-WORD-11 文件復原之紀錄: 行程代號不符, 路徑不符者不刪, 他人之空子機碼不移除', function() {
        assert.deepEqual(o.recOthers, [0, { 'other-pid': ['v'], 'other-file': ['v'], 'other-name': ['v'], 'no-value': [] }, true])
    })

    it('R-WORD-11 文件復原之紀錄: 形式不符者不刪(空值, 過短, 無路徑, 長度欄超出, 路徑斷在半個字, 不成對之代理字元, 路徑含空字元, 非二進位), 且不妨礙其餘之清除', function() {
        assert.deepEqual(o.recShapes, [0, {
            'empty': ['v'],
            'short': ['v'],
            'no-path': ['v'],
            'length-over': ['v'],
            'length-huge': ['v'],
            'odd-bytes': ['v'],
            'bad-utf16': ['v'],
            'nul-in-path': ['v'],
            'text': ['v'],
            'number': ['v'],
            'none': ['v'],
        }, true])
    })

    it('R-WORD-11 文件復原之紀錄: 同一子機碼內另有他人之值或子機碼時, 只刪本次之值而子機碼保留, 不計為清不掉', function() {
        assert.deepEqual(o.recMixed, [0, { 'mixed': ['other'], 'nested': [], 'nested\\deep': [] }, true])
    })

    it('R-WORD-11 文件復原之紀錄: 值或子機碼刪不掉者計入剩餘數, 其餘照刪', function() {
        assert.deepEqual(o.recDeniedValue, [1, { own: ['v-own'] }, true])
        assert.deepEqual(o.recDeniedKey, [1, { own: [] }, true])
    })

    it('R-WORD-11 文件復原之紀錄: 到時結束Word後清除本次開始後才有者; 認定行程當下已有者, 即使行程代號與路徑皆符合亦不動(新起之Word會接手他人先前所留者而改寫其行程代號)', function() {
        assert.deepEqual(o.s_recovery, timeoutOf(700, ['Word instance is terminated', 'DisabledItems DocumentRecovery DocumentRecovery\\0000BEF0'], false))
    })

    it('R-WORD-11 另存期間到時: 清除本行程所留之~$檔與使用中之另存暫存檔, 原已存在之~$檔與無人使用之暫存檔不動', function() {
        assert.deepEqual(o.s_saving, timeoutOf(700, ['Word instance is terminated'], false, ['~$tpl.docx', '~WRD0002.tmp']))
        assert.deepEqual(o.ownerFiles, [['~$tpl.docx', '~$pl.docx', '~$l.docx'], ['~$wh2d-abcdefghij.docx', '~$h2d-abcdefghij.docx', '~$2d-abcdefghij.docx']])
        assert.deepEqual([o.openError, o.openErrorKept], [[32, 0, 2], [true, true]])
        assert.deepEqual(o.samePath, [true, true, false, true])
        assert.deepEqual(o.listSaveTempsNoFolder, [])
    })

    it('R-WORD-11 另存暫存檔之名稱: ~WR*.tmp與mso加16進位之.tmp才列(不分大小寫), 其餘相近者(mso.tmp, msoffice.tmp, mso12.tmp.docx等)不列; 無人使用者一個都不列', function() {
        assert.deepEqual(o.saveTempNames, { files: true, missed: [], wrong: [], released: [] })
    })

    it('R-WORD-11 匯出pdf期間到時: mso*.tmp只刪結束前使用中而結束後不再使用者; 他行程仍使用中者, 本來就無人使用者, 名稱不符者皆不動', function() {
        assert.deepEqual(o['s_saving-mso'], timeoutOf(700, ['Word instance is terminated'], false, ['mso0C0C.tmp', 'mso1A2B.tmp', 'msoffice.tmp', '~WRD0003.tmp']))
    })

    it('R-WORD-16 開檔回傳空值: 拋出明確之錯誤, 單行英文, 寫明路徑過長為常見原因而不含路徑; Word拋錯者原樣拋出', function() {
        for (let r of o.openNone) {
            assert.deepEqual([r.type, r.err, r.hwnds, r.during], ['WordOpenError', [], [], ['c.docx']])
            assert.match(r.msg, /^Word returned no document .*full path is too long.* 259 characters\)$/)
            assert.match(r.msg, /^[\x20-\x7e]+$/)
            assert.ok(!/secret-folder|c\.docx|[\\/]/.test(r.msg), r.msg)
        }
        assert.equal(o.openNone.length, 2)
        assert.deepEqual([o.openRaised.type, o.openRaised.msg, o.openRaised.same, o.openRaised.hwnds, o.openRaised.during], ['OSError', 'from Word', true, [], ['c.docx']])
    })

    it('R-WORD-10, 16 開檔沒有開成(回傳空值, 拋錯)者取消其「正在開啟」之登記: 其後到時, 他人於同一實例所開之同名文件仍算他人文件, 不結束該Word', function() {
        assert.deepEqual([...o.openNone.map((r) => r.after), o.openRaised.after], ['', '', ''])
        for (let name of ['open-none', 'open-raised']) {
            assert.deepEqual(o[`s_${name}`], timeoutOf(700, ['Word instance is kept since 1 document(s) opened by another client'], true), name)
        }
    })

    //raisedOf, 開檔後之觀察值: 例外, 登記之視窗, 收尾時應關閉之文件, 列舉文件之次數, 等待之秒數, stderr, 正在開啟之登記, 所列視窗之行程, 開檔之次數, 登記之~$檔數
    let raisedOf = (msg, hwnds, docs, calls, { sleeps = [], err = [], pids = [7], opens = 1 } = {}) => [msg, hwnds, docs, calls, sleeps, err, '', pids, opens, 0]
    let msgOpened = 'a document with the same file name has already been opened in this Word instance by another client'

    it('R-WORD-02, 16 開檔拋錯或回傳空值而文件其實已開啟: 原錯誤照拋, 其視窗登記為本行程者, 其文件供收尾關閉', function() {
        assert.deepEqual(o.raised.opened, raisedOf('from Word', [1], ['own'], 1))
        assert.match(o.raised['opened-none'][0], /^Word returned no document /)
        assert.deepEqual(o.raised['opened-none'].slice(1), raisedOf('', [1], ['own'], 1).slice(1))
        assert.deepEqual(o.raised['opened-new-window'], raisedOf('from Word', [5, 6], ['own'], 1)) //標題不顯示副檔名, 路徑大小寫不同
        assert.deepEqual(o.raised.unidentified, raisedOf('from Word', [1], ['own'], 1, { pids: [null] })) //行程未認定者列全部行程之Word
    })

    it('R-WORD-02, 16 開檔拋錯而沒有該檔者: 不登記視窗, 收尾時不列舉文件(不作任何COM呼叫); 沒有文件之視窗不當成該檔', function() {
        assert.deepEqual(o.raised['not-opened'], raisedOf('from Word', [], [], 0))
        assert.deepEqual(o.raised['not-opened-blank'], raisedOf('from Word', [], [], 0))
    })

    it('R-WORD-02, 16 開檔前他人已於同一實例開了同名文件者: 不開檔而拋出明確之錯誤, 不登記亦不列舉文件; 他種檔名者照常開檔', function() {
        for (let name of ['other-before', 'other-before-writable', 'other-before-no-ext']) {
            assert.deepEqual(o.raised[name], raisedOf(msgOpened, [], [], 0, { opens: 0 }), name)
        }
        assert.deepEqual(o.raised['other-name-before'], raisedOf('', [1], [], 0))
    })

    it('R-WORD-02, 16 行程未認定者所列含其他Word之同名文件: 照常開檔, 只以視窗分辨; 所得為先前已開者拋錯而不登記', function() {
        assert.deepEqual(o.raised['unidentified-ok'], raisedOf('', [1], [], 0, { pids: [null] }))
        assert.deepEqual(o.raised['unidentified-is-other'], raisedOf(msgOpened, [], [], 0, { pids: [null] }))
        assert.deepEqual(o.raised['unidentified-other'], raisedOf('from Word', [], [], 0, { pids: [null] }))
        assert.deepEqual(o.raised['unidentified-other-and-opened'], raisedOf('from Word', [1], ['own'], 1, { pids: [null] }))
    })

    it('R-WORD-02, 10 他人之文件不認作本行程者: 開檔期間所開之同名文件, 拋錯之後才開之同一檔', function() {
        assert.deepEqual(o.raised['other-during'], raisedOf('from Word', [], ['own'], 1)) //視窗無從分辨者不登記, 到時保留Word
        assert.deepEqual(o.raised['other-name-during'], raisedOf('from Word', [], [], 0))
        assert.deepEqual(o.raised['other-late'], raisedOf('from Word', [1], [], 1))
    })

    it('R-WORD-02 列舉文件失敗者有界重試(至多10次, 每次等0.5秒), 仍失敗者回傳空值而不拋錯', function() {
        assert.deepEqual(o.raised.busy, raisedOf('from Word', [1], ['own'], 10, { sleeps: Array(9).fill(0.5) }))
        assert.deepEqual(o.raised['busy-always'], raisedOf('from Word', [1], null, 10, { sleeps: Array(10).fill(0.5) }))
    })

    it('R-WORD-02, 16 開檔成功者只登記其視窗, 收尾時不列舉文件', function() {
        assert.deepEqual(o.raised.ok, raisedOf('', [1], [], 0))
        assert.deepEqual(o.raised['ok-again'], raisedOf('', [1, 1], [], 0))
        assert.deepEqual(o.raised['ok-no-window'], raisedOf('', [], [], 0, { err: ['Word window is not identified: AttributeError'] }))
    })

    it('R-WORD-10, 16 開檔拋錯而文件其實已開啟, 其後到時: 該文件為本行程者而結束Word; 開檔前或拋錯後另有他人之同名文件者保留', function() {
        let kept = timeoutOf(700, ['Word instance is kept since 1 document(s) opened by another client'], true)
        assert.deepEqual(o['s_raised-opened'], timeoutOf(700, ['Word instance is terminated'], false))
        assert.deepEqual(o['s_raised-opened-late'], kept)
        assert.deepEqual(o['s_raised-before'], kept)
    })

    it('R-WORD-10 開檔期間到時: 新出現之同名視窗為本行程者, 結束Word', function() {
        assert.deepEqual(o['s_opening-own'], timeoutOf(700, ['Word instance is terminated'], false))
    })

    it('R-WORD-10 視窗登記與「正在開啟」之取消之間恰逢判定者: 等登記完成才判定, 不多抵一個他人之同名視窗', function() {
        assert.deepEqual(o['s_raised-registering'], endOf('error: X: y', ['Word instance is kept since 1 document(s) opened by another client'], true))
    })

    it('R-WORD-10 判定進行中才開始開檔者: 本行程隨後所開之文件不被當成他人者', function() {
        assert.deepEqual(o['s_raised-judging'], endOf('error: X: y', ['Word instance is terminated'], false))
    })

    it('R-WORD-12 不列入最近使用清單: 另存與開檔之AddToRecentFiles皆為False; 可寫開啟者才登記~$檔', function() {
        assert.deepEqual(o.saveArgs, [['o.docx', 16, false, '', false]])
        assert.deepEqual(o.openArgs, [[false, true, false], [false, false, false]])
        assert.deepEqual(o.openHwnds, [77, 77])
        assert.deepEqual(o.openOwnerFiles, [0, ['~$b.docx', '~$.docx', '~$docx'], ''])
    })

    it('R-WORD-13 結束方式: 結果已定且Word已不在而行程仍未自行結束者, 由監看代為輸出結果並以對應之離開碼結束', function() {
        assert.deepEqual(o['s_hung-after-word-gone'], { code: 0, out: ['success'], err: [], wordAlive: false, files: [] })
        assert.deepEqual(o['s_hung-after-word-gone-error'], { code: 1, out: ['error: X: y'], err: [], wordAlive: false, files: [] })
    })

    it('R-WORD-14 新起之Word一律隱藏, 不詢問, 停用巨集(AutomationSecurity為3); 行程認定失敗不影響轉檔, 於stderr只寫例外類別', function() {
        assert.deepEqual(o.attach, [false, false, 3, true, ['Word process is not identified: ZeroDivisionError']])
    })

    it('R-POST-01 後處理步驟: 全部套用者不印; 有未套用者印一行處數; 拋錯者不影響轉檔, 印一行例外類別而不含例外訊息', function() {
        assert.deepEqual(o.runStep, [['fail'], ['warning: step-count: 12', 'warning: step-error: PathError']])
    })

})
