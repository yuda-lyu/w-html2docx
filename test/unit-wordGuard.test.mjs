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
        assert.deepEqual(o.foreign, [0, 0, 0, 0, 1, 0, 1, 1, 1, 1, 2, 0])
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

    it('R-WORD-11 另存期間到時: 清除本行程所留之~$檔與使用中之另存暫存檔, 原已存在之~$檔與無人使用之暫存檔不動', function() {
        assert.deepEqual(o.s_saving, timeoutOf(700, ['Word instance is terminated'], false, ['~$tpl.docx', '~WRD0002.tmp']))
        assert.deepEqual(o.ownerFiles, [['~$tpl.docx', '~$pl.docx', '~$l.docx'], ['~$wh2d-abcdefghij.docx', '~$h2d-abcdefghij.docx', '~$2d-abcdefghij.docx']])
        assert.deepEqual([o.openError, o.openErrorKept], [[32, 0, 2], [true, true]])
        assert.deepEqual(o.samePath, [true, true, false, true])
        assert.deepEqual(o.listSaveTempsNoFolder, [])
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
