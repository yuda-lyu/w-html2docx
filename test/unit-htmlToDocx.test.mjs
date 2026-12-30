import fs from 'fs'
import path from 'path'
import assert from 'assert/strict'
import { spawnSync } from 'child_process'


//srcPython/htmlToDocx.py之純函數與流程, 規則見sgud/rule/rulebook.md〈圖片〉〈後處理之警告〉
//  不啟動Word: 由test/tools/converterProbe.py以假Word物件跑出各情境之觀察值, 本檔逐項斷言; 真Word之案在WHtml2docx.test.mjs
describe('htmlToDocx.py(以假Word物件驗證, 不啟動Word)', function() {

    //check
    if (process.platform !== 'win32') {
        return
    }

    let fdW = path.resolve('./test/_tmp/unit-htmlToDocx')
    let o = null

    before(function() {
        this.timeout(120000)
        let chk = spawnSync('python', ['-I', '-c', 'import pythoncom, win32com'], { encoding: 'utf8', windowsHide: true, timeout: 60000 })
        if (chk.status !== 0) {
            console.log('skip [htmlToDocx.py]: python with pywin32 is not available')
            this.skip()
        }
        fs.rmSync(fdW, { recursive: true, force: true })
        let r = spawnSync('python', ['-I', '-B', path.resolve('./test/tools/converterProbe.py'), path.resolve('./srcPython/htmlToDocx.py'), fdW], { encoding: 'utf8', windowsHide: true, timeout: 100000 })
        assert.equal(r.status, 0, `${r.stdout} ${r.stderr}`)
        o = JSON.parse(String(r.stdout).trim().split(/\r?\n/).pop())
    })

    after(function() {
        fs.rmSync(fdW, { recursive: true, force: true })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (err) {}
    })

    it('R-IMG-07 版心寬高扣除裝訂邊: 預設扣寬, 在上方者扣高, 對稱邊界不變; 兩頁併一張與書籍摺頁依紙之橫直取半張, 直放者裝訂邊扣高; 整張紙溢位為負者還原', function() {
        //頁面600×800, 左右邊界50與40, 上下邊界70與60, 裝訂邊30
        assert.deepEqual(o.contentSize, {
            noGutter: [510, 670],
            left: [480, 670],
            right: [480, 670],
            top: [510, 640],
            mirror: [480, 670],
            twoLandscape: [480, 470], //整張紙1200×600
            twoPortrait: [510, 640], //整張紙600×1600
            foldLandscape: [480, 470],
            foldLandscapeOverflow: [730, 1070], //整張紙1700×1200
        })
    })

    it('R-IMG-07 圖片最大寬高以扣除裝訂邊後之版心計算, 預留格數之每頁格數亦同', function() {
        assert.deepEqual(o.imgSizeMax, [240, 627.818846]) //480×0.5, 670×0.937043054427296
        assert.deepEqual(o.imgSizeMaxTop, [255, 599.707555]) //510×0.5, 640×0.937043054427296
        assert.deepEqual(o.imgSizeMaxGrid, [255, 559.5]) //640÷20為32格, (32-4)×20-0.5
    })

    it('R-IMG-06 圖片縮放之範圍: 行內圖片為整份文件; 浮動圖片只有錨點不早於插入起點之圖片(內嵌, 連結, SVG), 模板自有者與文字方塊, 圖形不更動; 讀寫失敗者計入未套用處數', function() {
        //最大寬480: 寬960×高100之圖縮為480×50; 插入起點為100
        assert.deepEqual(o.fitImages.inline, [[480, 50], [480, 50], [50, 627.819], [100, 100]])
        assert.deepEqual(o.fitImages.shapes, [
            [13, 99, 960], //模板自有
            [13, 100, 480],
            [11, 500, 480],
            [28, 500, 480],
            [29, 500, 480],
            [17, 500, 960], //文字方塊
            [1, 500, 960], //圖形
            [3, 500, 960], //圖表
            [13, 500, 960], //讀寫失敗
            [17, 500, 960],
        ])
        assert.equal(o.fitImages.failed, 2)
    })

    it('R-IMG-08 損壞, 空白或不是SVG之.svg檔不通過; 有效之SVG(BOM, 編碼宣告, DOCTYPE, 命名空間前綴, 實體, UTF-16與big5編碼)通過; 不讀取外部實體, 不展開倍增之實體', function() {
        let ok = ['ok', 'bom', 'decl', 'doctype', 'prefix', 'entity', 'external', 'utf16', 'big5', 'latin1']
        let bad = ['empty', 'space', 'text', 'broken', 'unclosed', 'trailing', 'html', 'noNamespace', 'otherNamespace', 'innerSvg', 'badEncoding', 'wrongEncoding', 'png', 'bomb']
        assert.deepEqual(Object.keys(o.svg).sort(), [...ok, ...bad].sort())
        assert.deepEqual(ok.filter((k) => o.svg[k] !== false), [])
        assert.deepEqual(bad.filter((k) => o.svg[k] !== true), [])
    })

    it('R-IMG-08 檢查對象為本機之.svg檔(副檔名不分大小寫); 他種副檔名, 不存在之檔, 網址, 資料夾不在此列', function() {
        assert.deepEqual(o.svgScope, [true, false, false, false, false])
    })

    it('R-IMG-08 不通過之.svg不斷開連結, 與無法解析之圖一併回傳; 其餘照常內嵌', function() {
        assert.deepEqual(o.embed, [['broken.svg', 'a.png'], [1, 0, 1, 1]])
    })

    it('R-POST-02 零寬空格: 只有整段由U+200B組成者才算, 空段落, 夾有文字或空白, 他種零寬字元皆否', function() {
        assert.deepEqual(o.isZeroWidth, [true, true, false, false, false, false, false, false, false, false])
    })

    it('R-POST-02 零寬空格之清除: 只改寫整段只有零寬空格者; 錨有浮動圖片, 含欄位, 段內有書籤者不改寫, 跨段書籤不影響; 其他段落不改寫', function() {
        assert.deepEqual(o.clearZeroWidth, { failed: 1, writes: [[''], [''], [], [], [], [], [], [], [''], []] })
    })

    it('R-POST-01 字型: 依序套用, 某字型拋錯時其後之字型仍套用; 未套用處數為拋錯之字型數加鎖定內容之內容控制項數', function() {
        assert.deepEqual(o.fonts, [3, [['Name', 'A'], ['Name', 'B']]])
        assert.deepEqual(o.fontsOk, [0, [['Name', 'A'], ['Name', 'B']]])
        assert.deepEqual(o.fontsNone, [0, 0, 0, []])
    })

    it('R-POST-01 清單間距與對齊: 某段拋錯時其餘段落仍套用, 回傳未套用處數', function() {
        let kp = { SpaceBeforeAuto: false, SpaceAfterAuto: false, LineUnitBefore: 0.5, LineUnitAfter: 0.5 }
        assert.deepEqual(o.listSpacing, [2, [{}, kp, kp, {}, {}]])
        assert.deepEqual(o.alignment, [1, [3, 3, 1, 0, 0, 0, 0]])
    })

    it('R-POST-01 五個後處理步驟: 任一步驟失敗時轉檔仍成功, 其餘步驟照常執行, stderr只有該步驟一行警告而不含例外訊息', function() {
        let order = ['applyFonts', 'fitImages', 'setListSpacing', 'setAlignment', 'clearZeroWidthSpace']
        let steps = { applyFonts: 'font', fitImages: 'image-size', setListSpacing: 'list-spacing', setAlignment: 'alignment', clearZeroWidthSpace: 'zero-width-space' }
        for (let k of order) {
            assert.deepEqual(o.coreBroken[k], { state: 'success', stderr: [`warning: ${steps[k]}: ValueError`], order }, k)
        }
    })

    it('R-WORD-12~14 完整流程: 模板與來源皆以唯讀開啟, 開檔與另存皆不列入最近使用清單, 停用巨集, 插入起點為模板內文結尾, 結束Word一次, 無警告', function() {
        let { begin, posIns, order, ...r } = o.core
        assert.deepEqual(r, {
            state: 'success',
            stderr: [],
            open: [['C:/none/tpl.docx', false, true, false], ['C:/none/in.html', false, true, false]],
            save: [['C:/none/out.docx', 16, false, '', false]],
            security: 3,
            quit: 1,
        })
        assert.deepEqual(posIns, [5])
        assert.equal(order.length, 5)
    })

    it('R-WORD-08 時限與本次之檔(來源, 模板, 輸出)交給共通部分; 舊版呼叫端不送timeLimit時為未給', function() {
        let fps = ['C:/none/in.html', 'C:/none/tpl.docx', 'C:/none/out.docx']
        assert.deepEqual(o.core.begin, [[5000, fps]])
        assert.deepEqual(o.coreNoLimit, [[null, fps]])
        assert.ok(o.coreBadInput.startsWith('error: '), o.coreBadInput)
    })

})
