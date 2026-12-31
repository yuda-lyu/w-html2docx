import fs from 'fs'
import path from 'path'
import assert from 'assert/strict'
import { spawn, spawnSync } from 'child_process'


//srcPython/htmlToDocx.py之純函數與流程, 規則見sgud/rule/rulebook.md〈圖片〉〈後處理之警告〉
//  不啟動Word: 由test/tools/converterProbe.py以假Word物件跑出各情境之觀察值, 本檔逐項斷言; 真Word之案在WHtml2docx.test.mjs
describe('htmlToDocx.py(以假Word物件驗證, 不啟動Word)', function() {

    //check
    if (process.platform !== 'win32') {
        return
    }

    let fdW = path.resolve('./test/_tmp/unit-htmlToDocx')
    let fpPy = path.resolve('./srcPython/htmlToDocx.py')
    let fpProbe = path.resolve('./test/tools/converterProbe.py')
    let o = null

    before(function() {
        this.timeout(120000)
        let chk = spawnSync('python', ['-I', '-c', 'import pythoncom, win32com'], { encoding: 'utf8', windowsHide: true, timeout: 60000 })
        if (chk.status !== 0) {
            console.log('skip [htmlToDocx.py]: python with pywin32 is not available')
            this.skip()
        }
        fs.rmSync(fdW, { recursive: true, force: true })
        let r = spawnSync('python', ['-I', '-B', fpProbe, fpPy, fdW], { encoding: 'utf8', windowsHide: true, timeout: 100000 })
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

    //b64Inp, 交給轉檔器入口之引數; reasonOf, 假Word之錯誤之文字
    let b64Inp = Buffer.from(JSON.stringify({ fpInSrc: 'in.html', fpInTemp: 'tpl.docx', fpOut: 'out.docx', fontFamilies: [], imgRatioWidthMax: 1, imgRatioHeightMax: 1 }), 'utf8').toString('base64')
    let reasonOf = (scode, msg) => `com_error: (-2147352567, '發生例外狀況。', (0, 'Microsoft Word', '${msg}', 'wdmain11.chm', 0, ${scode}), None)`

    //closing, 收尾之情境: 轉換成功或失敗(另存時拋錯)後, 依flags令收尾各步拋錯, 停住或有他人之文件; resolve離開碼, stdout與stderr各行, 其stderr含quit(呼叫了Quit)與結束前Word之有無
    let closing = (flags) => new Promise((resolve, reject) => {
        let p = spawn('python', ['-I', '-B', fpProbe, fpPy, '--run', `closing:${flags}`, b64Inp], { windowsHide: true, timeout: 60000, stdio: ['ignore', 'pipe', 'pipe'] })
        let bs = { stdout: [], stderr: [] }
        for (let k of Object.keys(bs)) {
            p[k].on('data', (d) => bs[k].push(d))
        }
        p.on('error', reject)
        p.on('close', (code) => {
            let dec = (b) => new TextDecoder('utf-8').decode(Buffer.concat(b)).split(/\r?\n/).filter((v) => v !== '')
            resolve({ code, out: dec(bs.stdout), err: dec(bs.stderr) })
        })
    })

    //assertClosing, 各情境互不相干, 同時執行後逐一斷言; cases為[flags, 應有之輸出]
    let assertClosing = async (cases) => {
        let rs = await Promise.all(cases.map(([flags]) => closing(flags)))
        cases.forEach(([flags, expected], i) => {
            assert.deepEqual(rs[i], expected, `[${flags}] ${JSON.stringify(rs[i])}`)
        })
    }
    let failed = (err) => ({ code: 1, out: [`error: ${reasonOf(-2146819189, '無效指令')}`], err })
    let ok = (err) => ({ code: 0, out: ['success'], err })

    it('R-WORD-02 收尾各步皆正常者不等Word之行程消失即結束, 不論轉換之成敗', async function() {
        this.timeout(120000)
        await assertClosing([
            ['', ok(['quit', 'word alive'])],
            ['convert-fails', failed(['quit', 'word alive'])],
        ])
    })

    it('R-WORD-02 模板關不掉, Quit拋錯, 或兩者皆是: 結束本行程所起之Word, 原來之失敗原因不變; 轉換已成功者仍為成功', async function() {
        this.timeout(120000)
        await assertClosing([
            ['convert-fails,close-raises,quit-raises', failed(['quit', 'Word instance is terminated', 'word gone'])],
            ['convert-fails,quit-raises', failed(['quit', 'Word instance is terminated', 'word gone'])],
            ['convert-fails,close-raises,quit-ignored', failed(['quit', 'Word instance is terminated', 'word gone'])],
            ['close-raises,quit-raises', ok(['quit', 'Word instance is terminated', 'word gone'])],
        ])
    })

    it('R-WORD-02 模板關不掉而Quit已接受: 等Word自行結束, 自行結束者不強制', async function() {
        this.timeout(120000)
        await assertClosing([
            ['convert-fails,close-raises', failed(['quit', 'word gone'])],
        ])
    })

    it('R-WORD-02 有他人之文件者不Quit亦不結束; Quit拋錯而只有視窗看得到他人之文件者亦保留; 行程未認定者保留; 皆於stderr寫明而失敗原因不變', async function() {
        this.timeout(120000)
        await assertClosing([
            ['convert-fails,close-raises,other-doc', failed(['Word instance is kept since 1 document(s) opened by another client', 'word alive'])],
            ['convert-fails,close-raises,quit-raises,other-window', failed(['quit', 'Word instance is kept since 1 document(s) opened by another client', 'word alive'])],
            ['convert-fails,close-raises,quit-raises,unidentified', failed(['quit', 'Word instance is kept since its process is not identified', 'word alive'])],
        ])
    })

    it('R-WORD-02 無法經COM盤點文件者不Quit, 改以視窗判定: 沒有他人之文件者結束Word, 有者保留; 實例已失聯者先等其自行結束, 行程不消失者才結束之', async function() {
        this.timeout(120000)
        await assertClosing([
            ['convert-fails,busy', failed(['Word instance is terminated', 'word gone'])],
            ['convert-fails,busy,other-window', failed(['Word instance is kept since 1 document(s) opened by another client', 'word alive'])],
            ['convert-fails,gone', failed(['Word instance is terminated', 'word gone'])],
            ['convert-fails,gone-exits', failed(['word gone'])],
        ])
    })

    //openFailed, 開輸入檔時Word拋錯之輸出; notOpened, 未開啟文件之輸出
    let openFailed = (err) => ({ code: 1, out: [`error: ${reasonOf(-2146822286, 'Word 無法開始事件。')}`], err })
    let notOpened = (msg, err) => ({ code: 1, out: [`error: WordOpenError: ${msg}`], err })
    let kept = 'Word instance is kept since 1 document(s) opened by another client'

    it('R-WORD-02, 16 開輸入檔拋錯或回傳空值而該檔其實已開啟: 關閉該檔並結束Word, 原來之失敗原因不變; 關不掉或Quit拋錯者照常回收', async function() {
        this.timeout(120000)
        await assertClosing([
            ['open-raises', openFailed(['quit', 'word alive'])], //沒有開啟者
            ['open-raises,opened', openFailed(['quit', 'word alive'])],
            ['open-none,opened', notOpened('Word returned no document and no reason, a common cause is that the full path is too long (Word opens paths of up to 259 characters)', ['quit', 'word alive'])],
            ['open-raises,opened,close-raises', openFailed(['quit', 'word gone'])],
            ['open-raises,opened,close-raises,quit-raises', openFailed(['quit', 'Word instance is terminated', 'word gone'])],
        ])
    })

    it('R-WORD-02, 16 開輸入檔拋錯而該檔其實已開啟, 其後列舉文件不返回或讀取失敗: 至多逾收尾之上限即結束Word, 原來之失敗原因不變', async function() {
        this.timeout(120000)
        await assertClosing([
            ['open-raises,opened,list-hangs', openFailed(['Word instance is terminated', 'word gone'])],
            ['open-raises,opened,busy', openFailed(['Word instance is terminated', 'word gone'])],
            ['open-raises,opened,busy-first', openFailed(['Word instance is terminated', 'word gone'])], //其後讀得到者亦不可把該檔當成他人之文件
            ['open-raises,opened,busy-first,other-window', openFailed([kept, 'word alive'])],
            ['open-raises,opened,gone-exits', openFailed(['word gone'])], //實例已失聯者先等其自行結束, 不強制結束
        ])
    })

    it('R-WORD-02, 16 他人之文件不受影響: 開輸入檔拋錯時他人另開之文件不關閉且保留Word; 開檔前他人已開同名文件者, 不開檔亦不關閉它', async function() {
        this.timeout(120000)
        await assertClosing([
            ['open-raises,opened,other-doc', openFailed([kept, 'word alive'])],
            ['before', notOpened('a document with the same file name has already been opened in this Word instance by another client', [kept, 'word alive'])],
        ])
    })

    it('R-WORD-02 Close, Quit或釋放COM物件不返回而未給時限者, 逾收尾之上限即結束Word並照原結果回報', async function() {
        this.timeout(120000)
        await assertClosing([
            ['convert-fails,close-hangs', failed(['Word instance is terminated', 'word gone'])],
            ['quit-hangs', ok(['quit', 'Word instance is terminated', 'word gone'])],
            ['quit-ignored,release-hangs', ok(['quit', 'Word instance is terminated', 'word gone'])],
        ])
    })

})
