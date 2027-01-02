import fs from 'fs'
import http from 'http'
import path from 'path'
import { spawn, spawnSync, execFileSync } from 'child_process'
import w from 'wsemi'
import assert from 'assert'
import { unzipSync, strFromU8 } from 'fflate'
import WHtml2docx from '../src/WHtml2docx.mjs'
import ensureBins from '../src/ensureBins.mjs'
import { setBinEnv } from './tools/binEnv.mjs'
import { genPng, genTallPng, genGridTemplate, genFigureHtml, getImgHeights, getFigurePages } from './tools/imgHeightFixture.mjs'
import { LINK_CASES, genLinkCases, genHtml, genLinkHtml, getDocxPictures } from './tools/imgLinkFixture.mjs'
import { genGutterTpl, genCoverTpl, genLockedTpl, getPictureSizes } from './tools/tplFixture.mjs'
import { readU8, buildDocx, setAuthors, authorsOf, field, para, listFields } from './tools/docxFixture.mjs'
import { sleep, wordPids, isAutomationWord, waitWordGone, killNewAutomationWords, listDisabledItems, listStartupItems, listRecoveryItems, clearDisabledItems, startHeldWord, startBorrower, startVisibleWordWatch, denyCreateIn, startHoldServer } from './tools/wordInstance.mjs'


function isWindows() {
    return process.platform === 'win32'
}


function getDocumentXml(fp) {
    //docx為zip, 取出主文件word/document.xml
    let u8 = fs.readFileSync(fp)
    let files = unzipSync(new Uint8Array(u8))
    return strFromU8(files['word/document.xml'])
}


function getParagraphs(xml) {
    //切出全部段落<w:p>, 並標記其分類與水平對齊

    //tbls, 各表格之區間
    let tbls = []
    let rTbl = /<w:tbl>[\s\S]*?<\/w:tbl>/g
    let mt
    while ((mt = rTbl.exec(xml)) !== null) {
        tbls.push([mt.index, mt.index + mt[0].length])
    }
    let inTable = (i) => {
        return tbls.some((t) => i >= t[0] && i < t[1])
    }

    //ps, 各段落
    let ps = []
    let rP = /<w:p\b[^>]*\/>|<w:p\b[^>]*>[\s\S]*?<\/w:p>/g
    let mp
    while ((mp = rP.exec(xml)) !== null) {
        let s = mp[0]
        let mj = s.match(/<w:jc w:val="([^"]+)"\s*\/>/)
        ps.push({
            align: mj ? mj[1] : '', //both為左右對齊, center為置中, 空字串為未設定
            isHeading: /<w:outlineLvl\b/.test(s), //h1-h6匯入後帶有大綱層級
            isList: /<w:numPr>/.test(s), //ul或ol之li
            isImage: /<w:drawing\b|<w:pict\b/.test(s), //含圖片(w:drawing)或水平線hr(w:pict之v:rect)
            inTable: inTable(mp.index), //位於表格內
            text: [...s.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((v) => v[1]).join(''),
        })
    }

    return ps
}


function getTables(xml) {
    //切出全部表格<w:tbl>
    return [...xml.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/g)].map((v) => v[0])
}


function getCells(tbl) {
    //切出表格內全部儲存格<w:tc>, 並標記其文字與是否設定不換行
    return [...tbl.matchAll(/<w:tc>[\s\S]*?<\/w:tc>/g)].map((v) => {
        let s = v[0]
        return {
            noWrap: /<w:noWrap\s*\/>/.test(s), //來源html之white-space:nowrap匯入後為w:tcPr內之w:noWrap
            text: [...s.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((v) => v[1]).join(''),
        }
    })
}


describe('WHtml2docx', function() {

    //check
    if (!isWindows()) {
        return
    }

    let fpIn = `./test/ztmp.html`
    let fpOut = `./test/ztmp.docx`
    let imgRatioWidthMax = 0.5
    let fontFamilies = ['標楷體', 'Times New Roman']
    let opt = {
        imgRatioWidthMax,
        fontFamilies,
    }

    //轉出docx後解析word/document.xml, 各測試針對其內容比對, 不使用檔案大小門檻
    let xml = null
    let ps = null

    //restoreBinEnv, htmlToDocx.exe自本機鏡像(取自repo內bin/)取得, 不連外網
    let restoreBinEnv = null

    before(async function() {
        this.timeout(60000)
        restoreBinEnv = setBinEnv('WHtml2docx-bin')
        await WHtml2docx(fpIn, fpOut, opt)
        xml = getDocumentXml(fpOut)
        ps = getParagraphs(xml)
    })

    after(function() {
        w.fsDeleteFile(fpOut)
        restoreBinEnv()
    })

    it('convert', function() {
        assert.strict.deepEqual(true, ps.length > 0)
        assert.strict.deepEqual(true, xml.includes('計畫報告')) //來源html之h1
        assert.strict.deepEqual(true, xml.includes('資料流程自動化')) //來源html之li
    })

    it('本文段落與清單項目, 除已置中者外, 均為左右對齊', function() {
        let rs = ps.filter((p) => !p.isHeading && !p.isImage && !p.inTable && p.align !== 'center')
        assert.strict.deepEqual(true, rs.length > 0)
        let rsErr = rs.filter((p) => p.align !== 'both')
        assert.strict.deepEqual([], rsErr)
    })

    it('清單項目(li)已納入左右對齊', function() {
        let rs = ps.filter((p) => p.isList && !p.inTable && p.align !== 'center')
        assert.strict.deepEqual(true, rs.length > 0)
        let rsErr = rs.filter((p) => p.align !== 'both')
        assert.strict.deepEqual([], rsErr)
    })

    it('標題段落不套用左右對齊', function() {
        let rs = ps.filter((p) => p.isHeading)
        assert.strict.deepEqual(true, rs.length > 0)
        let rsErr = rs.filter((p) => p.align === 'both')
        assert.strict.deepEqual([], rsErr)
    })

    it('表格內段落不套用左右對齊', function() {
        let rs = ps.filter((p) => p.inTable)
        assert.strict.deepEqual(true, rs.length > 0)
        let rsErr = rs.filter((p) => p.align === 'both')
        assert.strict.deepEqual([], rsErr)
    })

    it('已強制更改字型', function() {
        assert.strict.deepEqual(true, xml.includes(`w:eastAsia="${fontFamilies[0]}"`))
        assert.strict.deepEqual(true, xml.includes(`w:ascii="${fontFamilies[1]}"`))
    })

    it('圖片寬度不超過版心寬度乘以imgRatioWidthMax', function() {

        //twContent, 版心寬度, 單位twip
        let mSz = xml.match(/<w:pgSz w:w="(\d+)"/)
        let mMar = xml.match(/<w:pgMar[^>]*w:right="(\d+)"[^>]*w:left="(\d+)"/)
        assert.strict.deepEqual(true, mSz !== null)
        assert.strict.deepEqual(true, mMar !== null)
        let twContent = parseInt(mSz[1]) - parseInt(mMar[1]) - parseInt(mMar[2])

        //emuMax, 圖片寬度上限, 單位EMU, 1twip=635EMU
        let emuMax = twContent * 635 * imgRatioWidthMax

        //cxs, 各圖片寬度, 單位EMU
        let cxs = [...xml.matchAll(/<wp:extent cx="(\d+)"/g)].map((v) => parseInt(v[1]))
        assert.strict.deepEqual(true, cxs.length > 0)

        let rsErr = cxs.filter((cx) => cx > emuMax)
        assert.strict.deepEqual([], rsErr)
    })

    it('表格內設定white-space:nowrap之儲存格已轉為不換行(w:noWrap)', function() {

        //tbl, 來源html之4.3表格, 以其獨有之'編號'欄位定位
        let tbl = getTables(xml).find((v) => v.includes('編號'))
        assert.strict.deepEqual(true, w.isestr(tbl))

        //cells
        let cells = getCells(tbl)
        assert.strict.deepEqual(true, cells.length > 0)

        //來源html內有設定white-space:nowrap之短欄位, 均須為不換行
        let tsNoWrap = ['編號', '項目', '單位', '狀態', '001', '甲項', '公尺', '完成', '002', '乙項', '公噸', '進行']
        let rsErr = tsNoWrap.filter((t) => {
            let c = cells.find((v) => v.text === t)
            return !c || !c.noWrap
        })
        assert.strict.deepEqual([], rsErr)

    })

    it('表格內未設定white-space:nowrap之儲存格維持可換行', function() {

        //tbl, 來源html之4.3表格
        let tbl = getTables(xml).find((v) => v.includes('編號'))
        let cells = getCells(tbl)

        //長文字欄位未設定white-space:nowrap, 須維持可換行
        let rs = cells.filter((v) => v.text.length > 10)
        assert.strict.deepEqual(true, rs.length > 0)
        let rsErr = rs.filter((v) => v.noWrap)
        assert.strict.deepEqual([], rsErr)

    })

    it('已移除零寬空格佔位字元(U+200B)', function() {
        assert.strict.deepEqual(false, xml.includes(String.fromCharCode(0x200B)))
    })

    it('指定非預設字型時確實套用, 且輸出資料夾不存在時自動建立', async function() {
        this.timeout(60000)

        //fdTmp, 測試專用暫存資料夾, 測前確認不存在, 測後刪除
        let fdTmp = `./test/_tmp/WHtml2docx`
        let fpOut2 = `${fdTmp}/sub/ztmp2.docx`
        w.fsDeleteFolder(fdTmp)
        assert.strict.deepEqual(false, w.fsIsFolder(fdTmp))

        //fontFamilies2, 與預設值不同且來源html未使用之字型, 轉出文件出現該字型即證明opt.fontFamilies確實被送入轉檔器
        let fontFamilies2 = ['新細明體', 'Georgia']
        let r = await WHtml2docx(fpIn, fpOut2, { fontFamilies: fontFamilies2 })
        assert.strict.deepEqual('ok', r)
        let xml2 = getDocumentXml(fpOut2)
        assert.strict.deepEqual(true, xml2.includes(`w:eastAsia="${fontFamilies2[0]}"`))
        assert.strict.deepEqual(true, xml2.includes(`w:ascii="${fontFamilies2[1]}"`))

        w.fsDeleteFolder(fdTmp)
    })

})


describe('WHtml2docx input checks', function() {

    //check
    if (!isWindows()) {
        return
    }

    //以下不需Word即可執行, 皆於轉檔前被擋下

    it('fpInHtml不存在時以固定說明reject, 不回顯路徑', async function() {
        let err = null
        await WHtml2docx('./test/no-such-file.html', './test/_tmp/WHtml2docx/x.docx')
            .catch((e) => {
                err = e
            })
        assert.strict.deepEqual('invalid fpInHtml: must be an existing file', err)
    })

    it('fpInTemp有給但不存在時以固定說明reject, 不回顯路徑', async function() {
        let err = null
        await WHtml2docx('./test/ztmp.html', './test/_tmp/WHtml2docx/x.docx', { fpInTemp: './test/no-such-temp.docx' })
            .catch((e) => {
                err = e
            })
        assert.strict.deepEqual('invalid fpInTemp: must be an existing file', err)
        assert.strict.deepEqual(false, w.fsIsFolder('./test/_tmp/WHtml2docx')) //於檢查階段即reject, 不會建立輸出資料夾
    })

    it('htmlToDocx.exe取不到(離線且無快取無鏡像)時reject字串並含錯誤代碼與檔名, 不含sha256與路徑, 放置位置見ensureBins()之err.missing[], 不啟動轉檔器', async function() {
        //規格T6/E2/V20: 轉檔器經ensureBins取得, 離線缺檔為E_OFFLINE_MISSING; 本函數以字串reject(沿用既有契約), 字串無結構欄位故只含檔名與固定說明
        let fdTmp = path.resolve('./test/_tmp/WHtml2docx-offline')
        let fpOut2 = `${fdTmp}/out/ztmp.docx`
        let keys = ['W_BIN_MIRROR', 'W_BIN_CACHE', 'W_BIN_OFFLINE']
        let bk = {}
        for (let k of keys) {
            bk[k] = process.env[k]
            delete process.env[k]
        }
        process.env.W_BIN_OFFLINE = '1'
        process.env.W_BIN_CACHE = path.join(fdTmp, 'cache')
        let err = null
        let errBins = null
        try {
            await WHtml2docx('./test/ztmp.html', fpOut2)
                .catch((e) => {
                    err = e
                })

            //應放之位置改由說明所指之途徑取得: 同環境下WHtml2docx.ensureBins()之err.missing[]
            await WHtml2docx.ensureBins()
                .catch((e) => {
                    errBins = e
                })
        }
        finally {
            for (let k of keys) {
                if (bk[k] === undefined) {
                    delete process.env[k]
                }
                else {
                    process.env[k] = bk[k]
                }
            }
        }
        let existOut = fs.existsSync(fpOut2)
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (e) {}
        assert.strict.deepEqual(true, typeof err === 'string' && err.includes('[E_OFFLINE_MISSING]') && err.includes('htmlToDocx.exe'), String(err))

        //V20: 字串不含sha256、大小、快取位置與快取根, 含固定說明(離線準備請呼叫ensureBins()並讀err.missing[])
        let manifest = JSON.parse(fs.readFileSync('bin/manifest.json', 'utf8'))
        let entry = manifest.files.find((v) => v.name === 'htmlToDocx.exe')
        let cachePath = path.join(fdTmp, 'cache', manifest.pkg, entry.sha256, 'htmlToDocx.exe')
        assert.strict.deepEqual(true, err.includes('ensureBins()') && err.includes('err.missing[]'), err)
        for (let s of [entry.sha256, String(entry.size), cachePath, path.join(fdTmp, 'cache'), fdTmp]) {
            assert.strict.deepEqual(false, err.includes(s), `message should not include [${s}]: ${err}`)
        }
        assert.strict.deepEqual(true, errBins instanceof Error, String(errBins))
        assert.strict.deepEqual('E_OFFLINE_MISSING', errBins.code, errBins.message)
        assert.strict.deepEqual([['htmlToDocx.exe', entry.sha256, entry.size, cachePath]], errBins.missing.map((v) => [v.name, v.sha256, v.size, v.cachePath]))

        assert.strict.deepEqual(false, existOut) //未啟動轉檔器, 無輸出
    })

})


describe('WHtml2docx imgHeightReserveLines', function() {

    //check
    if (!isWindows()) {
        return
    }

    //fdTmp, 本describe專用暫存資料夾, 於after刪除
    let fdTmp = path.resolve('./test/_tmp/WHtml2docx-imgHeight')
    let fpTempGrid = path.resolve(fdTmp, 'tempGrid.docx')
    let fpHtml = path.resolve(fdTmp, 'figures.html')

    //行格線模板由內建模板衍生(見genGridTemplate): A4且上下邊界72點, 版心高697.9點; 行距18點, 每頁格數floor(697.9÷18)=38
    let pitch = 18
    let nLines = 38
    let hDefault = 697.9 * 0.937043054427296 //未啟用時之圖高上限: 版心高×0.937043054427296×imgRatioHeightMax(1)
    let tol = 0.05 //Word之尺寸以twip(0.05點)量化

    let conv = async (name, opt) => {
        let fpOut = path.resolve(fdTmp, `${name}.docx`)
        let r = await WHtml2docx(fpHtml, fpOut, opt)
        assert.strict.deepEqual('ok', r)
        return fpOut
    }

    //assertHeights, 4張長圖皆恰縮至上限(長圖原高遠超上限, 縮放後即等於上限)
    let assertHeights = (fp, hExpect) => {
        let hs = getImgHeights(fp)
        assert.strict.deepEqual(4, hs.length)
        let rsErr = hs.filter((h) => Math.abs(h - hExpect) > tol)
        assert.strict.deepEqual([], rsErr, `expect ${hExpect}, got ${hs.join(',')}`)
    }

    //restoreBinEnv, htmlToDocx.exe自本機鏡像(取自repo內bin/)取得, 不連外網
    let restoreBinEnv = null

    before(function() {
        restoreBinEnv = setBinEnv('WHtml2docx-imgHeight-bin')
        fs.rmSync(fdTmp, { recursive: true, force: true })
        fs.mkdirSync(fdTmp, { recursive: true })
        genGridTemplate(path.resolve('./src/tmp.docx'), fpTempGrid)
        fs.writeFileSync(fpHtml, genFigureHtml(genTallPng().toString('base64')), 'utf8')
    })

    after(function() {
        restoreBinEnv()
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (err) {}
    })

    it('行格線模板給3格: 圖高上限為(每頁格數-3)×行距-0.5點, 且每張圖與其圖名(首行與末行)同頁', async function() {
        this.timeout(180000)
        let fp = await conv('grid-R3', { fpInTemp: fpTempGrid, imgHeightReserveLines: 3 })

        //規格: 圖片最大高度改為(每頁格數－本值)×行距－0.5點
        assertHeights(fp, (nLines - 3) * pitch - 0.5)

        //規格: 整頁高之圖下方仍留有本值格數供間隔段與圖名使用; 間隔段1格加2行圖名恰為3格, 即每頁恰好排滿, 圖與圖名仍同頁
        let ps = await getFigurePages(fp)
        assert.strict.deepEqual(4, ps.length)
        let rsErr = ps.filter((p) => p.capStart !== p.img || p.capEnd !== p.img)
        assert.strict.deepEqual([], rsErr)
    })

    it('行格線模板未給: 沿用預設上限(版心高×0.937043054427296)', async function() {
        this.timeout(180000)
        let fp = await conv('grid-none', { fpInTemp: fpTempGrid })

        //規格: 預設null(不啟用), 圖片最大高度為版心高乘以0.937043054427296再乘以imgRatioHeightMax
        assertHeights(fp, hDefault)
    })

    it('無行格線模板(內建模板)給3格: 不生效, 沿用預設上限', async function() {
        this.timeout(180000)
        let fp = await conv('builtin-R3', { imgHeightReserveLines: 3 })

        //規格: 模板無行格線時不生效
        assertHeights(fp, hDefault)
    })

    it('給無效值(負數、小數、非數字)或不小於每頁格數(38)時不生效, 沿用預設上限', async function() {
        this.timeout(300000)
        for (let [name, v] of [['neg', -1], ['float', 1.5], ['str', 'abc'], ['all', nLines]]) {
            let fp = await conv(`grid-${name}`, { fpInTemp: fpTempGrid, imgHeightReserveLines: v })

            //規格: 給無效值、或本值不小於每頁格數時不生效
            assertHeights(fp, hDefault)
        }
    })

    it('imgRatioHeightMax乘於其算出之高度', async function() {
        this.timeout(180000)
        let fp = await conv('grid-R3-ratio', { fpInTemp: fpTempGrid, imgHeightReserveLines: 3, imgRatioHeightMax: 0.5 })

        //規格: 有給imgHeightReserveLines且其生效時, 改為其算出之高度乘以imgRatioHeightMax
        assertHeights(fp, ((nLines - 3) * pitch - 0.5) * 0.5)
    })

    it('舊版呼叫端(轉檔器輸入不含imgHeightReserveLines)照常轉檔, 沿用預設上限', async function() {
        this.timeout(180000)

        //轉檔器自master取得, 舊版套件亦執行新版轉檔器, 故轉檔器須容許輸入缺此鍵; 以ensureBins校驗後之路徑(新版實際執行者)為準
        let fpExe = (await ensureBins({ names: 'htmlToDocx.exe' }))['htmlToDocx.exe']
        let fpOut = path.resolve(fdTmp, 'grid-oldcaller.docx')
        let inp = {
            fpInSrc: fpHtml,
            fpInTemp: fpTempGrid,
            fpOut,
            fontFamilies: ['標楷體', 'Times New Roman'],
            imgRatioWidthMax: 1,
            imgRatioHeightMax: 1,
        }
        let sp = spawnSync(fpExe, [Buffer.from(JSON.stringify(inp), 'utf8').toString('base64')], { windowsHide: true, timeout: 170000 })
        assert.strict.deepEqual(0, sp.status, String(sp.stdout))
        assert.strict.deepEqual('success', String(sp.stdout).trim())
        assertHeights(fpOut, hDefault)
    })

})


describe('WHtml2docx local pictures', function() {

    //check
    if (!isWindows()) {
        return
    }

    //規格: 建議w-html2docx調整.md(2026-10-29, 來源審計md2docx-run01): Word匯入html時本機圖片為連結圖, 轉檔須斷開連結內嵌, 解析不到者報錯
    //  可解析: 反斜線絕對路徑, 相對路徑原字, file:///原字; 不可解析: 正斜線絕對路徑, 百分比編碼之路徑或網址(Word 16實測)

    //fdTmp, 本describe專用暫存資料夾, 其下fx/含圖片夾「圖 資料夾」與網頁夾「頁 面」(路徑含中文與空白), 於after刪除
    let fdTmp = path.resolve('./test/_tmp/WHtml2docx-link')
    let fdOut = path.join(fdTmp, 'out')
    let fx = null

    //本機http伺服器(供Word取遠端圖片): /a.png回傳案A1之圖, 其餘404
    let port = 8938
    let server = null
    let urls = []

    let c = (id) => {
        return fx.cases.find((v) => v.id === id)
    }

    let cs = (ids) => {
        return ids.map(c)
    }

    //fpHtmlOf, 以案組出html
    let fpHtmlOf = (name, cases) => {
        return genLinkHtml(cases, path.join(fx.fdHtml, `${name}.html`))
    }

    //convOk, 轉檔須成功, 回傳docx路徑
    let convOk = async (name, fpHtml) => {
        let fpOut = path.join(fdOut, `${name}.docx`)
        let r = await WHtml2docx(fpHtml, fpOut)
        assert.strict.deepEqual('ok', r)
        return fpOut
    }

    //convErr, 轉檔須失敗(reject字串)且不產生輸出檔, 回傳訊息
    let convErr = async (name, fpHtml) => {
        let fpOut = path.join(fdOut, `${name}.docx`)
        let err = null
        await WHtml2docx(fpHtml, fpOut)
            .catch((e) => {
                err = e
            })
        assert.strict.deepEqual('string', typeof err, String(err))
        assert.strict.deepEqual(false, fs.existsSync(fpOut))
        return err
    }

    //assertEmbedded, docx須自足: 圖片關聯無外部連結, a:blip皆為r:embed並指向word/media內之檔, word/media內有各來源圖片(位元組相同)
    let assertEmbedded = (fp, srcs) => {
        let p = getDocxPictures(fp)

        //規格: 圖片關聯無TargetMode="External"
        assert.strict.deepEqual([], p.imageRels.filter((v) => v.external))

        //規格: <a:blip>為r:embed而非r:link, 且參照之關聯指向word/media內存在之檔
        assert.strict.deepEqual(true, p.blips.length >= srcs.length, `blips ${p.blips.length}`)
        for (let b of p.blips) {
            assert.strict.deepEqual('', b.link)
            let rel = p.imageRels.find((v) => v.id === b.embed)
            assert.strict.deepEqual(true, rel !== undefined, `blip embed[${b.embed}]`)
            assert.strict.deepEqual(true, p.media.some((m) => m.name === rel.target), rel.target)
        }

        //規格: word/media有各來源圖片, 位元組與來源檔(data URI者為其解碼內容)相同
        for (let bytes of srcs) {
            assert.strict.deepEqual(true, p.media.some((m) => m.bytes.equals(bytes)), `media ${p.media.map((m) => `${m.name}:${m.bytes.length}`).join(',')}`)
        }

        return p
    }

    //restoreBinEnv, htmlToDocx.exe自本機鏡像(取自repo內bin/)取得, 不連外網
    let restoreBinEnv = null

    before(async function() {
        restoreBinEnv = setBinEnv('WHtml2docx-link-bin')
        fs.rmSync(fdTmp, { recursive: true, force: true })
        fs.mkdirSync(fdOut, { recursive: true })
        fx = genLinkCases(path.join(fdTmp, 'fx'))
        server = http.createServer((req, res) => {
            urls.push(req.url)
            if (req.url === '/a.png') {
                res.writeHead(200, { 'content-type': 'image/png', 'content-length': String(c('A1').bytes.length) })
                res.end(c('A1').bytes)
            }
            else {
                res.writeHead(404)
                res.end()
            }
        })
        await new Promise((resolve, reject) => {
            server.once('error', reject)
            server.listen(port, '127.0.0.1', resolve)
        })
    })

    after(async function() {
        await new Promise((resolve) => {
            server.close(resolve)
        })
        restoreBinEnv()
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (err) {}
    })

    //assertSvgEmbedded, SVG以向量(svg)與點陣預覽(png)內嵌; Word會重寫svg內容(如色碼轉大寫), 故不比對位元組, 只確認為來源之svg(含來源之紅色矩形)
    let assertSvgEmbedded = (p) => {
        let svgs = p.media.filter((m) => m.name.endsWith('.svg')).map((m) => m.bytes.toString('utf8').toLowerCase())
        assert.strict.deepEqual(true, svgs.some((s) => s.includes('<svg') && s.includes('#dc2626')), JSON.stringify(svgs))
        assert.strict.deepEqual(true, p.media.some((m) => m.name.endsWith('.png')))
    }

    for (let id of ['A1', 'R1', 'F2', 'J1', 'S1']) {
        it(`${id} Word可解析之本機路徑寫法(${LINK_CASES.find((v) => v.id === id).desc}): 圖片斷開連結內嵌, docx自足`, async function() {
            this.timeout(180000)
            let fp = await convOk(id, fpHtmlOf(id, cs([id])))
            if (id === 'S1') {
                assertSvgEmbedded(assertEmbedded(fp, []))
            }
            else {
                assertEmbedded(fp, [c(id).bytes])
            }
        })
    }

    for (let id of ['B', 'D2']) {
        it(`${id} ${LINK_CASES.find((v) => v.id === id).desc}: 照舊內嵌, 圖數與顯示尺寸與改前相同`, async function() {
            this.timeout(180000)
            let fp = await convOk(id, fpHtmlOf(id, cs([id])))
            let p = assertEmbedded(fp, [c(id).bytes])

            //規格: data URI之圖片轉檔結果與改前相同; 改前(2026-10-29以現行bin/htmlToDocx.exe轉同夾具)之顯示尺寸: 320×180 px之PNG為240×135點, 240×120 px之JPEG為180×90點
            assert.strict.deepEqual(1, p.extents.length)
            let ex = id === 'B' ? { cx: 240, cy: 135 } : { cx: 180, cy: 90 }
            assert.strict.deepEqual(true, Math.abs(p.extents[0].cx - ex.cx) <= 0.05 && Math.abs(p.extents[0].cy - ex.cy) <= 0.05, JSON.stringify(p.extents))
        })
    }

    for (let [id, mk] of [['A2', 'A2.png'], ['R2', 'R2.png'], ['F1', 'F1.png']]) {
        it(`${id} Word無法解析之寫法(${LINK_CASES.find((v) => v.id === id).desc}): reject並列出該圖來源, 不產生輸出檔`, async function() {
            this.timeout(180000)
            let err = await convErr(id, fpHtmlOf(id, cs([id])))

            //規格: 斷開後仍為連結圖者以非0離開碼結束, 訊息列出SourceFullName(Word解析失敗時為其改寫之路徑, 仍含檔名)
            assert.strict.deepEqual(true, err.startsWith('code[1]:'), err)
            assert.strict.deepEqual(true, err.includes(`unresolved linked picture: `) && err.includes(mk), err)
            assert.strict.deepEqual(true, /\b1 linked picture\(s\)/.test(err), err)
        })
    }

    it('同一份html含10案: reject並只列出3個無法解析者, Word可解析者與data URI不列入', async function() {
        this.timeout(180000)
        let err = await convErr('all10', fpHtmlOf('all10', fx.cases))

        //規格: 列出各無法解析圖片之SourceFullName, 其餘不列
        assert.strict.deepEqual(true, /\b3 linked picture\(s\)/.test(err), err)
        for (let mk of ['A2.png', 'R2.png', 'F1.png']) {
            assert.strict.deepEqual(true, err.includes(mk), `${mk}: ${err}`)
        }
        for (let mk of ['A1.png', 'R1.png', 'F2.png', 'J1.jpg', 'S1.svg', 'B.png', 'D2.jpg']) {
            assert.strict.deepEqual(false, err.includes(mk), `${mk}: ${err}`)
        }
        assert.strict.deepEqual(3, err.split('unresolved linked picture: ').length - 1, err)
    })

    it('同一份html含全部可解析者(5案)與data URI(2案): 7張圖皆內嵌', async function() {
        this.timeout(180000)
        let ids = ['A1', 'R1', 'F2', 'J1', 'S1', 'B', 'D2']
        let fp = await convOk('embed7', fpHtmlOf('embed7', cs(ids)))
        assertSvgEmbedded(assertEmbedded(fp, cs(ids.filter((v) => v !== 'S1')).map((v) => v.bytes)))
    })

    it('圖檔不存在: reject並列出該路徑, 不產生輸出檔', async function() {
        this.timeout(180000)
        let fpNo = path.join(path.dirname(c('A1').fp), '不 存在.png')
        let fpHtml = genHtml(`<p>missing</p><p><img src="${fpNo}"></p>`, path.join(fx.fdHtml, 'missing.html'))
        let err = await convErr('missing', fpHtml)

        //規格: 解析不到之路徑報錯並列出SourceFullName
        assert.strict.deepEqual(true, err.includes(`unresolved linked picture: ${fpNo}`), err)
    })

    it('浮動圖片(align="right"之Shapes)亦內嵌; 其不存在時亦reject並列出路徑', async function() {
        this.timeout(180000)

        //規格: 對全部InlineShapes與Shapes之連結圖斷開連結; Word匯入html時<img align="left|right">為浮動圖片(Shapes, 實測),
        //  style="float:left|right"與position:absolute則仍為行內圖片(InlineShapes), 故以align測Shapes
        let txt = 'text text text text text text text text text text text text'
        let fpHtml = genHtml(`<p>float</p><p><img src="${c('A1').fp}" align="right" width="100"> ${txt}</p>`, path.join(fx.fdHtml, 'float.html'))
        let fp = await convOk('float', fpHtml)
        assertEmbedded(fp, [c('A1').bytes])
        assert.strict.deepEqual(true, getDocumentXml(fp).includes('<wp:anchor'), 'the picture is expected to be a floating shape(wp:anchor)')

        let fpNo = path.join(path.dirname(c('A1').fp), '浮 動不存在.png')
        let fpHtml2 = genHtml(`<p>float</p><p><img src="${fpNo}" align="right" width="100"> ${txt}</p>`, path.join(fx.fdHtml, 'float-missing.html'))
        let err = await convErr('float-missing', fpHtml2)
        assert.strict.deepEqual(true, err.includes(`unresolved linked picture: ${fpNo}`), err)
    })

    it('http圖片: Word取回後內嵌; 取不到(404)時reject並列出網址', async function() {
        this.timeout(180000)

        //規格: 斷開連結時Word自網址取回圖片內嵌, 取不到者仍為連結圖而報錯
        let fpHtml = genHtml(`<p>http</p><p><img src="http://127.0.0.1:${port}/a.png"></p>`, path.join(fx.fdHtml, 'http.html'))
        let fp = await convOk('http', fpHtml)
        assertEmbedded(fp, [c('A1').bytes])
        assert.strict.deepEqual(true, urls.includes('/a.png'), JSON.stringify(urls))

        let fpHtml2 = genHtml(`<p>http</p><p><img src="http://127.0.0.1:${port}/nope.png"></p>`, path.join(fx.fdHtml, 'http-404.html'))
        let err = await convErr('http-404', fpHtml2)
        assert.strict.deepEqual(true, err.includes(`unresolved linked picture: http://127.0.0.1:${port}/nope.png`), err)
    })

})


describe('WHtml2docx Word instance isolation', function() {

    //check
    if (!isWindows()) {
        return
    }

    //規格: 主控排程第408項(hd408, 2026-11-10, 源自下游w-md2docx之調查): 轉檔器每次另開獨立之Word實例(DispatchEx), 只結束本行程所開者
    //  ①他行程已開之Word(含其未存內容)不被借用, 不被結束; ②兩行程並行轉檔(同時, 錯開1.5秒, 交錯)皆成功;
    //  ③例外路徑(轉檔失敗, 來源或模板開啟失敗)亦只結束自己之實例且不殘留WINWORD; ④本行程之實例被他行程(舊寫法Dispatch)連上並開文件時, 轉完不結束該實例
    //  他行程之Word以PowerShell經COM扮演(見tools/wordInstance.mjs), 一律隱藏; 本組須在無其他Word時執行(見before)
    //  另存之暫時性衝突(主控排程第439項, 2026-11-27): ⑥輸出夾暫時無法建立檔案時轉檔器重試, 解除後成功; ⑦一直無法建立時重試用盡即失敗(fail-closed); ⑧opt.saveRetryCount/saveRetryInterval傳至轉檔器;
    //  ⑨兩個真實Word實例同刻另存至同一資料夾時不失敗. 成因: 兩個Word實例同時另存至同一資料夾時, 其一於數十毫秒內回報「無法儲存或建立此檔案」(scode -2146823132), 與負載或防毒無關(見sgud/exp/experience.md)

    let fdTmp = path.resolve('./test/_tmp/WHtml2docx-word')
    let fdOut = path.join(fdTmp, 'out')

    //png, 1×1之PNG, 由扣住點伺服器回傳
    let png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64')

    //pre, 本組開始時已存在之WINWORD(須為空, 見before); null為本組未執行(略過或初始化前失敗), 此時after不結束任何WINWORD
    let pre = null

    //restoreBinEnv, htmlToDocx.exe自本機鏡像(取自repo內bin/)取得, 不連外網
    let restoreBinEnv = null

    //watch, 可見Word視窗之監看(規格: 不得開啟可見之Word視窗)
    let watch = null

    let fpStopOf = (name) => {
        return path.join(fdTmp, `${name}.stop`)
    }

    let genPage = (name, body) => {
        let fp = path.join(fdTmp, `${name}.html`)
        fs.writeFileSync(fp, `<html><head><meta charset="utf-8"></head><body>${body}</body></html>`, 'utf8')
        return fp
    }

    //genHoldHtml, 含一張自扣住點伺服器取得之圖片: Word匯入時向伺服器取圖, 伺服器扣住期間即為「轉檔進行中」之確定時點
    let genHoldHtml = (name, url) => {
        return genPage(name, `<h1>Word instance ${name}</h1><p>hold</p><p><img src="${url}"></p>`)
    }

    //longPath, 於fd之下(必要時加一層資料夾)取完整路徑恰為n字元之檔名(單一名稱至多200餘字元), 其資料夾先建立
    let longPath = (fd, n, ext) => {
        let rest = n - fd.length - ext.length
        let fdSub = rest > 200 ? path.join(fd, 's'.repeat(100)) : fd
        fs.mkdirSync(fdSub, { recursive: true })
        let fp = path.join(fdSub, 'x'.repeat(n - fdSub.length - 1 - ext.length) + ext)
        assert.strict.deepEqual(n, fp.length)
        return fp
    }

    //conv, 轉檔並回傳{ ok, err, fpOut }, 不拋錯
    let conv = async (fpHtml, name) => {
        let fpOut = path.join(fdOut, `${name}.docx`)
        let r = { ok: false, err: '', fpOut }
        await WHtml2docx(fpHtml, fpOut)
            .then((v) => {
                r.ok = v === 'ok'
            })
            .catch((e) => {
                r.err = String(e)
            })
        return r
    }

    //conv2, 轉檔至指定輸出路徑並帶opt, 回傳{ ok, err }, 不拋錯
    let conv2 = async (fpHtml, fpOut, opt) => {
        let r = { ok: false, err: '' }
        await WHtml2docx(fpHtml, fpOut, opt)
            .then((v) => {
                r.ok = v === 'ok'
            })
            .catch((e) => {
                r.err = String(e)
            })
        return r
    }

    //untilHold, 等轉檔進行到Word向伺服器取圖; 轉檔先結束者回傳false
    let untilHold = async (srv, p) => {
        return Promise.race([srv.firstRequest().then(() => true), p.then(() => false)])
    }

    //newPids, 本組開始後新出現之WINWORD
    let newPids = () => {
        return wordPids().filter((v) => !pre.includes(v))
    }

    //assertHeldIntact, H於轉檔後仍在, 其後連續2次讀取皆為文件數不變且未存文字不變, 自始無讀取失敗
    let assertHeldIntact = async (h) => {
        let i = h.lines.length
        for (let k = 0; k < 2; k++) {
            let { i: j, line } = await h.waitLine(/^(DOCS|ERR)/, i)
            assert.strict.deepEqual(`DOCS ${h.docs} ${h.text}`, line)
            i = j + 1
        }
        assert.strict.deepEqual([], h.lines.filter((v) => /^(ERR|STDERR|SPAWNERR)/.test(v)))
        assert.strict.deepEqual(true, wordPids().includes(h.pid), `held WINWORD ${h.pid}`)
    }

    //assertNoVisible, 規格: 自監看第iw行起無可見之Word視窗(等監看再完成一輪後判定)
    let assertNoVisible = async (iw) => {
        assert.strict.deepEqual([], await watch.visibleSince(iw))
    }

    //baseInp, 直接呼叫轉檔器之輸入(與WHtml2docx送出者同形, 不含另存重試設定)
    let baseInp = (fpHtml, fpOut) => {
        return {
            fpInSrc: fpHtml,
            fpInTemp: path.resolve('./src/tmp.docx'),
            fpOut,
            fontFamilies: ['標楷體', 'Times New Roman'],
            imgRatioWidthMax: 1,
            imgRatioHeightMax: 1,
            imgHeightReserveLines: null,
        }
    }

    //startConverter, 直接起轉檔器(略過WHtml2docx), 收其stdout與stderr(utf-8)與離開碼; waitStderr(re)等其stderr出現符合re之內容(事件同步), 轉檔器先結束仍無則reject
    let startConverter = (prog, inp) => {
        let c = { stdout: '', stderr: '', code: null, closed: false }
        let waiters = []
        let notify = () => {
            for (let f of waiters.slice()) {
                f()
            }
        }
        let p = spawn(prog, [Buffer.from(JSON.stringify(inp), 'utf8').toString('base64')], { windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] })
        p.stdout.setEncoding('utf8')
        p.stderr.setEncoding('utf8')
        p.stdout.on('data', (d) => {
            c.stdout += d
            notify()
        })
        p.stderr.on('data', (d) => {
            c.stderr += d
            notify()
        })
        c.done = new Promise((resolve) => {
            p.on('close', (code) => {
                c.code = code
                c.closed = true
                notify()
                resolve(code)
            })
            p.on('error', (err) => {
                c.stderr += `SPAWNERR ${err.message}`
                c.closed = true
                notify()
                resolve(null)
            })
        })
        c.waitStderr = (re, ms = 120000) => new Promise((resolve, reject) => {
            let timer = null
            let check = null
            let fin = () => {
                clearTimeout(timer)
                waiters = waiters.filter((f) => f !== check)
            }
            check = () => {
                if (re.test(c.stderr)) {
                    fin()
                    resolve()
                }
                else if (c.closed) {
                    fin()
                    reject(new Error(`converter exited without ${re}: ${c.code} ${c.stdout} ${c.stderr}`))
                }
            }
            timer = setTimeout(() => {
                fin()
                reject(new Error(`timeout waiting for ${re}: ${c.stderr}`))
            }, ms)
            waiters.push(check)
            check()
        })
        c.kill = () => {
            try {
                p.kill()
            }
            catch (err) {}
        }
        return c
    }

    //retryLines, 輸出中之另存重試行(轉檔器每次重試於stderr印一行`save retry k/n after ...`)
    let retryLines = (s) => {
        return String(s).split(/\r?\n/).filter((v) => /^save retry /.test(v))
    }

    //pyReady, 本機有python且已裝pywin32(建置轉檔器之相依)才能跑⑨(轉檔器之python程式以模組載入驗證)
    let pyReady = () => {
        let r = spawnSync('python', ['-I', '-c', 'import pythoncom, win32com'], { encoding: 'utf8', windowsHide: true, timeout: 60000 })
        return r.status === 0
    }

    before(async function() {
        this.timeout(120000)

        //前一組之轉檔器所開之Word可能仍在結束中
        await waitWordGone(wordPids().filter(isAutomationWord), 30000)

        //有其他Word(含使用者開啟者)時不跑本組: 修前(Dispatch)之轉檔器會借用並以不儲存結束之; ④之他行程以GetActiveObject連上時亦無法確定連上本行程之實例
        let pids = wordPids()
        if (pids.length > 0) {
            console.log(`skip [Word instance isolation]: other WINWORD is running(${pids.join(',')})`)
            this.skip()
        }
        pre = pids

        restoreBinEnv = setBinEnv('WHtml2docx-word-bin')

        //並行轉檔前先取得轉檔器至快取, 免兩個轉檔同時寫快取
        await WHtml2docx.ensureBins()

        fs.rmSync(fdTmp, { recursive: true, force: true })
        fs.mkdirSync(fdOut, { recursive: true })

        //先前被強制結束之Word所留下、指向本套件檔案之停用項目, 會使開檔跳出可見訊息框而停住, 先清除
        let rd = clearDisabledItems(path.resolve('.'))
        if (rd.removed.length > 0 || rd.failed.length > 0) {
            console.log(`Word disabled items under this package: ${JSON.stringify(rd)}`)
        }

        watch = await startVisibleWordWatch(fpStopOf('watch'))
    })

    after(async function() {
        this.timeout(60000)
        if (watch) {
            await watch.stop()
        }

        //收尾: 只結束本組新出現且經COM自動化啟動之WINWORD(各案已斷言不殘留, 此處為失敗時之清理); 有強制結束者再清其可能留下之停用項目
        if (pre !== null) {
            let rk = await killNewAutomationWords(pre)
            if (rk.killed.length > 0) {
                let rd = clearDisabledItems(path.resolve('.'))
                console.log(`cleanup: killed WINWORD ${JSON.stringify(rk)}, Word disabled items ${JSON.stringify(rd)}`)
            }
        }
        if (restoreBinEnv) {
            restoreBinEnv()
        }
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (err) {}
    })

    it('①他行程已開之Word(含未存文件)不被借用亦不被結束: 轉檔期間另起WINWORD, 轉完原實例仍在且文件數與未存文字不變, 轉檔器之WINWORD不殘留', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let h = await startHeldWord(fpStopOf('held1'))
        let srv = await startHoldServer(png)
        try {
            let p = conv(genHoldHtml('held1', srv.url), 'held1')
            assert.strict.deepEqual(true, await untilHold(srv, p), 'conversion ended before Word requested the picture')
            let during = newPids()
            srv.release()
            let r = await p

            //規格①: 轉檔成功, 輸出含來源內容
            assert.strict.deepEqual(true, r.ok, r.err)
            assert.strict.deepEqual(true, getDocumentXml(r.fpOut).includes('Word instance held1'))

            //規格①: 轉檔進行中有H以外之WINWORD, 即轉檔器另起之實例(未借用H)
            let mine = during.filter((v) => v !== h.pid)
            assert.strict.deepEqual(true, during.includes(h.pid) && mine.length >= 1, JSON.stringify({ during, held: h.pid }))

            //規格①: 轉完H仍在, 文件數與未存文字不變
            await assertHeldIntact(h)

            //規格③: 轉檔器所開之WINWORD轉完即結束
            assert.strict.deepEqual([], await waitWordGone(mine))
        }
        finally {
            await srv.close()
            await h.stop()
        }
        assert.strict.deepEqual([], await waitWordGone(newPids()))

        //規格: 不得開啟可見之Word視窗
        await assertNoVisible(iw)
    })

    it('③例外路徑亦只結束自己之實例: 圖片無法解析、來源開啟失敗、模板開啟失敗皆回報錯誤且不產生輸出檔, 他行程之Word仍在且文件不變, 轉檔器之WINWORD不殘留', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let h = await startHeldWord(fpStopOf('held3'))
        try {

            //(a)轉檔失敗: 圖檔不存在, 兩份文件皆已開啟後拋LinkedPictureError
            let fpNo = path.join(fdTmp, 'no-such-picture.png')
            let fpHtml = genPage('fail-picture', `<p>fail</p><p><img src="${fpNo}"></p>`)
            let ra = await conv(fpHtml, 'fail-picture')
            assert.strict.deepEqual(false, ra.ok)
            assert.strict.deepEqual(true, ra.err.includes(`unresolved linked picture: ${fpNo}`), ra.err)
            assert.strict.deepEqual(false, fs.existsSync(ra.fpOut))

            //規格③: 每一例外之後他行程之Word皆仍在且文件不變
            await assertHeldIntact(h)

            //(b)來源開啟失敗, (c)模板開啟失敗: 直接呼叫轉檔器(略過WHtml2docx之存在檢查), 轉檔器以非0離開碼回報error, 訊息為Word找不到該檔(含其路徑)
            let prog = (await WHtml2docx.ensureBins())['htmlToDocx.exe']
            let base = {
                fpInSrc: fpHtml,
                fpInTemp: path.resolve('./src/tmp.docx'),
                fpOut: path.join(fdOut, 'fail-open.docx'),
                fontFamilies: ['標楷體', 'Times New Roman'],
                imgRatioWidthMax: 1,
                imgRatioHeightMax: 1,
                imgHeightReserveLines: null,
            }
            for (let [inp, fn] of [[{ ...base, fpInSrc: path.join(fdTmp, 'no-such.html') }, 'no-such.html'], [{ ...base, fpInTemp: path.join(fdTmp, 'no-such-temp.docx') }, 'no-such-temp.docx']]) {
                let rb = spawnSync(prog, [Buffer.from(JSON.stringify(inp), 'utf8').toString('base64')], { encoding: 'utf8', windowsHide: true, timeout: 120000 })
                assert.strict.deepEqual(1, rb.status, `${rb.status} ${rb.stdout} ${rb.stderr}`)
                assert.strict.deepEqual(true, rb.stdout.startsWith('error: ') && rb.stdout.includes(fn), rb.stdout)
                assert.strict.deepEqual(false, fs.existsSync(inp.fpOut))
                await assertHeldIntact(h)
            }

            //(d)html或模板之完整路徑過長(R-WORD-16): Word不拋錯而回傳空值, 回報明確之原因(不含路徑); 259字元者可轉檔
            let msgTooLong = 'WordOpenError: Word returned no document and no reason, a common cause is that the full path is too long (Word opens paths of up to 259 characters)'
            let fpHtmlOk = genPage('long-src', '<p>Word instance long path</p>')
            for (let [key, n, ok] of [['fpInSrc', 259, true], ['fpInSrc', 261, false], ['fpInTemp', 259, true], ['fpInTemp', 261, false]]) {
                let isSrc = key === 'fpInSrc'
                let fp = longPath(path.join(fdTmp, 'long'), n, isSrc ? '.html' : '.docx')
                fs.copyFileSync(isSrc ? fpHtmlOk : base.fpInTemp, fp)
                let fpOut = path.join(fdOut, `long-${key}-${n}.docx`)
                let rd = await WHtml2docx(isSrc ? fp : fpHtmlOk, fpOut, isSrc ? {} : { fpInTemp: fp }).then((v) => v, (e) => String(e))
                assert.strict.deepEqual(ok ? 'ok' : `code[1]:\nerror: ${msgTooLong}`, rd, `${key} ${n}`)
                assert.strict.deepEqual(ok, fs.existsSync(fpOut), `${key} ${n}`)
                await assertHeldIntact(h)
            }

            //規格③: 轉檔器所開之WINWORD皆已結束
            assert.strict.deepEqual([], await waitWordGone(newPids().filter((v) => v !== h.pid)))
        }
        finally {
            await h.stop()
        }
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('②兩行程交錯轉檔: 甲轉檔進行中(Word正取圖)時乙完整轉完一份, 兩者皆成功且輸出完整, 不殘留WINWORD', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let srv = await startHoldServer(png)
        let rA = null
        let rB = null
        let aSettled = false
        try {
            let pA = conv(genHoldHtml('interleaveA', srv.url), 'interleaveA')
            pA.then(() => {
                aSettled = true
            })
            assert.strict.deepEqual(true, await untilHold(srv, pA), 'conversion A ended before Word requested the picture')
            rB = await conv(genPage('interleaveB', '<h1>Word instance interleaveB</h1><p>plain</p>'), 'interleaveB')

            //乙轉完時甲仍被扣住(兩者確實交錯; 乙與甲同用內建模板, 甲之實例已開著它)
            assert.strict.deepEqual(false, aSettled)
            srv.release()
            rA = await pA
        }
        finally {
            await srv.close()
        }

        //規格②: 兩者皆成功, 各自輸出含其來源內容且不含對方之內容
        assert.strict.deepEqual([true, true], [rA.ok, rB.ok], JSON.stringify({ A: rA.err, B: rB.err }))
        let xa = getDocumentXml(rA.fpOut)
        let xb = getDocumentXml(rB.fpOut)
        assert.strict.deepEqual([true, false], [xa.includes('Word instance interleaveA'), xa.includes('interleaveB')])
        assert.strict.deepEqual([true, false], [xb.includes('Word instance interleaveB'), xb.includes('interleaveA')])

        //規格③: 不殘留WINWORD
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('②兩行程並行轉檔(同時開始、錯開1.5秒, 各2次): 皆成功且輸出完整, 每次結束後不殘留WINWORD', async function() {
        this.timeout(900000)
        let iw = watch.lines.length
        let fpIn = path.resolve('./test/ztmp.html')
        let rs = []
        for (let rep = 0; rep < 2; rep++) {
            for (let off of [0, 1500]) {
                let name = `race-${off}-${rep}`

                //maxWord, 轉檔期間同時存在之轉檔器WINWORD數(取樣觀察, 用以確認兩個實例確有重疊)
                let maxWord = 0
                let smp = { on: true }
                let sampler = (async () => {
                    while (smp.on) {
                        maxWord = Math.max(maxWord, newPids().length)
                        await sleep(300)
                    }
                })()

                //off為情境參數(乙晚甲off毫秒開始), 非同步點
                let [a, b] = await Promise.all([
                    conv(fpIn, `${name}-a`),
                    sleep(off).then(() => conv(fpIn, `${name}-b`)),
                ])
                smp.on = false
                await sampler
                let full = (r) => r.ok && getDocumentXml(r.fpOut).includes('計畫報告') //來源html之h1
                let left = await waitWordGone(newPids())
                rs.push({ name, a: full(a) || a.err, b: full(b) || b.err, maxWord, left })
            }
        }

        //規格②: 0失敗, 兩轉檔各自一個實例且期間重疊(同模板同html); 規格③: 每次結束後不殘留WINWORD
        assert.strict.deepEqual([], rs.filter((v) => v.a !== true || v.b !== true || v.maxWord < 2 || v.left.length > 0), JSON.stringify(rs))
        await assertNoVisible(iw)
    })

    it('④本行程之Word被他行程(舊寫法Dispatch)連上並開文件時: 轉檔成功, 轉完不結束該實例, 對方之文件保留, 對方用畢結束後不殘留', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let srv = await startHoldServer(png)
        let b = null
        let x = []
        let r = null
        try {
            let p = conv(genHoldHtml('borrowed', srv.url), 'borrowed')
            assert.strict.deepEqual(true, await untilHold(srv, p), 'conversion ended before Word requested the picture')

            //x, 轉檔器之實例(本組開始時無其他Word, 故此時僅此一個)
            x = newPids()
            assert.strict.deepEqual(1, x.length, JSON.stringify(x))

            //他行程以GetActiveObject連上並新增文件、寫入未存文字(Word取圖期間仍受理COM呼叫)
            b = startBorrower(fpStopOf('borrower'), { text: 'unsaved text of the borrowing client 408' })
            let { line } = await b.waitLine(/^(ADDED|NOATTACH|VISIBLE|EXIT)/)
            assert.strict.deepEqual('ADDED', line, b.lines.join(' / '))
            srv.release()
            r = await p

            //規格④: 轉檔成功, 輸出不含對方文件之文字
            assert.strict.deepEqual(true, r.ok, r.err)
            let xml = getDocumentXml(r.fpOut)
            assert.strict.deepEqual([true, false], [xml.includes('Word instance borrowed'), xml.includes(b.text)])

            //規格④: 對方於轉完後仍持有其同一份文件(文件數1, 以其文件參考讀得其未存文字), 即實例與該文件皆未被轉檔器關閉
            let { line: lt } = await b.waitLine(/^(TEXTSET|SETFAIL|EXIT)/)
            assert.strict.deepEqual('TEXTSET', lt, b.lines.join(' / '))
            await b.stop()
            assert.strict.deepEqual(true, b.lines.includes(`DOCS 1 ${b.text}`), b.lines.join(' / '))
            b = null
        }
        finally {
            if (b) {
                await b.stop()
            }
            await srv.close()
        }

        //對方用畢以Quit結束該實例, 不殘留
        assert.strict.deepEqual([], await waitWordGone(x))
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('⑤輸出路徑即模板(fpOutDocx與opt.fpInTemp為同一檔)時入口拒收: 輸出不得毀輸入(改前轉檔器以可寫開啟模板而覆寫之, 2026-12起改為拒收), reject固定說明字串, 模板未被更動, 不啟動Word', async function() {
        this.timeout(180000)
        let iw = watch.lines.length

        //規格(R-INPUT-02): fpOutDocx不得為fpInHtml或模板之同一檔; 入口先於轉檔器, 故不起Word(轉檔器之模板可寫開啟例外R-WORD-04仍在轉檔器內, 不再經由本函數觸發)
        let fpT = path.join(fdTmp, 'same-path.docx')
        fs.copyFileSync(path.resolve('./src/tmp.docx'), fpT)
        let bytesT = fs.readFileSync(fpT)
        let fpHtml = genPage('same-path', '<h1>Word instance same-path</h1><p>text</p>')
        let err = null
        await WHtml2docx(fpHtml, fpT, { fpInTemp: fpT })
            .catch((e) => {
                err = e
            })
        assert.strict.deepEqual('invalid fpOutDocx: must not be the same file as fpInTemp', err)
        assert.strict.deepEqual(true, bytesT.equals(fs.readFileSync(fpT)))
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('⑤b轉檔器端之例外(直接起動轉檔器, 略過WHtml2docx之入口): 輸出路徑即模板時模板以可寫開啟, 照常轉檔並覆寫(R-WORD-04, 轉檔器行為不變)', async function() {
        this.timeout(180000)
        let iw = watch.lines.length

        //規格(R-WORD-04, 不得改變轉檔器): fpOut與fpInTemp同檔時模板以可寫開啟, 另存成功; 唯讀開啟則Word拒絕另存回原路徑(實測)
        let fpT = path.join(fdTmp, 'same-path-conv.docx')
        fs.copyFileSync(path.resolve('./src/tmp.docx'), fpT)
        let fpHtml = genPage('same-path-conv', '<h1>Word instance same-path-conv</h1><p>text</p>')
        let prog = (await WHtml2docx.ensureBins())['htmlToDocx.exe']
        let c = startConverter(prog, { ...baseInp(fpHtml, fpT), fpInTemp: fpT })
        try {
            await c.done
        }
        finally {
            c.kill()
        }
        assert.strict.deepEqual([0, 'success'], [c.code, c.stdout.trim()], `${c.stdout} ${c.stderr}`)
        assert.strict.deepEqual(true, getDocumentXml(fpT).includes('Word instance same-path-conv'))
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('⑥另存遇暫時性衝突(輸出夾暫時無法建立檔案, Word回報「無法儲存或建立此檔案」): 轉檔器於同一份文件重試, 衝突解除後轉檔成功, 輸出完整, 不殘留WINWORD', async function() {
        this.timeout(180000)
        let iw = watch.lines.length

        //規格⑥: 衝突(替身: 輸出夾拒絕建立檔案)期間轉檔器重試另存而非即刻失敗; 解除後重試成功
        let fdS = path.join(fdTmp, 'save-retry-ok')
        fs.mkdirSync(fdS, { recursive: true })
        let fpOut = path.join(fdS, 'out.docx')
        let fpHtml = genPage('save-retry-ok', '<h1>Word instance save-retry-ok</h1><p>text</p>')
        let prog = (await WHtml2docx.ensureBins())['htmlToDocx.exe']
        let d = denyCreateIn(fdS)
        let c = null
        try {
            assert.strict.deepEqual(true, d.denied, 'the substitute lock did not take effect')
            c = startConverter(prog, { ...baseInp(fpHtml, fpOut), saveRetryCount: 50, saveRetryInterval: 100 })

            //等轉檔器回報第1次重試(事件同步, 不以延時): 此時另存已被擋下一次, 輸出尚未產生
            await c.waitStderr(/^save retry 1\/50 /m)
            assert.strict.deepEqual(false, fs.existsSync(fpOut), 'the output must not exist while the save is blocked')
            d.release()
            await c.done
        }
        finally {
            d.release()
            if (c) {
                c.kill()
            }
        }

        //規格⑥: 衝突解除後成功: 離開碼0, 輸出success, 輸出含來源內容, 曾重試至少1次
        assert.strict.deepEqual([0, 'success'], [c.code, c.stdout.trim()], `${c.stdout} ${c.stderr}`)
        assert.strict.deepEqual(true, getDocumentXml(fpOut).includes('Word instance save-retry-ok'))
        assert.strict.deepEqual(true, retryLines(c.stderr).length >= 1, c.stderr)

        //規格⑥: 每次重試之等待為基準間隔(100毫秒)乘以[1,2)之倍率
        let msOut = retryLines(c.stderr).map((v) => Number((v.match(/^save retry \d+\/\d+ after (\d+) ms /) || [])[1])).filter((v) => !(v >= 100 && v < 200))
        assert.strict.deepEqual([], msOut, c.stderr)

        //規格③: 不殘留WINWORD, 不開可見視窗
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('⑦輸出夾一直無法建立檔案: 重試用盡後轉檔失敗(fail-closed, 不回成功), 離開碼1且回報原錯誤, 不產生輸出檔, 重試次數即所設, 不殘留WINWORD', async function() {
        this.timeout(180000)
        let iw = watch.lines.length

        //規格⑦: 衝突不解除時, 重試至所設次數(2)即失敗, 失敗訊息仍為Word之原錯誤(scode -2146823132), 不得回成功
        let fdS = path.join(fdTmp, 'save-retry-fail')
        fs.mkdirSync(fdS, { recursive: true })
        let fpOut = path.join(fdS, 'out.docx')
        let fpHtml = genPage('save-retry-fail', '<h1>Word instance save-retry-fail</h1><p>text</p>')
        let prog = (await WHtml2docx.ensureBins())['htmlToDocx.exe']
        let d = denyCreateIn(fdS)
        let c = null
        try {
            assert.strict.deepEqual(true, d.denied, 'the substitute lock did not take effect')
            c = startConverter(prog, { ...baseInp(fpHtml, fpOut), saveRetryCount: 2, saveRetryInterval: 100 })
            await c.done
        }
        finally {
            d.release()
            if (c) {
                c.kill()
            }
        }
        assert.strict.deepEqual(1, c.code, `${c.stdout} ${c.stderr}`)
        assert.strict.deepEqual(true, c.stdout.startsWith('error: com_error') && c.stdout.includes('-2146823132'), c.stdout)
        assert.strict.deepEqual(['save retry 1/2', 'save retry 2/2'], retryLines(c.stderr).map((v) => v.slice(0, 14)), c.stderr)
        assert.strict.deepEqual(false, fs.existsSync(fpOut))

        //規格③: 例外路徑亦不殘留WINWORD
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('⑧WHtml2docx之opt.saveRetryCount與opt.saveRetryInterval傳至轉檔器: 輸出夾一直無法建立檔案時, reject訊息中之重試次數與每次等待依設定, 設0不重試, 未給或無效值為預設(5次, 基準300毫秒)', async function() {
        this.timeout(300000)
        let iw = watch.lines.length
        let fdS = path.join(fdTmp, 'save-retry-opt')
        fs.mkdirSync(fdS, { recursive: true })
        let fpHtml = genPage('save-retry-opt', '<h1>Word instance save-retry-opt</h1><p>text</p>')
        let d = denyCreateIn(fdS)
        let rs = []
        try {
            assert.strict.deepEqual(true, d.denied, 'the substitute lock did not take effect')
            //[opt, 重試次數, 每次等待(毫秒)之範圍[下界, 上界)]: 等待為基準間隔乘以[1,2)之倍率, 重試行印出該次之等待值(計算值, 非量測值, 故不受負載影響); 預設為5次, 基準300毫秒
            for (let [opt, n, lo, hi] of [
                [{ saveRetryCount: 2, saveRetryInterval: 50 }, 2, 50, 100],
                [{ saveRetryCount: '1', saveRetryInterval: '50' }, 1, 50, 100],
                [{ saveRetryCount: 0 }, 0, 300, 600],
                [{ saveRetryCount: 1, saveRetryInterval: 1000 }, 1, 1000, 2000],
                [{ saveRetryCount: 1, saveRetryInterval: 0 }, 1, 0, 1],
                [{ saveRetryCount: 1, saveRetryInterval: 2147483648 }, 1, 300, 600],
                [{ saveRetryCount: -1, saveRetryInterval: -1 }, 5, 300, 600],
                [{ saveRetryCount: 1.5, saveRetryInterval: 'x' }, 5, 300, 600],
                [{}, 5, 300, 600],
            ]) {
                //opt.timeout為防懸置上限(逾時即結束轉檔器): 無效值之處置若被改壞(如間隔超出計時上限而照用), 轉檔器會等上數十日
                let r = await conv2(fpHtml, path.join(fdS, `out-${rs.length}.docx`), { timeout: 150000, ...opt })
                let ls = retryLines(r.err)
                let ms = ls.map((v) => Number((v.match(/^save retry \d+\/\d+ after (\d+) ms /) || [])[1]))
                rs.push({ opt, n, ok: r.ok, lines: ls.length, msOut: ms.filter((v) => !(v >= lo && v < hi)), err: r.err.slice(0, 300) })
            }
        }
        finally {
            d.release()
        }

        //規格⑧: 皆失敗(fail-closed), 重試行數與每次等待依設定
        assert.strict.deepEqual([], rs.filter((v) => v.ok || v.lines !== v.n || v.msOut.length > 0 || !v.err.includes('-2146823132')), JSON.stringify(rs))
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('⑨兩個真實Word實例於同一刻另存至同一資料夾(30輪): 轉檔器之另存重試使全部另存成功且輸出完整, 不殘留WINWORD', async function() {
        this.timeout(300000)
        if (!pyReady()) {
            console.log('skip [⑨]: python with pywin32 is not available')
            this.skip()
        }
        let iw = watch.lines.length

        //規格⑨: 無重試時30輪共60次另存中約11~19次失敗(實測, 見test/tools/saveRaceProbe.py之說明); 有重試(轉檔器之saveAs2WithRetry)須0失敗. 以轉檔器之python程式載入驗證(兩個獨立行程各一個DispatchEx實例, 於約定時刻同刻另存)
        let fdR = path.join(fdTmp, 'save-race')
        fs.mkdirSync(fdR, { recursive: true })
        let r = spawnSync('python', ['-I', '-B', path.resolve('./test/tools/saveRaceProbe.py'), path.resolve('./srcPython/htmlToDocx.py'), path.resolve('./src/tmp.docx'), fdR, '30'], { encoding: 'utf8', windowsHide: true, timeout: 240000 })
        assert.strict.deepEqual(0, r.status, `${r.stdout} ${r.stderr}`)
        let o = JSON.parse(String(r.stdout).trim().split(/\r?\n/).pop())
        assert.strict.deepEqual({ saves: 60, failed: [], bad: [], errs: [] }, { saves: o.saves, failed: o.failed, bad: o.bad, errs: o.errs })

        //本案之鑑別力前提: 本次確實發生過衝突並經重試成功(0表示兩實例未撞上, 結果空過; Word日後若修正此衝突則此前提不成立, 屆時重審本案)
        assert.strict.deepEqual(true, o.retried >= 1, `no save conflict happened in this run, the result proves nothing: ${JSON.stringify(o)}`)
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    //leftAt, 指向fd之下各檔之停用項目, 開檔中之紀錄與文件復原紀錄(強制結束所留者); 須於起其他Word之前列出(見listRecoveryItems)
    let leftAt = (fd) => {
        return [...listDisabledItems(), ...listStartupItems(), ...listRecoveryItems()].filter((v) => v.fp.toLowerCase().startsWith(fd.toLowerCase()))
    }

    it('⑩時限到時(R-WORD-08, 09, 11): Word停在匯入中時, 轉檔器結束自己所起之Word並reject可辨認為逾時之訊息; 他行程之Word(正開啟同一模板)與其文件復原紀錄不受影響, 原有之輸出檔不變, 不留暫存檔, 停用項目與文件復原紀錄, 模板隨即可再轉檔', async function() {
        this.timeout(240000)
        let iw = watch.lines.length
        let fdT = path.join(fdTmp, 'timeout')
        fs.mkdirSync(fdT, { recursive: true })
        let fpT = path.join(fdT, 'tpl.docx')
        fs.copyFileSync(path.resolve('./src/tmp.docx'), fpT)

        //他行程之Word唯讀開啟同一模板: 其文件復原紀錄(路徑同, 行程代號不同)於轉檔器清理時須保留
        let h = await startHeldWord(fpStopOf('held10'), { fpRead: fpT })
        let rec0 = listRecoveryItems()
        let srv = await startHoldServer(png)
        let fpOut = path.join(fdT, 'out.docx')
        fs.writeFileSync(fpOut, 'OLD')
        try {
            assert.strict.deepEqual([[Number(h.pid), fpT]], rec0.map((v) => [v.pid, v.fp]))
            let p = conv2(genHoldHtml('timeout/hold', srv.url), fpOut, { fpInTemp: fpT, timeout: 8000 })
            assert.strict.deepEqual(true, await untilHold(srv, p), 'conversion ended before Word requested the picture')
            let mine = newPids().filter((v) => v !== h.pid)
            assert.strict.deepEqual(1, mine.length, JSON.stringify(mine))
            let r = await p

            //規格: 拒絕訊息可辨認為逾時, 並寫明Word已結束
            assert.strict.deepEqual(false, r.ok)
            assert.strict.deepEqual(true, r.err.startsWith('code[1]:') && r.err.includes('error: TimeoutError: conversion exceeded 8000 ms') && r.err.includes('Word instance is terminated'), r.err)

            //規格: 自己之WINWORD不留, 他行程之Word仍在且文件不變
            assert.strict.deepEqual([], await waitWordGone(mine))
            await assertHeldIntact(h)

            //規格: 原有之輸出檔不變, 不留暫存檔(wh2d-*, ~$*), 不留停用項目與開檔中之紀錄; 文件復原紀錄只剩他行程之Word原有者
            assert.strict.deepEqual(['hold.html', 'out.docx', 'tpl.docx'], fs.readdirSync(fdT).sort())
            assert.strict.deepEqual('OLD', fs.readFileSync(fpOut, 'utf8'))
            assert.strict.deepEqual(rec0, listRecoveryItems())
            assert.strict.deepEqual([], leftAt(fdT).filter((v) => v.pid !== Number(h.pid)))

            //規格: 同一模板與同一來源隨即可再轉檔成功
            srv.release()
            let r2 = await conv2(path.join(fdT, 'hold.html'), fpOut, { fpInTemp: fpT })
            assert.strict.deepEqual({ ok: true, err: '' }, r2)
            assert.strict.deepEqual(true, getDocumentXml(fpOut).includes('Word instance timeout/hold'))
        }
        finally {
            await srv.close()
            await h.stop()
        }
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        assert.strict.deepEqual([], leftAt(fdT))
        await assertNoVisible(iw)
    })

    it('⑪時限到時而實例內有他行程之文件(R-WORD-10): 不結束該Word, 於訊息寫明, 對方之文件保留而可續用', async function() {
        this.timeout(240000)
        let iw = watch.lines.length
        let srv = await startHoldServer(png)
        let b = null
        let x = []
        try {
            let p = conv2(genHoldHtml('timeout-borrowed', srv.url), path.join(fdOut, 'timeout-borrowed.docx'), { timeout: 20000 })
            assert.strict.deepEqual(true, await untilHold(srv, p), 'conversion ended before Word requested the picture')
            x = newPids()
            assert.strict.deepEqual(1, x.length, JSON.stringify(x))
            b = startBorrower(fpStopOf('borrower11'), { text: 'unsaved text of the borrowing client 1792' })
            let { line } = await b.waitLine(/^(ADDED|NOATTACH|VISIBLE|EXIT)/)
            assert.strict.deepEqual('ADDED', line, b.lines.join(' / '))
            let r = await p

            //規格: 仍以逾時reject, 訊息寫明保留之理由; 該WINWORD仍在
            assert.strict.deepEqual(false, r.ok)
            assert.strict.deepEqual(true, r.err.includes('error: TimeoutError: conversion exceeded 20000 ms') && r.err.includes('Word instance is kept since 1 document(s) opened by another client'), r.err)
            assert.strict.deepEqual(x, newPids())

            //規格: 放行後對方可寫入並讀得自己之文件; 對方用畢結束該實例
            srv.release()
            let { line: lt } = await b.waitLine(/^(TEXTSET|SETFAIL|EXIT)/)
            assert.strict.deepEqual('TEXTSET', lt, b.lines.join(' / '))
            await b.stop()
            assert.strict.deepEqual(true, b.lines.some((v) => /^DOCS \d+ /.test(v) && v.endsWith(b.text)), b.lines.join(' / '))
            b = null
        }
        finally {
            if (b) {
                await b.stop()
            }
            await srv.close()
        }
        assert.strict.deepEqual([], await waitWordGone(x))
        await assertNoVisible(iw)
    })

    it('⑫時限於另存重試期間到(R-WORD-08): 結束自己所起之Word並以逾時結束, 不產生輸出檔, 不留暫存檔', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let fdS = path.join(fdTmp, 'timeout-save')
        fs.mkdirSync(fdS, { recursive: true })
        let fpHtml = genPage('timeout-save-src', '<h1>Word instance timeout-save</h1><p>text</p>')
        let prog = (await WHtml2docx.ensureBins())['htmlToDocx.exe']
        let d = denyCreateIn(fdS)
        let c = null
        try {
            assert.strict.deepEqual(true, d.denied, 'the substitute lock did not take effect')
            c = startConverter(prog, { ...baseInp(fpHtml, path.join(fdS, 'out.docx')), saveRetryCount: 100000, saveRetryInterval: 100, timeLimit: 10000 })
            await c.waitStderr(/^save retry 1\/100000 /m)
            await c.done
        }
        finally {
            d.release()
            if (c) {
                c.kill()
            }
        }
        assert.strict.deepEqual([1, 'error: TimeoutError: conversion exceeded 10000 ms'], [c.code, c.stdout.trim()], c.stderr.slice(-600))
        assert.strict.deepEqual(true, c.stderr.includes('Word instance is terminated'), c.stderr.slice(-600))
        assert.strict.deepEqual([], fs.readdirSync(fdS))
        assert.strict.deepEqual([], leftAt(path.resolve('.'))) //含src內之模板
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('⑬時限於Word另存進行中到(R-WORD-11): 結束後清除本行程所留之~$檔與另存暫存檔, 不產生輸出檔', async function() {
        this.timeout(240000)
        if (!pyReady()) {
            console.log('skip [⑬]: python with pywin32 is not available')
            this.skip()
        }
        let iw = watch.lines.length

        //規格⑬: 以轉檔器之python程式載入, 於大檔之另存開始後始令其到時(時刻由另存開始推算, 非以整體耗時猜測)
        let fdS = path.join(fdTmp, 'timeout-saving')
        fs.mkdirSync(fdS, { recursive: true })
        let r = spawnSync('python', ['-I', '-B', path.resolve('./test/tools/saveTimeoutProbe.py'), path.resolve('./srcPython/htmlToDocx.py'), path.resolve('./src/tmp.docx'), fdS], { encoding: 'utf8', windowsHide: true, timeout: 180000 })
        assert.strict.deepEqual(1, r.status, `${r.stdout} ${r.stderr}`)
        assert.strict.deepEqual(true, /^error: TimeoutError: conversion exceeded \d+ ms$/.test(r.stdout.trim()), r.stdout)

        //前提: 到時當下確在另存中(已出現使用中之另存暫存檔或~$檔), 否則本案空過
        assert.strict.deepEqual(true, /^seen while saving: .*~/m.test(r.stderr), r.stderr)
        assert.strict.deepEqual(true, r.stderr.includes('Word instance is terminated'), r.stderr)
        assert.strict.deepEqual(['in.html'], fs.readdirSync(fdS))
        assert.strict.deepEqual([], leftAt(path.resolve('.'))) //含src內之模板
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('⑭不列入最近使用清單(R-WORD-12): 轉檔後Word之各清單皆無來源, 模板與輸出, 原有之項目不被擠掉', async function() {
        this.timeout(180000)
        let iw = watch.lines.length

        //mru, Word登錄內名稱含MRU之各機碼之全部檔案項目(只讀)
        let mru = () => {
            let out = execFileSync('reg', ['query', 'HKCU\\Software\\Microsoft\\Office\\16.0\\Word', '/s'], { encoding: 'latin1', windowsHide: true, maxBuffer: 64 * 1024 * 1024 })
            let rs = []
            let key = ''
            for (let l of out.split(/\r?\n/)) {
                if (/^HKEY_/.test(l)) {
                    key = l
                }
                else if (/\\(File|Place|User) MRU/i.test(key) && /REG_SZ/.test(l)) {
                    rs.push(l.replace(/^\s+\S+ \d+\s+REG_SZ\s+/, '').replace(/^(\[[^\]]*\])+\*?/, ''))
                }
            }
            return rs
        }

        //檔名取本次獨有之名稱: 清單之項目為路徑(非ASCII字元以系統字碼頁讀出為亂碼, 故以英數之檔名比對)
        let token = `mru${process.pid}${Date.now()}`
        let fdM = path.join(fdTmp, token)
        fs.mkdirSync(fdM, { recursive: true })
        let fpT = path.join(fdM, `tpl-${token}.docx`)
        fs.copyFileSync(path.resolve('./src/tmp.docx'), fpT)
        let fpHtml = genPage(`${token}/in-${token}`, '<h1>Word instance mru</h1><p>text</p>')
        let pre0 = mru()
        let r = await conv2(fpHtml, path.join(fdM, `out-${token}.docx`), { fpInTemp: fpT })
        assert.strict.deepEqual({ ok: true, err: '' }, r)
        assert.strict.deepEqual([], await waitWordGone(newPids())) //清單於Word結束時才寫入登錄
        let post0 = mru()
        assert.strict.deepEqual([], post0.filter((v) => v.includes(token)))
        assert.strict.deepEqual([], pre0.filter((v) => !post0.includes(v)))
        await assertNoVisible(iw)
    })

    it('⑮Word於開檔時拋錯而該檔其實已開啟者(R-WORD-02, 16; 文字之字級為1638點): 回報Word原來之錯誤, 返回後自己之WINWORD已不在, 不留文件復原紀錄, 輸出與可見視窗; 他行程之Word不受影響, 其後照常轉檔', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let fdT = path.join(fdTmp, 'raised')
        fs.mkdirSync(fdT)
        let fpHtml = genPage('raised/in', '<p style="font-size:1638pt">Word instance raised</p>')
        let h = await startHeldWord(fpStopOf('held-raised'))
        try {
            let rec0 = listRecoveryItems()

            //同一輸入檔連續2次: 前一次若留下Word或停用項目, 後一次會停住
            for (let i = 0; i < 2; i++) {
                let t0 = Date.now()
                let r = await conv(fpHtml, 'raised')
                let ms = Date.now() - t0

                //規格: 錯誤為開檔時Word所拋者(scode -2146822286, 「Word 無法開始事件」), 沒有收尾之說明(Word未被保留, 亦不需強制結束)
                assert.strict.deepEqual([false, true, false], [r.ok, r.err.includes('-2146822286'), r.err.includes('Word instance')], r.err)

                //規格: Word由轉檔器關閉文件後自行結束(不等收尾之上限30秒), 文件復原紀錄與轉檔前相同, 沒有輸出與暫存檔
                assert.strict.ok(ms < 30000, `${ms} ms`)
                assert.strict.deepEqual([], await waitWordGone(newPids().filter((v) => v !== h.pid), 10000))
                assert.strict.deepEqual(rec0, listRecoveryItems())
                assert.strict.deepEqual([['in.html'], false], [fs.readdirSync(fdT), fs.existsSync(r.fpOut)])
            }
            await assertHeldIntact(h)
            let r = await conv(genPage('raised/ok', '<p>Word instance raised</p>'), 'raised')
            assert.strict.deepEqual([true, '', true], [r.ok, r.err, fs.existsSync(r.fpOut)])
        }
        finally {
            await h.stop()
        }
        assert.strict.deepEqual([], await waitWordGone(newPids()))

        //規格: 不出現可見視窗
        await assertNoVisible(iw)
    })

})


describe('WHtml2docx converter output(真Word: 浮動圖片, 裝訂邊, SVG檔, 零寬空格, 後處理警告)', function() {

    //check
    if (!isWindows()) {
        return
    }

    let fdTmp = path.resolve('./test/_tmp/WHtml2docx-output')
    let restoreBinEnv = null
    let watch = null
    let fps = {}

    //內建模板之版心(點): 頁面11906×16838, 左右邊界1800, 上下邊界1440 twip; 圖片最大高度為版心高乘以0.937043054427296
    let ratioH = 0.937043054427296
    let contentW = (11906 - 3600) / 20
    let contentH = (16838 - 2880) / 20

    //fit, 寬w高h之圖縮至不超過maxW×maxH(等比例, 不放大)
    let fit = (w, h, maxW, maxH) => {
        let s = Math.min(1, maxW / w, maxH / h)
        return [w * s, h * s]
    }

    //assertSizes, 各圖片之種類與寬高(點), 容許0.6點(Word之尺寸進位)
    let assertSizes = (xml, wants) => {
        let ps = getPictureSizes(xml)
        assert.strict.deepEqual(wants.map((v) => v[0]), ps.map((v) => v.kind))
        for (let i = 0; i < wants.length; i++) {
            let [, [w, h]] = wants[i]
            assert.strict.ok(Math.abs(ps[i].w - w) <= 0.6 && Math.abs(ps[i].h - h) <= 0.6, `picture ${i}: ${ps[i].w}×${ps[i].h}, expected ${w}×${h}`)
        }
    }

    let genPage = (name, body) => {
        let fp = path.join(fdTmp, `${name}.html`)
        fs.writeFileSync(fp, `<!DOCTYPE html><html><head><meta charset="utf-8"></head><body>${body}</body></html>`, 'utf8')
        return fp
    }

    //conv, 轉檔並回傳{ ok, err, xml, files, logs }; logs為opt.debug為true時由opt.funLog收到之警告
    let conv = async (name, body, opt = {}) => {
        let fpOut = path.join(fdTmp, `${name}.docx`)
        let r = { ok: false, err: '', xml: '', files: {}, logs: [] }
        let funLog = (msg, info) => {
            r.logs.push([info.key, msg.split(': ').pop()])
        }
        await WHtml2docx(genPage(name, body), fpOut, { debug: true, funLog, ...opt })
            .then((v) => {
                r.ok = v === 'ok'
            })
            .catch((e) => {
                r.err = String(e)
            })
        if (r.ok) {
            r.files = unzipSync(new Uint8Array(fs.readFileSync(fpOut)))
            r.xml = strFromU8(r.files['word/document.xml'])
        }
        return r
    }

    before(async function() {
        this.timeout(120000)
        restoreBinEnv = setBinEnv('WHtml2docx-output-bin')
        await WHtml2docx.ensureBins()
        fs.rmSync(fdTmp, { recursive: true, force: true })
        fs.mkdirSync(fdTmp, { recursive: true })

        //圖檔: 尺寸(像素)乘以0.75為點
        let put = (name, data) => {
            fps[name] = path.join(fdTmp, name)
            fs.writeFileSync(fps[name], data)
        }
        put('tall.png', genPng(900, 1500, [30, 90, 200])) //675×1125點
        put('wide.png', genPng(1400, 300, [30, 160, 90])) //1050×225點
        put('small.png', genPng(80, 40, [200, 60, 60])) //60×30點
        let body = (color) => `<rect width="900" height="600" fill="${color}"/>` //各檔不同色: 內容相同者Word只存一份
        let attr = 'width="900" height="600" viewBox="0 0 900 600"' //675×450點
        put('plain.svg', `<svg xmlns="http://www.w3.org/2000/svg" ${attr}>${body('#dc2626')}</svg>`)
        put('bom.svg', `\uFEFF<?xml version="1.0" encoding="UTF-8"?><svg xmlns="http://www.w3.org/2000/svg" ${attr}>${body('#16a34a')}</svg>`)
        put('doctype.svg', `<?xml version="1.0"?><!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://127.0.0.1:9/svg11.dtd"><svg xmlns="http://www.w3.org/2000/svg" ${attr}>${body('#2563eb')}</svg>`)
        put('prefix.svg', `<s:svg xmlns:s="http://www.w3.org/2000/svg" ${attr}><s:rect width="900" height="600" fill="#9333ea"/></s:svg>`)
        put('big5.svg', Buffer.concat([Buffer.from(`<?xml version="1.0" encoding="big5"?><svg xmlns="http://www.w3.org/2000/svg" ${attr}>${body('#ca8a04')}<text>`), Buffer.from([0xa4, 0xa4]), Buffer.from('</text></svg>')]))
        put('broken.svg', `<svg xmlns="http://www.w3.org/2000/svg" ${attr}><rect`)
        put('empty.svg', '')
        put('html.svg', '<html><body>x</body></html>')

        watch = await startVisibleWordWatch(path.join(fdTmp, 'watch.stop'))
    })

    after(async function() {
        this.timeout(60000)
        let vis = watch ? await watch.visibleSince(0) : []
        if (watch) {
            await watch.stop()
        }
        if (restoreBinEnv) {
            restoreBinEnv()
        }
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (err) {}
        assert.strict.deepEqual([], vis) //規格: 不得開啟可見之Word視窗
    })

    it('R-IMG-06 浮動圖片(png與svg)套用與行內圖片相同之最大寬高; 模板自有之整頁浮動底圖不縮小', async function() {
        this.timeout(120000)
        let fpT = genCoverTpl(path.join(fdTmp, 'tpl-cover.docx'))
        let t = 'float text '.repeat(40)
        let r = await conv('float', `<p><img src="${fps['tall.png']}" align="right">${t}</p><p><img src="${fps['plain.svg']}" align="left">${t}</p><p><img src="${fps['small.png']}" align="right">${t}</p><p>tail</p>`, { fpInTemp: fpT, imgRatioHeightMax: 0.5 })
        assert.strict.deepEqual([true, []], [r.ok, r.logs], r.err)
        let maxH = contentH * ratioH * 0.5
        assertSizes(r.xml, [
            ['anchor', [595.3, 841.9]],
            ['anchor', fit(675, 1125, contentW, maxH)],
            ['anchor', fit(675, 450, contentW, maxH)],
            ['anchor', [60, 30]],
        ])
    })

    for (let [name, opt, w, h] of [
        ['裝訂邊在左(72點): 扣版心寬', { top: false }, contentW - 72, contentH],
        ['裝訂邊在上(72點): 扣版心高', { top: true }, contentW, contentH - 72],
        ['兩頁併一張, 每頁為橫式A5(裝訂邊72點): 以單頁之版心計算', { two: true }, contentW - 72, (8391 - 2880) / 20],
    ]) {
        it(`R-IMG-07 ${name}`, async function() {
            this.timeout(120000)
            let id = `gutter-${opt.two ? 'two' : opt.top ? 'top' : 'left'}`
            let fpT = genGutterTpl(path.join(fdTmp, `tpl-${id}.docx`), 1440, opt)
            let r = await conv(id, `<p>a</p><p><img src="${fps['wide.png']}"></p><p><img src="${fps['tall.png']}"></p>`, { fpInTemp: fpT })
            assert.strict.deepEqual([true, []], [r.ok, r.logs], r.err)
            assertSizes(r.xml, [['inline', fit(1050, 225, w, h * ratioH)], ['inline', fit(675, 1125, w, h * ratioH)]])
        })
    }

    it('R-IMG-08 損壞, 空白, 不是SVG之.svg檔: reject並逐一列出來源, 有效者不列入, 不產生輸出檔', async function() {
        this.timeout(120000)
        let names = ['plain.svg', 'broken.svg', 'empty.svg', 'html.svg', 'small.png']
        let r = await conv('svg-bad', names.map((v) => `<p><img src="${fps[v]}"></p>`).join(''))
        assert.strict.deepEqual(false, r.ok)
        assert.strict.deepEqual(['broken.svg', 'empty.svg', 'html.svg'].map((v) => `unresolved linked picture: ${fps[v]}`), r.err.split(/\r?\n/).filter((v) => /^unresolved linked picture: /.test(v)), r.err)
        assert.strict.deepEqual(true, r.err.includes('error: LinkedPictureError: 3 linked picture(s) can not be embedded since Word can not resolve their source(see stderr)'), r.err)
        assert.strict.deepEqual(false, fs.existsSync(path.join(fdTmp, 'svg-bad.docx')))
    })

    it('R-IMG-08 有效之SVG檔(BOM, DOCTYPE, 命名空間前綴, big5編碼)照常內嵌', async function() {
        this.timeout(120000)
        let names = ['plain.svg', 'bom.svg', 'doctype.svg', 'prefix.svg', 'big5.svg']
        let r = await conv('svg-ok', names.map((v) => `<p><img src="${fps[v]}"></p>`).join(''))
        assert.strict.deepEqual([true, []], [r.ok, r.logs], r.err)
        assertSizes(r.xml, names.map(() => ['inline', fit(675, 450, contentW, contentH * ratioH)]))
        assert.strict.deepEqual(5, Object.keys(r.files).filter((v) => /^word\/media\/.*\.svg$/.test(v)).length)
        assert.strict.deepEqual(false, strFromU8(r.files['word/_rels/document.xml.rels']).includes('relationships/image" Target="file:'))
    })

    it('R-POST-02 零寬空格: 整段只有零寬空格者(含儲存格內)清除, 夾有文字之段落維持粗體, 連結, 圖片與其零寬空格', async function() {
        this.timeout(120000)
        let z = String.fromCharCode(0x200B)
        let r = await conv('zwsp', `<p>甲${z}文字<b>粗體</b>與<a href="http://127.0.0.1/x">連結</a>。</p><p>圖<img src="${fps['small.png']}">後${z}<i>斜體</i></p><div data-for="br">${z}</div><div style="text-align:center" data-for="br">${z}</div><table border="1"><tr><td>${z}</td><td>乙${z}<b>粗</b></td></tr></table><p>end</p>`)
        assert.strict.deepEqual([true, []], [r.ok, r.logs], r.err)
        let texts = getParagraphs(r.xml).map((v) => v.text)
        assert.strict.deepEqual([`甲${z}文字粗體與連結。`, `圖後${z}斜體`, '', '', '', `乙${z}粗`, 'end'], texts.slice(texts.findIndex((v) => v.includes('甲')), texts.findIndex((v) => v === 'end') + 1))
        let runOf = (t) => (r.xml.match(/<w:r\b[^>]*>(?:(?!<\/w:r>)[\s\S])*<\/w:r>/g) || []).find((v) => v.includes(`>${t}</w:t>`)) || ''
        assert.strict.deepEqual([true, true, true], [/<w:b\/>/.test(runOf('粗體')), /<w:i\/>/.test(runOf('斜體')), /<w:b\/>/.test(runOf('粗'))])
        assert.strict.deepEqual(true, /<w:hyperlink\b[^>]*r:id=/.test(r.xml) && strFromU8(r.files['word/_rels/document.xml.rels']).includes('Target="http://127.0.0.1/x"'))
        assertSizes(r.xml, [['inline', [60, 30]]])
    })

    it('R-POST-01 後處理之警告: 模板內有鎖定內容之控制項時仍轉檔成功, 其餘內容照常處理, 各步驟以opt.funLog輸出一則未套用處數', async function() {
        this.timeout(120000)
        let fpT = genLockedTpl(path.join(fdTmp, 'tpl-locked.docx'))
        let z = String.fromCharCode(0x200B)
        let r = await conv('locked', `<p>unlocked</p><div data-for="br">${z}</div><p><img src="${fps['wide.png']}"></p>`, { fpInTemp: fpT })
        assert.strict.deepEqual(true, r.ok, r.err)
        assert.strict.deepEqual([['font', '1'], ['image-size', '1'], ['alignment', '2'], ['zero-width-space', '1']], r.logs)
        assertSizes(r.xml, [['inline', [600, 60]], ['inline', fit(1050, 225, contentW, contentH * ratioH)]])
        assert.strict.deepEqual(1, r.xml.split(z).length - 1) //只剩鎖定段落內者
        let p = getParagraphs(r.xml).find((v) => v.text === 'unlocked')
        assert.strict.deepEqual('both', p.align)
    })

})

describe('WHtml2docx fields and authors(真Word: 欄位, 作者與最後修改者)', function() {

    //check
    if (!isWindows()) {
        return
    }

    let fdTmp = path.resolve('./test/_tmp/WHtml2docx-fields')
    let restoreBinEnv = null
    let watch = null
    let server = null
    let hits = []

    //conv, 於其專用資料夾內轉檔(h為html檔之內容, u8Temp為模板), 回傳產出之docx; 原檔不變且不留其他檔
    let conv = async (name, h, u8Temp) => {
        let fd = path.join(fdTmp, name)
        fs.mkdirSync(path.join(fd, 'img'), { recursive: true })
        fs.writeFileSync(path.join(fd, 'img', 'a.png'), genPng(80, 40, [30, 90, 200]))
        let files = { 'in.htm': Buffer.from(h), 'tpl.docx': Buffer.from(u8Temp) }
        for (let [k, v] of Object.entries(files)) {
            fs.writeFileSync(path.join(fd, k), v)
        }
        let fpOut = path.join(fd, 'out.docx')
        assert.strict.equal(await WHtml2docx(path.join(fd, 'in.htm'), fpOut, { fpInTemp: path.join(fd, 'tpl.docx'), timeout: 90000 }), 'ok')
        assert.strict.deepEqual(fs.readdirSync(fd).sort(), ['img', 'in.htm', 'out.docx', 'tpl.docx'])
        for (let [k, v] of Object.entries(files)) {
            assert.strict.ok(fs.readFileSync(path.join(fd, k)).equals(v), k)
        }
        return readU8(fpOut)
    }

    before(async function() {
        this.timeout(120000)
        restoreBinEnv = setBinEnv('WHtml2docx-fields-bin')
        await WHtml2docx.ensureBins()
        fs.rmSync(fdTmp, { recursive: true, force: true })
        fs.mkdirSync(fdTmp, { recursive: true })
        server = http.createServer((req, res) => {
            hits.push(req.url)
            res.setHeader('content-type', 'image/png')
            res.end(genPng(20, 20, [200, 60, 60]))
        })
        await new Promise((resolve) => {
            server.listen(0, '127.0.0.1', resolve)
        })
        watch = await startVisibleWordWatch(path.join(fdTmp, 'watch.stop'))
    })

    after(async function() {
        this.timeout(60000)
        let vis = watch ? await watch.visibleSince(0) : []
        if (watch) {
            await watch.stop()
        }
        if (server) {
            server.closeAllConnections()
            server.close()
        }
        if (restoreBinEnv) {
            restoreBinEnv()
        }
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (err) {}
        assert.strict.deepEqual([], vis) //規格: 不得開啟可見之Word視窗
    })

    it('R-FIELD-01~03 模板與html(UTF-8, Big5, UTF-16)內之欄位: 標示須更新之欄位中只用文件自身內容者更新, 其餘保有原文字而欄位仍在, 不連線亦不帶入他檔; 相對路徑之圖片照常內嵌', async function() {
        this.timeout(480000)
        let fpOther = path.join(fdTmp, 'other.docx')
        fs.writeFileSync(fpOther, buildDocx(para('<w:r><w:t>OTHERDOC</w:t></w:r>')))
        let fp2 = fpOther.replace(/\\/g, '\\\\')
        let url = `http://127.0.0.1:${server.address().port}/a.png`
        let codes = [`INCLUDEPICTURE "${url}" \\d`, `INCLUDETEXT "${fp2}"`, `LINK Word.Document.12 "${fp2}" "" \\a \\t`, 'AUTHOR', '= 1 + 2']
        let wants = (k) => codes.map((code, i) => ({ code, text: k === 'T' && i === 4 ? '3' : `${k}${i}` })) //規格: 可更新者是否更新由Word決定: 模板內標示須更新者更新, html內者匯入時保有原文字
        let sp = (type) => `<span style="mso-element:field-${type}"></span>`
        let ref = (c) => c.replace(/["\u0080-\uffff]/g, (v) => `&#${v.charCodeAt(0)};`) //路徑可能含中文, 以字元參照寫出而與編碼無關
        let body = codes.map((c, i) => `<p>${sp('begin')} ${ref(c)} ${sp('separator')}H${i}${sp('end')}</p>`).join('')
        let html = (cs, text) => `<html><head>${cs === '' ? '' : `<meta http-equiv=Content-Type content="text/html; charset=${cs}">`}</head><body><p>${text}</p>${body}<p><img src="img/a.png"></p></body></html>`
        let [b0, b1] = html('big5', '@').split('@')
        let tpl = buildDocx(codes.map((c, i) => para(field(c, `T${i}`))).join('').replace(/w:fldCharType="begin"/g, 'w:fldCharType="begin" w:dirty="true"'))
        let cases = [
            ['utf8', html('utf-8', '許功'), buildDocx()],
            ['big5', Buffer.concat([Buffer.from(b0), Buffer.from([0xb3, 0x5c, 0xa5, 0x5c]), Buffer.from(b1)]), buildDocx()],
            ['utf16', Buffer.from(`\uFEFF${html('', '許功')}`, 'utf16le'), tpl],
        ]
        for (let [name, h, u8Temp] of cases) {
            let u8 = await conv(name, h, u8Temp)
            let files = unzipSync(u8)
            let xml = strFromU8(files['word/document.xml'])
            assert.strict.deepEqual(listFields(xml), [...(u8Temp === tpl ? wants('T') : []), ...wants('H')], name)
            assert.strict.deepEqual([xml.includes('許功'), xml.includes('OTHERDOC'), /fldLock=|\bW[0-9A-Za-z]{12}\b/.test(xml)], [true, false, false], name)
            assert.strict.equal(Object.keys(files).filter((k) => k.startsWith('word/media/')).length, 1, name)
        }
        assert.strict.deepEqual(hits, [])
    })

    it('R-AUTHOR-01, 02 最後修改者為空字串, 作者為模板自帶者; 模板開啟追蹤修訂者, 轉檔所記之修訂之作者為空字串, 其產物仍可由Word開啟', async function() {
        this.timeout(360000)
        let html = '<html><head><meta charset="utf-8"></head><body><p>甲</p><p><b>乙</b></p></body></html>'
        let revs = (u8) => Object.entries(unzipSync(u8)).filter(([k]) => k.endsWith('.xml')).flatMap(([, v]) => [...strFromU8(v).matchAll(/:author="([^"]*)"/g)].map((m) => m[1]))

        let u8 = await conv('none', html, buildDocx())
        assert.strict.deepEqual([authorsOf(u8), revs(u8)], [['', ''], []])

        let tpl = buildDocx('', { 'docProps/core.xml': setAuthors('某單位', '某人'), 'word/settings.xml': (x) => x.replace('</w:settings>', '<w:trackRevisions/></w:settings>') })
        let u8Track = await conv('track', html, tpl)
        assert.strict.deepEqual(authorsOf(u8Track), ['某單位', ''])
        assert.strict.deepEqual([...new Set(revs(u8Track))], ['']) //有修訂而皆無作者

        //以產物為模板再轉一次
        let u8Again = await conv('again', html, u8Track)
        assert.strict.deepEqual([authorsOf(u8Again), [...new Set(revs(u8Again))]], [['某單位', ''], ['']])
        assert.strict.equal(revs(u8Again).length > revs(u8Track).length, true)
    })

})


describe('WHtml2docx save retry(轉檔器之另存重試, 以假Word物件驗證, 不啟動Word)', function() {

    //check
    if (!isWindows()) {
        return
    }

    //規格(主控排程第439項, 2026-11-27; 2026-12-30增第二碼): 另存遇暫時性衝突(scode -2146823132, -2146822828)有界重試, 重試用盡或其他錯誤照常失敗(fail-closed);
    //  srcPython/htmlToDocx.py以模組載入(不執行run), 由test/tools/saveRetryProbe.py以假Word物件跑出各情境之觀察值, 本組逐項斷言

    let o = null

    before(function() {
        this.timeout(120000)
        let chk = spawnSync('python', ['-I', '-c', 'import pythoncom, win32com'], { encoding: 'utf8', windowsHide: true, timeout: 60000 })
        if (chk.status !== 0) {
            console.log('skip [save retry]: python with pywin32 is not available')
            this.skip()
        }
        let r = spawnSync('python', ['-I', '-B', path.resolve('./test/tools/saveRetryProbe.py'), path.resolve('./srcPython/htmlToDocx.py')], { encoding: 'utf8', windowsHide: true, timeout: 100000 })
        assert.strict.deepEqual(0, r.status, `${r.stdout} ${r.stderr}`)
        o = JSON.parse(String(r.stdout).trim().split(/\r?\n/).pop())
    })

    it('首次即成功不重試; 暫時性衝突(scode -2146823132)重試至成功: 回傳重試次數, 每次等待為基準間隔乘以[1,2)之倍率', function() {
        assert.strict.deepEqual({ ret: 0, raised: null, calls: 1, sleeps: [] }, o.u_first_ok)
        assert.strict.deepEqual({ ret: 2, raised: null, calls: 3, sleeps: [0.375, 0.375] }, o.u_two_then_ok) //基準300毫秒, 倍率1.25
        assert.strict.deepEqual([0.3], o.u_rand_lo.sleeps) //倍率下界1
        assert.strict.deepEqual(true, o.u_rand_hi.sleeps.length === 1 && o.u_rand_hi.sleeps[0] > 0.59 && o.u_rand_hi.sleeps[0] <= 0.6, JSON.stringify(o.u_rand_hi)) //倍率趨近2(不含)
    })

    it('重試用盡仍失敗者拋出原例外(fail-closed, 不回成功): 呼叫次數為首次加重試次數, 重試次數為0即不重試', function() {
        assert.strict.deepEqual({ ret: null, raised: 'com_error:-2146823132', calls: 4, sleeps: [0.45, 0.45, 0.45] }, o.u_exhausted)
        assert.strict.deepEqual({ ret: null, raised: 'com_error:-2146823132', calls: 1, sleeps: [] }, o.u_count0)
    })

    it('同一情境之另一碼(scode -2146822828, 「發生檔案錯誤」)同樣重試: 兩碼之次數合計, 用盡者拋出原例外, 重試行所印為當次之碼', function() {
        assert.strict.deepEqual({ ret: 2, raised: null, calls: 3, sleeps: [0.375, 0.375] }, o.u_second_code)
        assert.strict.deepEqual({ ret: null, raised: 'com_error:-2146822828', calls: 3, sleeps: [0.375, 0.375] }, o.u_second_exhausted)
        assert.strict.deepEqual(['success', 3], [o.c_second_code.state, o.c_second_code.calls])
        assert.strict.deepEqual(['1/2 -2146822828', '2/2 -2146823132'], o.c_second_code.retryLines.map((v) => v.replace(/^save retry (\S+) after \d+ ms since SaveAs2 failed with (\S+)$/, '$1 $2')))
    })

    it('其他錯誤不重試: 他種scode(輸出檔使用中)、非COM例外、重試中改回他種錯誤皆即刻拋出', function() {
        assert.strict.deepEqual({ ret: null, raised: 'com_error:-2146822935', calls: 1, sleeps: [] }, o.u_other_code)
        assert.strict.deepEqual({ ret: null, raised: 'ValueError:boom', calls: 1, sleeps: [] }, o.u_not_com_error)
        assert.strict.deepEqual({ ret: null, raised: 'com_error:-2146822935', calls: 2, sleeps: [0.375] }, o.u_conflict_then_other)
    })

    //nLines, 該情境於stderr印出之重試行數
    let nLines = (v) => v.retryLines.length

    it('轉檔器入口(core)之設定: 依saveRetryCount與saveRetryInterval重試並於stderr印重試行, 成功回success; 用盡回error與原錯誤; 每條路徑皆結束Word實例', function() {
        assert.strict.deepEqual(['success', 3, 2, 1], [o.c_retry_ok.state, o.c_retry_ok.calls, nLines(o.c_retry_ok), o.c_retry_ok.quit])
        assert.strict.deepEqual(['save retry 1/2', 'save retry 2/2'], o.c_retry_ok.retryLines.map((v) => v.slice(0, 14)))
        assert.strict.deepEqual([true, 3, 2, 1], [o.c_exhausted.state.startsWith('error: com_error') && o.c_exhausted.state.includes('-2146823132'), o.c_exhausted.calls, nLines(o.c_exhausted), o.c_exhausted.quit])
        assert.strict.deepEqual([true, 1, 0, 1], [o.c_count0.state.startsWith('error: com_error'), o.c_count0.calls, nLines(o.c_count0), o.c_count0.quit])
        assert.strict.deepEqual([true, 1, 0, 1], [o.c_other_code.state.includes('-2146822935'), o.c_other_code.calls, nLines(o.c_other_code), o.c_other_code.quit])
    })

    it('轉檔器入口之預設與無效值: 舊版呼叫端不送此二鍵、送null、無效值(負數, 小數, 字串, 布林, 無限大, 間隔超出計時上限2147483647)時重試次數為預設5, 間隔基準為預設300毫秒', function() {
        let inRange = (v, lo, hi) => v.sleeps.length > 0 && v.sleeps.every((s) => s >= lo && s < hi)
        for (let k of ['c_default', 'c_null']) {
            assert.strict.deepEqual([6, 5], [o[k].calls, nLines(o[k])], k)
            assert.strict.deepEqual(true, inRange(o[k], 0.3, 0.6), `${k} ${JSON.stringify(o[k].sleeps)}`)
        }
        for (let k of ['neg', 'frac', 'str', 'bool', 'inf']) {
            assert.strict.deepEqual([6, 5], [o[`c_bad_count_${k}`].calls, nLines(o[`c_bad_count_${k}`])], k)
        }
        for (let k of ['neg', 'str', 'bool', 'inf', 'big']) { //big為超出計時上限2147483647(視為未給, 規格〈輸入參數之檢測機制〉K3)
            assert.strict.deepEqual(true, inRange(o[`c_bad_interval_${k}`], 0.3, 0.6), `${k} ${JSON.stringify(o[`c_bad_interval_${k}`].sleeps)}`)
        }
        assert.strict.deepEqual(true, inRange(o.c_interval_custom, 1, 2), JSON.stringify(o.c_interval_custom.sleeps)) //給1000毫秒即[1,2)秒
        assert.strict.deepEqual(true, inRange(o.c_interval_max, 2147483.647, 4294967.295), JSON.stringify(o.c_interval_max.sleeps)) //計時上限本身有效(假時鐘, 不實際等待)
    })

})
