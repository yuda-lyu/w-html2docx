import path from 'path'
import process from 'process'
import get from 'lodash-es/get.js'
import isarr from 'wsemi/src/isarr.mjs'
import isestr from 'wsemi/src/isestr.mjs'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import genID from 'wsemi/src/genID.mjs'
import str2b64 from 'wsemi/src/str2b64.mjs'
import execProcess from 'wsemi/src/execProcess.mjs'
import fsIsFile from 'wsemi/src/fsIsFile.mjs'
import fsIsFolder from 'wsemi/src/fsIsFolder.mjs'
import fsCreateFolder from 'wsemi/src/fsCreateFolder.mjs'
import fsGetEntryKind from 'wsemi/src/fsGetEntryKind.mjs'
import fsRealPath from 'wsemi/src/fsRealPath.mjs'
import fsRenameFileSafe from 'wsemi/src/fsRenameFileSafe.mjs'
import fsDeleteFileSafe from 'wsemi/src/fsDeleteFileSafe.mjs'
import pm2resolve from 'wsemi/src/pm2resolve.mjs'
import ensureBins from './ensureBins.mjs'
import { chkOutFp, chkOutTarget } from './chkInput.mjs'
import { prepInputs, finishDocx } from './wordFiles.mjs'


let fdSrv = path.resolve()

//fnExe, 轉檔器名稱(bin/manifest.json之name)
let fnExe = 'htmlToDocx.exe'

//TIMEOUT_DEFAULT, opt.timeout之預設毫秒(30分鐘); TIMEOUT_MAX, 計時毫秒之上限; TIMEOUT_BUFFER, 後備時限較轉檔器時限多出之毫秒, 供轉檔器啟動與回收Word之用
let TIMEOUT_DEFAULT = 1800000
let TIMEOUT_MAX = 2147483647
let TIMEOUT_BUFFER = 60000


function isWindows() {
    return process.platform === 'win32'
}


//reportWarning, 輸出一則警告, 僅opt.debug為true時, 出口同opt檢測之警告(opt.funLog或console.warn); text由呼叫處組成, 不含路徑與文件內容; 出口拋錯或回傳之拒絕不影響轉檔結果
function reportWarning(rd, key, text) {
    if (!rd.debug) {
        return
    }
    let msg = `[w-html2docx WHtml2docx] ${text}`
    try {
        if (rd.funLog) {
            let r = rd.funLog(msg, { fn: 'w-html2docx WHtml2docx', reason: 'warning', key })
            pm2resolve(() => r)() //不等待, 其後失敗不成為未處理之rejection
        }
        else {
            console.warn(msg)
        }
    }
    catch (err) {
        //診斷出口本身之失敗不影響轉檔結果
    }
}


//reportWarnings, 輸出轉檔器stderr內之後處理警告(每步驟一行 warning: <步驟>: <未套用之處數或例外類別>)
//  只收固定格式之行, 該格式不含文件內容與路徑, 其餘輸出不轉出
function reportWarnings(sErr, rd) {
    for (let m of sErr.matchAll(/^warning: ([a-z]+(?:-[a-z]+)*): (\d+|[A-Za-z_]\w*)\r?$/gm)) {
        reportWarning(rd, m[1], `${m[1]} not fully applied: ${m[2]}`)
    }
}


//clearTmp, 刪除本次之暫存檔, 不存在者視為已刪除; 重試後仍刪不掉者(一直被其他程式占用)留下, 只以警告告知檔名
function clearTmp(fps, rd) {
    for (let fp of fps) {
        if (fsDeleteFileSafe(fp).error) {
            reportWarning(rd, 'temporary-file', `can not delete temporary file: ${path.basename(fp)}`)
        }
    }
}


/**
 * Html檔轉Docx檔
 *
 * 轉檔由htmlToDocx.exe調用本機Microsoft Word(win32com)完成，故須於Windows且已安裝Word之機器執行。htmlToDocx.exe不含於npm包，首次轉檔時經ensureBins自GitHub(釘選提交)或環境變數W_BIN_MIRROR之鏡像取得，以bin/manifest.json之SHA-256與大小校驗後存於快取(預設為套件根之bin-cache/，可由W_BIN_CACHE改位置)，之後自快取取得(亦校驗)；環境變數W_BIN_OFFLINE=1時不連網。取得失敗則reject字串「[錯誤碼] 訊息」(wsemi錯誤之rejectText，如E_OFFLINE_MISSING、E_HASH_MISMATCH；不帶路徑、網址與sha256)，離線缺檔者只列檔名與固定說明，放置位置請呼叫`ensureBins()`自其錯誤之`err.missing[]`(`cachePath`、`mirrorPath`)取得，詳見README〈外部執行檔〉
 * 轉檔器內部失敗(Word未安裝、模板無法開啟、另存失敗等)一律reject並帶轉檔器回報之原因；轉檔器回報成功而未產出檔案或檔案為空者reject 'fpOutDocx was not generated'。取得轉檔器後，輸出資料夾不存在時自動建立(指向既有資料夾之junction視為資料夾)，建立不成reject 'can not create folder for fpOutDocx'；其後轉檔失敗者不刪除該資料夾。本函數自組之失敗訊息皆不帶路徑(轉檔器以非0離開碼結束時之輸出原文除外, 其中可能含路徑)
 * 轉檔器先寫出至輸出資料夾內之暫存檔(`wh2d-<10字元>.docx`，每次呼叫各一個)，確認已產出且非空才改名取代fpOutDocx，故失敗時原有之輸出檔不變，成功時為完整之檔；同一fpOutDocx之並行呼叫以最後就位者為準。輸出檔無法取代(正被其他程式開著、唯讀等，暫時被占用者自動重試)時reject 'can not write fpOutDocx'。失敗時刪除暫存檔；一直被其他程式占用而刪不掉者留在輸出資料夾(檔名同上，解除占用後可自行刪除)，reject之訊息不變，opt.debug為true時另輸出一則警告(只含檔名)，詳見README〈輸出檔之寫出〉
 * html內圖片皆內嵌於輸出docx，使docx不依賴原圖：data URI照舊，本機路徑與網址之圖片由Word取回後斷開連結內嵌；解析不到者(圖檔不存在、Word無法解析之路徑寫法如正斜線絕對路徑與百分比編碼路徑、網址取不到)不產生輸出檔並reject，訊息每行列出一個無法解析之圖片來源(`unresolved linked picture: <來源>`)，可解析之路徑寫法詳見README〈圖片〉；本機之.svg檔內容損壞、空白或不是SVG(根元素須為SVG命名空間之svg)者，同樣不產生輸出檔並列出
 * 插入html內容後之字型、圖片縮放、清單間距、對齊、零寬空格處理未能全部套用時仍resolve 'ok'；opt.debug為true時每項至多輸出一則警告至opt.funLog(未給則console.warn)，詳見README〈後處理之警告〉
 * 模板與html內之欄位，只有只用文件自身內容者(目錄與交互參照、編號、頁碼與節、日期、統計、標題等文件摘要、運算與條件等)可由Word更新(是否更新由Word決定)，其餘保有原文字，欄位本身仍在，日後於Word內可照常更新。有須保有原文字者，以處理後之暫存副本交給轉檔器，原檔不變，副本不論成敗皆刪除；html之副本(`wh2d-<10字元>`加原副檔名)與原檔同資料夾，其內之相對路徑才解析得到，故該資料夾須可寫入，寫不出者reject 'can not create a temporary copy of fpInHtml: <錯誤碼>'，詳見README〈欄位〉
 * 輸出docx不含執行者之名稱：最後修改者為空字串，作者為模板自帶者(模板沒有者為空字串)；模板開啟追蹤修訂者，轉檔所記之修訂之作者亦為空字串，詳見README〈作者與最後修改者〉
 *
 * 入口檢測全部先於任何副作用(建資料夾、取轉檔器、起轉檔器)，不合者以固定說明字串reject，訊息只含參數名與規則、不含傳入之值：fpInHtml須為既存檔案；fpOutDocx須為可寫入之檔案路徑(見fpOutDocx)，且不得為輸入之同一檔(fpInHtml與模板)；opt須為一般物件(非一般物件視為皆未給)，只讀其自有屬性，其中之值無效者視為未給而取預設
 *
 * @param {String} fpInHtml 輸入來源Html檔位置字串，須為既存檔案(檔案符號連結跟隨，懸空連結與指向非檔案之連結拒收)，否則reject 'invalid fpInHtml: must be an existing file'
 * @param {String} fpOutDocx 輸入轉出Docx檔位置字串，須為可寫入之檔案路徑(wsemi之fsChkFileTarget)：非空白，不以分隔字元結尾，最末段為合法之Windows檔名且至多255字元，上層資料夾名不含控制字元與`<>:"|?*`，非根、`\\.\`裝置命名空間、磁碟區GUID或遠端具名管道`\\伺服器\pipe\…`等寫法；已存在者須為檔案(資料夾、指向資料夾之junction、懸空連結拒收)；不存在者其上層須為資料夾(junction跟隨)或可建立(上層為檔案、懸空連結、不存在之磁碟機拒收)；上層資料夾不存在時自動建立。已存在之檔案於轉檔成功時被取代，為檔案符號連結者取代其目標檔案而連結不變。不得為fpInHtml或模板(opt.fpInTemp或內建模板)之同一檔(先比路徑字串：大小寫、分隔字元與`\\?\`寫法視為同一檔；fpOutDocx已存在者再比檔案身分：跟隨連結之磁碟區序號與檔案索引相同即為同一檔，UNC管理分享、8.3短名、經junction或連結到達者、硬連結皆拒；fpOutDocx不存在或檔案系統不提供檔案索引時只有路徑字串可判)，違者reject固定說明字串且不產生任何檔案
 * @param {Object} [opt={}] 輸入設定物件，須為一般物件(非一般物件視為皆未給)，只讀其自有屬性，預設{}
 * @param {String} [opt.fpInTemp=''] 輸入Docx模板檔案位置字串，有給時須為既存檔案(檔案符號連結跟隨)，否則reject 'invalid fpInTemp: must be an existing file'；未給時依序取模組載入當下工作路徑之`./src/tmp.docx`或`./node_modules/w-html2docx/src/tmp.docx`(套件內建模板)，不得與fpOutDocx為同一檔。模板內文原有之內容保留於輸出之前段，字型、段落對齊、清單間距與圖片縮放等處理作用於整份內文，故亦套用於模板內文原有之內容(頁首與頁尾不受影響)，欲保留原樣之作法見README〈外部提供docx模板要點〉。預設''
 * @param {Array|String} [opt.fontFamilies=['標楷體','Times New Roman']] 輸入轉出Docx時強制更改字型陣列或字串，陣列順序為變更順序，若有要覆寫字型得放後面；須為非空字串或元素皆為非空字串之非空陣列，任一元素非字串者整個取預設。預設['標楷體','Times New Roman']
 * @param {Number} [opt.imgRatioWidthMax=1] 輸入圖片最大寬度比例，值大於0且至多1(數字或數字字串)，超出範圍或非數字取預設，圖片最大寬度為所在節之版心寬(頁寬減左右邊界與側邊之裝訂邊；兩頁併一張與書籍摺頁以單頁計，分欄者仍以整個版心寬計)乘以本值，超過者等比例縮小；html帶入之浮動圖片同樣套用，模板自有之浮動圖片不縮放。預設1
 * @param {Number} [opt.imgRatioHeightMax=1] 輸入圖片最大高度比例，值大於0且至多1(數字或數字字串)，超出範圍或非數字取預設，圖片最大高度為所在節之版心高(頁高減上下邊界與上方之裝訂邊)乘以0.937043054427296(為圖名預留空間)再乘以本值，浮動圖片同imgRatioWidthMax；有給imgHeightReserveLines且其生效時，改為其算出之高度乘以本值。預設1
 * @param {Integer} [opt.imgHeightReserveLines=null] 輸入行格線模板之圖片下方預留格數，為非負整數，預設null(不啟用)。僅於圖片所在節設有文件格線(Word之「只指定行的格線」「指定行與字元的格線」「文字對齊字元格線」)時生效：圖片最大高度改為(每頁格數－本值)×行距－0.5點，行距為模板之文件格線行距(w:docGrid之w:linePitch)，每頁格數為版心高÷行距之整數部分。行格線下圖片段佔「圖高÷行距」無條件進位之格數，故整頁高之圖下方仍留有本值格數，供間隔段與圖名使用，例如間隔段1格、圖名至多2行時至少給3。格數依實際所佔計，行距18點時12pt中文字每行佔1格、14pt之標楷體每行佔2格。建議再多給1格作為餘裕(如前例給4)：帶段前段後距離之段落會使其後各行不再對齊格線而多佔，頁首頁尾高於邊界時Word亦會縮小本文區，使每頁實際格數少於推算值。給無效值、模板無行格線、或本值不小於每頁格數時不生效，沿用imgRatioHeightMax之預設算法
 * @param {Integer} [opt.saveRetryCount=5] 輸入另存遇暫時性衝突時之重試次數(不含首次)，為非負整數，預設5；無效值沿用預設。多個轉檔同時另存至同一資料夾時，Word(各轉檔各一個實例)偶有一方回報「Word 無法儲存或建立此檔案」(com_error錯誤碼-2146823132，數十毫秒內即失敗，另一實例之暫存檔所致)或少數回報「發生檔案錯誤」(-2146822828)，轉檔器僅對此二碼於同一份文件重試另存；重試用盡仍失敗者照常reject(訊息含重試過程)，其他錯誤(圖片無法解析、路徑無效等)不重試。給0即不重試
 * @param {Number} [opt.saveRetryInterval=300] 輸入另存重試之基準間隔毫秒數，為0至2147483647(計時上限)之數，預設300，無效或超出範圍者沿用預設(由轉檔器判定)；每次實際等待為基準間隔乘以[1,2)之隨機倍率(避免多個失敗者同刻再撞)
 * @param {Number} [opt.timeout=1800000] 輸入一次轉檔之時限毫秒數，為0至2147483647(計時上限)之數，自轉檔器啟動起算，0為不限時，無效或超出範圍者取預設。到時由轉檔器結束自己所起之Word並reject，字串含`error: TimeoutError: conversion exceeded <毫秒> ms`；該Word內另有他人之文件，或無法確認為轉檔器所起者不結束，並於字串內寫明。轉檔器到時仍未自行結束者，由本函數之後備時限結束之，後備時限較本值多60000毫秒，但不超過2147483647，詳見README〈逾時〉。預設1800000(30分鐘)
 * @returns {Promise} 回傳Promise，resolve回傳'ok'，reject回傳錯誤訊息字串
 * @example
 *
 * import w from 'wsemi'
 * import WHtml2docx from './src/WHtml2docx.mjs'
 * //import WHtml2docx from 'w-html2docx/src/WHtml2docx.mjs'
 * //import WHtml2docx from 'w-html2docx'
 *
 * async function test() {
 *
 *     let fpIn = `./test/ztmp.html`
 *     let fpOut = `./test/ztmp.docx`
 *     let opt = {
 *         imgRatioWidthMax: 0.5,
 *     }
 *
 *     let r = await WHtml2docx(fpIn, fpOut, opt)
 *     console.log(r)
 *     // => ok
 *
 *     w.fsDeleteFile(fpOut)
 *
 * }
 * test()
 *     .catch((err) => {
 *         console.log('catch', err)
 *     })
 *
 */
async function WHtml2docx(fpInHtml, fpOutDocx, opt = {}) {
    let errTemp = null

    //isWindows
    if (!isWindows()) {
        return Promise.reject('operating system is not windows')
    }

    //check
    if (!fsIsFile(fpInHtml, { followLink: true })) {
        return Promise.reject('invalid fpInHtml: must be an existing file')
    }

    //fpOutDocx, 入口檢測(輸出路徑形式), 固定字串reject不帶傳入之值, 先於任何副作用
    let chkOut = chkOutFp(fpOutDocx)
    if (chkOut.err !== '') {
        return Promise.reject(chkOut.err)
    }

    //rd, opt之讀取函數: opt須為一般物件(否則各鍵視為未給), 只讀其自有屬性且每鍵只取一次; 讀取拋錯與無效值皆視為未給而取預設(不拋錯)
    let rd = getOptReader('w-html2docx WHtml2docx', opt)

    //fontFamilies, 非空字串或元素皆為非空字串之非空陣列, 任一元素非字串者整個取預設; 於檢測當下取副本, 其後只用該副本
    let fontFamilies = ['標楷體', 'Times New Roman']
    let fontFamiliesChk = null
    rd('fontFamilies', null, (v) => {
        let c = isestr(v) ? [v] : (isarr(v) ? [...v] : null)
        if (c === null || c.length === 0 || !c.every((s) => isestr(s))) {
            return false
        }
        fontFamiliesChk = c
        return true
    }, 'a non-empty string or a non-empty array of non-empty strings', `['標楷體', 'Times New Roman']`)
    if (fontFamiliesChk !== null) {
        fontFamilies = fontFamiliesChk
    }

    //imgRatioWidthMax, 大於0且至多1之數字(含數字字串), 其餘取預設1
    let imgRatioWidthMax = rd.num('imgRatioWidthMax', 1, { gt: 0, max: 1 }, 'a number greater than 0 and at most 1')

    //imgRatioHeightMax, 同imgRatioWidthMax
    let imgRatioHeightMax = rd.num('imgRatioHeightMax', 1, { gt: 0, max: 1 }, 'a number greater than 0 and at most 1')

    //imgHeightReserveLines, 非負整數才採用, 其餘(含Infinity等非有限值)為null(不啟用)
    let imgHeightReserveLines = rd.int('imgHeightReserveLines', null, { min: 0 }, 'a non-negative integer')

    //saveRetryCount, 非負整數才採用, 其餘為null(送null時由轉檔器採其預設)
    let saveRetryCount = rd.int('saveRetryCount', null, { min: 0 }, 'a non-negative integer')

    //saveRetryInterval, 非負有限數才採用, 其餘為null(送null時由轉檔器採其預設)
    let saveRetryInterval = rd.num('saveRetryInterval', null, { min: 0 }, 'a non-negative number')

    //timeout, 時限毫秒, 0為不限時, 未給(含null)與無效值取預設; 由轉檔器計時(見inp之timeLimit)
    let timeout = rd.num('timeout', TIMEOUT_DEFAULT, { min: 0, max: TIMEOUT_MAX }, `a number between 0 and ${TIMEOUT_MAX}`)

    //fpInTemp
    let fpInTemp = rd('fpInTemp', '', (v) => isestr(v), 'a non-empty string', 'the built-in template')
    if (isestr(fpInTemp)) {

        //check, 呼叫端有提供時須存在, 與fpInHtml之檢查對稱; 否則會由轉檔器於開啟模板時失敗, 訊息為Word之COM錯誤而看不出是路徑問題
        if (!fsIsFile(fpInTemp, { followLink: true })) {
            return Promise.reject('invalid fpInTemp: must be an existing file')
        }

    }
    else {

        //fnTmp
        let fnTmp = `tmp.docx`

        //fpInTemp
        if (true) {
            let fpTmpSrc = `${fdSrv}/src/${fnTmp}`
            let fpTmpNM = `${fdSrv}/node_modules/w-html2docx/src/${fnTmp}`
            if (fsIsFile(fpTmpSrc, { followLink: true })) {
                fpInTemp = fpTmpSrc
            }
            else if (fsIsFile(fpTmpNM, { followLink: true })) {
                fpInTemp = fpTmpNM
            }
            else {
                return Promise.reject(`can not find folder for ${fnTmp}`)
            }

        }

    }

    //轉絕對路徑
    fpInHtml = path.resolve(fpInHtml)
    fpInTemp = path.resolve(fpInTemp)
    fpOutDocx = chkOut.fp

    //輸出不得毀輸入: fpOutDocx不得為fpInHtml或模板(含套件內建模板)之同一檔; 先於建資料夾與起轉檔器
    let errTarget = chkOutTarget(fpOutDocx, [{ key: 'fpInHtml', fp: fpInHtml }, { key: 'fpInTemp', fp: fpInTemp }])
    if (errTarget !== '') {
        return Promise.reject(errTarget)
    }

    //prog, 經ensureBins取得htmlToDocx.exe(快取命中亦校驗, 未命中則自鏡像或GitHub取得並校驗), 本函數以字串reject, 取wsemi錯誤之rejectText(「[錯誤碼] 訊息」, 不帶路徑、網址與sha256, 規格V20), 無可用者以固定字串
    let prog = ''
    let errBin = null
    await ensureBins({ names: fnExe })
        .then((r) => {
            prog = r[fnExe]
        })
        .catch((err) => {
            let s = get(err, 'rejectText')
            errBin = isestr(s) ? s : `can not get ${fnExe}`
        })
    if (errBin) {
        return Promise.reject(errBin)
    }
    // console.log('prog', prog)

    //fdOutDocx, 輸出資料夾不存在時自動建立, 否則Word另存時失敗; 指向既有資料夾之連結(junction)視為資料夾; 於取得轉檔器之後才建立, 取不到轉檔器者不留下新資料夾
    let fdOutDocx = path.dirname(fpOutDocx)
    if (!fsIsFolder(fdOutDocx, { followLink: true })) {
        fsCreateFolder(fdOutDocx)
        if (!fsIsFolder(fdOutDocx, { followLink: true })) {
            return Promise.reject('can not create folder for fpOutDocx')
        }
    }

    //fpFinal, 就位處: 輸出位置為檔案連結者為其目標(改名取代不收連結, 且連結須維持), 其餘即輸出位置; 取不到目標者沿用輸出位置, 就位時被拒
    let fpFinal = fpOutDocx
    if (get(fsGetEntryKind(fpOutDocx), 'success') === 'link') {
        fpFinal = fsRealPath(fpOutDocx) || fpOutDocx
    }

    //fpGen, 轉檔器寫出之暫存檔: 與就位處同資料夾, 每次呼叫一個名稱; 名稱取短(20字元), 因Word之完整路徑至多255字元
    let fpGen = path.join(path.dirname(fpFinal), `wh2d-${genID(10)}.docx`)

    //prep, 交給轉檔器之模板與html: 內有不可更新之欄位者為處理後之暫存副本, 其餘即原檔; 於轉檔器啟動之前處理, 因Word開檔時即可能更新欄位
    let fpsTmp = [fpGen]
    let prep = null
    await prepInputs({ fpInHtml, fpInTemp }, fpsTmp)
        .then((r) => {
            prep = r
        })
        .catch((err) => {
            errTemp = err
        })
    if (errTemp) {
        clearTmp(fpsTmp, rd)
        return Promise.reject(errTemp)
    }

    //inp
    let inp = {
        fpInSrc: prep.fpInHtml,
        fpInTemp: prep.fpInTemp,
        fpOut: fpGen,
        fontFamilies,
        imgRatioWidthMax,
        imgRatioHeightMax,
        imgHeightReserveLines,
        saveRetryCount,
        saveRetryInterval,
        timeLimit: timeout,
    }
    // console.log('inp', inp)

    //input to b64
    let cInput = JSON.stringify(inp)
    let b64Input = str2b64(cInput)
    // console.log('b64Input', b64Input)

    //execProcess, 轉檔器成功時印success且離開碼0, 失敗時印error: 原因且離開碼1, 故離開碼非0即reject並帶其輸出
    //  codeCmd給auto: 現行轉檔器以utf-8輸出, 尚未重新下載之舊版轉檔器以系統字碼頁(中文Windows為cp950)輸出, auto先以utf-8嚴格解碼, 遇非utf-8位元組改用系統字碼頁, 兩者皆可正確解碼; 轉檔器損毀時bootloader之ANSI訊息亦同
    //  timeout給轉檔器之時限加緩衝(合計不超過計時器之上限TIMEOUT_MAX, 時限接近上限者緩衝較短), 只作後備: 到時由轉檔器自己結束其所起之Word(Word不在轉檔器之程序樹內, 由此結束轉檔器時會留下)
    let sErr = ''
    let timeoutExec = timeout > 0 ? Math.min(timeout + TIMEOUT_BUFFER, TIMEOUT_MAX) : null
    let cbStderr = (s) => {
        sErr += s
    }
    let msStart = Date.now()
    await execProcess(prog, b64Input, { codeCmd: 'auto', timeout: timeoutExec, cbStderr })
        .catch((err) => {
            errTemp = String(err).trim()
        })

    //確認暫存檔存在且非空: 舊版轉檔器於Word未安裝、模板無法開啟等失敗時仍以離開碼0結束, 只在輸出印出error
    if (!errTemp && !fsIsFile(fpGen, { minSize: 1 })) {
        errTemp = 'fpOutDocx was not generated'
    }

    //還原欄位並清除使用者名稱, 皆於暫存檔進行
    let reasonAuthor = ''
    if (!errTemp) {
        await finishDocx(fpGen, prep, msStart)
            .then((r) => {
                reasonAuthor = r
            })
            .catch((err) => {
                errTemp = err
            })
    }

    //就位, 以改名取代輸出檔(目標被占用者依fsRenameFileSafe之預設重試)
    if (!errTemp && fsRenameFileSafe(fpGen, fpFinal, { overwrite: true }).error) {
        errTemp = 'can not write fpOutDocx'
    }

    //清掉暫存檔(成功時fpGen已改名就位而不存在); 失敗者原有之輸出檔不變
    clearTmp(fpsTmp, rd)
    if (errTemp) {
        return Promise.reject(errTemp)
    }

    //後處理之警告, 轉檔成功而部分外觀調整未套用者
    reportWarnings(sErr, rd)
    if (reasonAuthor !== '') {
        reportWarning(rd, 'author', `author not cleared: ${reasonAuthor}`)
    }

    return 'ok'
}


//ensureBins, 以靜態屬性提供(不另加具名匯出, 使UMD打包後default匯出形態不變): 供部署前預先取得htmlToDocx.exe, 見README〈外部執行檔〉
WHtml2docx.ensureBins = ensureBins


export default WHtml2docx
