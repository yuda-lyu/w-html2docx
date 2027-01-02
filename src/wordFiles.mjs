import fs from 'fs'
import path from 'path'
import get from 'lodash-es/get.js'
import genID from 'wsemi/src/genID.mjs'
import genTmpFilePath from 'wsemi/src/genTmpFilePath.mjs'
import pmRetry from 'wsemi/src/pmRetry.mjs'
import { genMark, lockFields, unlockFields } from './docxFields.mjs'
import { markHtmlBuf } from './htmlFields.mjs'
import { readAuthors, dropRevAuthors, clearAuthors } from './docxAuthors.mjs'


//wordFiles: 交給轉檔器前之模板與html、轉檔器產出之docx之處理(規則帳本 R-FIELD-03、R-AUTHOR-01)


//maxBytesRead: fs.readFileSync一次可讀之上限
let maxBytesRead = 2 ** 31 - 1


//retryBusy: 檔案剛寫出時常被防毒或索引器短暫占用, 此類錯誤延遲後重試, 其餘直接拋出
let retryBusy = (fun) => pmRetry(async () => fun(), {
    maxAttempts: 6,
    delayMs: 400,
    shouldRetry: (r) => ['EBUSY', 'EPERM', 'EACCES'].includes(get(r, 'reason.code')),
})


//readBytes: 讀入整個檔案; 直接使用讀得之記憶體而不另複製, 因檔案可達數百MB
async function readBytes(fp) {
    let b = await retryBusy(() => fs.readFileSync(fp))
    return new Uint8Array(b.buffer, b.byteOffset, b.length)
}


//tryOr: 執行fun, 拋錯者回傳def
async function tryOr(fun, def) {
    try {
        return await fun()
    }
    catch (err) {
        return def
    }
}


/**
 * 準備交給轉檔器之模板與html
 *
 * 兩者內不可更新之欄位(見docxFields.mjs)須於Word開檔之前處理，有此類欄位者另寫一份處理後之副本，沒有者沿用原檔；原檔不變。讀不出(損壞、加密、逾可讀上限)者沿用原檔，由轉檔器回報。
 *
 * html之副本與原檔同資料夾，其內之相對路徑才解析得到；模板之副本於系統暫存夾。
 *
 * @param {Object} fps 輸入{fpInHtml,fpInTemp}物件，為html與模板之絕對路徑
 * @param {Array} fpsTmp 輸入供登錄所產生之檔之陣列，於寫出之前加入，由呼叫端刪除
 * @returns {Promise} 回傳Promise，resolve回傳{fpInHtml,fpInTemp,keep,authors}，keep為還原欄位所需之資料，不須還原者為null，authors為模板之readAuthors結果，讀不出者其creator為null；副本無法寫出時reject錯誤訊息字串
 */
async function prepInputs({ fpInHtml, fpInTemp }, fpsTmp) {
    let write = (fp, data, name) => {
        fpsTmp.push(fp)
        try {
            fs.writeFileSync(fp, data, { flag: 'wx' })
        }
        catch (err) {
            return Promise.reject(`can not create a temporary copy of ${name}: ${err.code}`)
        }
        return fp
    }

    let u8 = await tryOr(() => readBytes(fpInTemp), new Uint8Array())
    let authors = await tryOr(() => readAuthors(u8), { creator: null, isTracked: false })
    let r = await tryOr(() => lockFields(u8), { keep: null })
    let keep = r.keep
    if (keep !== null) {
        fpInTemp = await write(genTmpFilePath('docx', { prefix: 'wh2d_' }), r.u8, 'fpInTemp')
    }

    let mark = keep?.mark ?? genMark()
    let b = await tryOr(async () => markHtmlBuf(await retryBusy(() => fs.readFileSync(fpInHtml)), mark), null)
    if (b !== null) {
        keep = keep ?? { mark, keys: null }
        fpInHtml = await write(path.join(path.dirname(fpInHtml), `wh2d-${genID(10)}${path.extname(fpInHtml)}`), b, 'fpInHtml')
    }

    return { fpInHtml, fpInTemp, keep, authors }
}


/**
 * 處理轉檔器產出之docx：還原欄位，清除執行環境之使用者名稱
 *
 * @param {String} fp 輸入轉檔器產出之docx檔位置字串，會被改寫
 * @param {Object} prep 輸入prepInputs之結果
 * @param {Number} ms 輸入轉檔器啟動之時刻(Unix毫秒)
 * @returns {Promise} 回傳Promise，resolve回傳使用者名稱未能清除之原因字串，已清除者為空字串，reject回傳錯誤訊息字串
 */
async function finishDocx(fp, { keep, authors }, ms) {
    let reason = ''
    if (keep !== null || authors.isTracked) {
        try {
            let size = fs.statSync(fp).size
            if (size > maxBytesRead) {
                throw new Error(`docx is too large to be read into memory in one piece (${size} bytes, over the limit of ${maxBytesRead} bytes = 2 GiB)`)
            }
            let u8Ori = await readBytes(fp)
            let u8 = keep === null ? u8Ori : unlockFields(u8Ori, keep)
            u8 = authors.isTracked ? dropRevAuthors(u8, ms) : u8
            if (u8 !== u8Ori) {
                await retryBusy(() => fs.writeFileSync(fp, u8))
            }
        }
        catch (err) {
            if (keep !== null) {
                return Promise.reject(`can not restore the fields: ${err.syscall === undefined ? err.message : err.code}`) //讀寫檔案之錯誤, 其訊息含路徑
            }
            reason = 'revisions'
        }
    }
    try {
        await retryBusy(() => clearAuthors(fp, authors.creator))
    }
    catch (err) {
        if (err.syscall !== undefined) {
            return Promise.reject('can not write fpOutDocx')
        }
        reason = 'properties' //不是docx者(如Word依組織設定加密者)照原樣交付
    }
    return reason
}


export { prepInputs, finishDocx }
