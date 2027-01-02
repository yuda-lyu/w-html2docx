import fs from 'fs'
import { unzipSync, zipSync, inflateSync, strToU8 } from 'fflate'
import { decodeXml, writeDocx } from './docxXml.mjs'


//docxAuthors: 清除Word存檔時寫入docx之執行環境之使用者名稱(規則帳本 R-AUTHOR-01、02)
//why: Word另存時把執行者之名稱寫成最後修改者, 模板沒有作者者亦寫成作者, 模板開啟追蹤修訂者另寫成各筆修訂之作者


//isCore: 是否為摘要資訊(作者、最後修改者等)之部件
let isCore = (name) => /^docProps\/core\.xml$|\.psmdcp$/i.test(name)


//reCreator, reLast: 摘要資訊內之作者與最後修改者, 依序為開始標籤、內容(未還原實體)
let reOf = (name) => new RegExp(`(<(?:[\\w.-]+:)?${name}(?:\\s[^>]*)?>)([^<]*)(?=</)`)
let reCreator = reOf('creator')
let reLast = reOf('lastModifiedBy')
let valueOf = (xml, re) => xml.match(re)?.[2] ?? ''


//reRev: 修訂之作者與時刻, Word寫出之次序固定
let reRev = /( w:author=")([^"]*)("(?: [^<>]*?)? w:date=")([^"]*)/g


/**
 * 取docx之作者與是否開啟追蹤修訂
 *
 * @param {Uint8Array} u8 輸入docx檔之內容，不是docx者拋錯
 * @returns {Object} 回傳{creator,isTracked}，creator為作者字串(未還原實體)，沒有者為空字串，isTracked為是否開啟追蹤修訂布林值
 */
function readAuthors(u8) {
    let z = unzipSync(u8, { filter: (f) => isCore(f.name) || f.name === 'word/settings.xml' })
    let r = { creator: '', isTracked: false }
    for (let [name, v] of Object.entries(z)) {
        let xml = decodeXml(v, 'an XML part')
        if (isCore(name)) {
            r.creator = valueOf(xml, reCreator).trim()
        }
        else {
            r.isTracked = /<(?:[\w.-]+:)?trackRevisions[\s/>]/.test(xml)
        }
    }
    return r
}


/**
 * 清除docx內由本次Word處理所記之修訂之作者
 *
 * 作者同最後修改者，且時刻不早於ms所在之分鐘者，視為本次所記，其作者改為空字串；其餘修訂不動。此作者不再有修訂者，一併自人員清單(word/people.xml)移除。
 *
 * @param {Uint8Array} u8 輸入Word剛存檔之docx之內容
 * @param {Number} ms 輸入Word開始處理之時刻(Unix毫秒)
 * @returns {Uint8Array} 回傳處理後之內容，沒有此類修訂者為原內容
 */
function dropRevAuthors(u8, ms) {
    let z = unzipSync(u8)
    let core = Object.keys(z).find(isCore)
    let user = core === undefined ? '' : valueOf(decodeXml(z[core], 'an XML part'), reLast)
    if (user === '') {
        return u8
    }
    let since = `${new Date(ms - new Date(ms).getTimezoneOffset() * 60000).toISOString().slice(0, 16)}:00Z` //Word以當地時間記至分鐘而標為Z
    let news = {}
    let isLeft = false
    for (let name of Object.keys(z).filter((k) => /^word\/.*\.xml$/i.test(k) && k !== 'word/people.xml')) {
        let xml = decodeXml(z[name], 'an XML part')
        let r = xml.replace(reRev, (m, a, author, b, date) => (author === user && date >= since ? `${a}${b}${date}` : m))
        if (r !== xml) {
            news[name] = r
        }
        isLeft = isLeft || r.includes(`:author="${user}"`)
    }
    if (Object.keys(news).length === 0) {
        return u8
    }
    if (!isLeft && z['word/people.xml'] !== undefined) {
        news['word/people.xml'] = decodeXml(z['word/people.xml'], 'an XML part')
            .replace(/<w15:person w15:author="([^"]*)"(?:\/>|>[\s\S]*?<\/w15:person>)/g, (m, author) => (author === user ? '' : m))
    }
    return writeDocx(z, news)
}


//readAt: 讀檔案之i至j
function readAt(fd, i, j) {
    let b = Buffer.alloc(j - i)
    for (let n = 0; n < b.length;) {
        let k = fs.readSync(fd, b, n, b.length - n, i + n)
        if (k === 0) {
            throw new Error('unexpected end of the docx')
        }
        n += k
    }
    return b
}


//planCore: 改寫摘要資訊, 回傳自其位置起之新檔尾{ i, tail }; 沒有該部件或內容不變者為null; 不是docx、含zip64者拋錯
//  只重寫檔尾: 其前之內容不動, 其後之各檔原樣搬移, 故其餘部件之壓縮後位元組亦不變, 且不必讀入圖片
function planCore(fd, fun) {
    let size = fs.fstatSync(fd).size
    let iEnd = Math.max(0, size - 65557) //結尾記錄22位元組與至多65535位元組之註解
    let end = readAt(fd, iEnd, size)
    let k = end.lastIndexOf(Buffer.from('504b0506', 'hex'))
    if (k < 0 || k + 22 > end.length || end.readUInt32LE(k + 16) === 0xFFFFFFFF) {
        throw new Error('invalid zip data')
    }
    iEnd += k
    let iDir = end.readUInt32LE(k + 16)
    let jDir = iDir + end.readUInt32LE(k + 12)
    if (jDir > iEnd) {
        throw new Error('invalid zip data')
    }
    let dir = readAt(fd, iDir, jDir)
    let items = []
    for (let p = 0; p + 46 <= dir.length;) {
        let n = dir.readUInt16LE(p + 28)
        let q = p + 46 + n + dir.readUInt16LE(p + 30) + dir.readUInt16LE(p + 32)
        items.push({ b: dir.subarray(p, q), name: dir.toString('utf8', p + 46, p + 46 + n), at: dir.readUInt32LE(p + 42) })
        p = q
    }
    let core = items.find((v) => isCore(v.name))
    if (core === undefined) {
        return null
    }
    let i = core.at
    let old = readAt(fd, i, size)
    let data = old.subarray(30 + old.readUInt16LE(26) + old.readUInt16LE(28))
    let u8 = data.subarray(0, core.b.readUInt32LE(20))
    let xml = decodeXml(core.b.readUInt16LE(10) === 0 ? u8 : inflateSync(u8), 'the core properties')
    let xmlNew = fun(xml)
    if (xmlNew === xml) {
        return null
    }
    let one = Buffer.from(zipSync({ [core.name]: strToU8(xmlNew) }, { mtime: new Date(1980, 0, 1) })) //只含該檔之zip, 取其檔頭、內容與目錄項
    let iOne = one.readUInt32LE(one.length - 6)
    let next = Math.min(iDir, ...items.map((v) => v.at).filter((v) => v > i))
    let d = iOne - (next - i)
    let dirNew = items.map((v) => {
        let b = Buffer.from(v === core ? one.subarray(iOne, one.length - 22) : v.b)
        b.writeUInt32LE(v.at > i ? v.at + d : v.at, 42)
        return b
    })
    let tail = Buffer.concat([one.subarray(0, iOne), old.subarray(next - i, iDir - i), ...dirNew, old.subarray(jDir - i)])
    let iRec = tail.length - (size - iEnd)
    tail.writeUInt32LE(dirNew.reduce((n, b) => n + b.length, 0), iRec + 12)
    tail.writeUInt32LE(iDir + d, iRec + 16)
    return { i, tail }
}


/**
 * 清除docx之最後修改者，並使作者維持為模板自帶者
 *
 * 就地改寫檔案，只改摘要資訊(docProps/core.xml)，其餘部件之位元組不變。不是docx者拋錯而檔案不變；讀寫檔案失敗者拋出該錯誤(帶syscall)，寫入中途失敗者檔案不完整，故須以暫存檔呼叫。
 *
 * @param {String} fp 輸入docx檔位置字串，會被改寫
 * @param {String|null} creator 輸入模板自帶之作者字串，為空字串者清空作者，為null(讀不出)者於作者與最後修改者相同時清空，其餘作者不動
 */
function clearAuthors(fp, creator) {
    let fd = fs.openSync(fp, 'r+')
    try {
        let r = planCore(fd, (xml) => {
            let isHost = creator === null ? valueOf(xml, reCreator) === valueOf(xml, reLast) : creator === ''
            let x = xml.replace(reLast, '$1')
            return isHost ? x.replace(reCreator, '$1') : x
        })
        if (r === null) {
            return
        }
        for (let n = 0; n < r.tail.length;) {
            n += fs.writeSync(fd, r.tail, n, r.tail.length - n, r.i + n)
        }
        fs.ftruncateSync(fd, r.i + r.tail.length)
    }
    finally {
        fs.closeSync(fd)
    }
}


export { readAuthors, dropRevAuthors, clearAuthors }
