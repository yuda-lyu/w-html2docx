import { zipSync, strToU8 } from 'fflate'
import isstr from 'wsemi/src/isstr.mjs'


//docxXml: docx內各檔之讀寫共用工具, 供docxFields、docxAuthors與下游套件使用


//encs: 起首兩個位元組(BOM, 或沒有BOM時之'<')所對應之編碼, 其餘為UTF-8
let encs = { '255,254': 'utf-16le', '60,0': 'utf-16le', '254,255': 'utf-16be', '0,60': 'utf-16be' }


/**
 * 將docx內之XML部件由位元組轉為文字
 *
 * 編碼限UTF-8與UTF-16(OPC之規定)；宣告為其他編碼、不合法之位元組、含NUL或DTD者拋錯。
 *
 * @param {Uint8Array} u8 輸入部件內容
 * @param {String} name 輸入錯誤訊息用之名稱字串，如'a relationships part'
 * @returns {String} 回傳文字字串，不含BOM
 */
function decodeXml(u8, name) {
    let s = new TextDecoder(encs[`${u8[0]},${u8[1]}`] || 'utf-8', { fatal: true }).decode(u8)
    let m = s.match(/^<\?xml\s[^>]*?\sencoding\s*=\s*["']([^"']*)["']/)
    if ((m !== null && !/^utf-(?:8|16)$/i.test(m[1])) || s.includes(String.fromCharCode(0))) {
        throw new Error(`unsupported encoding of ${name}`)
    }
    if (/<!DOCTYPE/i.test(s)) {
        throw new Error(`${name} must not have a DTD`)
    }
    return s
}


/**
 * 還原XML文字之實體
 *
 * @param {String} s 輸入XML文字字串
 * @returns {String} 回傳還原後字串
 */
function unesc(s) {
    return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, '\'').replace(/&amp;/g, '&')
}


/**
 * 取檔案於docx內之名稱供比對：反斜線視為斜線，還原百分號編碼，不分大小寫
 *
 * @param {String} name 輸入檔案於docx內之名稱字串
 * @returns {String} 回傳比對用之名稱字串
 */
function nameOf(name) {
    try {
        name = decodeURIComponent(name)
    }
    catch (err) {
        //不是百分號編碼, 照用原名
    }
    return name.replace(/\\/g, '/').toLowerCase()
}


/**
 * 依各段改寫文字
 *
 * @param {String} text 輸入文字字串
 * @param {Array} edits 輸入各段改寫{i,j,s}陣列，i至j換成s(未給為移除)，各段不得重疊，次序不拘
 * @returns {String} 回傳改寫後字串，沒有改寫者為原字串
 */
function editText(text, edits) {
    let out = ''
    let p = 0
    for (let { i, j, s = '' } of edits.sort((a, b) => a.i - b.i || a.j - b.j)) {
        out += text.slice(p, i) + s
        p = j
    }
    return out + text.slice(p)
}


/**
 * 以unzipSync之結果寫出docx，可取代部分檔案之內容
 *
 * 檔案順序沿用原docx；圖檔已壓縮故不再壓，其餘以壓縮等級6寫出。
 *
 * @param {Object} z 輸入fflate之unzipSync回傳物件
 * @param {Object} [parts={}] 輸入欲取代之檔案物件，鍵為檔名、值為文字內容
 * @returns {Uint8Array} 回傳docx內容
 */
function writeDocx(z, parts = {}) {
    let out = {}
    for (let [k, v] of Object.entries(z)) {
        let d = isstr(parts[k]) ? strToU8(parts[k]) : v
        out[k] = /^word\/media\//.test(k) ? [d, { level: 0 }] : d
    }
    return zipSync(out, { level: 6 })
}


export { decodeXml, unesc, nameOf, editText, writeDocx }
