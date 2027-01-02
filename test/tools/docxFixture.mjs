import fs from 'fs'
import path from 'path'
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate'


//docxFixture: 以套件內建模板為底合成docx, 並讀取docx內之檔案與欄位, 供欄位與作者之測試


let fpBase = path.resolve('./src/tmp.docx')
let esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
let unesc = (s) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, '\'').replace(/&amp;/g, '&')


//readU8: 讀檔為Uint8Array; readPart: 取docx內之檔案文字, 沒有該檔者為null
let readU8 = (fp) => new Uint8Array(fs.readFileSync(fp))
let readPart = (u8, name) => {
    let v = unzipSync(u8)[name]
    return v === undefined ? null : strFromU8(v)
}


//editDocx: 以edits{ 檔名: 改寫函數(原文字)或新文字, 為null者移除該檔 }改寫docx
function editDocx(u8, edits) {
    let z = unzipSync(u8)
    for (let [name, v] of Object.entries(edits)) {
        if (v === null) {
            delete z[name]
        }
        else {
            z[name] = strToU8(typeof v === 'function' ? v(strFromU8(z[name])) : v)
        }
    }
    return zipSync(z)
}


//buildDocx: 於內建模板之本文開頭加入bodyXml; edits同editDocx
let buildDocx = (bodyXml = '', edits = {}) => editDocx(readU8(fpBase), { 'word/document.xml': (s) => s.replace('<w:body>', () => `<w:body>${bodyXml}`), ...edits })


//setAuthors: 供edits之core.xml用: 設定作者與最後修改者
let setAuthors = (creator, last) => (s) => s.replace(/(<dc:creator>)[^<]*/, () => `<dc:creator>${creator}`).replace(/(<cp:lastModifiedBy>)[^<]*/, () => `<cp:lastModifiedBy>${last}`)


//authorsOf: 取docx之[作者, 最後修改者], 沒有者為null
function authorsOf(u8) {
    let s = readPart(u8, 'docProps/core.xml') ?? ''
    return [/<dc:creator>([^<]*)</, /<cp:lastModifiedBy>([^<]*)</].map((re) => s.match(re)?.[1] ?? null)
}


//diffParts: 比對兩份docx內各檔之名稱、次序與內容, 回傳內容不同者之名稱, 名稱或次序不同者為['order']
function diffParts(a, b) {
    let [x, y] = [unzipSync(a), unzipSync(b)]
    let ks = Object.keys(x)
    if (JSON.stringify(ks) !== JSON.stringify(Object.keys(y))) {
        return ['order']
    }
    return ks.filter((k) => !Buffer.from(x[k]).equals(Buffer.from(y[k])))
}


//field: 產一個欄位(code 為欄位代碼, text 為其結果文字); para: 段落
let field = (code, text) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${esc(code)} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t xml:space="preserve">${esc(text)}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`
let para = (inner) => `<w:p>${inner}</w:p>`


//listFields: 依結束之順序列出部件內之欄位 {code,text}; 欄位代碼與結果文字可分散於多段文字, 內層欄位之結果文字亦計入外層所在之處(代碼或結果)
function listFields(xml) {
    let out = []
    let stack = []
    let add = (s) => {
        for (let f of stack) {
            f[f.sep ? 'text' : 'code'] += s
        }
    }
    for (let m of xml.matchAll(/<w:fldChar\b[^>]*w:fldCharType="(\w+)"|<w:(instrText|t)(?: [^>]*)?>([^<]*)<|<w:fldSimple\b[^>]*w:instr="([^"]*)"|<\/w:fldSimple>/g)) {
        if (m[1] === 'begin') {
            stack.push({ code: '', text: '', sep: false })
        }
        else if (m[1] === 'separate') {
            stack[stack.length - 1].sep = true
        }
        else if (m[1] === 'end' || m[0] === '</w:fldSimple>') {
            let f = stack.pop()
            out.push({ code: f.code.trim(), text: f.text })
        }
        else if (m[4] !== undefined) {
            stack.push({ code: unesc(m[4]), text: '', sep: true })
        }
        else if (m[2] === 'instrText' && !stack[stack.length - 1].sep) {
            stack[stack.length - 1].code += unesc(m[3])
        }
        else {
            add(unesc(m[3]))
        }
    }
    return out
}


export { readU8, readPart, editDocx, buildDocx, setAuthors, authorsOf, diffParts, field, para, listFields }
