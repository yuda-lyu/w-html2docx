import { kindOf } from './docxFields.mjs'
import { editText } from './docxXml.mjs'


//htmlFields: 交給Word之html內, 於不可更新之欄位(docxFields之kindOf)之代碼前加記號, 使Word匯入時不當成任何一種欄位(規則帳本 R-FIELD-02)
//why: html可經style宣告欄位(mso-element、mso-field-code), 其中有些於匯入時即更新, 待產出docx後才處理已來不及
//  記號由docxFields之unlockFields自docx移除, 欄位仍在
//  html一律以「一個字元對應原檔之一個位元組或一個UTF-16單位」之字串處理, 只插入或取代ASCII字元, 故其餘內容原樣寫回


//unescHtml: 還原字元參照, 每個參照還原為一個字元; 只還原Word會還原者(五種具名者, 與可省略分號之數值者)
let refs = { lt: '<', gt: '>', quot: '"', nbsp: String.fromCharCode(160), amp: '&' }
let reRef = /&(?:#(?:x([0-9a-f]+)|([0-9]+));?|(lt|gt|quot|nbsp|amp);)/gi
let unescHtml = (s) => s.replace(reRef, (m, h, d, name) => {
    let n = h !== undefined ? parseInt(h, 16) : Number(d)
    return refs[name?.toLowerCase()] ?? (n <= 0xFFFF ? String.fromCharCode(n) : '?')
})


//reChar: 一個字元或一個字元參照
let reChar = new RegExp(`${reRef.source}|[\\s\\S]`, 'gi')


//plain: 去除註解、還原跳脫後之小寫CSS, 並去除空白與控制字元, 供比對屬性名稱
let plain = (css) => css.replace(/\/\*[\s\S]*?(?:\*\/|$)/g, '')
    .replace(/\\([0-9A-Fa-f]{1,6})\s?/g, (m, h) => String.fromCharCode(parseInt(h, 16)))
    .replace(/[\s\\\p{Cc}\p{Cf}]/gu, '')
    .toLowerCase()


//reField: 是否提及欄位宣告(經plain處理者)
let reField = /mso-element.*field|mso-field-code/


//reQuoted: CSS之字串與註解, 其內之分號不分隔宣告
let reQuoted = /"(?:[^"\\]|\\[\s\S])*"|'(?:[^'\\]|\\[\s\S])*'|\/\*[\s\S]*?\*\//


//splitDecls: 將CSS依分號分成各宣告{ i, s }; 引號或註解沒有結尾者無法確定而回傳null
function splitDecls(css) {
    if (/["']|\/\*/.test(css.replace(new RegExp(reQuoted, 'g'), ''))) {
        return null
    }
    return [...css.matchAll(new RegExp(`(?:${reQuoted.source}|[^;])+`, 'g'))].map((m) => ({ i: m.index, s: m[0] }))
}


//readCss: 判讀一個style屬性內之欄位宣告, 回傳{ type, drops, marks }: type為'begin'、'separator'、'end'或''(無標記), drops為該標記之範圍, marks為mso-field-code之代碼起點中須加記號者
//  寫法無法確定者(如引號沒有結尾、值內另有欄位宣告之字樣、多個標記)回傳null, 由呼叫端捨棄整個屬性值
function readCss(css) {
    let r = { type: '', drops: [], marks: [] }
    let decls = splitDecls(css)
    if (decls === null) {
        return null
    }
    for (let { i, s } of decls) {
        let t = plain(s)
        let m = t.match(/^mso-element:field-(begin|separator|end)$/)
        if (m !== null) {
            if (r.type !== '') {
                return null
            }
            r.type = m[1]
            r.drops.push({ i, j: i + s.length + 1 }) //含其後之分號
            continue
        }
        let c = s.match(/^(\s*mso-field-code\s*:\s*["']?)([\s\S]*)$/i)
        if (reField.test(c === null ? t : plain(c[2]))) {
            return null
        }
        if (c !== null && kindOf({ parts: [{ s: c[2].replaceAll('\\', refs.nbsp), isCode: true }], end: 0 }) !== 'free') { //跳脫字元視為讀不出
            r.marks.push(i + c[1].length)
        }
    }
    return r
}


//isSp: 是否為標籤內之空白; 不用\s, 因其含U+00A0, 而該值可為其他編碼之文字之一個位元組
//skip: 自i起略過合於fun之字元, 回傳其後之位置; 不用正則, 因屬性值可為數十MB之data:網址
let isSp = (c) => c === 32 || c === 9 || c === 10 || c === 12 || c === 13
let skip = (s, i, fun) => {
    while (i < s.length && fun(s.charCodeAt(i))) {
        i++
    }
    return i
}


//rawTags: 內容不解讀為標籤之元素
let rawTags = new Set(['script', 'style', 'title', 'textarea'])


//scanTags: 依序讀取各開始標籤, 以onTag(tag)通知, 回傳false者停止; 切分方式同Word匯入時(引號只於等號後才算, 註解至'-->'為止, 條件註解之內容視為一般內容)
//  tag為{ name, at, end, attrs, isEmpty, raw }: at至end為標籤(緊接其結束標籤者含之, 此時isEmpty為true), attrs為有值之各屬性{ name, i, j, isQuoted }, raw為rawTags之內容範圍, 其餘為null
function scanTags(html, onTag) {
    let noEnds = new Set() //其後已沒有結束標籤者, 不重複查找
    let i = 0
    for (;;) {
        let at = html.indexOf('<', i)
        if (at < 0) {
            return
        }
        if (html.startsWith('<!--', at) && html.slice(at + 4, at + 7).toLowerCase() !== '[if') {
            let e = html.indexOf('-->', at + 4)
            if (e < 0) {
                return
            }
            i = e + 3
            continue
        }
        i = skip(html, at + 1, (c) => !isSp(c) && c !== 62)
        let name = html.slice(at + 1, i).toLowerCase()
        if (!/^[a-z]/.test(name)) {
            i = at + 1
            continue
        }
        let attrs = []
        for (;;) {
            i = skip(html, i, isSp)
            if (i >= html.length) {
                return //標籤沒有結尾
            }
            if (html[i] === '>') {
                i++
                break
            }
            let k = i
            i = skip(html, i, (c) => !isSp(c) && c !== 61 && c !== 62)
            let attr = html.slice(k, i).toLowerCase()
            k = skip(html, i, isSp)
            if (html[k] !== '=') {
                continue
            }
            k = skip(html, k + 1, isSp)
            let isQuoted = html[k] === '"' || html[k] === '\''
            let j = isQuoted ? html.indexOf(html[k], k + 1) : skip(html, k, (c) => !isSp(c) && c !== 62)
            if (j < 0) {
                return
            }
            attrs.push({ name: attr, i: isQuoted ? k + 1 : k, j, isQuoted })
            i = isQuoted ? j + 1 : j
        }
        let isEmpty = html.slice(i, i + name.length + 3).toLowerCase() === `</${name}>`
        let raw = null
        if (rawTags.has(name) && !noEnds.has(name)) {
            let re = new RegExp(`</${name}`, 'gi')
            re.lastIndex = i
            let e = re.exec(html)?.index
            if (e === undefined) {
                noEnds.add(name)
            }
            else {
                raw = { i, j: e }
            }
        }
        if (onTag({ name, at, end: i + (isEmpty ? name.length + 3 : 0), attrs, isEmpty, raw }) === false) {
            return
        }
        i = raw?.j ?? i
    }
}


//sheetEdits: 樣式表內之欄位宣告改為不認得之名稱; 樣式表無法得知套用於何處, 故不逐一判定
function sheetEdits(css, at) {
    return [...css.matchAll(/mso-(element|field-code)/gi)]
        .filter((m) => m[1].length > 7 || /^:?(?:field|$)/.test(plain(css.slice(m.index + m[0].length, m.index + 2000)))) //該段只有註解者無法確定, 一併改名
        .map((m) => ({ i: at + m.index, j: at + m.index, s: 'x-' }))
}


//flat: Word另存之html以spacerun標示空白, 還原為空白
let flat = (s) => s.replace(/<span\s+style\s*=\s*(["']?)mso-spacerun:\s*yes\1\s*>(?:\s|&nbsp;|\xC2\xA0)*<\/span>/gi, ' ')


//reTag, reAttr: 寫法無歧義之標籤與其屬性; namesPlain, rePropPlain: 不影響代碼文字之標籤與樣式, 只列經真Word量測者
//why: Word不把隱藏之文字當成代碼, 有隱藏者其名稱與所見不同
let reTag = /<(\/?)([a-z]+)((?:[ \t\r\n\f]+[a-z-]+[ \t\r\n\f]*=[ \t\r\n\f]*(?:"[^"<>]*"|'[^'<>]*'|[^ \t\r\n\f"'<>=]+))*)[ \t\r\n\f]*>/gi
let reAttr = /([a-z-]+)[ \t\r\n\f]*=[ \t\r\n\f]*(?:"([^"]*)"|'([^']*)'|([^ \t\r\n\f"']+))/gi
let namesPlain = new Set(['span', 'b', 'i', 'u', 's', 'sub', 'sup'])
let rePropPlain = /^(?:(?:mso-(?:(?:ascii|hansi|ansi|bidi|fareast)-)?)?(?:font-(?:family|size|weight|style|width|kerning)|language|theme-font|themecolor|highlight|no-proof|bookmark|text-raise)|color|background|letter-spacing|text-decoration|text-underline|layout-grid-mode|position|top|border|padding|)$/


//isPlainCss, isPlainTag: 樣式、開始標籤(reTag之結果)是否不影響代碼文字
let isPlainCss = (css) => splitDecls(css)?.every(({ s }) => rePropPlain.test(plain(s).split(':')[0])) === true
let isPlainTag = ([, , name, attrs]) => namesPlain.has(name.toLowerCase()) &&
    [...attrs.matchAll(reAttr)].every(([, k, a, b, c]) => /^lang$/i.test(k) || (/^style$/i.test(k) && isPlainCss(unescHtml(a ?? b ?? c))))


//isPlainSheet: 樣式表是否未以元素名稱(如span)設定rePropPlain以外之樣式; 各選取器只看其最後一段, 為類別或其他元素者與namesPlain無關
function isPlainSheet(css) {
    let parts = css.replace(/\/\*[\s\S]*?(?:\*\/|$)|<!--|-->/g, '').split('{')
    return parts.slice(1).every((v, i) => {
        let sels = parts[i].split('}').at(-1).split(',').map((s) => s.trim().split(/[\s>+~]+/).at(-1))
        return isPlainCss(v.split('}')[0]) || !sels.some((s) => s.includes('\\') || /^(?:span|b|i|u|s|sub|sup)?(?![\w.#@-])/i.test(s))
    })
}


//leadTags: 緊接於位置i之前且不影響代碼文字之各開始標籤之名稱, 由外而內
function leadTags(html, i, isPlain) {
    let names = []
    for (;;) {
        let at = html.lastIndexOf('<', i - 1)
        let [m] = at < 0 ? [] : html.slice(at, i).matchAll(reTag)
        if (m === undefined || m[0].length !== i - at || m[1] === '/' || !isPlain(m)) {
            return names
        }
        names.unshift(m[2].toLowerCase())
        i = at
    }
}


//readCode: 判讀代碼區內之一段內容, 回傳{ s, n, isOdd, isMixed }: s為去除標籤之文字, n為有文字之段數, isOdd為含無法判讀之標籤, isMixed為含可能使部分文字隱藏之標籤
//  names為已知不影響文字而未結束之標籤, 就地更新; 結束標籤不屬於其最內層者, 無法確定所結束者為何, 視為isMixed
function readCode(text, names, isPlain) {
    let r = { s: '', n: 0, isOdd: false, isMixed: false }
    let add = (s) => {
        r.s += s
        r.n += /[^ \t\r\n\f]/.test(s) ? 1 : 0
        r.isOdd = r.isOdd || s.includes('<')
    }
    let i = 0
    for (let m of text.matchAll(reTag)) {
        add(text.slice(i, m.index))
        i = m.index + m[0].length
        let name = m[2].toLowerCase()
        if (!namesPlain.has(name)) {
            r.isOdd = true
        }
        else if (m[1] === '' && isPlain(m)) {
            names.push(name)
        }
        else if (m[1] === '/' && names.at(-1) === name) {
            names.pop()
        }
        else {
            r.isMixed = true
            names.length = 0
        }
    }
    add(text.slice(i))
    return r
}


//judge: 依各標記組成欄位, 於不可更新者之起始標記標示isHeld; 起始至分隔(或結束)之間有無法判讀之標籤者視為讀不出
//  有可能使部分文字隱藏之標籤者亦同, 但其內只有一段文字且沒有其他欄位時, 隱藏與否必為一致, 不影響判定
function judge(html, tags, isPlain) {
    let opens = []
    let iDone = 0
    let nOdd = 0 //至今無法判讀之標籤與非空之標記之處數, 欄位之起始與分隔兩處之值不同者即其代碼區內有之
    let nMixed = 0 //至今可能使部分文字隱藏之標籤之處數, 用法同nOdd
    let names = []
    for (let t of tags) {
        let top = opens.at(-1)
        let isCode = opens.some((f) => f.inCode)
        if (isCode) {
            let r = readCode(flat(html.slice(iDone, t.at)), names, isPlain)
            nOdd += r.isOdd ? 1 : 0
            nMixed += r.isMixed ? 1 : 0
            if (top.inCode) {
                top.n += r.n
                top.parts.push({ s: unescHtml(r.s), isCode: true })
            }
        }
        nOdd += !t.isEmpty || t.type === '' ? 1 : 0
        if (t.type === 'begin') {
            top?.parts.push({}) //其他欄位之代碼內
            names = isCode ? names : leadTags(html, t.at, isPlain)
            opens.push({ tag: t, parts: [], inCode: true, end: null, n: 0, nOdd: t.isEmpty ? nOdd : -1, nMixed })
            t.isHeld = true //沒有結束者亦為讀不出
        }
        else if (t.type !== '' && top !== undefined) {
            if (top.inCode) {
                let isOne = top.n <= 1 && top.parts.every((p) => p.isCode)
                top.isOdd = top.nOdd !== nOdd || (top.nMixed !== nMixed && !isOne)
            }
            top.inCode = false
            if (t.type === 'end') {
                opens.pop()
                top.end = t.at
                top.tag.isHeld = top.isOdd || kindOf(top) !== 'free'
            }
        }
        iDone = t.end
    }
}


/**
 * 於html內不可更新之欄位之代碼前加記號
 *
 * 辨認style屬性之mso-element(field-begin、field-separator、field-end)與mso-field-code，不分大小寫，屬性值以雙引號、單引號包住或無引號皆可，含註解、跳脫字元與字元參照之寫法亦辨認；寫法無法確定者移除該屬性值。樣式表(style元素)內之欄位宣告改為不認得之名稱。可更新之欄位與其餘內容不變。
 *
 * @param {String} html 輸入html字串
 * @param {String} mark 輸入記號字串，須為英文字母與數字
 * @param {String} [view=html] 輸入供判讀之html字串，長度須與html相同，用於須遮蔽部分文字者，預設html
 * @returns {String} 回傳改寫後之html字串，沒有不可更新之欄位者為原字串
 * @example
 *
 * let f = (code) => `<span style="mso-element:field-begin"></span> ${code} <span style="mso-element:field-end"></span>`
 * console.log(markHtmlFields(f('PAGE'), 'W1') === f('PAGE'))
 * // => true
 *
 * console.log(markHtmlFields(f('AUTHOR'), 'W1'))
 * // => '<span style="mso-element:field-begin"></span>W1 <span style=""></span> AUTHOR <span style="mso-element:field-end"></span>'
 *
 */
function markHtmlFields(html, mark, view = html) {
    let edits = []
    let tags = []
    let sheets = []
    scanTags(view, ({ name, at, end, attrs, isEmpty, raw }) => {
        if (name === 'style' && raw !== null) {
            sheets.push(view.slice(raw.i, raw.j))
            edits.push(...sheetEdits(sheets.at(-1), raw.i))
        }
        let a = attrs.findLast((v) => v.name === 'style') //重複者以最後一個為準, 同Word
        if (a === undefined) {
            return
        }
        let s = view.slice(a.i, a.j)
        if (!/mso|[&\\]|\/\*/i.test(s) || !reField.test(plain(unescHtml(s)))) { //一般之屬性值不含欄位宣告, 先以前者判斷
            return
        }
        let raws = s.match(reChar)
        let css = readCss(unescHtml(s))
        tags.push({ at, end, isEmpty, a, raws, type: css?.type ?? '', css })
    })
    judge(view, tags, tags.length > 0 && sheets.every(isPlainSheet) ? isPlainTag : () => false)
    for (let { at, a, raws, css, isHeld } of tags) {
        if (isHeld) {
            edits.push({ i: at, j: at, s: `<span style="mso-element:field-begin"></span>${mark} ` })
        }
        let pos = (n) => raws.slice(0, n).join('').length //還原後之第n個字元於原文之位置
        let es = css === null ? [{ i: 0, j: raws.length }] : [...(isHeld ? css.drops : []), ...css.marks.map((i) => ({ i, j: i, s: a.isQuoted ? `${mark} ` : mark }))] //無引號之值內不可有空白
        for (let { i, j, s } of es) {
            let isAll = i === 0 && j >= raws.length
            edits.push({ i: a.i + pos(i), j: a.i + pos(j), s: isAll && !a.isQuoted ? '""' : s }) //無引號而沒有值者, 其後之屬性會被當成值
        }
    }
    return edits.length === 0 ? html : editText(html, edits)
}


//charsetOf: 取html內第一個meta所宣告之編碼, 沒有為空字串; Word以第一個為準
function charsetOf(html) {
    let r = ''
    scanTags(html, ({ name, attrs }) => {
        let vs = name === 'meta' ? attrs.map((a) => (a.name === 'charset' ? 'charset=' : '') + html.slice(a.i, a.j)) : []
        r = vs.join(' ').match(/charset\s*=\s*["']?([^\s"';]+)/i)?.[1].toLowerCase() ?? ''
        return r === ''
    })
    return r
}


//decodeUtf7: 將utf-7之位元組(每個位元組一個字元之字串)轉為文字
let decodeUtf7 = (s) => s.replace(/\+([A-Za-z0-9+/]*)-?/g, (m, b) => {
    let u = Buffer.from(b, 'base64')
    return b === '' ? '+' : u.subarray(0, u.length - u.length % 2).swap16().toString('utf16le')
})


//maskShift: 以移位序列切換文字集之編碼(iso-2022系列、hz), 其雙位元組文字以ASCII範圍之位元組表示, 判讀時須遮蔽
let esc = String.fromCharCode(27)
let [so, si] = [String.fromCharCode(14), String.fromCharCode(15)]
let reShift = {
    iso: new RegExp(`${esc}\\$[\\s\\S]*?(?=${esc}\\([BJ]|$)|${so}[^${si}]*`, 'g'),
    hz: /~\{[\s\S]*?(?:~\}|$)/g,
}
let maskShift = (s, kind) => s.replace(reShift[kind], (m) => 'x'.repeat(m.length))


/**
 * 於html檔之內容內，不可更新之欄位之代碼前加記號
 *
 * 不須得知編碼之名稱：有UTF-16之BOM者以其為單位處理，其餘逐位元組處理(UTF-8、Big5等與ASCII相容之編碼)，除插入與移除處外之位元組不變；宣告為utf-7者改寫時轉為帶BOM之UTF-8。沒有BOM之UTF-16與不含ASCII之編碼無法辨認，視為沒有欄位。
 *
 * @param {Buffer} buf 輸入html檔之內容
 * @param {String} mark 輸入記號字串，須為英文字母與數字
 * @returns {Buffer|null} 回傳改寫後之內容，沒有須加記號者為null
 */
function markHtmlBuf(buf, mark) {
    let run = (s, view) => {
        let r = markHtmlFields(s, mark, view)
        return r === s ? null : r
    }
    let bom = buf.toString('latin1', 0, 2)
    if (bom === '\xFF\xFE' || bom === '\xFE\xFF') {
        let swap = (b) => (bom === '\xFE\xFF' ? Buffer.from(b).swap16() : b)
        let n = buf.length - buf.length % 2
        let r = run(swap(buf.subarray(0, n)).toString('utf16le'))
        return r === null ? null : Buffer.concat([swap(Buffer.from(r, 'utf16le')), buf.subarray(n)])
    }
    let s = buf.toString('latin1')
    let cs = !s.startsWith('\xEF\xBB\xBF') && /utf-?7|2022|hz/i.test(s) ? charsetOf(s) : '' //有BOM者Word不看宣告
    if (/utf-?7/.test(cs)) {
        let r = run(decodeUtf7(s))
        return r === null ? null : Buffer.from(`\uFEFF${r}`, 'utf8')
    }
    let kind = /2022/.test(cs) ? 'iso' : /hz/.test(cs) ? 'hz' : ''
    let r = run(s, kind === '' ? s : maskShift(s, kind))
    return r === null ? null : Buffer.from(r, 'latin1')
}


export { markHtmlBuf }
export default markHtmlFields
