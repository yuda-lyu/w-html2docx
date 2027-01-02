import assert from 'assert/strict'
import markHtmlFields, { markHtmlBuf } from '../src/htmlFields.mjs'


//規則帳本 R-FIELD-02: html以style宣告之欄位, 不可更新者於交給Word之前加記號, 可更新者與其餘內容不變
describe('htmlFields(html內之欄位宣告)', function() {

    let mark = 'W0123456789ab'
    let sp = (type, tail = '') => `<span style="mso-element:field-${type}${tail}"></span>`
    let field = (code, res = 'KEEP') => `${sp('begin')} ${code} ${res === null ? '' : `${sp('separator')}${res}`}${sp('end')}`
    let marked = `${sp('begin')}${mark} <span style=""></span>` //加記號後之起始
    let head = '<!DOCTYPE html><html><head><style>a > b { color: red }</style></head><body><p style="color:red">前'
    let tail = '後</p></body></html>'
    let doc = (x) => `${head}${x}${tail}`
    let conv = (x) => {
        let h = markHtmlFields(doc(x), mark)
        assert.equal(h.startsWith(head) && h.endsWith(tail), true, h) //其外之內容不變
        return h.slice(head.length, -tail.length)
    }

    it('可更新之欄位不變; 不可更新者(讀檔、連線、詢問、主機資料、不認得)之代碼前加記號', function() {
        for (let c of ['PAGE', 'page', 'DATE \\@ "yyyy"', 'SEQ 圖 \\* ARABIC', '= 1 + 2', 'INFO TITLE', 'HYPERLINK "https://x.com/?a=1&amp;b=2"', 'IF 1 &lt; 2 "Y" "N"']) {
            for (let res of ['KEEP', null, '<b>x</b>']) {
                assert.equal(conv(field(c, res)), field(c, res), c)
            }
        }
        for (let c of ['INCLUDEPICTURE "x"', 'fillin "x"', 'AUTHOR', 'PRIVATE', 'INFO AUTHOR', 'NOSUCHFIELD', '', '&nbsp;PAGE', 'P&amp;AGE']) {
            for (let res of ['KEEP', null]) {
                assert.equal(conv(field(c, res)), field(c, res).replace(sp('begin'), marked), c)
            }
        }
    })

    it('巢狀者各自判定; 同一文件內多個欄位各自處理', function() {
        let x = `${sp('begin')}IF 1 = 1 "${field('AUTHOR', 'a')}" "${field('PAGE', '1')}" ${sp('separator')}r${sp('end')}${field('ASK b')}${field('DATE')}`
        assert.equal(conv(x), `${sp('begin')}IF 1 = 1 "${field('AUTHOR', 'a').replace(sp('begin'), marked)}" "${field('PAGE', '1')}" ${sp('separator')}r${sp('end')}${field('ASK b').replace(sp('begin'), marked)}${field('DATE')}`)
        let y = `${sp('begin')}${field('QUOTE "PA"', 'PA')}GE${sp('end')}` //名稱由其他欄位組成
        assert.equal(conv(y), y.replace(sp('begin'), marked))
        let w = `${sp('begin')}${field('QUOTE "x"', 'x')}PAGE${sp('end')}` //名稱之前另有其他欄位
        assert.equal(conv(w), w.replace(sp('begin'), marked))
        let z = `${sp('begin')}AUTHOR ${sp('separator')}${field('PAGE', '1')}${field('AUTHOR', 'a')}${sp('end')}` //結果內之欄位
        assert.equal(conv(z), `${marked}AUTHOR ${sp('separator')}${field('PAGE', '1')}${field('AUTHOR', 'a').replace(sp('begin'), marked)}${sp('end')}`)
    })

    it('代碼區內有不明之標籤, 或標記不是空元素者, 視為讀不出而加記號', function() {
        for (let x of [
            `${sp('begin')}<em>PAGE</em>${sp('end')}`,
            `<em>${sp('begin')}PAGE </em>x${sp('separator')}1${sp('end')}`,
            `${sp('begin')}PAGE <!-- x -->${sp('separator')}1${sp('end')}`,
            `${sp('begin')}PAGE <br>${sp('end')}`,
            `${sp('begin')}IF 1 = 1 "${sp('begin')}PAGE${sp('separator')}<p>1</p>${sp('end')}"${sp('end')}`, //內層之結果為外層之代碼
            `${sp('begin')}PAGE`, //沒有結束
            `${sp('begin')}PAGE ${sp('separator')}1`,
        ]) {
            let r = conv(x)
            assert.equal(r.startsWith(x.startsWith('<em>') ? `<em>${marked}` : marked), true, x)
            assert.equal(r.replace(marked, sp('begin')), x, x)
        }
        assert.equal(conv(`<span style="mso-element:field-begin"> PAGE </span>x${sp('end')}`), `${sp('begin')}${mark} <span style=""> PAGE </span>x${sp('end')}`)
        assert.equal(conv(`${sp('begin')}PAGE<span style="mso-element:field-separator">x</span>1${sp('end')}`), `${marked}PAGE<span style="mso-element:field-separator">x</span>1${sp('end')}`)
        for (let x of [sp('end'), sp('separator'), `${sp('end')}${field('PAGE')}`]) { //沒有起始
            assert.equal(conv(x), x)
        }
    })

    it('宣告之寫法: 大小寫、空白、註解、跳脫字元、與其他宣告並列, 皆辨認; 其他宣告保留', function() {
        let begins = ['MSO-Element:Field-Begin', ' mso-element : field-begin ;', 'mso-element/**/:/* ; */field-begin', 'mso-ele/* x */ment:field-begin', 'mso-\\65lement:field-begin', 'mso-element:field\\-begin', 'mso-element:&nbsp;field-begin', 'mso-element:\nfield-begin']
        for (let b of begins) {
            assert.equal(conv(`<span style="${b}"></span>AUTHOR${sp('end')}`), `${marked}AUTHOR${sp('end')}`, b)
            let ok = `<span style="${b}"></span>PAGE${sp('end')}`
            assert.equal(conv(ok), ok, b)
        }
        assert.equal(conv(`<span class="a" style="color:red;mso-element:field-begin;font-family:&quot;a;b&quot;" lang="en"></span>AUTHOR${sp('end')}`), `${sp('begin')}${mark} <span class="a" style="color:red;font-family:&quot;a;b&quot;" lang="en"></span>AUTHOR${sp('end')}`)
        assert.equal(conv(`<b style="mso-element:field-begin"></b>AUTHOR${sp('end')}`), `${sp('begin')}${mark} <b style=""></b>AUTHOR${sp('end')}`) //不限元素
        assert.equal(conv(`${sp('begin', ';mso-field-lock:yes')}AUTHOR${sp('end')}`), `${sp('begin')}${mark} <span style="mso-field-lock:yes"></span>AUTHOR${sp('end')}`)
    })

    it('mso-field-code: 不可更新者之代碼前加記號, 可更新者不變', function() {
        let fc = (v) => `<span style="mso-field-code:${v}">x</span>`
        for (let v of ['&quot;PAGE&quot;', '&quot; DATE \\\\@ \\&quot;yyyy\\&quot;&quot;', '\'SEQ a;b\'', ' = 1', '&quot;IF 1 &lt; 2 a b&quot;']) {
            assert.equal(conv(fc(v)), fc(v), v)
        }
        for (let [v, exp] of [
            ['&quot;AUTHOR&quot;', `&quot;${mark} AUTHOR&quot;`],
            ['&quot; ASK b \\&quot;q;r\\&quot;&quot;', `&quot;${mark}  ASK b \\&quot;q;r\\&quot;&quot;`],
            [' \'LINK a\'', ` '${mark} LINK a'`],
            ['AUTHOR', `${mark} AUTHOR`],
            ['&quot;PAG\\45&quot;', `&quot;${mark} PAG\\45&quot;`], //跳脫字元視為讀不出
            ['&quot;PAGE\\*&quot;', `&quot;${mark} PAGE\\*&quot;`],
            ['&quot;ASK a&nbsp;&lt;b&gt; &amp;amp;&quot;', `&quot;${mark} ASK a&nbsp;&lt;b&gt; &amp;amp;&quot;`], //其餘字元參照之內容不變
        ]) {
            assert.equal(conv(fc(v)), fc(exp), v)
        }
        assert.equal(conv('<span style="color:red;MSO-FIELD-CODE:&quot;AUTHOR&quot;;x:y">x</span>'), `<span style="color:red;MSO-FIELD-CODE:&quot;${mark} AUTHOR&quot;;x:y">x</span>`)
    })

    it('寫法無法確定者移除該屬性值', function() {
        for (let v of [
            'mso-element:field-begin;mso-element:field-end',
            'mso-element:field-begin x',
            'x mso-element:field-begin',
            'mso-element:field-other',
            'font-family:&quot;mso-element:field-begin&quot;',
            'font-family:&quot;;mso-element:field-begin',
            'font-family:\';mso-element:field-end',
            'mso-element:field-begin;/* x',
            'mso-field-code:&quot;AUTHOR',
            'mso-field-code/**/:&quot;AUTHOR&quot;',
            'mso-\\66ield-code:&quot;AUTHOR&quot;',
            'mso-field-code:&quot;a mso-element:field-begin&quot;',
        ]) {
            assert.equal(conv(`<b style="color:red;${v}">x</b>`), '<b style="">x</b>', v)
        }
        let mk = (b, v) => `${b}PAGE<b style="${v}"></b> x${sp('separator')}1${sp('end')}` //於代碼區內者, 該欄位視為讀不出
        assert.equal(conv(mk(sp('begin'), 'mso-element:field-separator x')), mk(marked, ''))
    })

    it('文字、其他屬性值、註解與不解讀標籤之元素內之同形文字不變; 沒有欄位宣告者回傳原字串', function() {
        let bad = '<span style="mso-element:field-begin"></span>AUTHOR'
        let en = bad.replaceAll('<', '&lt;').replaceAll('>', '&gt;')
        let others = [
            `<code>${en}</code>`,
            `<b title="${bad.replaceAll('"', '&quot;')}">x</b>`,
            `<b title="a style='mso-element:field-begin' >" data-style="mso-element:field-begin">x</b>`,
            `<!-- ${bad} -->`,
            '<!---->',
            '<',
            `<script>${bad}</script>`,
            `<TITLE>${bad}</TITLE>`,
            `<script></b>${bad}</script>`,
            `<TITLE></b>${bad}</title>`,
            '<b style="mso-element:footnote">x</b>',
            '<b style="mso-elem: field">x</b>',
        ]
        for (let x of others) {
            assert.equal(conv(x), x, x)
            assert.equal(conv(`${x}${field('AUTHOR')}`), `${x}${field('AUTHOR').replace(sp('begin'), marked)}`, x) //其後之欄位照常處理
        }
        for (let h of ['', 'x', '<', '<p', '<p style="', '<p style="a:b">x</p>', `<!-- ${bad}`, '<p style="mso-element:field-begin', '<p title=">" style="mso-element:field-begin"', '<p title=">" style="mso-element:field-begin" x="']) {
            assert.equal(markHtmlFields(h, mark), h, h)
        }
    })

    it('標籤之寫法: 單引號、無引號、等號前後空白、屬性間無空白或換行、數值字元參照、重複之屬性取最後一個, 皆辨認', function() {
        let css = 'mso-element:field-begin'
        for (let [tag, out] of [
            [`<span style='${css}'>`, `<span style=''>`],
            [`<span style=${css}>`, `<span style="">`],
            [`<span style=${css} class=a>`, `<span style="" class=a>`], //移除後其後之屬性不成為值
            [`<span style=color:red;${css}>`, `<span style=color:red;>`],
            [`<span style = "${css}">`, `<span style = "">`],
            [`<span\r\n\tstyle="${css}"\n>`, `<span\r\n\tstyle=""\n>`],
            [`<span id="a"style="${css}">`, `<span id="a"style="">`],
            [`<span id=a/ style="${css}">`, `<span id=a/ style="">`],
            [`<span hidden style="${css}" x>`, `<span hidden style="" x>`],
            [`<span = style="${css}">`, `<span = style="${css}">`], //等號前沒有名稱者, 其後為值
            [`<span style="&#109;so-element:field-begin">`, `<span style="">`],
            [`<span style="&#x6D;so-element&#58field-begin">`, `<span style="">`],
            [`<span style="color:red" style="${css}">`, `<span style="color:red" style="">`],
            [`<span style="${css}" style="color:red">`, null],
            [`<span data-style="${css}">`, null],
        ]) {
            let isHeld = out !== null && out !== tag
            assert.equal(conv(`${tag}</span>AUTHOR${sp('end')}`), isHeld ? `${sp('begin')}${mark} ${out}</span>AUTHOR${sp('end')}` : `${tag}</span>AUTHOR${sp('end')}`, tag)
            assert.equal(conv(`${tag}</span>PAGE${sp('end')}`), `${tag}</span>PAGE${sp('end')}`, tag)
        }
        for (let [v, exp] of [
            [`style='mso-field-code:" AUTHOR "'`, `style='mso-field-code:"${mark}  AUTHOR "'`],
            [`style=mso-field-code:"AUTHOR"`, `style=mso-field-code:"${mark}AUTHOR"`], //無引號之值內不插入空白
            [`style=mso-field-code:"PAGE"`, `style=mso-field-code:"PAGE"`],
            [`style=x:mso-field-code id=b`, `style="" id=b`],
        ]) {
            assert.equal(conv(`<span ${v}>x</span>`), `<span ${exp}>x</span>`, v)
        }
    })

    it('引號只於等號後才算; 引號、註解沒有結尾者其後皆不是標籤; 註解至第一個-->為止; 條件註解之內容為一般內容', function() {
        let f = field('AUTHOR')
        let out = f.replace(sp('begin'), marked)
        for (let x of [`<a ">y</a>`, `<a title=x">y</a>`, `<a title='"'>`, `< span title="`, `<!-- a --!> " -->`, `<!-- <a title=" -->`, `<!---->`, `<!-->a-->`, `<?x "`, `<!x "`, `<br/>`]) {
            assert.equal(conv(`${x}${f}`), `${x}${out}`, x)
        }
        for (let x of [`<a title="x>${f.replaceAll('"', '')}`, `<a title='x>${f}`, `<!-- a ${f}`, `<!-->${f}`, `<!--->${f}`, `<!-- [if mso]>${f}`]) {
            assert.equal(markHtmlFields(x, mark), x, x)
        }
        for (let c of ['<!--[if supportFields]>', '<!--[IF gte mso 9]>', '<![if supportFields]>']) {
            assert.equal(conv(`${c}${f}<![endif]-->`), `${c}${out}<![endif]-->`, c)
        }
    })

    it('Word匯入時照常解讀之元素(noscript、xmp等)內者辨認; 沒有結束標籤之script等其後照常辨認', function() {
        let f = field('AUTHOR')
        let out = f.replace(sp('begin'), marked)
        for (let t of ['noscript', 'xmp', 'iframe', 'noframes', 'noembed', 'plaintext', 'svg']) {
            assert.equal(conv(`<${t}>${f}</${t}>`), `<${t}>${out}</${t}>`, t)
        }
        for (let t of ['script', 'title', 'textarea', 'style']) {
            assert.equal(markHtmlFields(`<${t}>a${f}`, mark), `<${t}>a${out}`, t)
            assert.equal(markHtmlFields(`<${t}>a</${t}>${f}<${t}>${f}`, mark), `<${t}>a</${t}>${out}<${t}>${out}`, t)
        }
    })

    //isHeld: 代碼區為c(其前緊接pre)之欄位是否加記號, 其餘內容須不變
    let isHeld = (c, { pre = '', sheet = '', end = sp('end') } = {}) => {
        let x = (b) => `${sheet}${pre}${b}${c}${sp('separator')}1${end}`
        let h = conv(x(sp('begin')))
        let r = h !== x(sp('begin'))
        assert.equal(h, x(r ? marked : sp('begin')), c)
        return r
    }

    it('Word另存之html: 代碼區內標示空白、語言與字型等而不影響文字之標籤不影響判定', function() {
        let space = '<span\nstyle=\'mso-spacerun:yes\'>&nbsp;</span>'
        let hide = '<span\nstyle=\'color:windowtext;display:none;mso-hide:screen\'>'
        let cjk = '<span\nstyle=\'font-family:"\xB7\x4C\xB3\x6E\xA5\xBF",sans-serif;mso-ascii-font-family:Calibri;\nmso-hansi-font-family:Calibri\'>'
        for (let [c, pre = ''] of [
            [`${space}TOC \\o &quot;1-3&quot; \\h `],
            ['<span lang=EN-US> PAGEREF _Toc1 \\h </span>'],
            ['<span lang="EN-US">PA</span><span>GE</span>'],
            [`${space.replace('&nbsp;', ' \xC2\xA0 ')}PAGE`],
            [`${space}SEQ </span>${cjk}\xB9\xCF</span><span lang=EN-US> \\* ARABIC${space}`, '<p><span\nlang=EN-US>'], //圖表編號: 標籤為中文者另有字型
            [`</span>${hide}${space}PAGEREF _Toc1 \\h ${space}</span>${hide}`, hide], //目錄之各項
            ['<span><b><I>PA</i></B>GE</span>'],
            ['<u>P</u><s>A</s><sub>G</sub><sup>E</sup>'],
            ['</b>PA</span>GE', '<span lang=x><b>'],
            ['<span lang=EN-US>IF </span>PAGE = 1 "a"'],
        ]) {
            assert.equal(isHeld(c, { pre }), false, c)
        }
        for (let k of ['font-family', 'font-size', 'font-weight', 'font-style', 'color', 'background', 'letter-spacing', 'text-decoration', 'text-underline', 'layout-grid-mode', 'position', 'top', 'border', 'padding',
            'mso-ascii-font-family', 'mso-hansi-font-family', 'mso-bidi-font-family', 'mso-fareast-font-family', 'mso-ascii-theme-font', 'mso-bidi-font-size', 'mso-bidi-font-weight', 'mso-bidi-font-style', 'mso-font-width', 'mso-font-kerning',
            'mso-ansi-language', 'mso-fareast-language', 'mso-bidi-language', 'mso-themecolor', 'mso-highlight', 'mso-no-proof', 'mso-bookmark', 'mso-text-raise']) {
            assert.equal(isHeld(`<span lang=x style="${k}:a;">PA</span>GE`), false, k)
        }
        assert.equal(isHeld(`${space}AUTHOR`), true)
        assert.equal(isHeld('<span lang=EN-US>ASK b</span>'), true)
        let h = `<b>${sp('begin')}PA</b>GE${sp('end')}` //所結束之標籤位於檔首
        assert.equal(markHtmlFields(h, mark), h)
    })

    //why: Word不把隱藏之文字當成代碼, 名稱為其餘文字所成
    it('代碼區內有可能使部分文字隱藏之標籤者視為讀不出; 文字只有一段且沒有其他欄位者, 隱藏與否必為一致, 仍可判定', function() {
        for (let [c, pre = ''] of [
            ['<span style="display:none">REF </span>PAGE'],
            ['<span style="color:red;mso-hide:all">REF </span>PAGE'],
            ['<span style="foo">REF </span>PAGE'],
            ['<span style="color:&quot;">REF </span>PAGE'],
            ['<span class=a>REF </span>PAGE'],
            ['<span lang=EN-US class=a>REF </span>PAGE'],
            ['<span style=\'mso-spacerun:yes\'>x</span>PAGE'],
            ['REF </span>INCLUDETEXT a'], //所結束者在代碼區之外
            ['REF </span></span>INCLUDETEXT a', '<span class=a><span lang=x>'],
            ['REF </span>INCLUDETEXT a', '<span class=a>'],
            ['REF </span>INCLUDETEXT a', '<span class=a><span lang=x></span>'],
            ['REF </span>INCLUDETEXT a', '<span class=a><span lang=x>b'],
            ['<b>REF </span>INCLUDETEXT a</b>'],
            ['<span class=a><b>REF </b></span></span>INCLUDETEXT a', '<span lang=x>'],
            [`<span class=a>IF </span>${field('PAGE', '1')}`],
            [`IF ${sp('begin')}<span class=a>PAGE</span>${sp('end')} </span>= 1`],
        ]) {
            assert.equal(isHeld(c, { pre }), true, c)
        }
        for (let c of ['<!--[if !mso]>REF <![endif]-->PAGE', '<i>REF </i><em>PAGE</em>', 'REF<br>a', '<a name=x>PAGE</a>', '<span lang=x title>PAGE</span>', '<span lang="<">PAGE</span>']) { //不明之標籤, 一段文字亦然
            assert.equal(isHeld(c), true, c)
        }
        for (let c of ['<span style="display:none">PAGE</span>', '<span class=a> PAGE </span> \n', '</span>PAGE<span class=a>']) {
            assert.equal(isHeld(c), false, c)
        }
        assert.equal(isHeld('<span class=a>INCLUDETEXT a</span>'), true)
    })

    it('樣式表以元素名稱設定一般樣式以外者: 代碼區內之該類標籤視為可能使文字隱藏', function() {
        let c = '<span lang=EN-US>REF </span>a'
        let sheet = (css) => `<style>${css}</style>`
        for (let css of ['span{display:none}', 'a, B:x {mso-hide:all}', '.a{color:red}\np span\n{display:none}', '.a>i{display:none', 's[lang]{x:y}', 'sp\\61n{display:none}', '@media print{u{display:none}}', '*{display:none}', '<!-- sub{display:none} -->', 'sup{color:"}']) {
            assert.equal(isHeld(c, { sheet: sheet(css) }), true, css)
            assert.equal(isHeld(c, { sheet: `${sheet('')}${sheet(css)}${sheet('p{x:y}')}` }), true, css)
            assert.equal(isHeld('<span lang=x>PAGE</span>', { sheet: sheet(css) }), false, css) //只有一段文字
            assert.equal(isHeld('REF a', { sheet: sheet(css) }), false, css)
        }
        for (let css of ['', 'span{color:red;font-size:9pt}', '.a{display:none}', 'span.a, span#b{display:none}', 'span p, a:link, strong, i-x{display:none}', '/* span{display:none} */p{x:y}', '@font-face\n{src:x}', '@page a{size:1}', '@list l0:level1\n\t{mso-level-text:o}', '{color:red}']) {
            assert.equal(isHeld(c, { sheet: sheet(css) }), false, css)
        }
    })

    it('樣式表內之欄位宣告改為不認得之名稱; 其餘樣式與其他名稱不變', function() {
        let st = (s) => `<STYLE type="text/css">${s}</style>`
        for (let [s, exp] of [
            ['.a{mso-element:field-begin}', '.a{x-mso-element:field-begin}'],
            ['<!-- .a{color:red;MSO-ELEMENT : Field-end} -->', '<!-- .a{color:red;x-MSO-ELEMENT : Field-end} -->'],
            ['.a{mso-element:/* ; } */field-begin}', '.a{x-mso-element:/* ; } */field-begin}'],
            ['.a{mso-element/**/:\n/**/field-separator}.b{mso-field-code:" X "}', '.a{x-mso-element/**/:\n/**/field-separator}.b{x-mso-field-code:" X "}'],
            [`.a{mso-element:/*${' '.repeat(3000)}*/field-begin}`, `.a{x-mso-element:/*${' '.repeat(3000)}*/field-begin}`],
            ['.a{mso-element:frame;mso-element-wrap:around;mso-element-anchor-horizontal:field}', '.a{mso-element:frame;mso-element-wrap:around;mso-element-anchor-horizontal:field}'],
            ['a > b{content:"<"}', 'a > b{content:"<"}'],
        ]) {
            assert.equal(conv(`${st(s)}${field('ASK a')}`), `${st(exp)}${field('ASK a').replace(sp('begin'), marked)}`, s.slice(0, 60))
        }
        assert.equal(conv('<p>.a{mso-element:field-begin}</p>'), '<p>.a{mso-element:field-begin}</p>') //樣式表外之文字不變
    })

    it('供判讀之字串: 位置依之, 改寫於原字串', function() {
        let h = `AB${field('ASK a')}`
        assert.equal(markHtmlFields(h, mark, `xx${h.slice(2)}`), `AB${field('ASK a').replace(sp('begin'), marked)}`)
        assert.equal(markHtmlFields(h, mark, 'x'.repeat(h.length)), h)
    })

    it('markHtmlBuf: 各編碼之檔, 除加記號處外之位元組不變; 沒有須加記號者為null', function() {
        let meta = (cs) => `<meta http-equiv=Content-Type content="text/html; charset=${cs}">`
        let f = field('AUTHOR', 'R')
        let out = f.replace(sp('begin'), marked)
        let lat = (s) => Buffer.from(s, 'latin1')
        let be = (s) => Buffer.from(s, 'utf16le').swap16()
        let le = (s) => Buffer.from(s, 'utf16le')
        //big5: 第二位元組含ASCII之反斜線、直線與英文字母; raw: 各種不合法或高位之位元組
        let big5 = Buffer.from([0xA5, 0x5C, 0xB3, 0x5C, 0xA4, 0x7C, 0xA6, 0x41, 0xA4, 0xA4])
        let raw = Buffer.from([0x80, 0x85, 0xA0, 0xAD, 0xC0, 0xFE, 0xFF, 0x00, 0x1A])
        let cat = (enc, pre, x, post) => Buffer.concat([pre, enc(x), post])
        for (let [name, enc, pre, post] of [
            ['utf-8', (s) => Buffer.from(s), Buffer.from(`${meta('utf-8')}中文 𠮷`), Buffer.from('後 𠮷')],
            ['utf-8 BOM', (s) => Buffer.from(s), Buffer.from('\uFEFF中文'), Buffer.from('後')],
            ['utf-8 BOM而另有宣告', (s) => Buffer.from(s), Buffer.from(`\uFEFF${meta('utf-7')}+ADw- 中`), Buffer.from('後')],
            ['big5', lat, Buffer.concat([lat(meta('big5')), big5]), Buffer.concat([big5, lat(`<p title=${big5.toString('latin1')}>`), big5])],
            ['沒有宣告', lat, raw, raw],
            ['utf-16le', le, le('\uFEFF中文\uD800'), Buffer.concat([le('後𠮷'), Buffer.from([0x41])])],
            ['utf-16be', be, be('\uFEFF中文'), be('後𠮷\uDC00')],
            ['先宣告其他編碼者不是utf-7', lat, lat(`${meta('utf-8')}${meta('utf-7')}+ADw-`), lat('+AD4-')],
        ]) {
            let buf = cat(enc, pre, f, post)
            let ori = Buffer.from(buf)
            let r = markHtmlBuf(buf, mark)
            assert.ok(r !== null && r.equals(cat(enc, pre, out, post)), name)
            assert.ok(buf.equals(ori), `${name}: the input is not changed`)
            assert.equal(markHtmlBuf(cat(enc, pre, field('PAGE', 'R'), post), mark), null, name)
        }
        for (let n of [0, 1, 2]) { //各種長度
            for (let enc of [le, be]) {
                let mk = (x) => enc(`\uFEFF${x}${'後'.repeat(n)}`)
                assert.ok(markHtmlBuf(mk(f), mark).equals(mk(out)), `${n}`)
            }
        }
        for (let b of ['', 'a', '\xFF', '\xFF\xFE', '\xFE\xFF', '\xFF\xFEa']) {
            assert.equal(markHtmlBuf(lat(b), mark), null)
        }
    })

    it('markHtmlBuf: 宣告為utf-7者改寫為帶BOM之UTF-8; iso-2022系列與hz之雙位元組文字不當成標籤', function() {
        let f = field('AUTHOR', 'R')
        let out = f.replace(sp('begin'), marked)
        let enc7 = (s) => s.replace(/\+/g, '+-').replace(/[<>"]|[^\0-\x7F]+/g, (m) => `+${Buffer.from(m, 'utf16le').swap16().toString('base64').replace(/=+$/, '')}-`)
        for (let m of ['<meta charset="utf-7">', `<META content='text/html; charset=UTF-7' http-equiv=a>`, '<meta name=a content=b><!-- <meta charset=utf-8> --><meta charset=unicode-1-1-utf-7><meta charset=utf-8>']) {
            let r = markHtmlBuf(Buffer.from(`${m}${enc7(`1+1 中文${f}`)}`), mark)
            assert.equal(r?.toString('utf8'), `\uFEFF${m}1+1 中文${out}`, m)
            assert.equal(markHtmlBuf(Buffer.from(`${m}${enc7(field('PAGE'))}`), mark), null, m)
        }
        let e = String.fromCharCode(27)
        for (let [cs, a, b] of [
            ['iso-2022-jp', `${e}$B<!--${e}(B`, `${e}$B-->!${e}(J`],
            ['iso-2022-jp', `${e}$B!!${e}(B ${e}$B(B<!--${e}(B $5 `, ''], //數段、其內之同形文字、其外之同形文字
            ['csISO2022JP', `${e}$@<a b="${e}(B`, ''],
            ['iso-2022-kr', `${String.fromCharCode(14)}<!--${String.fromCharCode(15)}`, ''],
            ['hz-gb-2312', '~{<!--~}', '~{-->!~}'],
        ]) {
            let m = `<meta charset=${cs}>`
            let r = markHtmlBuf(Buffer.from(`${m}${a}${f}${b}`, 'latin1'), mark)
            assert.equal(r?.toString('latin1'), `${m}${a}${out}${b}`, cs)
        }
        //未宣告為此類編碼者, 同樣之位元組為一般文字
        assert.equal(markHtmlBuf(Buffer.from(`<meta charset=utf-8>hz ~{<!--~}${f}`), mark), null)
    })

    it('耗時隨長度約成正比; 屬性值為數十MB者不拋錯', function() {
        this.timeout(60000)
        let cost = (n, unit) => {
            let h = doc(unit.startsWith(' ') ? `<b${unit.repeat(n)} style="mso-element:field-begin">` : unit.repeat(n))
            let t0 = process.hrtime.bigint()
            markHtmlFields(h, mark)
            return Number(process.hrtime.bigint() - t0) / 1e6
        }
        for (let unit of [field('AUTHOR'), field('PAGE'), sp('begin'), '<b style="mso-element:field-begin;mso-field-code:\'x', '<title>', ' a=""']) {
            cost(500, unit)
            let a = Math.max(Math.min(cost(1000, unit), cost(1000, unit), cost(1000, unit)), 1)
            let b = Math.min(cost(8000, unit), cost(8000, unit), cost(8000, unit))
            assert.equal(b / a < 30, true, `${unit}: ${a} ms -> ${b} ms`)
        }
        let img = `<img src="data:image/png;base64,${'A'.repeat(30 * 1024 * 1024)}" style="${'a:b;'.repeat(1000)}">`
        assert.equal(markHtmlFields(`${img}${field('AUTHOR')}`, mark).length, img.length + field('AUTHOR').length + marked.length - sp('begin').length)
    })

})
