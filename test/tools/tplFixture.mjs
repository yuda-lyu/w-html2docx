import fs from 'fs'
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate'
import { genPng } from './imgHeightFixture.mjs'


//由內建模板(src/tmp.docx)改寫之模板夾具, 及輸出docx之量測; 改寫未生效者拋錯(避免夾具失效而測試空過)
//  內建模板: 單一節, 頁面11906×16838, 左右邊界1800, 上下邊界1440, 無裝訂邊(單位皆為twip, 1點為20twip)


let EMU = 12700 //1點之EMU


//genTpl, 以改寫函數產生模板: opt.doc改寫word/document.xml, opt.set改寫word/settings.xml, opt.png有給時以關聯id rIdPic1加入該圖
function genTpl(fpOut, opt = {}) {
    let files = unzipSync(new Uint8Array(fs.readFileSync('./src/tmp.docx')))
    let edit = (name, f) => {
        let s = strFromU8(files[name])
        let t = f(s)
        if (t === s) {
            throw new Error(`the template fixture leaves ${name} unchanged`)
        }
        files[name] = strToU8(t)
    }
    if (opt.doc) {
        edit('word/document.xml', opt.doc)
    }
    if (opt.set) {
        edit('word/settings.xml', opt.set)
    }
    if (opt.png) {
        files['word/media/fixture1.png'] = new Uint8Array(opt.png)
        edit('word/_rels/document.xml.rels', (s) => s.replace('</Relationships>', '<Relationship Id="rIdPic1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/fixture1.png"/></Relationships>'))
        if (!/Extension="png"/.test(strFromU8(files['[Content_Types].xml']))) {
            edit('[Content_Types].xml', (s) => s.replace(/(<Types\b[^>]*>)/, '$1<Default Extension="png" ContentType="image/png"/>'))
        }
    }
    fs.writeFileSync(fpOut, zipSync(files))
    return fpOut
}


//xmlPic, 寬w高h點之圖片(參照rIdPic1); kind為'inline'或'anchor'(文字在前, 自頁面左上角起, 如整頁之封面底圖)
function xmlPic(kind, w, h) {
    let ext = `cx="${Math.round(w * EMU)}" cy="${Math.round(h * EMU)}"`
    let ns = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    let g = `<wp:docPr id="901" name="fixture picture"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="901" name="fixture1.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPic1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${ext}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`
    if (kind === 'inline') {
        return `<w:r><w:drawing><wp:inline ${ns} distT="0" distB="0" distL="0" distR="0"><wp:extent ${ext}/>${g}</wp:inline></w:drawing></w:r>`
    }
    return `<w:r><w:drawing><wp:anchor ${ns} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent ${ext}/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>${g}</wp:anchor></w:drawing></w:r>`
}


//genGutterTpl, 裝訂邊v(twip)之模板; top為true者裝訂邊在上方; two為true者為兩頁併一張, 每頁為橫式之A5(11906×8391)
function genGutterTpl(fpOut, v, { top = false, two = false } = {}) {
    let doc = (s) => {
        s = s.replace(/w:gutter="\d+"/, `w:gutter="${v}"`)
        return two ? s.replace(/<w:pgSz\b[^>]*\/>/, '<w:pgSz w:w="11906" w:h="8391" w:orient="landscape"/>') : s
    }
    let set = null
    if (top) {
        set = (s) => s.replace(/<w:bordersDoNotSurroundFooter\/>/, (m) => `${m}<w:gutterAtTop/>`)
    }
    if (two) {
        set = (s) => s.replace(/<w:characterSpacingControl\b[^>]*\/>/, (m) => `${m}<w:printTwoOnOne/>`)
    }
    return genTpl(fpOut, { doc, set })
}


//genCoverTpl, 內文開頭有整頁浮動底圖之封面(595.3×841.9點)
function genCoverTpl(fpOut) {
    return genTpl(fpOut, {
        png: genPng(80, 113, [240, 220, 180]),
        doc: (s) => s.replace(/(<w:body>)/, `$1<w:p>${xmlPic('anchor', 595.3, 841.9)}<w:r><w:t>COVER</w:t></w:r></w:p>`),
    })
}


//genLockedTpl, 內文開頭有鎖定內容之內容控制項: 三段, 依序為文字, 只有零寬空格, 寬600點之行內圖片
function genLockedTpl(fpOut) {
    let z = String.fromCharCode(0x200B)
    let sdt = `<w:sdt><w:sdtPr><w:id w:val="1792001"/><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>LOCKED TEXT</w:t></w:r></w:p><w:p><w:r><w:t>${z}</w:t></w:r></w:p><w:p>${xmlPic('inline', 600, 60)}</w:p></w:sdtContent></w:sdt>`
    return genTpl(fpOut, {
        png: genPng(600, 60, [90, 160, 90]),
        doc: (s) => s.replace(/(<w:body>)/, `$1${sdt}`),
    })
}


//getPictureSizes, 主文各圖片之{ kind: 'inline'|'anchor', w, h }(點), 依文件次序
function getPictureSizes(xml) {
    return [...xml.matchAll(/<wp:(inline|anchor)\b[\s\S]*?<wp:extent cx="(\d+)" cy="(\d+)"/g)].map((m) => ({ kind: m[1], w: Number(m[2]) / EMU, h: Number(m[3]) / EMU }))
}


export { genGutterTpl, genCoverTpl, genLockedTpl, getPictureSizes }
