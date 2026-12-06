import fs from 'fs'
import path from 'path'
import chkPath from 'wsemi/src/chkPath.mjs'
import isPathInside from 'wsemi/src/isPathInside.mjs'


//chkInput, WHtml2docx之入口檢測(輸出路徑部分), 內部函數(不入JSDoc): 全部檢查先於任何副作用(建資料夾, 取執行檔, 起轉檔器), 訊息只含參數名與規則, 不含傳入之值
//  chkOutFp: fpOutDocx須為非空白且可寫入之檔案路徑形式, 通過回傳{ err: '', fp: 絕對路徑(呼叫當下依工作目錄固定) }, 否則回傳{ err: 說明字串, fp: '' }
//  chkOutTarget: 輸出不得毀輸入: fpOutDocx不得為fpInHtml或fpInTemp(模板)之同一檔, 且若已存在不得為資料夾; 通過回傳'', 否則回傳說明字串
//  同一檔之判定分兩層: 路徑字串(不存取檔案系統)與檔案身分(跟隨連結之dev與ino); 同族docx套件(w-docx2pdf等)之同一作法, wsemi之fsIsSameFile(排程第917項)發布後改用之取代getFileId


//reDevicePath, 解析後之裝置命名空間寫法: '\\.\'起首(含具名管道), 或'\\?\'起首而其後非磁碟('\\?\C:\')亦非UNC('\\?\UNC\')者(如磁碟區GUID); 非可寫入之一般檔案路徑, 故於入口即拒
let reDevicePath = /^\\\\(?:\.\\|\?\\(?!(?:[a-z]:|unc)\\))/i


//getFileId, 檔案身分(跟隨連結之dev與ino), 取不到(不存在, 無權限)或檔案系統不提供ino(ino為0)者回'', 不判; 以bigint取值免ino超出安全整數而失真; fsx供測試注入
//  同一檔經不同路徑寫法到達, 路徑字串比對無從得知(UNC管理分享, 8.3短名, 經junction之資料夾, 硬連結, 符號連結, subst磁碟等), 其dev與ino則相同
//  限制: 磁碟區層級之複本(陰影複本, 整顆複製之磁碟)可能識別碼相同而內容不同, 此時視為同一檔
function getFileId(fp, fsx = fs) {
    try {
        let s = fsx.statSync(fp, { bigint: true })
        return s.ino ? `${s.dev}:${s.ino}` : ''
    }
    catch (err) {
        return ''
    }
}


//chkOutFp, 輸出路徑之形式: 非空白字串, 不以分隔字元結尾, 最末段為合法之Windows檔名(拒'.', '..', 尾端點或空白, 保留裝置名, 含冒號等字元者, 如資料流寫法'x.docx::$DATA'), 非裝置命名空間寫法
function chkOutFp(fpOutDocx) {
    let msg = chkPath(fpOutDocx, 'fpOutDocx', { nonBlank: true })
    if (msg !== '') {
        return { err: msg, fp: '' }
    }

    //固定為絕對路徑
    let fp = path.resolve(fpOutDocx)

    if (/[\\/]$/.test(fpOutDocx) || chkPath(path.basename(fpOutDocx), 'fpOutDocx', { segment: true }) !== '' || reDevicePath.test(fp)) {
        return { err: 'invalid fpOutDocx: must be a file path', fp: '' }
    }

    return { err: '', fp }
}


//chkOutTarget, 輸出不得毀輸入: ins為[{ key: 參數名, fp: 絕對路徑 }], 依序比對
//  先比路徑字串(以toNamespacedPath統一\\?\寫法後比對, 大小寫與分隔字元寫法依Windows語意視為同一檔; 不解析連結亦不辨識另一種根或名稱, fpOutDocx不存在時只能靠它);
//  fpOutDocx已存在者再比檔案身分(UNC管理分享, 8.3短名, 經junction之資料夾到達者其dev與ino相同; 硬連結亦拒收)
function chkOutTarget(fpOutAbs, ins) {
    for (let v of ins) {
        if (isPathInside(path.toNamespacedPath(v.fp), path.toNamespacedPath(fpOutAbs), { includeSelf: true, path })) {
            return `invalid fpOutDocx: must not be the same file as ${v.key}`
        }
    }

    let idOut = getFileId(fpOutAbs)
    if (idOut !== '') {
        for (let v of ins) {
            if (idOut === getFileId(v.fp)) {
                return `invalid fpOutDocx: must not be the same file as ${v.key}`
            }
        }
    }

    //已存在之資料夾(跟隨連結)不可寫成檔案, 免轉完才由Word失敗
    try {
        if (fs.statSync(fpOutAbs).isDirectory()) {
            return 'invalid fpOutDocx: must not be an existing folder'
        }
    }
    catch (err) {
        //不存在或無權限者不判
    }

    return ''
}


export { getFileId, chkOutFp, chkOutTarget }
