import path from 'path'
import fsChkFileTarget from 'wsemi/src/fsChkFileTarget.mjs'
import fsIsSameFile from 'wsemi/src/fsIsSameFile.mjs'
import isPathInside from 'wsemi/src/isPathInside.mjs'


//chkInput, WHtml2docx之入口檢測(輸出路徑部分), 內部函數(不入JSDoc): 全部檢查先於任何副作用(建資料夾, 取執行檔, 起轉檔器), 訊息只含參數名與規則, 不含傳入之值
//  chkOutFp: fpOutDocx須為可寫入之檔案路徑, 通過回傳{ err: '', fp: 絕對路徑(呼叫當下依工作目錄固定) }, 否則回傳{ err: 說明字串, fp: '' }
//  chkOutTarget: 輸出不得毀輸入: fpOutDocx不得為fpInHtml或fpInTemp(模板)之同一檔; 通過回傳'', 否則回傳說明字串
//  同一檔之判定分兩層: 路徑字串(不存取檔案系統)與檔案身分(wsemi之fsIsSameFile, 跟隨連結之dev與ino)


//chkOutFp, 輸出路徑之判定交wsemi之fsChkFileTarget: 非空白字串且為檔案路徑形式(不以分隔字元結尾, 最末段為合法之Windows檔名, 非根, 裝置命名空間與遠端具名管道),
//  檔名至多255字元, 既存之資料夾、懸空連結、指向資料夾之連結等不可寫成檔案者拒收, 不存在者其上層須為資料夾或可建立; 上層之junction照常放行
function chkOutFp(fpOutDocx) {
    let msg = fsChkFileTarget(fpOutDocx, 'fpOutDocx')
    if (msg !== '') {
        return { err: msg, fp: '' }
    }

    //固定為絕對路徑
    return { err: '', fp: path.resolve(fpOutDocx) }
}


//chkOutTarget, 輸出不得毀輸入: ins為[{ key: 參數名, fp: 絕對路徑 }], 依序比對
//  先比路徑字串(以toNamespacedPath統一\\?\寫法後比對, 大小寫與分隔字元寫法依Windows語意視為同一檔; 不解析連結亦不辨識另一種根或名稱, fpOutDocx不存在時只能靠它);
//  再比檔案身分(UNC管理分享, 8.3短名, 經junction之資料夾到達者其dev與ino相同, 硬連結亦拒收); 任一不存在或取不到ino者不判
//  限制: 磁碟區層級之複本(陰影複本, 整顆複製之磁碟)可能識別碼相同而內容不同, 此時視為同一檔
function chkOutTarget(fpOutAbs, ins) {
    for (let v of ins) {
        if (isPathInside(path.toNamespacedPath(v.fp), path.toNamespacedPath(fpOutAbs), { includeSelf: true, path })) {
            return `invalid fpOutDocx: must not be the same file as ${v.key}`
        }
    }

    for (let v of ins) {
        if (fsIsSameFile(v.fp, fpOutAbs)) {
            return `invalid fpOutDocx: must not be the same file as ${v.key}`
        }
    }

    return ''
}


export { chkOutFp, chkOutTarget }
