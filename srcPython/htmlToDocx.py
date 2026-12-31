from win32com import client as wc
import sys
from wordGuard import WordGuard, note, runStep, saveDocAs

#使用win32com
#win32com因更新問題會出現 ImportError: DLL load failed while importing win32api: 找不到指定的模組。
#1. 安裝 pip install pywin32
#2. 使用系統管理員權限開啟cmd
#3. cd至安裝目錄 C:\ProgramData\Anaconda3\Scripts
#4. 用python安裝腳本 python pywin32_postinstall.py -install

#編譯
#1. 安裝編譯套件 pip install pyinstaller
#2. 編譯 pyinstaller -F htmlToDocx.py

#win32com教學
#https://zhuanlan.zhihu.com/p/67543981


def getErrorState():
    #目前例外之結果文字; 只取文字而不留例外物件: 其回溯參照各層區域變數內之COM物件, 會使其延後釋放
    e = sys.exc_info()[1]
    return 'error: '+type(e).__name__+': '+str(e)


def j2o(v):
    #json轉物件
    import json
    return json.loads(v)


def o2j(v):
    #物件轉json
    import json
    return json.dumps(v, ensure_ascii=False)


def str2b64(v):
    #字串轉base64字串
    import base64
    v=base64.b64encode(v.encode('utf-8'))
    return str(v,'utf-8')


def b642str(v):
    #base64字串轉字串
    import base64
    return base64.b64decode(v).decode('utf-8')


def readText(fn):
    #讀取檔案fn內文字
    import codecs
    with codecs.open(fn,'r',encoding='utf8') as f:
        return f.read()


def writeText(fn,str):
    #寫出文字str至檔案fn
    import codecs
    with codecs.open(fn,'w',encoding='utf8') as f:
        f.write(str)


def getSectGrids(fpTemp):
    #讀模板各節之文件格線, 依文件順序回傳[{type, pitch}], 與Word之Sections索引同序; 讀取失敗回傳[]
    #why: Word COM之PageSetup無行距(LinePitch)屬性, 而版心高÷LinesPage並非實際行距(實測行距18點之模板為18.37), 須自模板之docGrid取得
    import re
    import zipfile

    try:
        with zipfile.ZipFile(fpTemp) as z:
            xml = z.read('word/document.xml').decode('utf-8')
    except:
        return []

    #修訂紀錄內之舊設定不計
    xml = re.sub(r'<w:(sectPrChange|pPrChange)\b[\s\S]*?</w:\1>', '', xml)

    rs = []
    for m in re.finditer(r'<w:sectPr\b[^>]*?/>|<w:sectPr\b[^>]*>[\s\S]*?</w:sectPr>', xml):
        t = 'default' #未給type即無格線
        pitch = 0
        g = re.search(r'<w:docGrid\b([^>]*)>', m.group(0))
        if g:
            mt = re.search(r'w:type="([^"]+)"', g.group(1))
            mp = re.search(r'w:linePitch="(\d+)"', g.group(1))
            if mt:
                t = mt.group(1)
            if mp:
                pitch = int(mp.group(1)) / 20 #twip轉點
        rs.append({'type': t, 'pitch': pitch})

    return rs


def getImgHeightMaxByGrid(ps, grid, contentH, reserveLines):
    #行格線模板之圖片最大高度: (每頁格數-預留格數)×行距-0.5點, 不適用時回傳None
    #實測(Word 16.0.14334): 行距即docGrid之linePitch; 每頁格數為floor(版心高÷行距); 行內圖片段佔ceil(圖高÷行距)格, 不另加下沿;
    #  由k格進位為k+1格之門檻多恰為k×行距, 部分行距(如20點)下提前至多0.25點, 故減0.5點
    import math

    if grid is None or grid['type'] not in ('lines', 'linesAndChars', 'snapToChars'):
        return None
    if ps.LayoutMode not in (1, 2, 3): #wdLayoutModeGrid, wdLayoutModeLineGrid, wdLayoutModeGenko
        return None
    pitch = grid['pitch']
    if pitch <= 0:
        return None
    nLines = int(math.floor(contentH / pitch + 1e-6))
    if reserveLines >= nLines:
        print(f'imgHeightReserveLines[{reserveLines}] is not less than the lines per page[{nLines}], use the default max height', file=sys.stderr)
        return None
    return (nLines - reserveLines) * pitch - 0.5


def getContentSize(ps):
    #節之版心寬高(點): 頁面扣除邊界與裝訂邊
    #實測(Word 16, 以每行字數與起始位置量得): 裝訂邊預設扣寬, 設於上方時扣高; 對稱邊界(MirrorMargins)不改變寬高
    #  兩頁併一張(TwoPagesOnOne)與書籍摺頁(BookFoldPrinting, 反向者此值亦為真)時, PageWidth與PageHeight為整張紙: 紙橫放者每頁為寬之半, 裝訂邊同上; 紙直放者每頁為高之半, 裝訂邊一律扣高
    #  整張紙之邊長逾1638.35點者(如A4橫向之兩頁併一張), 該屬性溢位為負, 較實際少3276.8點
    WdGutterPosTop = 1
    WdOrientLandscape = 1
    w, h = [v + 3276.8 if v < 0 else v for v in (ps.PageWidth, ps.PageHeight)]
    gutterTop = ps.GutterPos == WdGutterPosTop
    if ps.TwoPagesOnOne or ps.BookFoldPrinting:
        if ps.Orientation == WdOrientLandscape:
            w = w / 2
        else:
            h = h / 2
            gutterTop = True
    w = w - ps.LeftMargin - ps.RightMargin
    h = h - ps.TopMargin - ps.BottomMargin
    if gutterTop:
        h = h - ps.Gutter
    else:
        w = w - ps.Gutter
    return w, h


def getImgSizeMax(ps, grid, opt):
    #圖片最大寬高, 依所在節之版心計算

    #版心
    contentW, contentH = getContentSize(ps)

    #maxW
    maxW = contentW * opt['imgRatioWidthMax']

    #maxH, 預設版心高之0.937043054427296倍, 為圖名預留空間; 有給預留格數且模板有行格線時改以格數計算
    maxH = contentH * 0.937043054427296
    if opt['imgHeightReserveLines'] is not None:
        h = getImgHeightMaxByGrid(ps, grid, contentH, opt['imgHeightReserveLines'])
        if h is not None:
            maxH = h
    maxH = maxH * opt['imgRatioHeightMax']

    return maxW, maxH


class LinkedPictureError(Exception):
    #斷開連結後仍為連結圖, 即Word無法解析其來源路徑
    pass


def getLinkedPictures(doc):
    #取出主文全部連結圖之[(LinkFormat, 來源SourceFullName)], 含行內圖片(InlineShapes)與浮動圖片(Shapes)
    #note: 非連結圖取s.LinkFormat不會拋例外, 須讀其SourceFullName才能判斷(非連結圖會拋例外), 故以能否讀到SourceFullName為準
    rs = []
    for shapes in (doc.InlineShapes, doc.Shapes):
        for s in shapes:
            try:
                lf = s.LinkFormat
                rs.append((lf, str(lf.SourceFullName)))
            except:
                pass
    return rs


def isSvgRoot(b, encoding=None):
    #以XML解析位元組b, 格式正確且根元素為SVG命名空間之svg才為True; encoding有給時取代檔內之編碼宣告
    #note: 未設外部實體之處理函數, expat略過外部實體與外部DTD, 不讀取任何檔案或網址; 實體展開之倍數由expat限制
    from xml.parsers import expat
    roots = []

    def onStart(name, attrs):
        if len(roots) == 0:
            roots.append(name)

    p = expat.ParserCreate(encoding, ' ')
    p.StartElementHandler = onStart
    p.Parse(b, True)
    return roots[0] == 'http://www.w3.org/2000/svg svg'


def isSvgFile(fp):
    #檔案內容是否為有效之SVG; 讀不到者為False
    import re
    try:
        with open(fp, 'rb') as f:
            b = f.read()
        try:
            return isSvgRoot(b)
        except ValueError:
            #expat不支援多位元組之編碼(如big5, gb2312): 依宣告先解碼再解析
            m = re.match(rb'\s*<\?xml[^>]*?\sencoding\s*=\s*["\']([\w.:-]+)["\']', b)
            if m is None:
                return False
            return isSvgRoot(b.decode(m.group(1).decode('ascii')).encode('utf-8'), 'utf-8')
    except:
        return False


def isBadSvg(fp):
    #來源為本機之.svg檔而其內容損壞, 空白或不是SVG; 不是檔案者(不存在, 網址)由Word能否解析判定, 不在此列
    import os
    return os.path.splitext(fp)[1].lower() == '.svg' and os.path.isfile(fp) and not isSvgFile(fp)


def embedLinkedPictures(doc):
    #本機圖片內嵌: Word匯入html時本機圖片一律成連結圖(LinkFormat.SavePictureWithDocument=False), 另存docx照存為外部連結(TargetMode="External", a:blip只有r:link),
    #  docx移至他處或刪除原圖後即成空框; 故複製進模板後逐一改為存入文件並斷開連結, data URI之圖片本即內嵌不受影響
    #why: Word只解析反斜線絕對路徑, 相對路徑原字, file:///原字(實測Word 16); 正斜線絕對路徑, 百分比編碼之路徑或網址無法解析, 成24×24之破圖連結, 斷開後仍為連結圖,
    #  此類不得悄悄存為破圖, 回傳其SourceFullName供呼叫端失敗並列出
    #  損壞之.svg檔不同: Word照樣能斷開連結而存為破圖且不報錯(實測), 故先檢查其內容, 不合者不斷開連結, 與無法解析者一併回傳
    for lf, fp in getLinkedPictures(doc):
        if isBadSvg(fp):
            continue
        try:
            lf.SavePictureWithDocument = True
            lf.BreakLink()
        except:
            pass #失敗者於下面複查仍為連結圖, 一併列為未內嵌

    return [fp for lf, fp in getLinkedPictures(doc)]


#Word另存失敗之暫時性衝突: Word經IDispatch回報之excepinfo之scode為0x800A1424(-2146823132, Word錯誤5156), 訊息「Word 無法儲存或建立此檔案」
#why: 兩個Word實例同時另存至同一資料夾時, 其一會於十餘毫秒內失敗(實測: 兩實例約定同刻SaveAs2至同夾, 120次中23次失敗, 且皆為此碼; 至不同資料夾則118次0失敗; 失敗者隔0.2秒重存即成功, 12/12); 機轉推論為兩實例於同夾建立暫存檔之競態(未取得系統層證據), 與機器負載, 防毒, 輸出檔被占用皆無關, 非轉檔器之輸入問題
#  同一情境另有少數回報0x800A1554(-2146822828, Word錯誤5460), 訊息「發生檔案錯誤」: 只見於兩實例同刻另存至同一資料夾時(至不同資料夾者260次中0次), 失敗當下輸出檔不存在, 同一份文件隔0.1秒重存即成功
SCODE_SAVE_CONFLICTS = (-2146823132, -2146822828)

#預設重試次數(不含首次)與基準間隔(毫秒); 由呼叫端經saveRetryCount, saveRetryInterval覆寫
SAVE_RETRY_COUNT_DEFAULT = 5
SAVE_RETRY_INTERVAL_DEFAULT = 300
SAVE_RETRY_INTERVAL_MAX = 2147483647 #計時毫秒之上限(同wsemi之TIMER_TIME_MAX), 超出視為未給


def isSaveConflict(e):
    #是否為另存之暫時性衝突(僅上列二碼, 其餘錯誤如路徑無效, 檔案使用中皆不重試)
    try:
        return e.excepinfo is not None and e.excepinfo[5] in SCODE_SAVE_CONFLICTS
    except:
        return False


def saveAs2WithRetry(doc, fpOut, fmt, retryCount, retryInterval, sleep=None, rand=None):
    #SaveAs2, 遇暫時性衝突(isSaveConflict)時有界重試: 最多重試retryCount次, 每次等待retryInterval毫秒乘以[1,2)之隨機倍率(避免多個失敗者同刻再撞);
    #  重試用盡或非暫時性錯誤即拋出原例外(fail-closed: 不回成功); 回傳實際重試次數. sleep, rand為注入點, 供測試以假時鐘與固定亂數驗證
    import time
    import random
    import pythoncom

    if sleep is None:
        sleep = time.sleep
    if rand is None:
        rand = random.random

    k = 0
    while True:
        try:
            saveDocAs(doc, fpOut, fmt)
            return k
        except pythoncom.com_error as e:
            if k >= retryCount or not isSaveConflict(e):
                raise
            k += 1
            ms = retryInterval * (1 + rand())
            print(f'save retry {k}/{retryCount} after {int(ms)} ms since SaveAs2 failed with {e.excepinfo[5]}', file=sys.stderr)
            sleep(ms / 1000)


def applyFonts(doc, fontFamilies):
    #依序強制更改整份內文之字型, 回傳未套用之處數: 設定時拋錯之字型數, 加上鎖定內容之內容控制項數
    #note: 文件內有鎖定內容之內容控制項時, 整份設定不拋錯而全無作用, 控制項以外之文字亦不套用(實測), 只能以控制項之鎖定狀態得知;
    #  不以套完後之Font.Name判定: 中英文混排之段落本即回傳空字串(字型不一)
    if not isinstance(fontFamilies, (list, tuple)) or len(fontFamilies) == 0:
        return 0
    n = 0
    rng = doc.Range()
    for fn in fontFamilies:
        try:
            rng.Font.Name = fn
        except:
            n += 1
    return n + sum(1 for c in doc.ContentControls if c.LockContents)


def fitImages(doc, posIns, fpTemp, opt):
    #圖片寬高大於最大值(見getImgSizeMax)者等比例縮小, 回傳未套用之處數
    #  行內圖片為整份文件; 浮動圖片只處理由來源帶入者(錨點不早於插入起點posIns), 模板自有者(如整頁之封面底圖)不更動, 文字方塊與圖形亦不更動

    #grids, 模板各節之文件格線, 僅有給預留格數時需要; 節數與文件不符(轉入內容另有分節)時不採用, 沿用預設算法
    grids = getSectGrids(fpTemp) if opt['imgHeightReserveLines'] is not None else []
    if len(grids) != doc.Sections.Count:
        grids = []

    #kpMax, 各節之最大寬高
    #why: 以圖片所在節之版面計算, 各節版面不同之模板以doc.PageSetup取值會得wdUndefined
    kpMax = {}

    def fit(s, rng):

        #maxW, maxH
        sect = rng.Sections(1)
        k = sect.Index
        if k not in kpMax:
            grid = grids[k - 1] if len(grids) > 0 else None
            kpMax[k] = getImgSizeMax(sect.PageSetup, grid, opt)
        maxW, maxH = kpMax[k]

        #w, h
        w = s.Width
        h = s.Height

        #scale, 計算縮放比例
        scaleW = maxW / w if w > maxW else 1
        scaleH = maxH / h if h > maxH else 1
        scale = min(scaleW, scaleH)

        if scale < 1:
            s.LockAspectRatio = True #LockAspectRatio=true時只設一邊, 另一邊依比例調整
            if scaleH < scaleW:
                s.Height = h * scale #高度受限時直接設高度, 避免由寬度換算之進位使高度略超上限(行格線下超過即多佔1格)
            else:
                s.Width = w * scale

    n = 0

    for s in doc.InlineShapes:
        try:
            fit(s, s.Range)
        except:
            n += 1

    MsoPictures = (13, 11, 28, 29) #msoPicture, msoLinkedPicture, msoGraphic(SVG), msoLinkedGraphic
    for s in doc.Shapes:
        try:
            if s.Type in MsoPictures and s.Anchor.Start >= posIns:
                fit(s, s.Anchor)
        except:
            n += 1

    return n


def setListSpacing(doc):
    #設定清單段落之前後行距, 回傳未套用之處數
    n = 0
    for p in doc.Paragraphs:
        try:

            lf = p.Range.ListFormat
            listType = lf.ListType   # 0,1,2,3,4
            listStr  = lf.ListString # '•', '1.', ''...

            WdListNoNumbering = 0       #普通段落
            WdListSingleLevelNumber = 1 #單層編號清單
            WdListMultiLevel = 2        #多層編號清單
            WdListBullet = 3            #項目符號清單
            WdListOutlineNumbering = 4  #大綱編號
            is_list = (listType != WdListNoNumbering) or (listStr != "")

            if is_list:

                fmt = p.Format

                #關閉自動段前段後距離
                try:
                    fmt.SpaceBeforeAuto = False
                    fmt.SpaceAfterAuto = False
                except:
                    pass

                # 設定為 0.5 行
                fmt.LineUnitBefore = 0.5
                fmt.LineUnitAfter = 0.5

        except:
            n += 1
    return n


def setAlignment(doc):
    #設定本文段落(p)與清單項目(li)之水平對齊, 已為置中者(如表格標題列, 圖名)不更動, 其餘改為左右對齊(兩端對齊), 使右側邊界齊平較為美觀; 回傳未套用之處數

    WdAlignParagraphCenter = 1   #置中對齊
    WdAlignParagraphJustify = 3  #左右對齊
    WdOutlineLevelBodyText = 10  #本文層級, 標題(h1-h6)匯入後為大綱層級1-9
    WdWithInTable = 12           #Information之參數, 判斷是否位於表格內

    n = 0
    for p in doc.Paragraphs:
        try:

            rng = p.Range

            #跳過標題段落
            if p.OutlineLevel != WdOutlineLevelBodyText:
                continue

            #跳過表格內段落
            if rng.Information(WdWithInTable):
                continue

            #跳過圖片段落
            if rng.InlineShapes.Count > 0:
                continue

            #跳過置中段落
            if p.Alignment == WdAlignParagraphCenter:
                continue

            p.Alignment = WdAlignParagraphJustify

        except:
            n += 1
    return n


def isZeroWidthText(t):
    #去掉段落標記後之文字是否只由零寬空格(U+200B)組成; 空段落為否
    return t is not None and t != '' and t.strip(chr(0x200B)) == ''


def clearZeroWidthSpace(doc):
    #清除整段只有零寬空格(U+200B)之段落之該字元, 含表格儲存格內者, 回傳未套用之處數
    #  來源為w-md2html於換行標記空div內插入之佔位字元, 用以撐過Word匯入不被當成空段落丟棄; 清除後成為真正的空段落(乾淨段落標記, 顯示編輯標記時亦無可見字元)
    #why: 改寫整段文字會使同段之粗體, 連結與圖片遺失, 故夾有其他內容之段落一律不改寫, 其零寬空格原樣保留;
    #  錨定於該段之浮動圖片, 該段內之欄位(連結)與書籤不計入文字而會隨改寫遺失(實測), 有者亦不改寫
    n = 0
    for p in doc.Paragraphs:
        try:
            rng = p.Range.Duplicate
            rng.End = rng.End - 1 #排除段落結尾之段落標記, 避免破壞段落結構
            if not isZeroWidthText(rng.Text):
                continue
            if p.Range.ShapeRange.Count > 0 or p.Range.Fields.Count > 0:
                continue
            if any(b.Start >= rng.Start and b.End <= rng.End for b in rng.Bookmarks):
                continue
            rng.Text = ''
        except:
            n += 1
    return n


def htmlToDocxCore(app, docs, fpInSrc, fpInTemp, fpOut, opt, guard):

    #openDoc, 開啟之文件推入docs, 供htmlToDocx以closeOwnWord關閉
    #  以唯讀開啟: 本轉檔器只SaveAs2至fpOut, 不存回模板與來源;
    #  惟fpOut即該檔時(如以輸出覆寫模板)須可寫開啟, 否則Word拒絕另存回原路徑(實測), 與改前行為相同
    #why: 各轉檔各自一個Word實例, 兩個轉檔同時以可寫方式開同一模板(如內建模板)或同一html時, 後開者跳出「檔案使用中」對話框而停住(實測)
    docInTemp = guard.openDoc(app, fpInTemp, not isSamePath(fpInTemp, fpOut))
    docs.append(docInTemp)
    docInSrc = guard.openDoc(app, fpInSrc, not isSamePath(fpInSrc, fpOut))
    docs.append(docInSrc)

    # 取得來源文件全文 Range（含格式）
    rngSrc = docInSrc.Range()

    # 取得模板文件的主內容 Range
    rngDst = docInTemp.Content  # 或 docInTemp.Range()

    # 如果你想插在文件最後，可先收合到結尾
    WdCollapseEnd = 0 #wdCollapseEnd, 收合到Range結尾
    rngDst.Collapse(WdCollapseEnd)
    posIns = rngDst.Start #插入起點, 其後之內容由來源帶入

    # 直接複製格式化文字（等同貼上，但不經過剪貼簿也不靠 Selection）
    rngDst.FormattedText = rngSrc.FormattedText

    #本機圖片內嵌, 有無法內嵌者即失敗(尚未另存, 不產生輸出檔), 逐一列出來源至stderr
    fpsUnresolved = embedLinkedPictures(docInTemp)
    if len(fpsUnresolved) > 0:
        for fp in fpsUnresolved:
            print(f'unresolved linked picture: {fp}', file=sys.stderr)
        raise LinkedPictureError(f'{len(fpsUnresolved)} linked picture(s) can not be embedded since Word can not resolve their source(see stderr)')

    # #選擇src並複製全文
    # docInSrc.Activate()
    # app.Selection.WholeStory()
    # app.Selection.Copy()

    # #選擇模板並貼上全文
    # docInTemp.Activate()
    # app.Selection.Paste()
    # # WdFormatOriginalFormatting = 16
    # # app.Selection.PasteAndFormat(WdFormatOriginalFormatting)

    #後處理, 各步驟失敗仍完成轉檔, 未套用之處數於stderr印一行警告(見runStep)
    fontFamilies = opt['fontFamilies']
    runStep('font', lambda: applyFonts(docInTemp, fontFamilies))
    runStep('image-size', lambda: fitImages(docInTemp, posIns, fpInTemp, opt))
    runStep('list-spacing', lambda: setListSpacing(docInTemp))
    runStep('alignment', lambda: setAlignment(docInTemp))
    runStep('zero-width-space', lambda: clearZeroWidthSpace(docInTemp))

    #SaveAs, 遇另一Word實例同時另存至同資料夾所致之暫時性衝突時有界重試(見saveAs2WithRetry), 重試用盡仍失敗者照常拋出
    WdSaveFormat = 16 #wdFormatDocumentDefault=16(docx) #https://learn.microsoft.com/zh-tw/office/vba/api/word.wdsaveformat
    guard.willSave(fpOut)
    saveAs2WithRetry(docInTemp, fpOut, WdSaveFormat, opt['saveRetryCount'], opt['saveRetryInterval'])


def isSamePath(fp1, fp2):
    #兩路徑是否為同一檔(大小寫, 相對路徑, 符號連結與短檔名皆正規化); 無法判定時視為不同
    import os
    try:
        return os.path.normcase(os.path.realpath(fp1)) == os.path.normcase(os.path.realpath(fp2))
    except:
        return False


def countOtherDocs(app, docsLeft):
    #實例內非本行程之文件數, 含受保護檢視之視窗(其不在Documents內); docsLeft為本行程關閉失敗而仍開著者, 以COM物件身分比對(不以路徑: 他人可能重開同一路徑)
    #回傳(數量, 狀態): 狀態'ok'為已判定, 'gone'為實例已不存在(如已被他人Quit), 'unknown'為無法判定(忙碌或讀取失敗)
    import time
    import pythoncom

    #實例已不存在之錯誤: RPC_S_SERVER_UNAVAILABLE, RPC_S_CALL_FAILED, RPC_E_DISCONNECTED
    hrsGone = (-2147023174, -2147023170, -2147417848)

    for i in range(10):
        try:
            try:
                n = app.ProtectedViewWindows.Count
            except AttributeError:
                n = 0 #無此集合之Word版本
            for d in app.Documents:
                if not any(d == o for o in docsLeft):
                    n += 1
            return n, 'ok'
        except pythoncom.com_error as e:
            if getattr(e, 'hresult', None) in hrsGone:
                return 0, 'gone'
        except:
            pass
        time.sleep(0.5) #他人呼叫中(忙碌)等暫時失敗, 稍候重試
    return None, 'unknown'


def closeOwnWord(app, docs, guard):
    #關閉本行程開啟之文件, 再結束本行程所開之Word實例; 實例內另有他人之文件時不結束, 無法盤點時不Quit
    #why: DispatchEx所開之實例仍登錄於ROT, 他行程以Dispatch(先GetActiveObject)可連上並於其中開文件(實測), 此時Quit會關掉對方之文件且不儲存;
    #  連上者(舊寫法)用畢自會Quit, 故保留實例; 盤點與Quit之間他人仍可連入, 此窗口無法消除

    #Close, 關閉失敗者仍屬本行程
    WdDoNotSaveChanges = 0 #wdDoNotSaveChanges
    docsLeft = []
    docsRaised = guard.getRaisedDocs(app) #開檔拋錯而其實已開啟之文件, 亦屬本行程; 讀不到者為None
    for doc in reversed(docs + (docsRaised or [])):
        try:
            doc.Close(WdDoNotSaveChanges)
        except:
            docsLeft.append(doc)

    #nOther
    nOther, st = countOtherDocs(app, docsLeft)
    if st == 'ok' and docsRaised is None:
        st = 'unknown' #所得之數可能含本行程者, 改以視窗判定
    if st == 'ok' and nOther > 0:
        note(f'Word instance is kept since {nOther} document(s) opened by another client')
        return

    #Quit
    WdSaveOptions = 0 #wdDoNotSaveChanges=0(不儲存擱置中變更) #https://learn.microsoft.com/zh-tw/office/vba/api/word.wdsaveoptions
    isQuit = st == 'gone'
    if st == 'ok':
        try:
            app.Quit(WdSaveOptions)
            isQuit = True
        except:
            pass

    #recover, 未能正常完成者由看守確認Word已結束, 不會自行結束者結束之
    if st != 'ok' or not isQuit or len(docsLeft) > 0:
        guard.recover(isQuit)


def htmlToDocx(fpInSrc, fpInTemp, fpOut, opt, guard):
    #轉檔並結束本行程所開之Word, 不拋錯, 回傳結果文字(success或error: ...)

    app = None

    #docs, 本行程開啟之文件, 由htmlToDocxCore推入
    docs = []

    try:

        #DispatchEx, 每次另開獨立之Word實例(CoCreateInstanceEx, 實測已有其他Word時亦另起WINWORD)
        #why: Dispatch會先以GetActiveObject連上已在執行之Word(他行程之轉檔或使用者開啟者), 轉完Quit即關掉對方之文件且不儲存, 兩邊同時轉檔則互相失敗
        app = wc.DispatchEx('Word.Application')

        #attach, 隱藏, 不詢問, 停用巨集, 並認定其行程
        guard.attach(app)

        htmlToDocxCore(app, docs, fpInSrc, fpInTemp, fpOut, opt, guard)

        state = 'success'

    except:
        state = getErrorState()

    #conclude, 結果已定
    guard.conclude(state)

    #任一步驟例外時亦須關閉已開啟之文件並結束本行程所開之Word, 否則殘留之WINWORD會鎖住模板與輸出檔, 使後續轉檔失敗
    if app is not None:
        closeOwnWord(app, docs, guard)

    #finish, 已到時者停在此處, 由監看輸出逾時訊息並結束
    guard.finish()

    return state


def core(b64, guard=None):
    #解析輸入並轉檔, 不拋錯, 回傳結果文字
    import math

    if guard is None:
        guard = WordGuard()

    try:

        #b642str
        s=b642str(b64)

        #j2o
        o=j2o(s)

        #params
        fpInSrc=o['fpInSrc']
        fpInTemp=o['fpInTemp']
        fpOut=o['fpOut']

        #opt
        opt={}
        opt['fontFamilies']=o['fontFamilies']
        opt['imgRatioWidthMax']=o['imgRatioWidthMax']
        opt['imgRatioHeightMax']=o['imgRatioHeightMax']

        #imgHeightReserveLines, 非負整數才採用, 其餘為None(不啟用)
        #note: 須以get取得, 舊版呼叫端不送此鍵, 而轉檔器一律自master下載, 舊版亦會執行新版轉檔器
        reserveLines=o.get('imgHeightReserveLines')
        if isinstance(reserveLines, bool) or not isinstance(reserveLines, (int, float)) or not math.isfinite(reserveLines) or reserveLines < 0 or reserveLines != int(reserveLines):
            reserveLines=None
        else:
            reserveLines=int(reserveLines)
        opt['imgHeightReserveLines']=reserveLines

        #saveRetryCount, 另存遇暫時性衝突時之重試次數(不含首次), 非負整數才採用, 其餘為預設
        #saveRetryInterval, 重試之基準間隔毫秒, 非負有限數且不大於計時上限(SAVE_RETRY_INTERVAL_MAX)才採用, 其餘為預設
        #note: 須以get取得, 舊版呼叫端不送此鍵
        retryCount=o.get('saveRetryCount')
        if isinstance(retryCount, bool) or not isinstance(retryCount, (int, float)) or not math.isfinite(retryCount) or retryCount < 0 or retryCount != int(retryCount):
            retryCount=SAVE_RETRY_COUNT_DEFAULT
        else:
            retryCount=int(retryCount)
        opt['saveRetryCount']=retryCount
        retryInterval=o.get('saveRetryInterval')
        if isinstance(retryInterval, bool) or not isinstance(retryInterval, (int, float)) or not math.isfinite(retryInterval) or retryInterval < 0 or retryInterval > SAVE_RETRY_INTERVAL_MAX:
            retryInterval=SAVE_RETRY_INTERVAL_DEFAULT
        opt['saveRetryInterval']=retryInterval

        #timeLimit, 時限毫秒, 自本行程開始起算; 大於0且至多2147483647之數才採用, 其餘(含省略, 0)為不限時
        #note: 須以get取得, 舊版呼叫端不送此鍵
        guard.begin(o.get('timeLimit'), [fpInSrc, fpInTemp, fpOut])

    except:
        return getErrorState()

    #htmlToDocx
    return htmlToDocx(fpInSrc, fpInTemp, fpOut, opt, guard)


def run():

    #stdout與stderr改為utf-8: Python寫pipe時預設用系統ANSI字碼頁(中文Windows為cp950), 呼叫端須猜編碼才能讀, 且訊息含cp950無法編碼之字元時print會拋UnicodeEncodeError;
    #PyInstaller打包後不吃PYTHONIOENCODING與PYTHONUTF8, 只能於此設定
    for f in (sys.stdout, sys.stderr):
        try:
            f.reconfigure(encoding='utf-8', errors='backslashreplace')
        except:
            pass

    #guard, 時限自此起算
    guard = WordGuard()

    #由外部程序呼叫
    argv=sys.argv
    if len(argv)==2:
        state=core(argv[1], guard)
    else:
        state='error: invalid length of argv'

    #釋放全部COM物件之參照(含因循環參照而未即時釋放者)
    import gc
    gc.collect()

    #exit, 印結果並結束; 失敗時離開碼為1, 使呼叫端(如wsemi之execProcess)能直接以離開碼判定成敗, 不必解析輸出
    guard.exit(state)


if __name__ == '__main__':
    #正式版(PyInstaller打包後主程式之__name__亦為__main__); 以模組匯入時(測試以python載入本檔驗證saveAs2WithRetry等函數)不執行

    #run
    run()


if False:
    #產生測試輸入b64

    #inp
    inp={
        'fpInSrc':'./ztmp.html',
        'fpInTemp':'./tmp.docx',
        'fpOut':'./ztmp.docx',
        'fontFamilies': ['標楷體','Times New Roman'], #word使用, 因由左往右設定, 故得先設定標楷體再設定Times New Roman
    }
    # print(o2j(inp))

    #str2b64
    b64=str2b64(o2j(inp))
    print(b64)

    #core
    state=core(b64)

    print(state)

