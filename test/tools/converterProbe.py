#測試輔助(可自行以 python -I -B 執行): 載入srcPython/htmlToDocx.py(以模組載入, 不執行run), 以假Word物件驗證版心計算, 圖片縮放之範圍, 零寬空格之判定, SVG檢查與後處理警告
#  用法: python -I -B converterProbe.py <htmlToDocx.py之絕對路徑> <工作夾之絕對路徑>
#        python -I -B converterProbe.py <htmlToDocx.py之絕對路徑> --run closing:<情境> <引數>  (照轉檔器之入口執行, 輸出與離開碼即轉檔器者)
#  前提: 已安裝pywin32(建置轉檔器之相依); 不啟動Word
#  輸出: 一行JSON, 各鍵為檢查項, 值為觀察結果(由unit-htmlToDocx.test.mjs逐項斷言)
import base64
import contextlib
import importlib.util
import io
import json
import os
import sys
import threading
import time
from types import SimpleNamespace as NS
from unittest.mock import MagicMock

import pythoncom

sys.path.insert(0, os.path.dirname(sys.argv[1])) #轉檔器匯入同夾之wordGuard.py, 而python -I不含該夾
spec = importlib.util.spec_from_file_location('htmlToDocxUnderTest', sys.argv[1])
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)
m.WordGuard._identify = lambda self, app: None #假Word沒有視窗與行程, 不認定


def comErr(scode, msg):
    return pythoncom.com_error(-2147352567, '發生例外狀況。', (0, 'Microsoft Word', msg, 'wdmain11.chm', 0, scode), None)


#----- --run: 照轉檔器之入口執行 -----


def setClosing(flags):
    #收尾之情境, 回傳DispatchEx之替身: Word之行程以停住之python子行程代表, 其映像名與視窗清單以替身提供, 其餘(行程之認定, 結束)皆為真
    #  flags: convert-fails 另存時拋錯; close-raises, close-hangs(由模板開啟之文件), quit-raises, quit-hangs; release-hangs 釋放COM物件時停住; quit-ignored Quit未拋錯而Word不結束(其餘於0.3秒後結束);
    #    other-doc COM盤點時有他人之文件; other-window 只有視窗清單看得到他人之文件; busy 盤點時一律拋錯; gone 盤點時實例已失聯而行程仍在; gone-exits 同gone而行程於0.3秒後自行結束; unidentified 行程未認定
    #    open-raises, open-none 開輸入檔時拋錯, 回傳空值, 加opened者該檔其實已開啟(此時close-raises指該檔); before 開檔前他人已開同一輸入檔; list-hangs 列舉文件時停住; busy-first 只有前10次列舉拋錯
    #  stderr另印quit(呼叫了Quit)與結束前Word之有無(word alive, word gone)
    import subprocess
    wg = sys.modules['wordGuard']
    W = m.WordGuard
    word = []

    def dispatch(name):
        word.append(subprocess.Popen([sys.executable, '-I', '-c', 'import time; print("READY", flush=True); time.sleep(60)', '/Automation'], stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, creationflags=subprocess.CREATE_NO_WINDOW))
        word[0].stdout.readline() #行程剛起之數毫秒內查不到其命令列(實測約2%), 而真Word之DispatchEx返回時早已開始執行
        return app

    def identify(self, app):
        self.version = 'converterProbe' #登錄內無此版本, 讀取為空
        self.pid = word[0].pid
        self.handle = wg.kernel32.OpenProcess(wg.PROCESS_TERMINATE | wg.PROCESS_QUERY_LIMITED_INFORMATION | wg.SYNCHRONIZE, False, self.pid)

    def fail(kind, scode, msg):
        if kind + '-raises' in flags:
            raise comErr(scode, msg)
        if kind + '-hangs' in flags:
            threading.Event().wait(30)

    def quitWord(*args):
        wg.note('quit')
        fail('quit', -2146822286, '尚有開啟的對話方塊')
        if 'quit-ignored' not in flags:
            threading.Timer(0.3, word[0].kill).start()

    doc = MagicMock()
    doc.ActiveWindow.Hwnd = 1
    doc.Close.side_effect = lambda *args: (fail('close', -2146819189, '無效指令'), opened.remove(doc))
    if 'convert-fails' in flags:
        doc.SaveAs2.side_effect = comErr(-2146819189, '無效指令')
    docSrc = MagicMock()
    docSrc.ActiveWindow.Hwnd = 2
    docSrc.Close.side_effect = lambda *args: (fail('close', -2146819189, '無效指令') if 'opened' in flags else None, opened.remove(docSrc))

    #opened為本行程所開而尚未關閉之文件; other為他人之文件(before者為開檔前已開之同一輸入檔); wins為各視窗, 沒有文件時之視窗由第一份文件沿用
    opened = []
    other = MagicMock()
    other.FullName = 'in.html' if 'before' in flags else 'letter.docx'
    other.ActiveWindow.Hwnd = 8
    other.Close.side_effect = lambda *args: wg.note('other closed')
    wins = [{'hwnd': 1, 'pid': 0, 'title': 'Word'}]
    if 'before' in flags or 'other-window' in flags:
        wins.append({'hwnd': 8, 'pid': 0, 'title': other.FullName + ' - Word'})

    def show(d, fp):
        #文件出現於實例內
        d.FullName = fp
        wins[:] = [w for w in wins if w['hwnd'] != d.ActiveWindow.Hwnd] + [{'hwnd': d.ActiveWindow.Hwnd, 'pid': 0, 'title': os.path.basename(fp) + ' - Word'}]
        opened.append(d)
        return d

    class Docs:
        #Documents: 列舉為本行程所開而尚未關閉者與他人之文件
        n = 0

        def Open(self, fp, *args):
            if not fp.endswith('.html'):
                return show(doc, fp)
            isFailed = 'open-raises' in flags or 'open-none' in flags
            if 'before' in flags and not isFailed:
                wg.note('other reopened') #Word會改動他人已開之文件並回傳它
                return other
            if not isFailed or 'opened' in flags:
                show(docSrc, fp)
            if 'open-raises' in flags:
                raise comErr(-2146822286, 'Word 無法開始事件。')
            return None if 'open-none' in flags else docSrc

        def __iter__(self):
            self.n += 1
            if 'list-hangs' in flags:
                threading.Event().wait(30)
            if 'gone-exits' in flags:
                threading.Timer(0.3, word[0].kill).start()
            if 'gone' in flags or 'gone-exits' in flags:
                raise pythoncom.com_error(-2147023174, 'x', None, None)
            if 'busy' in flags or ('busy-first' in flags and self.n <= 10):
                raise pythoncom.com_error(-2147418111, 'x', None, None)
            return iter(opened + ([other] if 'other-doc' in flags or 'before' in flags else []))

    if 'release-hangs' in flags:
        import gc
        gc.collect = lambda: threading.Event().wait(30)
    exitReal = W.exit

    def exitAndTell(self, state):
        wg.note('word ' + ('alive' if word[0].poll() is None else 'gone'))
        word[0].kill()
        exitReal(self, state)

    app = MagicMock()
    app.ProtectedViewWindows.Count = 0
    app.Documents = Docs()
    app.Quit.side_effect = quitWord
    if 'unidentified' not in flags:
        W._identify = identify
    W.exit = exitAndTell
    wg.getProcessImage = lambda handle: 'WINWORD.EXE'
    wg.listWordWindows = lambda pid=None: [dict(w) for w in wins]
    time.sleep = lambda sec: None #盤點之重試不等待; 監看不用time.sleep
    if 'quit-ignored' in flags or 'gone' in flags: #等待之秒數須為整數
        wg.QUIT_GRACE = 1
    if any(v.endswith('-hangs') for v in flags):
        wg.CLOSE_LIMIT = 0.5
    return dispatch


if sys.argv[2] == '--run':
    m.wc.DispatchEx = setClosing(sys.argv[3].partition(':')[2].split(','))
    sys.argv = [sys.argv[1]] + sys.argv[4:]
    m.run()


#----- 以下於同一行程內逐項檢查 -----


sys.modules['wordGuard'].EXIT_GRACE = float('inf') #本檔於同一行程內多次呼叫core, 各次之監看不得代為結束行程

fdW = sys.argv[2]
os.makedirs(fdW, exist_ok=True)
res = {}
Z = chr(0x200B)


def attempt(f):
    try:
        return f()
    except BaseException as e:
        return 'raised ' + type(e).__name__


#----- 版心 -----


def ps(**kp):
    return NS(**{**dict(PageWidth=600, PageHeight=800, LeftMargin=50, RightMargin=40, TopMargin=70, BottomMargin=60, Gutter=30, GutterPos=0, TwoPagesOnOne=False, BookFoldPrinting=False, MirrorMargins=False, Orientation=0, LayoutMode=0), **kp})


res['contentSize'] = {k: list(m.getContentSize(v)) for k, v in dict(
    noGutter=ps(Gutter=0),
    left=ps(),
    right=ps(GutterPos=2), #wdGutterPosRight
    top=ps(GutterPos=1),
    mirror=ps(MirrorMargins=True),
    twoLandscape=ps(PageWidth=1200, PageHeight=600, Orientation=1, TwoPagesOnOne=True),
    twoPortrait=ps(PageWidth=600, PageHeight=1600, TwoPagesOnOne=True),
    foldLandscape=ps(PageWidth=1200, PageHeight=600, Orientation=1, BookFoldPrinting=True),
    foldLandscapeOverflow=ps(PageWidth=1700 - 3276.8, PageHeight=1200, Orientation=1, BookFoldPrinting=True),
).items()}

#getImgSizeMax: 以扣除裝訂邊後之版心計算, 含行格線之預留格數
opt = {'imgRatioWidthMax': 0.5, 'imgRatioHeightMax': 1, 'imgHeightReserveLines': None}
res['imgSizeMax'] = [round(v, 6) for v in m.getImgSizeMax(ps(), None, opt)]
res['imgSizeMaxTop'] = [round(v, 6) for v in m.getImgSizeMax(ps(GutterPos=1), None, opt)]
res['imgSizeMaxGrid'] = [round(v, 6) for v in m.getImgSizeMax(ps(GutterPos=1, LayoutMode=2), {'type': 'lines', 'pitch': 20}, {**opt, 'imgHeightReserveLines': 4})] #高640: 32格


#----- 圖片縮放 -----


class Pic:
    #假圖片: 等比例時設一邊而另一邊隨之調整; broken為True者讀寬度即拋錯
    def __init__(self, w, h, start=0, kind=3, broken=False):
        self._w, self._h, self.kind, self.broken = w, h, kind, broken
        self.LockAspectRatio = False
        self.rng = NS(Start=start, Sections=lambda i: NS(Index=1, PageSetup=ps()))
        self.Range = self.rng
        self.Anchor = self.rng
        self.Type = kind

    @property
    def Width(self):
        if self.broken:
            raise ValueError('x')
        return self._w

    @Width.setter
    def Width(self, v):
        self._h = self._h * v / self._w
        self._w = v

    @property
    def Height(self):
        return self._h

    @Height.setter
    def Height(self, v):
        self._w = self._w * v / self._h
        self._h = v

    def size(self):
        return [round(self._w, 3), round(self._h, 3)]


def imgDoc(inline, shapes):
    return NS(InlineShapes=inline, Shapes=shapes, Sections=NS(Count=1))


optImg = {'imgRatioWidthMax': 1, 'imgRatioHeightMax': 1, 'imgHeightReserveLines': None} #版心480×670, 最大480×627.8
ins = [Pic(960, 100, 0), Pic(960, 100, 500), Pic(100, 1255.638, 500), Pic(100, 100, 500), Pic(1, 1, 500, broken=True)]
shs = [Pic(960, 100, 99, 13), Pic(960, 100, 100, 13), Pic(960, 100, 500, 11), Pic(960, 100, 500, 28), Pic(960, 100, 500, 29), Pic(960, 100, 500, 17), Pic(960, 100, 500, 1), Pic(960, 100, 500, 3), Pic(960, 100, 500, 13, True), Pic(960, 100, 500, 17, True)]
n = m.fitImages(imgDoc(ins, shs), 100, 'none.docx', optImg)
res['fitImages'] = {'failed': n, 'inline': [v.size() for v in ins[:4]], 'shapes': [[v.kind, v.rng.Start, v.size()[0]] for v in shs]}


#----- 零寬空格 -----


class ZRange:
    def __init__(self, p, end):
        self.p = p
        self.Start = 10
        self.End = end

    @property
    def Duplicate(self):
        return ZRange(self.p, self.End)

    @property
    def Text(self):
        if self.p.broken:
            raise ValueError('x')
        return self.p.text[:self.End - 10]

    @Text.setter
    def Text(self, v):
        self.p.writes.append(v)

    ShapeRange = property(lambda self: NS(Count=self.p.shapes))
    Fields = property(lambda self: NS(Count=self.p.fields))
    Bookmarks = property(lambda self: self.p.marks)


class ZPara:
    def __init__(self, text, shapes=0, fields=0, marks=(), broken=False):
        self.text, self.shapes, self.fields, self.marks, self.broken = text + '\r', shapes, fields, marks, broken
        self.writes = []

    @property
    def Range(self):
        return ZRange(self, 10 + len(self.text))


res['isZeroWidth'] = [m.isZeroWidthText(v) for v in (Z, Z * 3, '', None, ' ', Z + ' ', 'a' + Z, Z + 'a' + Z, '\u200c', '\ufeff')]
ps1 = [ZPara(Z), ZPara(Z * 2), ZPara(''), ZPara('a' + Z + 'b'), ZPara(Z + 'bold'), ZPara(Z, shapes=1), ZPara(Z, fields=1), ZPara(Z, marks=[NS(Start=10, End=11)]), ZPara(Z, marks=[NS(Start=0, End=99)]), ZPara(Z, broken=True)]
n = m.clearZeroWidthSpace(NS(Paragraphs=ps1))
res['clearZeroWidth'] = {'failed': n, 'writes': [v.writes for v in ps1]}


#----- 字型, 清單間距, 對齊 -----


class Font:
    def __init__(self):
        object.__setattr__(self, 'names', [])

    def __setattr__(self, k, v):
        if v == 'bad':
            raise ValueError('x')
        self.names.append([k, v])


def fontDoc(locks):
    f = Font()
    return NS(Range=lambda: NS(Font=f), ContentControls=[NS(LockContents=v) for v in locks]), f


d, f = fontDoc([True, False, True])
res['fonts'] = [m.applyFonts(d, ['A', 'bad', 'B']), f.names]
d, f = fontDoc([])
res['fontsOk'] = [m.applyFonts(d, ['A', 'B']), f.names]
d, f = fontDoc([True])
res['fontsNone'] = [m.applyFonts(d, v) for v in ([], 'A', None)] + [f.names]


class Fmt:
    #假段落格式: locked為True者設定行距即拋錯
    def __init__(self, locked):
        object.__setattr__(self, 'locked', locked)
        object.__setattr__(self, 'kp', {})

    def __setattr__(self, k, v):
        if self.locked:
            raise ValueError('x')
        self.kp[k] = v


def listPara(kind, text, locked=False):
    return NS(Range=NS(ListFormat=NS(ListType=kind, ListString=text)), Format=Fmt(locked))


pl = [listPara(0, ''), listPara(3, 'x'), listPara(0, '1.'), listPara(1, '1.', True), listPara(3, 'x', True)]
res['listSpacing'] = [m.setListSpacing(NS(Paragraphs=pl)), [v.Format.kp for v in pl]]


class AlignPara:
    def __init__(self, alignment=0, level=10, table=False, images=0, locked=False):
        self.a, self.OutlineLevel, self.locked = alignment, level, locked
        self.Range = NS(Information=lambda k: table and k == 12, InlineShapes=NS(Count=images))

    @property
    def Alignment(self):
        return self.a

    @Alignment.setter
    def Alignment(self, v):
        if self.locked:
            raise ValueError('x')
        self.a = v


pa = [AlignPara(), AlignPara(2), AlignPara(1), AlignPara(level=1), AlignPara(table=True), AlignPara(images=1), AlignPara(locked=True)]
res['alignment'] = [m.setAlignment(NS(Paragraphs=pa)), [v.a for v in pa]]


#----- SVG -----


NSV = 'xmlns="http://www.w3.org/2000/svg"'
BODY = '<rect width="9" height="9"/>'
fpSecret = os.path.join(fdW, 'secret.txt')
with open(fpSecret, 'w') as fo:
    fo.write('<b>') #若讀取外部實體, 其內容會使解析失敗
svgs = dict(
    ok=f'<svg {NSV}>{BODY}</svg>',
    bom='\ufeff' + f'<svg {NSV}>{BODY}</svg>',
    decl=f'<?xml version="1.0" encoding="UTF-8"?>\n<!-- c -->\n<svg {NSV}>{BODY}</svg>',
    doctype=f'<?xml version="1.0"?><!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://127.0.0.1:9/svg11.dtd"><svg {NSV}>{BODY}</svg>',
    prefix='<s:svg xmlns:s="http://www.w3.org/2000/svg"><s:rect width="9" height="9"/></s:svg>',
    entity=f'<!DOCTYPE svg [<!ENTITY a "x">]><svg {NSV}><text>&a;</text></svg>',
    external=f'<!DOCTYPE svg [<!ENTITY a SYSTEM "file:///{fpSecret}">]><svg {NSV}><text>&a;</text></svg>',
    utf16=f'<?xml version="1.0" encoding="UTF-16"?><svg {NSV}>{BODY}</svg>'.encode('utf-16'),
    big5=f'<?xml version="1.0" encoding="big5"?><svg {NSV}><text>\u4e2d\u6587</text></svg>'.encode('big5'),
    latin1=f'<?xml version="1.0" encoding="ISO-8859-1"?><svg {NSV}><text>\xe9</text></svg>'.encode('latin-1'),
    empty='',
    space=' \n ',
    text='not xml',
    broken=f'<svg {NSV}><rect',
    unclosed=f'<svg {NSV}>{BODY}',
    trailing=f'<svg {NSV}>{BODY}</svg><p>',
    html='<html><body>x</body></html>',
    noNamespace='<svg width="9" height="9"/>',
    otherNamespace='<svg xmlns="http://example.com/x"/>',
    innerSvg=f'<div><svg {NSV}/></div>',
    badEncoding=f'<?xml version="1.0" encoding="nope"?><svg {NSV}/>',
    wrongEncoding=f'<?xml version="1.0" encoding="UTF-8"?><svg {NSV}><text>\u4e2d</text></svg>'.encode('big5'),
    png=b'\x89PNG\r\n\x1a\n' + bytes(20),
    bomb='<!DOCTYPE svg [<!ENTITY a "' + 'x' * 1000 + '">' + ''.join(f'<!ENTITY {chr(98 + i)} "{("&" + chr(97 + i) + ";") * 10}">' for i in range(8)) + f']><svg {NSV}>&i;</svg>',
)
res['svg'] = {}
for k, v in svgs.items():
    fp = os.path.join(fdW, f'{k}.svg')
    with open(fp, 'wb') as fo:
        fo.write(v if isinstance(v, bytes) else v.encode('utf-8'))
    res['svg'][k] = m.isBadSvg(fp)
fpUp = os.path.join(fdW, 'UPPER.SVG')
fpPng = os.path.join(fdW, 'x.png')
for fp in (fpUp, fpPng):
    open(fp, 'w').close()
res['svgScope'] = [m.isBadSvg(fpUp), m.isBadSvg(fpPng), m.isBadSvg(os.path.join(fdW, 'none.svg')), m.isBadSvg('http://127.0.0.1:9/a.svg'), m.isBadSvg(fdW)]


#----- 內嵌 -----


class Link:
    #假連結圖: 斷開連結後不再是連結圖; canBreak為False者斷不開
    def __init__(self, fp, canBreak=True):
        self.fp, self.canBreak, self.linked, self.breaks = fp, canBreak, True, 0
        self.SavePictureWithDocument = False

    @property
    def SourceFullName(self):
        if not self.linked:
            raise ValueError('x')
        return self.fp

    def BreakLink(self):
        self.breaks += 1
        if self.canBreak:
            self.linked = False


ls = [Link(os.path.join(fdW, 'ok.svg')), Link(os.path.join(fdW, 'broken.svg')), Link('C:/none/a.png', False), Link(fpPng)]
r = m.embedLinkedPictures(NS(InlineShapes=[NS(LinkFormat=v) for v in ls[:3]], Shapes=[NS(LinkFormat=ls[3])]))
res['embed'] = [[os.path.basename(v) for v in r], [v.breaks for v in ls]]


#----- 完整流程(core): 後處理失敗不影響轉檔, 引數與時限 -----


def runCore(inp, broken=(), files=None):
    #broken: 使拋錯之步驟函數名; 回傳{ state, stderr, open, save, begin, order }
    doc = MagicMock()
    doc.Content.Start = 5
    app = MagicMock()
    app.ProtectedViewWindows.Count = 0
    app.Documents.Open.return_value = doc
    order = []
    begun = []
    posIns = []
    names = ('applyFonts', 'fitImages', 'setListSpacing', 'setAlignment', 'clearZeroWidthSpace')
    bk = {k: getattr(m, k) for k in names}

    def step(k):
        def f(*args):
            order.append(k)
            if k == 'fitImages':
                posIns.append(args[1])
            if k in broken:
                raise ValueError('C:/secret/x.docx')
            return 0
        return f

    for k in names:
        setattr(m, k, step(k))
    bkDispatchEx = m.wc.DispatchEx
    bkBegin = m.WordGuard.begin
    m.wc.DispatchEx = lambda name: app
    m.WordGuard.begin = lambda self, limit, fps: begun.append([limit, fps])
    base = {'fpInSrc': 'C:/none/in.html', 'fpInTemp': 'C:/none/tpl.docx', 'fpOut': 'C:/none/out.docx', 'fontFamilies': ['x'], 'imgRatioWidthMax': 1, 'imgRatioHeightMax': 1}
    b64 = base64.b64encode(json.dumps({**base, **inp}).encode('utf-8')).decode('ascii')
    err = io.StringIO()
    try:
        with contextlib.redirect_stderr(err):
            state = m.core(b64)
    finally:
        m.wc.DispatchEx = bkDispatchEx
        m.WordGuard.begin = bkBegin
        for k in names:
            setattr(m, k, bk[k])
    return {'state': state, 'stderr': err.getvalue().splitlines(), 'open': [list(c.args) for c in app.Documents.Open.call_args_list], 'save': [list(c.args) for c in doc.SaveAs2.call_args_list], 'begin': begun, 'order': order, 'posIns': posIns, 'security': app.AutomationSecurity, 'quit': app.Quit.call_count}


res['core'] = runCore({'timeLimit': 5000})
res['coreNoLimit'] = runCore({})['begin']
res['coreBroken'] = {k: {kk: v for kk, v in runCore({}, (k,)).items() if kk in ('state', 'stderr', 'order')} for k in ('applyFonts', 'fitImages', 'setListSpacing', 'setAlignment', 'clearZeroWidthSpace')}
res['coreBadInput'] = attempt(lambda: m.core('***'))

print(json.dumps(res)) #ASCII輸出(含\uXXXX跳脫), 不受管線字碼頁影響
