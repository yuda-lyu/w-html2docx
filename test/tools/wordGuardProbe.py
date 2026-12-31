#測試輔助(可自行以 python -I -B 執行): 載入srcPython/wordGuard.py, 不啟動Word而驗證其純函數, 登錄清理與到時回收
#  用法: python -I -B wordGuardProbe.py <wordGuard.py之絕對路徑> <工作夾之絕對路徑>
#  前提: 已安裝pywin32(建置轉檔器之相依)
#  Word之替身: 一個停住之python子行程(可帶/Automation引數, 可占住一個另存暫存檔), 視窗清單與映像名以替身函數提供; 登錄以記憶體之替身提供
#  到時, 收尾與結束各情境會結束行程, 故各於獨立之子行程執行(--run), 由父行程收離開碼與輸出, 分兩批, 每批同時進行
#  輸出: 一行JSON, 各鍵為檢查項, 值為觀察結果(由unit-wordGuard.test.mjs逐項斷言); 本檔不含個別轉檔器之內容, 可隨wordGuard.py原檔複製
import contextlib
import ctypes
import importlib.util
import io
import json
import os
import subprocess
import sys
import threading
import time


def load(fp):
    spec = importlib.util.spec_from_file_location('wordGuardUnderTest', fp)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


def startHolder(args, fpsHold=()):
    #停住之子行程, 有給fpsHold者占住各檔(他行程此時無法刪除); 印READY後停住至多60秒
    code = 'import sys,time\nhs = [open(v, "r") for v in sys.argv[1].split("|") if v != "-"]\nprint("READY", flush=True)\ntime.sleep(60)'
    p = subprocess.Popen([sys.executable, '-I', '-c', code, '|'.join(fpsHold) or '-'] + args, stdout=subprocess.PIPE, creationflags=subprocess.CREATE_NO_WINDOW)
    p.stdout.readline()
    return p


def openHandle(wg, pid):
    return wg.kernel32.OpenProcess(wg.PROCESS_TERMINATE | wg.PROCESS_QUERY_LIMITED_INFORMATION | wg.SYNCHRONIZE, False, pid)


#----- 會結束行程之情境, 於子行程執行 -----


def runScenario(name, fpWg, fd, pidWord):
    wg = load(fpWg)
    g = wg.WordGuard()
    fpTpl = os.path.join(fd, 'tpl.docx')
    fpOut = os.path.join(fd, 'out.docx')
    hang = lambda: threading.Event().wait(30) #主執行緒停在COM呼叫之替身
    imageReal = wg.getProcessImage
    windowsOwn = [{'hwnd': 1, 'pid': 0, 'title': 'tpl.docx - Word'}, {'hwnd': 9, 'pid': 0, 'title': ''}]

    #g, 已開一份文件之狀態
    def attach():
        g.version = 'wordGuardProbe' #登錄內無此版本, 讀取為空
        g.hwnds = [1]
        g.pid = pidWord
        g.handle = openHandle(wg, pidWord)
        g._attached.set()

    wg.getProcessImage = lambda handle: 'WINWORD.EXE'
    wg.listWordWindows = lambda pid=None: windowsOwn
    ms = 700

    if name in ('own', 'foreign', 'image', 'cmdline', 'older', 'saving', 'saving-mso', 'gone'):
        if name == 'foreign':
            wg.listWordWindows = lambda pid=None: windowsOwn + [{'hwnd': 2, 'pid': 0, 'title': 'letter.docx - Word'}]
        if name == 'image':
            wg.getProcessImage = imageReal
        g.begin(ms, [fpTpl, fpOut])
        attach()
        if name == 'saving':
            #另存期間: ~$tpl.docx於登記前已存在(他人所有), ~$out.docx於登記後出現; ~WRD0001.tmp由Word占住, ~WRD0002.tmp無人使用
            g._expectOwnerFile(fpTpl)
            g.willSave(fpOut)
            open(os.path.join(fd, '~$out.docx'), 'w').close()
        if name == 'saving-mso':
            g.willSave(fpOut) #同夾各檔由何者占住見SAVING_MSO_FILES
        hang()
    elif name in ('open-none', 'open-raised'):
        #開檔沒有開成而於關閉期間到時: 他人於同一實例所開之同名文件不得當成本行程正在開啟者
        app = Opener(None if name == 'open-none' else OSError('x'))
        wg.listWordWindows = lambda pid=None: []
        g.begin(ms, [fpTpl, fpOut])
        attach()
        g.hwnds = []
        try:
            g.openDoc(app, fpTpl, True)
        except Exception:
            pass
        wg.listWordWindows = lambda pid=None: [{'hwnd': 2, 'pid': 0, 'title': 'tpl.docx - Word'}]
        g.conclude('error: X: y')
        hang()
    elif name in NAMES_RAISED:
        runRaised(name, wg, g, attach, fpTpl, [fpTpl, fpOut], ms)
    elif name == 'recovery':
        #文件復原之紀錄: 由認定行程起至到時清除止. 認定當下已有之KEY_BEFORE(他人先前所留, 行程代號已被新起之Word改為自己)不動, 其後才有之本次者移除
        reg = FakeReg({'DisabledItems': {}, 'DocumentRecovery': {}, KEY_BEFORE: {'v': recoveryItem(pidWord, fpTpl)}})
        real = wg.Resiliency
        wg.Resiliency = lambda version: real(version, reg)
        app = type('App', (), {'Version': '16.0', 'Caption': ''})()
        wg.listWordWindows = lambda pid=None: [{'hwnd': 1, 'pid': pidWord, 'title': app.Caption}]
        g.attach(app)
        g.titleBase = 'Word'
        g.hwnds = [1]
        wg.listWordWindows = lambda pid=None: windowsOwn
        for i, fp in enumerate((fpTpl, fpOut)):
            reg.keys[f'DocumentRecovery\\0000000{i}'] = {'v': recoveryItem(pidWord, fp)}
        recover = g._recover

        def recoverAndTell():
            recover()
            wg.note(' '.join(sorted(reg.keys)))

        g._recover = recoverAndTell
        g.begin(ms, [fpTpl, fpOut])
        hang()
    elif name == 'unidentified':
        wg.ATTACH_GRACE = 0.3
        g.begin(ms, [fpTpl, fpOut])
        hang()
    elif name == 'recover-error':
        wg.listWordWindows = lambda pid=None: 1 / 0
        g.begin(ms, [fpTpl, fpOut])
        attach()
        hang()
    elif name == 'no-limit':
        g.begin(0, [fpTpl, fpOut])
        attach()
        threading.Event().wait(1.2)
        g.finish()
        g.exit('success')
    elif name == 'finished-before':
        g.begin(ms, [fpTpl, fpOut])
        attach()
        g.conclude('success')
        g.finish()
        threading.Event().wait(1.2) #其後逾時限亦不算逾時
        g.exit('success')
    elif name == 'failed':
        g.begin(ms, [fpTpl, fpOut])
        g.conclude('error: X: y')
        g.finish()
        g.exit('error: X: y')
    elif name == 'expired-while-closing':
        #結果已定而關閉文件時到時: finish不返回, 只輸出逾時一行
        g.begin(ms, [fpTpl, fpOut])
        attach()
        g.conclude('success')
        threading.Event().wait(1.2)
        g.finish()
        g.exit('success')
    elif name in ('hung-after-word-gone', 'hung-after-word-gone-error'):
        #Word已不在而主執行緒停住: 由監看代為輸出結果並結束
        wg.EXIT_GRACE = 0.4
        g.begin(0, [fpTpl, fpOut])
        attach()
        g.conclude('success' if name == 'hung-after-word-gone' else 'error: X: y')
        wg.kernel32.TerminateProcess(g.handle, 0)
        hang()
    elif name == 'hung-while-word-alive':
        #Word仍在者不代為結束, 由時限處理
        wg.EXIT_GRACE = 0.2
        g.begin(1500, [fpTpl, fpOut])
        attach()
        g.conclude('success')
        hang()
    elif name in NAMES_CLOSING:
        runClosing(name, wg, g, attach, windowsOwn, [fpTpl, fpOut], fd)
    print('not reached')


#開檔拋錯而文件其實已開啟, 或開檔前他人已開同名文件, 其後到時之情境
NAMES_RAISED = ('raised-opened', 'raised-opened-late', 'raised-before', 'opening-own', 'raised-registering', 'raised-judging')


def runRaised(name, wg, g, attach, fp, fps, ms):
    #各視窗: BLANK為沒有文件時之視窗(第一份文件沿用之), OWN為本行程所開者, OTHER為他人所開之同名文件; 皆於Open期間或其前後才出現
    BLANK, OWN, OTHER = [{'hwnd': h, 'pid': 0, 'title': v} for h, v in ((1, 'Word'), (1, 'tpl.docx  -  相容模式 - Word'), (2, 'tpl.docx - Word'))]
    wins = [OTHER] if 'before' in name else [BLANK]
    judging, opened = threading.Event(), threading.Event()
    main = threading.get_ident()

    def listWins(pid=None):
        if name == 'raised-judging' and threading.get_ident() != main:
            #另一執行緒之判定已開始(已讀登記), 此時本執行緒才開始開檔; 開檔須等判定完成, 故此處等不到它
            judging.set()
            opened.wait(1)
        return list(wins)

    wg.listWordWindows = listWins
    hang = lambda: threading.Event().wait(30)

    class App:
        def Open(self, *args):
            wins[:] = [w for w in wins if w is not BLANK] + [OWN]
            opened.set()
            if name.startswith('opening-'):
                hang()
            raise OSError('x')

    app = App()
    app.Documents = app

    class Hwnds(list):
        #視窗登記之後, 「正在開啟」取消之前, 另一執行緒恰於此時判定(到時); 判定須等登記完成, 故此處等不到它
        def extend(self, vs):
            super().extend(vs)
            wins.append(OTHER)
            self.t = threading.Thread(target=g._recoverSafely, daemon=True)
            self.t.start()
            self.t.join(1)

    isRace = name in ('raised-registering', 'raised-judging')
    g.begin(ms if not isRace else 5000, fps)
    attach()
    g.hwnds = Hwnds() if name == 'raised-registering' else []
    if name == 'raised-judging':
        t = threading.Thread(target=g._recoverSafely, daemon=True)
        t.start()
        judging.wait(10)
    try:
        g.openDoc(app, fp, True)
    except (OSError, wg.WordOpenError):
        pass
    if name == 'raised-opened-late':
        wins.append(OTHER) #拋錯之後他人才開之同名文件
    if isRace:
        (t if name == 'raised-judging' else g.hwnds.t).join(20)
        g.conclude('error: X: y')
        g.finish()
        g.exit('error: X: y')
    hang()


#收尾(結果已定之後)未能正常完成或停住之情境
NAMES_CLOSING = (
    'close-failed', 'close-failed-success', 'close-foreign', 'close-unidentified', 'close-error', 'close-gone',
    'quit-exits', 'quit-stays', 'quit-unidentified',
    'close-then-limit', 'limit-then-close', 'limit-while-waiting',
    'hung-closing', 'hung-closing-error', 'hung-closing-foreign', 'hung-release', 'closing-in-time', 'close-over',
)


def runClosing(name, wg, g, attach, windowsOwn, fps, fd):
    #close-*: 文件關不掉或Quit拋錯者, 呼叫recover(False); quit-*: Quit已接受而仍有異狀者, 呼叫recover(True)
    #  *limit*: 收尾之回收與到時相遇, stderr以recovering與recovered記下每一次回收之始末; close-over: 收尾之回收進行中而逾收尾之上限
    #  hung-*: Close, Quit或釋放COM物件不返回, 由監看處理; 其中hung-closing-error, hung-release同真實之情形, Word一被結束主執行緒即返回而往下走(此時監看仍在清理, 清理放慢以驗其做完)
    state = 'success' if name in ('close-failed-success', 'hung-closing', 'hung-release', 'closing-in-time') else 'error: X: y'
    wait = lambda sec: threading.Event().wait(sec)
    if name.endswith('-foreign'):
        wg.listWordWindows = lambda pid=None: windowsOwn + [{'hwnd': 2, 'pid': 0, 'title': 'letter.docx - Word'}]
    if name == 'close-error':
        wg.listWordWindows = lambda pid=None: 1 / 0
    if 'limit' in name or name == 'close-over':
        recover = g._recover
        g._recover = lambda: (wg.note('recovering'), recover(), wait(1.2), wg.note('recovered'))
    if name.startswith('hung-') or name == 'close-over':
        wg.CLOSE_LIMIT = 0.5
    if name.startswith('hung-'):
        clean = wg.Resiliency.clean
        wg.Resiliency.clean = lambda *args: (wait(0.5), clean(*args))[1]
    if name == 'closing-in-time':
        wg.CLOSE_LIMIT = 1

    g.begin({'close-then-limit': 700, 'limit-then-close': 300, 'limit-while-waiting': 700, 'hung-closing-error': 5000}.get(name, 0), fps)
    if not name.endswith('-unidentified'):
        attach()
    if name in ('close-failed', 'hung-closing-error', 'hung-release'):
        g.willSave(fps[1])
        open(os.path.join(fd, '~$out.docx'), 'w').close()
    if name == 'close-gone':
        wg.kernel32.TerminateProcess(g.handle, 0)
        wg.isExited(g.handle, 5000)
    if name == 'closing-in-time':
        wait(1.3) #上限自結果已定起算, 此前之時間不計
    g.conclude(state)
    if name == 'hung-release':
        g.finish()
    if name in ('hung-closing-error', 'hung-release'):
        wg.isExited(g.handle, 30000)
        if name == 'hung-closing-error':
            g.recover(True)
    elif name.startswith('hung-'):
        wait(30)
    elif name == 'closing-in-time':
        wait(0.4)
    elif name in ('quit-exits', 'quit-stays', 'quit-unidentified', 'limit-while-waiting'):
        if name == 'quit-exits':
            threading.Timer(0.4, lambda: wg.kernel32.TerminateProcess(g.handle, 0)).start()
        if name == 'quit-stays':
            wg.QUIT_GRACE = 1
        t = time.monotonic()
        g.recover(True)
        wg.note('waited ' + ('briefly' if time.monotonic() - t < 5 else 'long'))
    else:
        if name == 'limit-then-close':
            wait(0.9)
        g.recover(False)
    g.finish()
    g.exit(state)


#saving-mso各檔於到時當下由何者占住: word為本行程所起之Word(結束後即釋放), other為他行程(結束後仍占住), 空字串為無人使用
SAVING_MSO_FILES = {'mso5EB0.tmp': 'word', 'msoffice.tmp': 'word', 'mso1A2B.tmp': 'other', '~WRD0003.tmp': 'other', 'mso0C0C.tmp': ''}


class Opener:
    #Word之替身: Documents.Open回傳r, r為例外者拋出; during記下呼叫當下看守所登記之正在開啟之檔
    def __init__(self, r, g=None):
        self.r = r
        self.g = g
        self.during = []
        self.Documents = self

    def Open(self, *args):
        if self.g is not None:
            self.during.append(os.path.basename(self.g.fpOpening))
        if isinstance(self.r, Exception):
            raise self.r
        return self.r


def startScenario(name, fpWg, fdRoot):
    fd = os.path.join(fdRoot, name)
    os.makedirs(fd, exist_ok=True)
    fpHold = []
    other = None
    if name == 'saving':
        fpHold = [os.path.join(fd, '~WRD0001.tmp')]
        for fn in ('~WRD0001.tmp', '~WRD0002.tmp', '~$tpl.docx'):
            open(os.path.join(fd, fn), 'w').close()
    if name == 'saving-mso':
        for fn in SAVING_MSO_FILES:
            open(os.path.join(fd, fn), 'w').close()
        fpHold = [os.path.join(fd, fn) for fn, by in SAVING_MSO_FILES.items() if by == 'word']
        other = startHolder([], [os.path.join(fd, fn) for fn, by in SAVING_MSO_FILES.items() if by == 'other'])

    #word, 替身: 'older'須早於轉檔器建立, 其餘須晚於轉檔器建立, 故由轉檔器之行程先起, 再起替身並把其代號交給它
    args = [] if name == 'cmdline' else ['/Automation']
    word = startHolder(args, fpHold) if name == 'older' else None
    p = subprocess.Popen([sys.executable, '-I', '-B', os.path.abspath(__file__), '--run', name, fpWg, fd], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding='utf-8', errors='replace', creationflags=subprocess.CREATE_NO_WINDOW)
    if word is None:
        word = startHolder(args, fpHold)
    if name == 'gone':
        word.kill()
        word.wait()
    t0 = time.monotonic()
    p.stdin.write(f'{word.pid}\n')
    p.stdin.flush()
    return {'name': name, 'p': p, 'word': word, 'other': other, 'fd': fd, 't0': t0}


def endScenario(s):
    #自起跑起逾40秒仍未結束者為停住: 結束它而不留下行程, 離開碼記為hung
    hung = False
    try:
        out, err = s['p'].communicate(timeout=max(1, 40 - (time.monotonic() - s['t0'])))
    except subprocess.TimeoutExpired:
        hung = True
        s['p'].kill()
        out, err = s['p'].communicate()
    alive = s['word'].poll() is None
    if alive:
        s['word'].kill()
    s['word'].wait()
    if s['other'] is not None:
        s['other'].kill()
        s['other'].wait()
    return {'code': 'hung' if hung else s['p'].returncode, 'out': out.splitlines(), 'err': err.splitlines(), 'wordAlive': alive, 'files': sorted(os.listdir(s['fd']))}


#----- 登錄之替身 -----


class FakeReg:
    #keys為{Resiliency下之機碼路徑: {值名: 內容}}, denied為刪除時被拒之值名或機碼路徑
    HKEY_CURRENT_USER = 'HKCU'
    KEY_SET_VALUE = 2

    def __init__(self, keys, onDelete=None, denied=()):
        self.keys = keys
        self.onDelete = onDelete
        self.denied = denied

    def find(self, root, sub):
        base = 'Software\\Microsoft\\Office\\16.0\\Word\\Resiliency\\'
        k = sub[len(base):]
        if root != 'HKCU' or not sub.startswith(base) or k not in self.keys:
            raise FileNotFoundError(2, 'x')
        return k

    def subs(self, k):
        #只列直接之子機碼
        return [v[len(k) + 1:] for v in self.keys if v.startswith(k + '\\') and '\\' not in v[len(k) + 1:]]

    @contextlib.contextmanager
    def OpenKey(self, root, sub, reserved=0, access=1):
        yield self.find(root, sub)

    def EnumKey(self, k, i):
        if i >= len(self.subs(k)):
            raise OSError(259, 'x')
        return self.subs(k)[i]

    def QueryInfoKey(self, k):
        return len(self.subs(k)), len(self.keys[k]), 0

    def DeleteKey(self, root, sub):
        #同winreg: 有子機碼者拒絕, 有值者連同其值一併移除
        k = self.find(root, sub)
        if k in self.denied or len(self.subs(k)) > 0:
            raise PermissionError(5, 'x')
        del self.keys[k]

    def EnumValue(self, k, i):
        kvs = list(self.keys[k].items())
        if i >= len(kvs):
            raise OSError(259, 'x')
        return kvs[i][0], kvs[i][1], 3

    def DeleteValue(self, k, name):
        if name in self.denied:
            raise PermissionError(5, 'x')
        v = self.keys[k].pop(name)
        if self.onDelete:
            self.onDelete(self, k, name, v)


def disabledItem(fp):
    b = (fp + '\0').encode('utf-16-le')
    return (1).to_bytes(4, 'little') + len(b).to_bytes(4, 'little') + bytes(4) + b


def startupItem(pid, fp):
    b = disabledItem(fp)
    return (1).to_bytes(4, 'little') + pid.to_bytes(4, 'little') + bytes(16) + len(b).to_bytes(4, 'little') + b


KEY_BEFORE = 'DocumentRecovery\\0000BEF0'


def recoveryHead(pid, fp, more=0):
    #至路徑為止, 其長度欄為路徑之字數加more
    b = fp.encode('utf-16-le', 'surrogatepass')
    return (4).to_bytes(4, 'little') + pid.to_bytes(4, 'little') + (len(b) // 2 + more).to_bytes(4, 'little') + b


def recoveryItem(pid, fp):
    #同真Word所寫(實測): 其後為檔名之字數與檔名, 再後為時刻等; 總長為奇數
    fn = fp.split('\\')[-1]
    return recoveryHead(pid, fp) + len(fn).to_bytes(4, 'little') + fn.encode('utf-16-le') + bytes(1301)


#----- 主程式 -----


def main(fpWg, fdRoot):
    wg = load(fpWg)
    os.makedirs(fdRoot, exist_ok=True)
    res = {}

    ss = [startScenario(name, fpWg, fdRoot) for name in ('own', 'foreign', 'image', 'cmdline', 'older', 'saving', 'saving-mso', 'gone', 'open-none', 'open-raised', 'recovery', 'unidentified', 'recover-error', 'no-limit', 'finished-before', 'failed', 'expired-while-closing', 'hung-after-word-gone', 'hung-after-word-gone-error', 'hung-while-word-alive')]

    #getTimeLimit
    res['timeLimit'] = [wg.getTimeLimit(v) for v in (None, 0, -1, True, '5', [], float('nan'), float('inf'), 2147483648, 0.5, 5, 2147483647)]

    #saveDocAs, openDoc: 交給Word之引數
    class Rec:
        def __init__(self):
            self.args = []
            self.ActiveWindow = self
            self.Hwnd = 77

        def __call__(self, *args):
            self.args.append(list(args))
            return self

    r = Rec()
    r.SaveAs2 = Rec()
    wg.saveDocAs(r, 'o.docx', 16)
    res['saveArgs'] = r.SaveAs2.args
    app = Rec()
    app.Documents = app
    app.Open = Rec()
    g = wg.WordGuard()
    g.openDoc(app, os.path.join(fdRoot, 'a.docx'), True)
    n1 = len(g.ownerFiles)
    g.openDoc(app, os.path.join(fdRoot, 'b.docx'), False)
    res['openArgs'] = [v[1:] for v in app.Open.args]
    res['openHwnds'] = g.hwnds
    res['openOwnerFiles'] = [n1, [os.path.basename(v) for v in g.ownerFiles], g.fpOpening]

    #openDoc: 沒有開成者(Open回傳空值, 拋錯)之例外, stderr, 開啟當下與其後之登記; fp帶資料夾名, 供驗訊息不含路徑
    listReal = wg.listWordWindows

    def openWith(r, readOnly):
        g = wg.WordGuard()
        app = Opener(r, g)
        wg.listWordWindows = lambda pid=None: []
        err = io.StringIO()
        e1 = None
        with contextlib.redirect_stderr(err):
            try:
                g.openDoc(app, os.path.join(fdRoot, 'secret-folder', 'c.docx'), readOnly)
            except Exception as e:
                e1 = e
        return {'type': type(e1).__name__, 'msg': str(e1), 'same': e1 is r, 'err': err.getvalue().splitlines(), 'during': app.during, 'after': g.fpOpening, 'hwnds': g.hwnds}

    res['openNone'] = [openWith(None, v) for v in (True, False)]
    res['openRaised'] = openWith(OSError('from Word'), True)

    #openDoc與getRaisedDocs: 開檔拋錯或回傳空值而文件其實已開啟者, 與他人之同名文件之分辨
    #  before, after為開檔前後之視窗[代號, 標題]; docs為收尾時實例內之文件[代號, 路徑, 名稱], 名稱供辨認所得者; r為Open之回傳(數字為視窗代號, 'no-window'為取不到代號之文件)或拋出之例外
    fpC = os.path.join(fdRoot, 'c.docx')
    fpOther = os.path.join(fdRoot, 'other', 'c.docx')

    class Doc:
        def __init__(self, hwnd, fp='', name=''):
            self.FullName = fp
            self.name = name
            if hwnd != 'no-window':
                self.ActiveWindow = self
                self.Hwnd = hwnd

    class Docs:
        #fails為列舉時先拋錯之次數; calls為列舉之次數; opens為開檔之次數
        def __init__(self, r, docs, fails):
            self.r, self.docs, self.fails, self.calls, self.opens = r, docs, fails, 0, 0

        def Open(self, *args):
            self.opens += 1
            wins[0] = wins[1]
            if isinstance(self.r, Exception):
                raise self.r
            return None if self.r is None else Doc(self.r)

        def __iter__(self):
            self.calls += 1
            if self.calls <= self.fails:
                raise OSError('busy')
            return iter([Doc(*v) for v in self.docs])

    def raised(r, before, after, docs=(), fails=0, titleBase='Word', own=(), pid=7, readOnly=True):
        #回傳[例外, 登記之視窗, 收尾時應關閉之文件, 列舉文件之次數, 等待之秒數, stderr, 正在開啟之登記, 所列視窗之行程, 開檔之次數, 登記之~$檔數]
        wins[:] = [[{'hwnd': h, 'pid': 7, 'title': t} for h, t in vs] for vs in (before, after)]
        pids = []
        wg.listWordWindows = lambda pid=None: (pids.append(pid), wins[0])[1]
        g = wg.WordGuard()
        g.pid = pid
        g.titleBase = titleBase
        g.hwnds = list(own)
        app = Docs(r, docs, fails)
        app.Documents = app
        err = io.StringIO()
        e1 = None
        sleeps = []
        sleepReal, time.sleep = time.sleep, sleeps.append
        try:
            with contextlib.redirect_stderr(err):
                try:
                    g.openDoc(app, fpC, readOnly)
                except Exception as e:
                    e1 = e
                ds = g.getRaisedDocs(app)
        except Exception as e:
            return f'{type(e).__name__}: {e}'
        finally:
            time.sleep = sleepReal
        return [str(e1) if e1 is not None else '', g.hwnds, ds if ds is None else [d.name for d in ds], app.calls, sleeps, err.getvalue().splitlines(), g.fpOpening, sorted(set(pids), key=str), app.opens, len(g.ownerFiles)]

    wins = [[], []]
    E = OSError('from Word')
    BLANK = [1, 'Word'], [9, '']
    OWN = [1, 'c.docx  -  相容模式 - Word'], [9, '']
    OTHER = [2, 'c.docx - Word']
    res['raised'] = {
        'opened': raised(E, BLANK, OWN, [[1, fpC, 'own']]),
        'opened-none': raised(None, BLANK, OWN, [[1, fpC, 'own']]),
        'opened-new-window': raised(E, [[5, 'tpl.docx - Word']], [[5, 'tpl.docx - Word'], [6, 'C - Word']], [[5, os.path.join(fdRoot, 'tpl.docx'), 'tpl'], [6, fpC.upper(), 'own']], own=[5]), #不顯示副檔名, 大小寫不同
        'not-opened': raised(E, BLANK, BLANK, [[3, fpC, 'late']]),
        'not-opened-blank': raised(E, [], [[5, 'C Word']], [[5, fpC, 'x']], titleBase='C Word'), #沒有文件之視窗之標題恰以檔名開頭
        'other-before': raised(2, [OTHER], [OTHER], [[2, fpC, 'other']]),
        'other-before-writable': raised(2, [OTHER], [OTHER], [[2, fpC, 'other']], readOnly=False),
        'other-before-no-ext': raised(2, [[2, 'C - Word']], [[2, 'C - Word']], [[2, fpC, 'other']]),
        'other-name-before': raised(1, [[2, 'letter.docx - Word']], [[2, 'letter.docx - Word'], OWN[0]]), #他人先前已開他種檔名者照常開檔
        'other-during': raised(E, BLANK, [OTHER, OWN[0]], [[2, fpOther, 'other'], [1, fpC, 'own']]), #開檔期間他人亦開同名者: 視窗無從分辨而不登記, 路徑可分辨
        'other-name-during': raised(E, BLANK, [[1, 'letter.docx - Word'], [9, '']], [[1, os.path.join(fdRoot, 'letter.docx'), 'other']]), #開檔期間他人開了他種檔名者
        'other-late': raised(E, BLANK, OWN, [[1, fpOther, 'moved'], [3, fpC, 'late']]),
        'busy': raised(E, BLANK, OWN, [[1, fpC, 'own']], fails=9),
        'busy-always': raised(E, BLANK, OWN, [[1, fpC, 'own']], fails=99),
        'unidentified': raised(E, BLANK, OWN, [[1, fpC, 'own']], pid=0),
        'ok': raised(1, BLANK, OWN),
        'ok-again': raised(1, OWN, OWN, own=[1]), #本行程自己已開者
        'ok-no-window': raised('no-window', BLANK, OWN),
        #行程未認定者: 所列含其他Word(如使用者自己者)之同名文件, 照常開檔而只比對其視窗
        'unidentified-ok': raised(1, [OTHER], [OTHER, OWN[0]], pid=0),
        'unidentified-is-other': raised(2, [OTHER], [OTHER], [[2, fpC, 'other']], pid=0),
        'unidentified-other': raised(E, [OTHER], [OTHER], [[2, fpC, 'other']], pid=0),
        'unidentified-other-and-opened': raised(E, [OTHER], [OTHER, OWN[0]], [[2, fpC, 'other'], [1, fpC, 'own']], pid=0),
    }
    wg.listWordWindows = listReal

    #attach: 設定值; 認定失敗不影響轉檔
    err = io.StringIO()
    app = Rec()
    g = wg.WordGuard()
    g._identify = lambda app: 1 / 0
    with contextlib.redirect_stderr(err):
        g.attach(app)
    res['attach'] = [app.Visible, app.DisplayAlerts, app.AutomationSecurity, g._attached.is_set(), err.getvalue().splitlines()]

    #runStep
    err = io.StringIO()
    called = []

    class PathError(Exception):
        pass

    def fail():
        called.append('fail')
        raise PathError('C:/secret/path.docx')

    with contextlib.redirect_stderr(err):
        wg.runStep('step-zero', lambda: 0)
        wg.runStep('step-count', lambda: 12)
        wg.runStep('step-error', fail)
    res['runStep'] = [called, err.getvalue().splitlines()]

    #listWordWindows: 本行程建立之隱藏視窗(類別同Word之主視窗)
    import win32gui
    wc = win32gui.WNDCLASS()
    wc.lpszClassName = 'OpusApp'
    wc.lpfnWndProc = lambda hwnd, msg, w, l: win32gui.DefWindowProc(hwnd, msg, w, l)
    win32gui.RegisterClass(wc)
    h = win32gui.CreateWindow('OpusApp', 'title of probe', 0, 0, 0, 10, 10, 0, 0, 0, None)
    rs = wg.listWordWindows(os.getpid())
    res['windows'] = [[w['hwnd'] == h, w['pid'] == os.getpid(), w['title']] for w in rs]
    res['windowsAll'] = any(w['hwnd'] == h for w in wg.listWordWindows())
    res['windowsOtherPid'] = len(wg.listWordWindows(os.getppid()))
    win32gui.DestroyWindow(h)

    #countForeignWindows: [視窗標題與代號, 本行程之代號, 開啟中之檔] → 他人文件數
    W = lambda *vs: [{'hwnd': i + 1, 'pid': 1, 'title': v} for i, v in enumerate(vs)]
    res['foreign'] = [wg.countForeignWindows(ws, own, 'Word', fpo) for ws, own, fpo in (
        (W('Word'), [], ''), #尚未開檔
        (W('tpl.docx - Word', ''), [1], ''), #只有自己之文件與輔助視窗
        (W('tpl.docx - Word', '', 'src.html - Word'), [1, 3], ''),
        (W('tpl.docx - Word', '', 'src.html - Word'), [1], 'C:/x/src.html'), #正在開啟, 視窗已出現而未登記
        (W('tpl.docx - Word', '', 'SRC.html - Word', 'src.html - Word'), [1], 'C:/x/src.html'), #同名者至多抵一個
        (W('tpl.docx - Word', '', 'src - Word'), [1], 'C:/x/src.html'), #系統設定為不顯示副檔名
        (W('tpl.docx - Word', '', 'src2.docx - Word'), [1], 'C:/x/src.html'), #檔名僅開頭相同者為他人文件
        (W('tpl.docx - Word', '', 'src.docx - Word'), [1], 'C:/x/src.html'), #副檔名不同者為他人文件
        (W('tpl.docx - Word', '', 'letter.docx - Word'), [1], 'C:/x/src.html'),
        (W('tpl.docx - Word', '', 'letter.docx - Word'), [1], ''),
        (W('a - Word', 'b - Word'), [], ''),
        ([], [1], ''),
        (W('tpl.docx - Word', '', 'src.html - Word'), [1], 'C:/x/SRC.HTML'), #檔名之大小寫不同
    )]

    #行程資訊: 以本行程與一個帶/Automation之子行程驗
    cur = wg.kernel32.GetCurrentProcess()
    holder = startHolder(['/Automation', '\u4e2d\u6587'])
    hh = openHandle(wg, holder.pid)
    res['process'] = {
        'image': wg.getProcessImage(cur).lower() == os.path.basename(sys.executable).lower(),
        'cmdline': '/Automation' in wg.getProcessCommandLine(hh) and '\u4e2d\u6587' in wg.getProcessCommandLine(hh),
        'later': wg.getProcessCreated(hh) > wg.getProcessCreated(cur),
        'exited': [wg.isExited(hh)],
        'invalid': [wg.getProcessImage(None), wg.getProcessCommandLine(None), wg.getProcessCreated(None)],
    }
    holder.kill()
    holder.wait()
    res['process']['exited'].append(wg.isExited(hh, 5000))
    J = wg.judgeWordProcess
    cl = '"C:/x/WINWORD.EXE" /Automation -Embedding'
    res['judge'] = [J('WINWORD.EXE', cl, 5, 4), J('winword.exe', cl.upper(), 5, 4), J('excel.exe', cl, 5, 4), J('', cl, 5, 4), J('WINWORD.EXE', '"C:/x/WINWORD.EXE" -Embedding', 5, 4), J('WINWORD.EXE', '', 5, 4), J('WINWORD.EXE', cl, 4, 4), J('WINWORD.EXE', cl, 3, 4), J('WINWORD.EXE', cl, None, 4), J('WINWORD.EXE', cl, 5, None)]

    #檔案
    res['ownerFiles'] = [[os.path.basename(v) for v in wg.getOwnerFiles(os.path.join(fdRoot, fn))] for fn in ('tpl.docx', 'wh2d-abcdefghij.docx')]
    fpA = os.path.join(fdRoot, 'held.tmp')
    fpB = os.path.join(fdRoot, 'free.tmp')
    for fp in (fpA, fpB):
        open(fp, 'w').close()
    with open(fpA) as f:
        res['openError'] = [wg.getOpenError(fpA), wg.getOpenError(fpB), wg.getOpenError(os.path.join(fdRoot, 'none.tmp'))]
    res['openErrorKept'] = [os.path.exists(fpA), os.path.exists(fpB)]
    res['samePath'] = [wg.isSameFilePath(a, b) for a, b in ((fpA, fpA.upper()), (fpA, fpA.replace('\\', '/')), (fpA, fpB), (os.path.join(fdRoot, 'x', '..', 'held.tmp'), fpA))]
    res['listSaveTempsNoFolder'] = wg.listSaveTemps(os.path.join(fdRoot, 'none', 'x.docx'))

    #另存暫存檔之名稱: 各檔皆由本行程占住, 列出者即為名稱符合者; 其後釋放, 無人使用者一個都不列
    fdN = os.path.join(fdRoot, 'names')
    os.makedirs(fdN, exist_ok=True)
    namesYes = ['~WRD0001.tmp', '~wrl0002.TMP', 'mso5EB0.tmp', 'MSOa9b4.TMP', 'mso0.tmp', 'mso0123456789abcdef.tmp']
    namesNo = ['mso.tmp', 'msoffice.tmp', 'mso12.tmp.docx', 'mso12.tmpx', 'mso12_tmp', 'mso12g.tmp', 'mso-12.tmp', 'mso 12.tmp', '~mso12.tmp', 'xmso12.tmp', 'mso12', 'mso12.docx', 'mso\uff11\uff12.tmp', 'm\u017fo34.tmp', 'WRD0001.tmp', '~WRD0001.docx', 'o.pdf']
    hs = [open(os.path.join(fdN, fn), 'w') for fn in namesYes + namesNo]
    rs = [os.path.basename(v) for v in wg.listSaveTemps(os.path.join(fdN, 'o.pdf'))]
    for h in hs:
        h.close()
    res['saveTempNames'] = {'files': len(os.listdir(fdN)) == len(namesYes) + len(namesNo), 'missed': [v for v in namesYes if v not in rs], 'wrong': [v for v in rs if v not in namesYes], 'released': wg.listSaveTemps(os.path.join(fdN, 'o.pdf'))}

    #登錄: 值之解析, 認定與清理
    res['parseDisabled'] = [wg.parseDisabledItem(v) for v in (disabledItem('C:\\a\\\u4e2d.docx'), b'', b'123', 'text', None, disabledItem(''))]
    res['parseStartup'] = [wg.parseStartupItem(v) for v in (startupItem(4321, 'C:\\a\\b.docx'), b'', disabledItem('C:\\a')[:20], None)]
    A, B, X = 'C:\\a\\tpl.docx', 'C:\\a\\src.html', 'C:\\user\\letter.docx'

    def keysNew():
        return {
            'StartupItems': {'s-own': startupItem(10, A), 's-own2': startupItem(10, B.lower()), 's-otherpid': startupItem(11, A), 's-otherfile': startupItem(10, X)},
            'DisabledItems': {'d-before': disabledItem(A), 'd-own': disabledItem(B), 'd-otherfile': disabledItem(X)},
        }

    def cleanWith(**kp):
        reg = FakeReg(keysNew(), **kp)
        left = wg.Resiliency('16.0', reg).clean(10, [A, B], ['d-before'])
        return [left, sorted(reg.keys['StartupItems']), sorted(reg.keys['DisabledItems'])]

    res['regClean'] = cleanWith()

    #他份Word於清理期間啟動, 把已刪之前者轉為後者(改寫): 回讀後再刪
    moved = []

    def convert(reg, k, name, v):
        if k == 'StartupItems' and len(moved) == 0:
            moved.append(name)
            reg.keys['DisabledItems']['d-moved'] = disabledItem(A)

    res['regConverted'] = cleanWith(onDelete=convert) + [len(moved)]
    res['regDenied'] = cleanWith(denied=('d-own',))
    reg = FakeReg({})
    res['regNoKey'] = wg.Resiliency('16.0', reg).clean(10, [A, B], [])
    res['regOtherVersion'] = wg.Resiliency('15.0', FakeReg(keysNew())).clean(10, [A, B], [])

    #登錄之文件復原紀錄: items為{子機碼: {值名: 內容}}, 回傳[仍留下之數, 清理後之各子機碼與其值名, DocumentRecovery與他處之值是否仍在]
    C = 'C:\\a\\\u4e2d \u6587.docx'

    def cleanRecovery(items, **kp):
        reg = FakeReg({'StartupItems': {'s': startupItem(11, A)}, 'DisabledItems': {'d': disabledItem(X)}, 'DocumentRecovery': {}, **{f'DocumentRecovery\\{k}': v for k, v in items.items()}}, **kp)
        left = wg.Resiliency('16.0', reg).clean(10, [A, B, C], [])
        kept = {k.split('\\', 1)[1]: sorted(v) for k, v in reg.keys.items() if '\\' in k}
        return [left, kept, 'DocumentRecovery' in reg.keys and len(reg.keys['StartupItems']) == 1 and len(reg.keys['DisabledItems']) == 1]

    res['recOwn'] = cleanRecovery({'own-a': {'own-a': recoveryItem(10, A)}, 'own-b': {'own-b': recoveryItem(10, B.upper())}, 'own-c': {'own-c': recoveryItem(10, C)}})
    res['recOthers'] = cleanRecovery({
        'own': {'own': recoveryItem(10, A)},
        'other-pid': {'v': recoveryItem(11, A)},
        'other-file': {'v': recoveryItem(10, X)},
        'other-name': {'v': recoveryItem(10, A + 'x')},
        'no-value': {},
    })
    res['recShapes'] = cleanRecovery({
        'own': {'own': recoveryItem(10, A)},
        'empty': {'v': b''},
        'short': {'v': recoveryItem(10, A)[:11]},
        'no-path': {'v': recoveryItem(10, '')},
        'length-over': {'v': recoveryHead(10, A, 5)},
        'length-huge': {'v': recoveryHead(10, A, 0x7fffff00)},
        'odd-bytes': {'v': recoveryHead(10, A)[:-1]},
        'bad-utf16': {'v': recoveryHead(10, A + '\udc00')},
        'nul-in-path': {'v': recoveryHead(10, A + '\0')},
        'text': {'v': A},
        'number': {'v': 10},
        'none': {'v': None},
    })
    res['recMixed'] = cleanRecovery({'mixed': {'own': recoveryItem(10, A), 'other': recoveryItem(11, X)}, 'nested': {'own': recoveryItem(10, B)}, 'nested\\deep': {}})
    res['recDeniedValue'] = cleanRecovery({'own': {'v-own': recoveryItem(10, A)}, 'own2': {'own2': recoveryItem(10, B)}}, denied=('v-own',))
    res['recDeniedKey'] = cleanRecovery({'own': {'own': recoveryItem(10, A)}, 'own2': {'own2': recoveryItem(10, B)}}, denied=('DocumentRecovery\\own',))

    for s in ss:
        res['s_' + s['name']] = endScenario(s)

    #收尾之各情境, 於前一批結束後才起, 免同時起過多行程
    res['closingDefaults'] = [getattr(wg, k, None) for k in ('QUIT_GRACE', 'CLOSE_LIMIT')]
    for s in [startScenario(name, fpWg, fdRoot) for name in NAMES_CLOSING + NAMES_RAISED]:
        res['s_' + s['name']] = endScenario(s)

    print(json.dumps(res)) #ASCII輸出(含\uXXXX跳脫), 不受管線字碼頁影響


if sys.argv[1] == '--run':
    pidWord = int(sys.stdin.readline())
    runScenario(sys.argv[2], sys.argv[3], sys.argv[4], pidWord)
else:
    main(sys.argv[1], sys.argv[2])
