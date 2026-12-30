#測試輔助(可自行以 python -I -B 執行): 載入srcPython/wordGuard.py, 不啟動Word而驗證其純函數, 登錄清理與到時回收
#  用法: python -I -B wordGuardProbe.py <wordGuard.py之絕對路徑> <工作夾之絕對路徑>
#  前提: 已安裝pywin32(建置轉檔器之相依)
#  Word之替身: 一個停住之python子行程(可帶/Automation引數, 可占住一個另存暫存檔), 視窗清單與映像名以替身函數提供; 登錄以記憶體之替身提供
#  到時與結束各情境會結束行程, 故各於獨立之子行程執行(--run), 由父行程收離開碼與輸出, 全部同時進行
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


def startHolder(args, fpHold=''):
    #停住之子行程, 有給fpHold者占住該檔(他行程此時無法刪除); 印READY後停住至多60秒
    code = 'import sys,time\nh = open(sys.argv[1], "r") if sys.argv[1] != "-" else None\nprint("READY", flush=True)\ntime.sleep(60)'
    p = subprocess.Popen([sys.executable, '-I', '-c', code, fpHold or '-'] + args, stdout=subprocess.PIPE, creationflags=subprocess.CREATE_NO_WINDOW)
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

    if name in ('own', 'foreign', 'image', 'cmdline', 'older', 'saving', 'gone'):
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
    print('not reached')


def startScenario(name, fpWg, fdRoot):
    fd = os.path.join(fdRoot, name)
    os.makedirs(fd, exist_ok=True)
    fpHold = ''
    if name == 'saving':
        fpHold = os.path.join(fd, '~WRD0001.tmp')
        for fn in ('~WRD0001.tmp', '~WRD0002.tmp', '~$tpl.docx'):
            open(os.path.join(fd, fn), 'w').close()

    #word, 替身: 'older'須早於轉檔器建立, 其餘須晚於轉檔器建立, 故由轉檔器之行程先起, 再起替身並把其代號交給它
    args = [] if name == 'cmdline' else ['/Automation']
    word = startHolder(args, fpHold) if name == 'older' else None
    p = subprocess.Popen([sys.executable, '-I', '-B', os.path.abspath(__file__), '--run', name, fpWg, fd], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding='utf-8', creationflags=subprocess.CREATE_NO_WINDOW)
    if word is None:
        word = startHolder(args, fpHold)
    if name == 'gone':
        word.kill()
        word.wait()
    t0 = time.monotonic()
    p.stdin.write(f'{word.pid}\n')
    p.stdin.flush()
    return {'name': name, 'p': p, 'word': word, 'fd': fd, 't0': t0}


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
    return {'code': 'hung' if hung else s['p'].returncode, 'out': out.splitlines(), 'err': err.splitlines(), 'wordAlive': alive, 'files': sorted(os.listdir(s['fd']))}


#----- 登錄之替身 -----


class FakeReg:
    HKEY_CURRENT_USER = 'HKCU'
    KEY_SET_VALUE = 2

    def __init__(self, keys, onDelete=None, denied=()):
        self.keys = keys
        self.onDelete = onDelete
        self.denied = denied

    @contextlib.contextmanager
    def OpenKey(self, root, sub, reserved=0, access=1):
        k = sub.split('\\')[-1]
        if root != 'HKCU' or not sub.startswith('Software\\Microsoft\\Office\\16.0\\Word\\Resiliency\\') or k not in self.keys:
            raise FileNotFoundError(2, 'x')
        yield k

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


#----- 主程式 -----


def main(fpWg, fdRoot):
    wg = load(fpWg)
    os.makedirs(fdRoot, exist_ok=True)
    res = {}

    ss = [startScenario(name, fpWg, fdRoot) for name in ('own', 'foreign', 'image', 'cmdline', 'older', 'saving', 'gone', 'unidentified', 'recover-error', 'no-limit', 'finished-before', 'failed', 'expired-while-closing', 'hung-after-word-gone', 'hung-after-word-gone-error', 'hung-while-word-alive')]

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

    for s in ss:
        res['s_' + s['name']] = endScenario(s)

    print(json.dumps(res)) #ASCII輸出(含\uXXXX跳脫), 不受管線字碼頁影響


if sys.argv[1] == '--run':
    pidWord = int(sys.stdin.readline())
    runScenario(sys.argv[2], sys.argv[3], sys.argv[4], pidWord)
else:
    main(sys.argv[1], sys.argv[2])
