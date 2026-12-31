#以COM驅動本機Word之轉檔器之共通部分: 啟動設定, 時限與回收, 文件開啟與另存之固定引數, 後處理警告, 輸出與結束
#  本檔不含個別轉檔器之內容, 供以pywin32驅動Word之轉檔器原檔複製使用; 用法: 建立WordGuard後依序呼叫
#    begin(時限, 本次之檔) → DispatchEx → attach(app) → openDoc, runStep, willSave與saveDocAs → conclude(結果) → 關閉文件與結束Word → finish() → 釋放COM物件 → exit(結果)
#  規則與實測依據見sgud/rule/rulebook.md之R-WORD與R-POST
import ctypes
import os
import re
import sys
import threading
import time
from ctypes import wintypes


TIME_LIMIT_MAX = 2147483647 #時限毫秒之上限(同呼叫端之計時上限), 超出視為不限時
WATCH_INTERVAL = 0.2 #監看之間隔秒數
ATTACH_GRACE = 10 #到時而Word仍在啟動中(尚未認定行程)者, 再等待之秒數
KILL_WAIT = 10 #強制結束後等待行程消失之秒數
EXIT_GRACE = 10 #Word已不在而本行程仍未自行結束者, 由監看代為輸出並結束之秒數

MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3 #msoAutomationSecurityForceDisable, 開檔時一律不執行巨集

PROCESS_TERMINATE = 0x0001
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
SYNCHRONIZE = 0x00100000
WAIT_OBJECT_0 = 0
ERROR_SHARING_VIOLATION = 32
ProcessCommandLineInformation = 60


kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
user32 = ctypes.WinDLL('user32', use_last_error=True)
ntdll = ctypes.WinDLL('ntdll')

kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
kernel32.OpenProcess.restype = wintypes.HANDLE
kernel32.GetCurrentProcess.argtypes = []
kernel32.GetCurrentProcess.restype = wintypes.HANDLE
kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
kernel32.TerminateProcess.argtypes = [wintypes.HANDLE, wintypes.UINT]
kernel32.TerminateProcess.restype = wintypes.BOOL
kernel32.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
kernel32.WaitForSingleObject.restype = wintypes.DWORD
kernel32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]
kernel32.QueryFullProcessImageNameW.restype = wintypes.BOOL
kernel32.GetProcessTimes.argtypes = [wintypes.HANDLE] + [ctypes.POINTER(wintypes.FILETIME)] * 4
kernel32.GetProcessTimes.restype = wintypes.BOOL
kernel32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
kernel32.CreateFileW.restype = wintypes.HANDLE
ntdll.NtQueryInformationProcess.argtypes = [wintypes.HANDLE, ctypes.c_int, ctypes.c_void_p, wintypes.ULONG, ctypes.POINTER(wintypes.ULONG)]
ntdll.NtQueryInformationProcess.restype = ctypes.c_long

WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
user32.EnumWindows.argtypes = [WNDENUMPROC, wintypes.LPARAM]
user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]


def note(msg):
    #寫一行至stderr並沖出; 寫不出(管線已關)不影響流程
    try:
        print(msg, file=sys.stderr, flush=True)
    except:
        pass


def pause(sec):
    #等待; 不用time.sleep, 使以假時鐘取代time.sleep之測試不影響監看
    threading.Event().wait(sec)


def saveDocAs(doc, fp, fmt):
    #另存. 引數依序為FileName, FileFormat, LockComments, Password, AddToRecentFiles: 不列入最近使用清單; 首次呼叫前須先呼叫WordGuard之willSave
    doc.SaveAs2(fp, fmt, False, '', False)


def getTimeLimit(v):
    #時限毫秒: 大於0且至多TIME_LIMIT_MAX之數才採用, 其餘(未給, 0, 非數字, 布林, 非有限值)為0, 即不限時
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return 0
    if not (0 < v <= TIME_LIMIT_MAX): #NaN之比較恆為假
        return 0
    return v


#----- 後處理警告 -----


def runStep(name, func):
    #執行一個後處理步驟: func回傳未套用之處數. 失敗不影響轉檔, 於stderr至多印一行 warning: <步驟>: <處數或例外類別>
    #  不含文件內容, 路徑與例外訊息(Word之訊息可能帶檔名); name為程式常數, 只用小寫英文與連字號
    r = ''
    try:
        n = func()
        if n > 0:
            r = str(n)
    except Exception as e:
        r = type(e).__name__
    if r != '':
        note(f'warning: {name}: {r}')


#----- 行程與視窗 -----


def listWordWindows(pid=None):
    #列出Word之視窗(類別OpusApp), 含隱藏者, 回傳[{hwnd, pid, title}]; 只讀視窗結構, 不送訊息, Word無回應時亦可取得
    rs = []

    def cb(hwnd, lparam):
        cls = ctypes.create_unicode_buffer(64)
        user32.GetClassNameW(hwnd, cls, 64)
        if cls.value == 'OpusApp':
            p = wintypes.DWORD()
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(p))
            if pid is None or p.value == pid:
                t = ctypes.create_unicode_buffer(1024)
                user32.GetWindowTextW(hwnd, t, 1024)
                rs.append({'hwnd': hwnd, 'pid': p.value, 'title': t.value})
        return True

    user32.EnumWindows(WNDENUMPROC(cb), 0)
    return rs


def countForeignWindows(windows, hwndsOwn, titleBase, fpOpening):
    #他人之文件視窗數. 實測(Word 16): 每份文件一個標題含檔名之視窗, 沒有文件時留一個標題同titleBase(Word之標題列名稱)之視窗, 另有一個標題為空之輔助視窗, 後兩者不計
    #  fpOpening為本行程正在開啟之檔(未開啟中為''): 其視窗已出現而代號尚未登記者, 以標題之檔名認定(依系統設定可能不顯示副檔名), 至多1個
    stem, ext = os.path.splitext(os.path.basename(fpOpening).lower()) if fpOpening else ('', '')
    n = 0
    for w in windows:
        if w['title'] in ('', titleBase) or w['hwnd'] in hwndsOwn:
            continue
        t = w['title'].lower()
        if stem != '' and (t.startswith(stem + ext + ' ') or t.startswith(stem + ' ')):
            stem = ''
            continue
        n += 1
    return n


def getProcessImage(handle):
    n = wintypes.DWORD(32768)
    buf = ctypes.create_unicode_buffer(n.value)
    if not kernel32.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(n)):
        return ''
    return os.path.basename(buf.value)


def getProcessCommandLine(handle):
    #回傳之緩衝區開頭為UNICODE_STRING(長度為位元組數, 字串指標指向同一緩衝區內)
    class UNICODE_STRING(ctypes.Structure):
        _fields_ = [('Length', wintypes.USHORT), ('MaximumLength', wintypes.USHORT), ('Buffer', ctypes.c_void_p)]

    buf = ctypes.create_string_buffer(65536 + ctypes.sizeof(UNICODE_STRING))
    n = wintypes.ULONG()
    if ntdll.NtQueryInformationProcess(handle, ProcessCommandLineInformation, buf, len(buf), ctypes.byref(n)) != 0:
        return ''
    s = UNICODE_STRING.from_buffer(buf)
    if not s.Buffer:
        return ''
    return ctypes.wstring_at(s.Buffer, s.Length // 2)


def getProcessCreated(handle):
    #行程之建立時刻(FILETIME之整數), 取不到為None
    ts = [wintypes.FILETIME() for i in range(4)]
    if not kernel32.GetProcessTimes(handle, *[ctypes.byref(t) for t in ts]):
        return None
    return (ts[0].dwHighDateTime << 32) + ts[0].dwLowDateTime


def judgeWordProcess(image, cmdline, created, createdSelf):
    #該行程是否為本行程所起之自動化Word: 回傳''為是, 否則為理由; 任一項取不到即視為不符
    if image.lower() != 'winword.exe':
        return 'its image name is not WINWORD.EXE'
    if '/automation' not in cmdline.lower():
        return 'its command line has no /Automation'
    if created is None or createdSelf is None or created <= createdSelf:
        return 'it was not started after this converter'
    return ''


def isExited(handle, ms=0):
    return kernel32.WaitForSingleObject(handle, ms) == WAIT_OBJECT_0


#----- 強制結束後之殘留 -----


def getOwnerFiles(fp):
    #Word以可寫開啟或另存一檔時, 於同夾建立之~$擁有者檔之可能檔名(依主檔名長度取代開頭0至2字)
    fd, fn = os.path.split(os.path.abspath(fp))
    return [os.path.join(fd, '~$' + fn[i:]) for i in range(3)]


def getOpenError(fp):
    #以刪除權限試開(共用全開, 不妨礙他人), 回傳0為可刪, 其餘為系統錯誤碼
    h = kernel32.CreateFileW(fp, 0x00010000, 7, None, 3, 0, None)
    if h is None or h == wintypes.HANDLE(-1).value:
        return ctypes.get_last_error()
    kernel32.CloseHandle(h)
    return 0


def isSaveTempName(fn):
    #是否為Word於輸出檔同夾自行命名之暫存檔: 另存docx者如~WRD0001.tmp, 匯出pdf者如mso5EB0.tmp(mso加16進位, 實測), 不分大小寫
    s = fn.lower()
    return (s.startswith('~wr') and s.endswith('.tmp')) or re.fullmatch(r'mso[0-9a-f]+\.tmp', s) is not None


def listSaveTemps(fp):
    #fp同夾內使用中之Word另存暫存檔
    fd = os.path.dirname(os.path.abspath(fp))
    try:
        fns = os.listdir(fd)
    except OSError:
        return []
    fps = [os.path.join(fd, fn) for fn in fns if isSaveTempName(fn)]
    return [v for v in fps if getOpenError(v) == ERROR_SHARING_VIOLATION]


def isSameFilePath(fp1, fp2):
    #兩路徑字串是否指同一檔(不分大小寫, 正反斜線, 連結)
    f1 = os.path.normcase(os.path.abspath(fp1))
    f2 = os.path.normcase(os.path.abspath(fp2))
    return f1 == f2 or os.path.normcase(os.path.realpath(fp1)) == os.path.normcase(os.path.realpath(fp2))


def parseDisabledItem(b):
    #停用項目(DisabledItems)之值: 12位元組之標頭(第5至8位元組為路徑之位元組數), 其後為UTF-16LE之路徑, 以空字元結尾; 形式不符回傳''
    if not isinstance(b, bytes) or len(b) < 12:
        return ''
    n = int.from_bytes(b[4:8], 'little')
    return b[12:12 + n].decode('utf-16-le', 'ignore').split(chr(0))[0]


def parseStartupItem(b):
    #開檔中之紀錄(StartupItems)之值: 第5至8位元組為Word之行程代號, 第25至28位元組為長度, 第29位元組起為停用項目形式之內容; 回傳(行程代號, 路徑), 形式不符為(0, '')
    if not isinstance(b, bytes) or len(b) < 28:
        return 0, ''
    n = int.from_bytes(b[24:28], 'little')
    return int.from_bytes(b[4:8], 'little'), parseDisabledItem(b[28:28 + n])


def parseRecoveryItem(b):
    #文件復原之紀錄(DocumentRecovery)之值: 第5至8位元組為Word之行程代號, 第9至12位元組為路徑之字數(UTF-16之單位數, 不含結尾), 第13位元組起為UTF-16LE之路徑, 其後為檔名與時刻等; 回傳(行程代號, 路徑), 形式不符為(0, '')
    if not isinstance(b, bytes):
        return 0, ''
    n = int.from_bytes(b[8:12], 'little') * 2
    if len(b) < 12 + n:
        return 0, ''
    try:
        fp = b[12:12 + n].decode('utf-16-le')
    except UnicodeDecodeError:
        return 0, ''
    return int.from_bytes(b[4:8], 'little'), fp


class Resiliency:
    #Word於登錄之當機紀錄(HKCU\Software\Microsoft\Office\<版本>\Word\Resiliency): 只刪除本次強制結束所造成, 且指向本次之檔者
    #why: 實測(Word 16)開檔中被強制結束者, 留下StartupItems之值; 之後任一Word啟動時將其轉為DisabledItems之值, 此後開該檔即停在可見之對話框. 兩處皆須清除
    #  已開啟文件而被強制結束者, 每份文件於DocumentRecovery留下一個子機碼(內為一個與子機碼同名之值); 使用者下次開啟Word時據以列出可復原之文件, 其內為與使用者無關之本次之檔, 故一併清除

    def __init__(self, version, reg=None):
        if reg is None:
            import winreg
            reg = winreg
        self.reg = reg
        self.key = 'Software\\Microsoft\\Office\\' + version + '\\Word\\Resiliency\\'

    def read(self, sub):
        rs = []
        try:
            with self.reg.OpenKey(self.reg.HKEY_CURRENT_USER, self.key + sub) as k:
                i = 0
                while True:
                    try:
                        name, value, kind = self.reg.EnumValue(k, i)
                    except OSError:
                        break
                    rs.append((name, value))
                    i += 1
        except OSError:
            pass
        return rs

    def listRecoveryKeys(self):
        #DocumentRecovery下之各子機碼
        rs = []
        try:
            with self.reg.OpenKey(self.reg.HKEY_CURRENT_USER, self.key + 'DocumentRecovery') as k:
                while True:
                    try:
                        rs.append('DocumentRecovery\\' + self.reg.EnumKey(k, len(rs)))
                    except OSError:
                        break
        except OSError:
            pass
        return rs

    def isEmptyKey(self, sub):
        #機碼仍在而其內沒有子機碼與值; 已不在或讀不到者為否
        try:
            with self.reg.OpenKey(self.reg.HKEY_CURRENT_USER, self.key + sub) as k:
                return self.reg.QueryInfoKey(k)[:2] == (0, 0)
        except OSError:
            return False

    def find(self, pid, fps, namesBefore, keysBefore=()):
        #本次造成者: StartupItems為行程代號與路徑皆符合者, DisabledItems為本次開始後才有且路徑符合者(其值不帶行程代號)
        #  DocumentRecovery為行程代號與路徑皆符合, 且其子機碼於本次開始後才有者. why: 新起之Word會接手已有之各筆, 把行程代號改為自己(實測), 只看代號與路徑則會誤刪使用者先前當機時同一檔所留者
        isOwn = lambda fp: fp != '' and any(isSameFilePath(fp, v) for v in fps)
        rs = []
        for name, value in self.read('StartupItems'):
            p, fp = parseStartupItem(value)
            if p == pid and isOwn(fp):
                rs.append(('StartupItems', name))
        for name, value in self.read('DisabledItems'):
            if name not in namesBefore and isOwn(parseDisabledItem(value)):
                rs.append(('DisabledItems', name))
        for sub in self.listRecoveryKeys():
            if sub in keysBefore:
                continue
            for name, value in self.read(sub):
                p, fp = parseRecoveryItem(value)
                if p == pid and isOwn(fp):
                    rs.append((sub, name))
        return rs

    def clean(self, pid, fps, namesBefore, keysBefore=()):
        #刪除後回讀, 仍有者再刪(兩次之間他份Word啟動時會由StartupItems轉為DisabledItems), 至多5次; 回傳仍留下之數
        #  DocumentRecovery之子機碼於刪去本次之值後已空者一併移除, 尚有他人之值者保留; DocumentRecovery本身不移除(他份Word可能使用中)
        keysOwn = []
        for i in range(5):
            rs = self.find(pid, fps, namesBefore, keysBefore)
            if len(rs) == 0 and not any(self.isEmptyKey(sub) for sub in keysOwn):
                return 0
            for sub, name in rs:
                try:
                    with self.reg.OpenKey(self.reg.HKEY_CURRENT_USER, self.key + sub, 0, self.reg.KEY_SET_VALUE) as k:
                        self.reg.DeleteValue(k, name)
                except OSError:
                    pass
                if sub.startswith('DocumentRecovery\\') and sub not in keysOwn:
                    keysOwn.append(sub)
            for sub in keysOwn:
                try:
                    if self.isEmptyKey(sub):
                        self.reg.DeleteKey(self.reg.HKEY_CURRENT_USER, self.key + sub)
                except OSError:
                    pass
        return len(self.find(pid, fps, namesBefore, keysBefore)) + sum(self.isEmptyKey(sub) for sub in keysOwn)


#----- 主體 -----


class WordOpenError(Exception):
    #Word沒有開啟文件而未回報原因
    pass


class WordGuard:
    #一次轉檔之看守: 以監看執行緒計時, 到時回收本行程所起之Word, 印逾時訊息並以離開碼1結束
    #  COM呼叫期間pywin32會釋放GIL, 故Word停住時監看仍能執行; 監看全程不經COM(此時COM可能已無回應)

    def __init__(self):
        self.t0 = time.monotonic()
        self.timeLimit = 0
        self.files = []
        self.pid = 0
        self.handle = None
        self.version = ''
        self.titleBase = 'Word'
        self.hwnds = []
        self.fpOpening = ''
        self.fpSaving = ''
        self.ownerFiles = []
        self.namesDisabled = []
        self.keysRecovery = []
        self.state = None
        self._attached = threading.Event()
        self._closed = threading.Event()
        self._lock = threading.Lock()
        self._lockExit = threading.Lock()
        self._winner = ''

    def begin(self, timeLimit, files):
        #開始計時: timeLimit為毫秒(見getTimeLimit), files為本次之檔(來源, 模板, 輸出)
        self.timeLimit = getTimeLimit(timeLimit)
        self.files = list(files)
        threading.Thread(target=self._watch, daemon=True).start()

    def attach(self, app):
        #新起之Word之設定與行程認定, 須於DispatchEx之後, 開檔之前呼叫
        app.Visible = False #正式版須隱藏
        app.DisplayAlerts = False #不詢問使用者
        app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        try:
            self._identify(app)
        except Exception as e:
            note(f'Word process is not identified: {type(e).__name__}')
        self._attached.set()

    def _identify(self, app):
        #行程代號之取法: 給本實例之標題列唯一之名稱, 以視窗清單找到它, 再由視窗取得行程代號; 隨即開啟並一直持有該行程, 其後之核對與結束皆對同一行程, 不受代號重用影響
        #why: COM不提供行程代號, 前後行程清單之差於他行程同時起Word時會認錯
        import uuid
        cap = 'Word ' + uuid.uuid4().hex
        app.Caption = cap
        try:
            pids = []
            for i in range(20):
                pids = list({w['pid'] for w in listWordWindows() if cap in w['title']})
                if len(pids) > 0:
                    break
                pause(0.1)
        finally:
            app.Caption = ''
        if len(pids) != 1:
            note('Word process is not identified: no window')
            return
        self.version = str(app.Version)
        self.titleBase = str(app.Caption)
        self.namesDisabled = [name for name, value in Resiliency(self.version).read('DisabledItems')]
        self.keysRecovery = Resiliency(self.version).listRecoveryKeys() #此時尚未開啟本次之檔, 已有者皆非本次所造成
        self.pid = pids[0]
        self.handle = kernel32.OpenProcess(PROCESS_TERMINATE | PROCESS_QUERY_LIMITED_INFORMATION | SYNCHRONIZE, False, self.pid)

    def openDoc(self, app, fp, readOnly):
        #開啟文件並登記其視窗, 沒有開成者拋錯. 引數依序為FileName, ConfirmConversions, ReadOnly, AddToRecentFiles: 不列入最近使用清單(預設會擠掉使用者自己之項目)
        #  Open可能不拋錯而回傳空值: 實測(Word 16)完整路徑259字元可開, 260字元拋「找不到您的檔案」, 261字元以上回傳空值; 訊息不含路徑
        #  不論有無開成, 返回時皆取消「正在開啟」之登記(fpOpening): 沒有開成者(拋錯, 回傳空值)實例內沒有該檔之視窗(實測), 登記留著則其後到時會把他人所開之同名文件當成本行程者而結束Word
        if not readOnly:
            self._expectOwnerFile(fp)
        self.fpOpening = fp
        try:
            doc = app.Documents.Open(fp, False, readOnly, False)
            if doc is None:
                raise WordOpenError('Word returned no document and no reason, a common cause is that the full path is too long (Word opens paths of up to 259 characters)')
            try:
                self.hwnds.append(doc.ActiveWindow.Hwnd)
            except Exception as e:
                note(f'Word window is not identified: {type(e).__name__}') #到時視為他人之文件而不結束
        finally:
            self.fpOpening = ''
        return doc

    def willSave(self, fp):
        #另存之前呼叫: 登記輸出檔, 供強制結束後清除本行程所留之~$檔與另存暫存檔
        self._expectOwnerFile(fp)
        self.fpSaving = fp

    def _expectOwnerFile(self, fp):
        #此時不存在而其後出現之~$檔即本行程所造成
        for v in getOwnerFiles(fp):
            if v not in self.ownerFiles and not os.path.exists(v):
                self.ownerFiles.append(v)

    def conclude(self, state):
        #轉檔之結果已定(成功或失敗), 其後只剩關閉文件與結束Word
        self.state = state
        self._attached.set()

    def finish(self):
        #Word已關閉, 不再計時; 已到時者由監看輸出並結束, 本執行緒等待至行程結束
        self._closed.set()
        if not self._claim('main'):
            threading.Event().wait()

    def exit(self, state):
        #輸出結果並結束行程, 只執行一次; 以os._exit結束而不經直譯器之終止程序
        #why: 曾見輸出已寫好, Word已結束而轉檔器仍在(成因未明), 直譯器終止時對COM之收尾為其一可能; 呼叫前須先釋放全部COM物件之參照
        self._lockExit.acquire()
        try:
            print(state)
            sys.stdout.flush()
            sys.stderr.flush()
        finally:
            os._exit(0 if state == 'success' else 1)

    def _claim(self, who):
        #到時與正常結束只有先到者算數
        with self._lock:
            if self._winner == '':
                self._winner = who
            return self._winner == who

    def _isWordGone(self):
        if self.handle:
            return isExited(self.handle)
        return self._closed.is_set()

    def _watch(self):
        tGone = None
        while True:
            pause(WATCH_INTERVAL)
            now = time.monotonic()
            if self.timeLimit > 0 and (now - self.t0) * 1000 >= self.timeLimit and self._claim('watch'):
                try:
                    self._recover()
                except Exception as e:
                    note(f'Word instance can not be recovered: {type(e).__name__}')
                self.exit(f'error: TimeoutError: conversion exceeded {self.timeLimit} ms')
            if self.state is not None and self._isWordGone():
                if tGone is None:
                    tGone = now
                elif now - tGone >= EXIT_GRACE:
                    self.exit(self.state)

    def _recover(self):
        #到時之回收: 只結束能確認為本行程所起, 且其中沒有他人文件之Word; 其餘保留並於stderr寫明
        self._attached.wait(ATTACH_GRACE)
        if not self.handle:
            note('Word instance is kept since its process is not identified')
            return
        if isExited(self.handle):
            return
        why = judgeWordProcess(getProcessImage(self.handle), getProcessCommandLine(self.handle), getProcessCreated(self.handle), getProcessCreated(kernel32.GetCurrentProcess()))
        if why != '':
            note(f'Word instance is kept since {why}')
            return
        n = countForeignWindows(listWordWindows(self.pid), self.hwnds, self.titleBase, self.fpOpening)
        if n > 0:
            note(f'Word instance is kept since {n} document(s) opened by another client')
            return

        #temps, 另存中之暫存檔(見isSaveTempName): 結束前被占用, 結束後不再被占用者即本行程所造成
        temps = listSaveTemps(self.fpSaving) if self.fpSaving != '' else []

        kernel32.TerminateProcess(self.handle, 1)
        if not isExited(self.handle, KILL_WAIT * 1000):
            note('Word instance can not be terminated')
            return
        note('Word instance is terminated')

        left = Resiliency(self.version).clean(self.pid, self.files, self.namesDisabled, self.keysRecovery)
        if left > 0:
            note(f'{left} resiliency item(s) can not be removed')
        for fp in self.ownerFiles + temps:
            try:
                if os.path.exists(fp) and getOpenError(fp) == 0:
                    os.remove(fp)
            except OSError:
                pass
