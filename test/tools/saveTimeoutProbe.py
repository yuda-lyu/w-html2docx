#測試輔助(可自行以 python -I -B 執行): 真Word之大檔另存進行中始令時限到, 驗證轉檔器之回收與清理
#  用法: python -I -B saveTimeoutProbe.py <htmlToDocx.py之絕對路徑> <模板docx之絕對路徑> <工作夾之絕對路徑>
#  前提: 已安裝pywin32與Word 2016以後; 須在Word測試閘內執行
#  作法: 載入轉檔器之程式並照其入口執行, 只於另存之呼叫前後加料: 由另一執行緒等到另存暫存檔或~$檔出現(即另存已在進行), 才把時限設為此刻
#  輸出: 同轉檔器(stdout為結果, 離開碼1); stderr另印一行「seen while saving: <檔名>」為到時當下工作夾內之暫存檔
import base64
import importlib.util
import json
import os
import sys
import threading
import time

fpPy, fpTpl, fd = sys.argv[1:4]
sys.path.insert(0, os.path.dirname(fpPy)) #轉檔器匯入同夾之wordGuard.py, 而python -I不含該夾
spec = importlib.util.spec_from_file_location('htmlToDocxUnderTest', fpPy)
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)
wg = sys.modules['wordGuard']

#來源約1200萬字, 使另存歷時數秒
fpIn = os.path.join(fd, 'in.html')
with open(fpIn, 'w', encoding='utf-8') as f:
    f.write('<html><head><meta charset="utf-8"></head><body><p>x</p></body></html>')
fpOut = os.path.join(fd, 'out-saving.docx')

guard = wg.WordGuard()
saveDocAs = wg.saveDocAs


def expireWhenSaving():
    t0 = time.monotonic()
    while time.monotonic() - t0 < 60:
        fns = [fn for fn in os.listdir(fd) if fn.startswith('~')]
        if any(fn.lower().startswith('~wr') for fn in fns):
            wg.note('seen while saving: ' + ' '.join(sorted(fns)))
            guard.timeLimit = int((time.monotonic() - guard.t0) * 1000)
            return
        time.sleep(0.005)


def save(doc, fp, fmt):
    doc.Content.InsertAfter(('x' * 99 + ' ') * 120000)
    threading.Thread(target=expireWhenSaving, daemon=True).start()
    saveDocAs(doc, fp, fmt)


m.saveDocAs = save
inp = {'fpInSrc': fpIn, 'fpInTemp': fpTpl, 'fpOut': fpOut, 'fontFamilies': ['Times New Roman'], 'imgRatioWidthMax': 1, 'imgRatioHeightMax': 1}
state = m.core(base64.b64encode(json.dumps(inp).encode('utf-8')).decode('ascii'), guard)
guard.exit(state)
