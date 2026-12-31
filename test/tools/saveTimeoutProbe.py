#測試輔助(可自行以 python -I -B 執行): 真Word另存html進行中始令時限到, 驗證轉檔器之回收與清理
#  用法: python -I -B saveTimeoutProbe.py <docx2html.py之絕對路徑> <來源docx之絕對路徑> <輸出html之絕對路徑>
#  前提: 已安裝pywin32與Word 2016以後; 須在Word測試閘內執行
#  作法: 載入轉檔器之程式並照其入口執行, 只於另存之呼叫前後加料: 先把文件加長(約800萬字), 看到Word於附屬資料夾寫出圖之暫存檔(副檔名末字為底線, 如image001.jp_)時把時限設為此刻
#    以可觀察之條件認定, 不以固定時間: 實測另存360萬字全程1.3秒, 主檔之暫存檔(o.htm_)於0.1秒出現, 圖之暫存檔於0.9秒出現, 完成時兩者皆消失. 只列舉而不開檔, 免干擾Word
#    來源docx須含圖; 輸出夾內原已有之檔不計
#  輸出: 同轉檔器(stdout為結果, 離開碼1); 於另存進行中令其到時者, stderr另印一行「expired while saving: <當下新出現之檔名>」
import base64
import importlib.util
import json
import os
import sys
import threading
import time

fpPy, fpIn, fpOut = sys.argv[1:4]
sys.path.insert(0, os.path.dirname(fpPy)) #轉檔器匯入同夾之wordGuard.py, 而python -I不含該夾
spec = importlib.util.spec_from_file_location('docx2htmlUnderTest', fpPy)
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)
wg = sys.modules['wordGuard']

guard = wg.WordGuard()
saveDocAs = wg.saveDocAs
returned = threading.Event()


def listFiles():
    fd = os.path.dirname(os.path.abspath(fpOut))
    return {os.path.relpath(os.path.join(d, fn), fd).replace('\\', '/') for d, _, fns in os.walk(fd) for fn in fns}


def expireWhenSaving(before):
    while not returned.wait(0.005):
        fns = listFiles() - before
        if any('/' in fn and fn.endswith('_') for fn in fns):
            guard.timeLimit = int((time.monotonic() - guard.t0) * 1000)
            wg.note('expired while saving: ' + ' '.join(sorted(fns)))
            return


def save(doc, fp, fmt):
    doc.Content.InsertAfter(('x' * 99 + ' ') * 80000)
    threading.Thread(target=expireWhenSaving, args=(listFiles(),), daemon=True).start()
    saveDocAs(doc, fp, fmt)
    returned.set()


m.saveDocAs = save
inp = {'fpIn': fpIn, 'fpOut': fpOut, 'execFontGrow': 0}
state = m.core(base64.b64encode(json.dumps(inp).encode('utf-8')).decode('ascii'), guard)
guard.exit(state)
