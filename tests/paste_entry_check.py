"""離屏驗證：客戶名稱欄能貼上外來文字、不因重建下拉而清掉，且自動補全正常。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from datetime import datetime

from PySide6.QtWidgets import QApplication

from src.models.oqc_record import OQCRecord
from src.ui.app_context import AppContext
from src.ui.entry_page import EntryPage
from src.utils.settings_manager import SettingsManager


def rec(customer, doc):
    return OQCRecord(month=9, date=datetime(2026, 9, 8), customer=customer,
                     company="力禾", document_number=doc,
                     shipment_type="出口", report_type="紙本")


app = QApplication.instance() or QApplication([])
sm = SettingsManager()          # 不改任何正式檔；僅離屏 UI 測試
ctx = AppContext(sm)
ctx.current_records = [rec("和碩(ASU)", "SCO-1"), rec("DELTA(泰國(TT)", "LIP-2"),
                       rec("晶睿", "TON-3")]
page = EntryPage(ctx)
combo = page.customer_combo
le = combo.lineEdit()
page.clear_form()               # 起於空表
page.refresh_data()             # 建立建議，不應自己塞一個客戶
assert le.text() == "", f"refresh 不應擅自放客戶, got={le.text()!r}"
le.setFocus()

le.setFocus()
paste_cn = "美律電聲(廈門)  新料"
app.clipboard().setText(paste_cn)
le.paste()
assert le.text() == paste_cn, f"貼上被清掉! got={le.text()!r}"
assert combo.currentText() == paste_cn, "currentText 未保留貼上文字"

# 再驗證自動補全資料已載入(以當前紀錄客戶為準)
model = page._cust_model
full = [model.index(r, 0).data() for r in range(model.rowCount())]
want = {r.customer for r in ctx.current_records}
for cust in want:
    assert cust in full, f"補全清單缺 {cust!r}"
print("PASTE+COMPLETER OK")
app.quit()
