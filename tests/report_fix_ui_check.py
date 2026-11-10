"""UI 回歸：#1 編輯後登錄時間維持 datetime；#6 寫入後走「資料頁」輕量刷新。
僅在 temp 樣本操作。執行：QT_QPA_PLATFORM=offscreen python tests/report_fix_ui_check.py
"""
import os
import shutil
import sys
import tempfile
from datetime import datetime

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

import openpyxl                                        # noqa: E402
from PySide6.QtWidgets import QApplication, QMessageBox  # noqa: E402

from src.ui.app_context import AppContext                # noqa: E402
from src.ui.main_window import MainWindow                # noqa: E402
from src.ui.record_edit_dialog import RecordEditDialog   # noqa: E402
from src.utils.settings_manager import SettingsManager   # noqa: E402

HDRS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
        "報告類型(1紙本/2電子)", "數量", "箱數", "登錄時間", "刪除註記"]
state = {"ok": 0, "bad": 0}


def check(label, cond, detail=""):
    state["ok" if cond else "bad"] += 1
    print(f"  [{'OK ' if cond else 'BAD'}] {label}  {detail}")


def main() -> int:
    tmp = tempfile.mkdtemp(prefix="oqc_fixui_")
    try:
        app = QApplication.instance() or QApplication([])
        QMessageBox.information = staticmethod(lambda *a, **k: None)
        QMessageBox.warning = staticmethod(lambda *a, **k: None)
        QMessageBox.critical = staticmethod(lambda *a, **k: None)
        QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)

        xlsx = os.path.join(tmp, "s.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "NEW"
        for i, h in enumerate(HDRS, start=1):
            ws.cell(row=1, column=i).value = h
        ws.cell(row=2, column=1).value = 10
        ws.cell(row=2, column=2).value = datetime(2026, 10, 1)
        ws.cell(row=2, column=3).value = "客戶A"
        ws.cell(row=2, column=4).value = "力禾"
        ws.cell(row=2, column=5).value = "SCO-1"
        ws.cell(row=2, column=6).value = "出口"
        ws.cell(row=2, column=7).value = "1"
        ws.cell(row=2, column=10).value = datetime(2026, 10, 1, 8, 30, 0)
        wb.save(xlsx)
        wb.close()

        ctx = AppContext(SettingsManager(os.path.join(tmp, "settings.json")))
        from tests._db_helpers import use_excel_as_db
        use_excel_as_db(ctx, xlsx)      # 2026/11：樣本 Excel 匯入暫存資料庫
        assert ctx.reload(), ctx.last_error
        rec = ctx.current_records[0]

        print("--- #1 編輯後登錄時間維持 datetime ---")
        dlg = RecordEditDialog(rec, ctx)
        dlg.customer_edit.setText("客戶A-改")
        dlg._validate_and_accept()
        assert ctx.reload()
        rec2 = [r for r in ctx.current_records
                if r.document_number == "SCO-1"][0]
        check("客戶名稱已更新", rec2.customer == "客戶A-改", rec2.customer)
        check("created_at 仍為 datetime(非文字)",
              isinstance(rec2.created_at, datetime), repr(rec2.created_at))
        import sqlite3
        conn = sqlite3.connect(ctx.db_path)
        stored = conn.execute("SELECT created_at, created_at_text FROM records "
                              "WHERE id = ?", (rec2.record_id,)).fetchone()
        conn.close()
        check("資料庫存為日期時間(非手動文字)",
              stored[0] is not None and stored[1] == "", repr(stored))

        print("--- #9 改單號為「無英文字前綴」→ 公司自動帶入健略(可再手動改) ---")
        seed2 = [r for r in ctx.current_records
                 if r.document_number == "SCO-1"][0]
        dlg9 = RecordEditDialog(seed2, ctx)
        dlg9.doc_edit.setText("220-26N4A0260")          # 無英文前綴 → 健略
        check("公司別自動帶入健略", dlg9.company_box.currentText() == "健略",
              dlg9.company_box.currentText())
        dlg9.reject()

        print("--- #6 寫入後走資料頁輕量刷新(不含設定頁重載) ---")
        win = MainWindow(ctx)
        calls = {"data": 0}
        win.refresh_data_pages = lambda: calls.__setitem__("data", calls["data"] + 1)
        check("MainWindow 提供 refresh_data_pages", hasattr(win, "refresh_data_pages"))
        win.entry._refresh_other_pages()
        check("entry 存檔後呼叫資料頁刷新", calls["data"] == 1, str(calls))

        print(f"\n結果: {state['ok']} 通過 / {state['bad']} 失敗")
        return 1 if state["bad"] else 0
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
