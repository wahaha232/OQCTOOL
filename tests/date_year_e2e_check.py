"""端對端驗證：修正後不會再把「年份多打一位」的日期寫進 Excel。

模擬實際登打流程（快速登打頁）：
  1. 使用者把日期設為今天。
  2. 在年份欄位誤滾滑鼠滾輪 / 誤按 PageUp（修正前會變成明年）。
  3. 填完欄位後存檔。

驗證重點：存進 Excel 的日期年份必須仍是「今天」的年份，
而不是被推成 2027（實際災情的成因）。

執行： QT_QPA_PLATFORM=offscreen python tests/date_year_e2e_check.py
只操作暫存檔，不觸碰正式 Excel。
"""
import os
import sys
import tempfile
from datetime import date

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

import openpyxl                                          # noqa: E402
from PySide6.QtCore import QDate, QEvent, QPoint, Qt      # noqa: E402
from PySide6.QtGui import QKeyEvent, QWheelEvent          # noqa: E402
from PySide6.QtWidgets import QApplication                # noqa: E402

from src.ui.app_context import AppContext                 # noqa: E402
from src.ui.entry_page import EntryPage                   # noqa: E402
from src.utils.settings_manager import SettingsManager    # noqa: E402

HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號",
           "出口/國內", "報告類型(1紙本/2電子)", "", "", "", "", "", "",
           "數量", "箱數", "刪除註記"]


def make_workbook(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    for i, h in enumerate(HEADERS, start=1):
        ws.cell(row=1, column=i).value = h
    wb.save(path)


def wheel(w):
    QApplication.sendEvent(w, QWheelEvent(
        QPoint(5, 5), w.mapToGlobal(QPoint(5, 5)), QPoint(0, 0), QPoint(0, 120),
        Qt.NoButton, Qt.NoModifier, Qt.NoScrollPhase, False))


def main() -> int:
    app = QApplication.instance() or QApplication([])
    tmp = tempfile.mkdtemp(prefix="oqc_date_e2e_")
    xlsx = os.path.join(tmp, "sample.xlsx")
    make_workbook(xlsx)

    ctx = AppContext(SettingsManager(os.path.join(tmp, "settings.json")))
    from tests._db_helpers import db_records, use_excel_as_db
    use_excel_as_db(ctx, xlsx)      # 2026/11：樣本 Excel 匯入暫存資料庫
    assert ctx.reload(), ctx.last_error

    page = EntryPage(ctx)
    today = date.today()

    # 模擬「誤滾滾輪」與「誤按 PageUp」，都不該動到年份
    page.date_edit.setDate(QDate(today.year, today.month, today.day))
    wheel(page.date_edit)
    QApplication.sendEvent(page.date_edit, QKeyEvent(
        QEvent.KeyPress, Qt.Key_PageUp, Qt.NoModifier))
    got = page.date_edit.date()
    print(f"  誤觸滾輪與 PageUp 後日期 = {got.toString('yyyy/MM/dd')} "
          f"(今天 {today.strftime('%Y/%m/%d')})")
    if got.year() != today.year:
        print("  [BAD] 年份仍被推走")
        return 1
    print("  [OK ] 年份未被推走")

    # 填寫並存檔（headless 環境下把模態對話框換成記錄器，避免卡住）
    seen = {}
    import src.ui.entry_page as ep
    orig = (ep.QMessageBox.warning, ep.QMessageBox.information,
            ep.QMessageBox.question, ep.QMessageBox.critical)
    ep.QMessageBox.warning = staticmethod(
        lambda *a, **k: seen.setdefault("warn", []).append(a[2]))
    ep.QMessageBox.information = staticmethod(
        lambda *a, **k: seen.setdefault("info", []).append(a[2]))
    ep.QMessageBox.question = staticmethod(
        lambda *a, **k: seen.setdefault("ask", []).append(a[2])
        or ep.QMessageBox.Yes)
    ep.QMessageBox.critical = staticmethod(
        lambda *a, **k: seen.setdefault("err", []).append(a[2]))
    try:
        page.customer_combo.setEditText("測試客戶")
        page.doc_edit.setText("SCO-220-26T9A0999")
        page.radio_domestic.setChecked(True)
        page.quantity_edit.setValue(1234)
        page.box_edit.setValue(2)
        saved = page.save_record()
    finally:
        (ep.QMessageBox.warning, ep.QMessageBox.information,
         ep.QMessageBox.question, ep.QMessageBox.critical) = orig
    print(f"  save_record() = {saved} | 對話框: {seen}")
    # 2026/11 介面最佳化：存檔成功不再跳「完成」視窗，改顯示頁面提示列。
    if (page.save_banner.isHidden() or seen.get("info")
            or seen.get("warn") or seen.get("err")):
        print("  [BAD] 存檔未成功（有警告或錯誤，或未顯示成功提示列）")
        return 1
    print("  [OK ] 存檔成功")

    last = db_records(ctx)[-1]
    cell = last.date
    print(f"  資料庫最後一筆(#{last.record_id})日期 = {cell}")
    year = getattr(cell, "year", None)
    if year != today.year:
        print(f"  [BAD] 資料庫年份為 {year}，應為 {today.year}")
        return 1
    print("  [OK ] 資料庫年份正確，未再寫入錯誤年份")

    # 首頁應統計到這一筆
    from src.ui.home_page import RANGE_INDEX_TODAY, HomePage
    home = HomePage(ctx)
    ctx.reload()
    home._end_date = today
    home._sync_date_edit(today)
    home._sync_range_edit(RANGE_INDEX_TODAY)
    home.refresh_data()
    print(f"  首頁今日筆數 = {home.data_labels['range'].text()}")
    if home.data_labels["range"].text() != "1":
        print("  [BAD] 首頁沒統計到剛登打的資料")
        return 1
    print("  [OK ] 首頁統計得到(登打與統計一致)")

    print("\n端對端結果: 全部通過")
    return 0


if __name__ == "__main__":
    sys.exit(main())
