"""數量／箱數功能檢查(離屏 offscreen)。

驗證：
  1. Excel 讀寫：新增含數量/箱數的紀錄 → 讀回值正確；0 視為未填(留白)。
  2. 舊格式(無「數量」「箱數」欄)仍可讀寫，不會壞。
  3. 首頁：區間列表有數量/箱數欄、統計卡片加總正確。
  4. 快速登打：欄位存在、collect 帶入、clear 歸零。
  5. 主視窗：系統匣還原會回到最大化狀態。

執行： QT_QPA_PLATFORM=offscreen python tests/quantity_box_check.py
使用 temp 樣本 Excel，不碰正式檔。
"""
import os
import sys
import tempfile
from datetime import date, datetime

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import openpyxl                                     # noqa: E402

from src.models.oqc_record import OQCRecord         # noqa: E402
from src.services.excel_service import ExcelService  # noqa: E402
from src.utils import helpers                        # noqa: E402


def make_sample(path: str, rows, extra_headers=("數量", "箱數")):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(["月份", "日期", "客戶名稱", "公司", "出通單號",
               "出口/國內", "報告類型(1紙本/2電子)", *extra_headers])
    for r in rows:
        ws.append(r)
    wb.save(path)

def main():
    from PySide6.QtWidgets import QApplication

    from src.ui.app_context import AppContext
    from src.ui.entry_page import EntryPage
    from src.ui.home_page import HomePage
    from src.utils.settings_manager import SettingsManager

    today = date.today()
    tmp = tempfile.mkdtemp(prefix="oqctool_qty_")
    xlsx = os.path.join(tmp, "sample.xlsx")
    make_sample(xlsx, [
        [today.month, datetime(today.year, today.month, today.day),
         "客戶A", "力禾", "SCO-001", "出口", "1", 1200, 3],
        [today.month, datetime(today.year, today.month, today.day),
         "客戶B", "力垣", "LIP-002", "國內", "2", 500, 2],
    ])

    # --- 1) ExcelService 寫入/讀回 ---
    svc = ExcelService(xlsx, "NEW")
    svc.load()
    assert "quantity" in svc.column_map, svc.column_map
    assert "box_count" in svc.column_map, svc.column_map
    recs = svc.read_all()
    assert [r.quantity for r in recs] == [1200, 500], [r.quantity for r in recs]
    assert [r.box_count for r in recs] == [3, 2]

    row = svc.add_record(OQCRecord(
        month=today.month, date=datetime(today.year, today.month, today.day),
        customer="客戶C", company="力禾", document_number="SCO-003",
        shipment_type="出口", report_type="紙本", quantity=88, box_count=4))
    svc.close()
    svc2 = ExcelService(xlsx, "NEW")
    svc2.load()
    by_doc = {r.document_number: r for r in svc2.read_all()}
    assert by_doc["SCO-003"].quantity == 88 and by_doc["SCO-003"].box_count == 4
    assert by_doc["SCO-003"].excel_row == row
    # 0 視為未填 → 寫入 None(留白)
    svc2.add_record(OQCRecord(
        month=today.month, date=datetime(today.year, today.month, today.day),
        customer="客戶D", company="力禾", document_number="SCO-004",
        shipment_type="出口", report_type="紙本", quantity=0, box_count=0))
    svc2.close()
    svc3 = ExcelService(xlsx, "NEW")
    svc3.load()
    ws = svc3.worksheet
    cmap = svc3.column_map
    d_row = next(r.excel_row for r in svc3.read_all()
                 if r.document_number == "SCO-004")
    assert ws.cell(row=d_row, column=cmap["quantity"]).value is None
    assert ws.cell(row=d_row, column=cmap["box_count"]).value is None
    svc3.close()
    print("EXCEL 數量/箱數 讀寫 OK")

    # --- 2) 舊格式(無該兩欄)相容 ---
    legacy = os.path.join(tmp, "legacy.xlsx")
    make_sample(legacy, [
        [today.month, datetime(today.year, today.month, today.day),
         "客戶A", "力禾", "SCO-101", "出口", "1"],
    ], extra_headers=())
    svc_l = ExcelService(legacy, "NEW")
    svc_l.load()
    assert "quantity" not in svc_l.column_map
    old = svc_l.read_all()[0]
    assert old.quantity == 0 and old.box_count == 0
    svc_l.add_record(OQCRecord(
        month=today.month, date=datetime(today.year, today.month, today.day),
        customer="客戶B", company="力禾", document_number="SCO-102",
        shipment_type="出口", report_type="電子", quantity=999, box_count=9))
    svc_l.close()
    svc_l2 = ExcelService(legacy, "NEW")
    svc_l2.load()
    assert {r.document_number for r in svc_l2.read_all()} == {"SCO-101", "SCO-102"}
    print("舊格式相容 OK")

    # --- 3) 工具函式 ---
    assert helpers.to_int_number("1,200") == 1200
    assert helpers.to_int_number(None) == 0
    assert helpers.to_int_number("") == 0
    assert helpers.to_int_number("12.0") == 12
    assert helpers.to_int_number(1500) == 1500
    print("helpers.to_int_number OK")




    # --- 4) 首頁 UI ---
    app = QApplication.instance() or QApplication([])
    settings = SettingsManager(os.path.join(tmp, "settings.json"))
    ctx = AppContext(settings)
    ctx.configure(xlsx, "NEW")
    ctx.reload()
    page = HomePage(ctx)
    page.range_combo.setCurrentIndex(3)            # 全部
    page.refresh_data()
    assert page.table.columnCount() == 9, page.table.columnCount()
    assert page.table.horizontalHeaderItem(6).text() == "數量（K）"
    assert page.table.horizontalHeaderItem(7).text() == "箱數"
    assert page.table.horizontalHeaderItem(8).text() == "登錄時間"
    # 1200+500+88 = 1788 ; 3+2+4 = 9 (SCO-004 為 0 不計)
    # 數量以 K / KK 呈現；完整數字在 tooltip。
    assert page.data_labels["quantity"].text() == helpers.format_qty(1788), \
        page.data_labels["quantity"].text()
    assert page.data_labels["quantity"].toolTip() == "1,788"
    assert page.data_labels["boxes"].text() == "9", page.data_labels["boxes"].text()
    assert page.table.rowCount() == 4, page.table.rowCount()
    assert page.table.item(0, 6).text() == "1.2K"
    assert page.table.item(3, 6).text() == ""      # 0 → 顯示空白
    print("首頁 數量/箱數 列表與統計 OK:", page.status_lbl.text())

    # 當日統計也應一致(資料都在今天)
    page.refresh_today()
    assert page.data_labels["quantity"].text() == helpers.format_qty(1788)
    assert page.data_labels["quantity"].toolTip() == "1,788"
    assert page.data_labels["boxes"].text() == "9"

    # --- 5) 快速登打 UI ---
    entry = EntryPage(ctx)
    entry.clear_form()
    assert entry.quantity_edit.value() == 0 and entry.box_edit.value() == 0
    entry.quantity_edit.setValue(300)
    entry.box_edit.setValue(6)
    rec = entry._collect_record()
    assert rec.quantity == 300 and rec.box_count == 6, (rec.quantity, rec.box_count)
    assert entry._num_summary(rec).endswith("數量：0.3K　箱數：6")
    # 數量大於 1000 時摘要以 K 呈現，但欄位值仍為完整整數
    entry.quantity_edit.setValue(4500)
    rec = entry._collect_record()
    assert rec.quantity == 4500, rec.quantity
    assert entry._num_summary(rec).endswith("數量：4.5K　箱數：6"), \
        entry._num_summary(rec)
    entry.clear_form()
    assert entry.quantity_edit.value() == 0 and entry.box_edit.value() == 0
    print("快速登打 數量/箱數 欄位 OK")

    # --- 6) 統計分析頁 ---
    from src.ui.statistics_page import StatisticsPage
    stats = StatisticsPage(ctx)
    stats.refresh_data()
    assert stats.cards["qty"].text() == helpers.format_qty(1788), \
        stats.cards["qty"].text()
    assert stats.cards["qty"].toolTip() == "1,788"
    assert stats.cards["box"].text() == "9", stats.cards["box"].text()
    print("統計分析 數量/箱數 OK")

    # --- 7) 主視窗：系統匣還原回到最大化 ---
    from PySide6.QtCore import QEvent, Qt
    from src.ui.main_window import MainWindow
    win = MainWindow(ctx)
    win.show()
    win.showMaximized()
    app.processEvents()
    # 模擬「最大化狀態改變」事件 → MainWindow 追蹤目前是否最大化
    win.changeEvent(QEvent(QEvent.WindowStateChange))
    assert bool(win._tray_was_maximized) == bool(win.isMaximized()), \
        (win._tray_was_maximized, win.isMaximized())
    assert win.isMaximized(), "測試前置：視窗應為最大化"
    # 模擬縮到系統匣(最小化) → 應記住先前是最大化
    win.setWindowState(win.windowState() | Qt.WindowMinimized)
    app.processEvents()
    assert win._was_maximized is True, "_was_maximized 應記住最大化狀態"
    # 由工具列圖示還原 → 應回到最大化(修正重點)
    win._restore_from_tray()
    app.processEvents()
    assert win.isMaximized(), "還原後應為最大化"
    win.hide()
    print("系統匣還原回到最大化 OK")

    print("QUANTITY/BOX CHECK OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())

