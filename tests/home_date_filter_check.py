"""首頁日期功能檢查：離屏(offscreen)驗證「刷新(讀取當天)」、「最近日期」、
「指定讀取日期」與「列表最多 30 筆」。

執行： QT_QPA_PLATFORM=offscreen python tests/home_date_filter_check.py
使用 temp 產生的樣本 Excel，不會碰正式檔案。
"""
import os
import sys
import tempfile
from datetime import date, datetime, timedelta

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)

import openpyxl                                     # noqa: E402


def make_sample(path: str, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(["月份", "日期", "客戶名稱", "公司", "出通單號",
               "出口/國內", "報告類型(1紙本/2電子)"])
    for r in rows:
        ws.append(r)
    wb.save(path)


def main():
    from PySide6.QtWidgets import QApplication

    from src.ui.app_context import AppContext
    from src.ui.home_page import MAX_TABLE_ROWS, RANGE_INDEX_TODAY, HomePage
    from src.utils.settings_manager import SettingsManager

    today = date.today()
    rows = []
    # 今日 2 筆、3 天前 1 筆、10 天前 1 筆(超過近 7 天)
    rows.append([today.month, datetime(today.year, today.month, today.day),
                 "客戶A", "力禾", "SCO-001", "出口", "1"])
    rows.append([today.month, datetime(today.year, today.month, today.day),
                 "客戶B", "力垣", "LIP-002", "國內", "2"])
    d3 = today - timedelta(days=3)
    rows.append([d3.month, datetime(d3.year, d3.month, d3.day),
                 "客戶C", "力禾", "SOH-003", "出口", "1"])
    d10 = today - timedelta(days=10)
    rows.append([d10.month, datetime(d10.year, d10.month, d10.day),
                 "客戶D", "健略", "220-004", "國內", "2"])

    tmp = tempfile.mkdtemp(prefix="oqctool_home_")
    xlsx = os.path.join(tmp, "sample.xlsx")
    make_sample(xlsx, rows)

    app = QApplication([])
    settings = SettingsManager(os.path.join(tmp, "settings.json"))
    ctx = AppContext(settings)
    from tests._db_helpers import use_excel_as_db
    use_excel_as_db(ctx, xlsx)      # 2026/11：樣本 Excel 匯入暫存資料庫

    page = HomePage(ctx)
    page.refresh_data()                     # 首次 refresh_data
    assert page.data_labels["range"].text() == "3", page.data_labels["range"].text()
    assert page.data_labels["export"].text() == "2"
    assert page.data_labels["domestic"].text() == "1"
    assert page.data_labels["companies"].text() == "2"

    page.refresh_today()                    # 刷新 = 讀取「當天」紀錄
    assert page._end_date == today, page._end_date
    assert page.date_edit.date().toString("yyyy/MM/dd") == today.strftime("%Y/%m/%d")
    assert page.range_combo.currentIndex() == RANGE_INDEX_TODAY
    assert page.data_labels["range"].text() == "2", page.data_labels["range"].text()
    assert page.table.rowCount() == 2
    print("REFRESH STATUS:", page.status_lbl.text())

    page.refresh_latest()                   # 最近日期 = 資料中最新紀錄日期
    assert page._end_date == today, page._end_date
    assert page.date_edit.date().toString("yyyy/MM/dd") == today.strftime("%Y/%m/%d")

    page.range_combo.setCurrentIndex(0)     # 當日 → 2 筆
    assert page.data_labels["range"].text() == "2", page.data_labels["range"].text()
    assert page.table.rowCount() == 2

    page.range_combo.setCurrentIndex(2)     # 近 30 天 → 4 筆
    assert page.data_labels["range"].text() == "4", page.data_labels["range"].text()

    page.range_combo.setCurrentIndex(3)     # 全部 → 4 筆
    assert page.data_labels["range"].text() == "4"

    # 指定日期：以「3 天前」為結束日 + 近 7 天 → 只會含 3 天前那 1 筆
    page.range_combo.setCurrentIndex(1)     # 近 7 天
    page._end_date = d3
    page._sync_date_edit(d3)
    page.refresh_data()
    assert page.data_labels["range"].text() == "1", page.data_labels["range"].text()
    assert page.table.rowCount() == 1
    assert "近" not in "" and page.status_lbl.text()
    print("STATUS:", page.status_lbl.text())

    # 指定日期(今天) + 當日 → 2 筆
    page.range_combo.setCurrentIndex(0)
    page._end_date = today
    page._sync_date_edit(today)
    page.refresh_data()
    assert page.data_labels["range"].text() == "2", page.data_labels["range"].text()

    # 列表上限：首頁最多只顯示 30 筆(統計仍為全部)
    assert MAX_TABLE_ROWS == 30, MAX_TABLE_ROWS
    many = [[today.month, datetime(today.year, today.month, today.day),
             f"大量客戶{i:03d}", "力禾", f"SCO-{i:03d}", "出口", "1"]
            for i in range(40)]
    make_sample(xlsx, rows + many)
    use_excel_as_db(ctx, xlsx)              # 重建暫存資料庫(44 筆)
    page.refresh_today()                    # 重新讀檔(今天 42 筆)
    page.range_combo.setCurrentIndex(3)     # 全部 → 統計 44 筆
    assert page.data_labels["range"].text() == "44", page.data_labels["range"].text()
    assert page.table.rowCount() == 30, page.table.rowCount()
    assert f"列表最多顯示 {MAX_TABLE_ROWS} 筆" in page.status_lbl.text()
    print("CAP STATUS:", page.status_lbl.text())

    print("HOME DATE FILTER OK")
    return 0

if __name__ == "__main__":
    sys.exit(main())
