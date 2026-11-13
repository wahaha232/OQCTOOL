"""首頁日期功能檢查：離屏(offscreen)驗證「刷新(讀取當天)」、各快捷、「全部」、
「指定讀取日期」、舊版範圍值轉換與狀態列文字(2026/11 改版)。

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
    from src.ui.home_page import HomePage, range_key_from_legacy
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
    page.refresh_data()                     # 首次：預設「今天」(今日作業)
    assert page.current_range() == "今天", page.current_range()
    assert page.data_labels["range"].text() == "2", page.data_labels["range"].text()
    assert page.data_labels["export"].text() == "1"
    assert page.data_labels["domestic"].text() == "1"
    assert "companies" not in page.data_labels
    assert not hasattr(page, "range_combo") and not hasattr(page, "btn_latest")

    page.set_range("近 7 天")              # 近 7 天 → 3 筆
    assert page.data_labels["range"].text() == "3", page.data_labels["range"].text()

    page.refresh_today()                    # F5/R = 重新讀取並切到今天
    assert page._end_date == today, page._end_date
    assert page.date_edit.date().toString("yyyy/MM/dd") == today.strftime("%Y/%m/%d")
    assert page.current_range() == "今天"
    assert page.quick_by_key["今天"].isChecked()
    assert page.data_labels["range"].text() == "2", page.data_labels["range"].text()
    assert page.table.rowCount() == 2
    print("REFRESH STATUS:", page.status_lbl.text())

    page.apply_quick_key("近 30 天")        # 近 30 天 → 4 筆
    assert page.data_labels["range"].text() == "4", page.data_labels["range"].text()
    page.apply_quick_key("全部")            # 全部 → 4 筆、結束日停用
    assert page.data_labels["range"].text() == "4"
    assert not page.date_edit.isEnabled()
    assert "全部資料" in page.status_lbl.text(), page.status_lbl.text()

    # 指定日期：以「3 天前」為結束日 + 近 7 天 → 只會含 3 天前那 1 筆
    page.set_range("近 7 天", refresh=False)
    assert page.date_edit.isEnabled()
    page.date_edit.setDate(page.date_edit.date().addDays(-3))   # 使用者改結束日
    assert page._end_date == d3, page._end_date
    assert page.data_labels["range"].text() == "1", page.data_labels["range"].text()
    assert page.table.rowCount() == 1
    print("STATUS:", page.status_lbl.text())

    # 舊版範圍值轉換：文字、天數、索引字串、垃圾值都不會出錯
    for raw, want in (("當日", "今天"), ("近 7 天", "近 7 天"), (30, "近 30 天"),
                      (0, "全部"), ("7", "近 7 天"), ("全部", "全部"),
                      (None, "今天"), ("亂寫", "今天"), (99, "今天"),
                      ({"x": 1}, "今天"), (True, "今天")):
        got = range_key_from_legacy(raw)
        assert got == want, (raw, got)
    page.set_range("當日")                  # 舊值直接丟進來也能用
    assert page.current_range() == "今天"

    # 狀態列：不再出現「列表最多顯示 30 筆」，分頁狀態由筆數標籤顯示
    many = [[today.month, datetime(today.year, today.month, today.day),
             f"大量客戶{i:03d}", "力禾", f"SCO-{i:03d}", "出口", "1"]
            for i in range(40)]
    make_sample(xlsx, rows + many)
    use_excel_as_db(ctx, xlsx)              # 重建暫存資料庫(44 筆)
    page.refresh_today()
    assert page.data_labels["range"].text() == "42", page.data_labels["range"].text()
    page.apply_quick_key("全部")
    assert page.data_labels["range"].text() == "44", page.data_labels["range"].text()
    assert page.table.rowCount() == 30, page.table.rowCount()
    st = page.status_lbl.text()
    assert "列表最多" not in st and "共 44 筆" in st, st
    assert "共 44 筆" in page.count_lbl.text(), page.count_lbl.text()
    assert page.pager_shown() and "第 1 / 2 頁" in page.page_lbl.text()
    print("CAP STATUS:", st, "|", page.count_lbl.text())

    # 本月：結束日所在月份 1 日起
    page.apply_quick_key("本月")
    s0, e0 = page.current_period()
    assert s0 == date(today.year, today.month, 1) and e0 == today, (s0, e0)

    print("HOME DATE FILTER OK")
    return 0

if __name__ == "__main__":
    sys.exit(main())
