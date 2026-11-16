"""程式碼審查修正的測試(v1.10.1～v1.10.3)：設定深層複製、客戶去重、單一實例鎖、匯出防公式注入、月份欄排序。"""
import os
import subprocess
import sys
import time

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from src.utils import settings_manager as sm             # noqa: E402
from src.utils import single_instance                    # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


# ---------------------------------------------------------------- 設定檔
def test_settings_instances_do_not_share_lists(tmp_path):
    a = sm.SettingsManager(str(tmp_path / "a.json"))
    b = sm.SettingsManager(str(tmp_path / "b.json"))
    a.get("keyword_warnings").append({"keyword": "x"})
    assert b.get("keyword_warnings") == []
    assert sm.DEFAULTS["keyword_warnings"] == []


# ---------------------------------------------------------------- 客戶清單
def test_list_customers_keeps_first_seen_order(tmp_path):
    from datetime import datetime
    from src.models.oqc_record import OQCRecord
    from src.services import sqlite_repository as sq
    db = str(tmp_path / "t.db")
    sq.create_database(db)
    repo = sq.SqliteRecordRepository(db)
    for i, name in enumerate(["乙", "甲", "乙", "丙", "甲"]):
        repo.add_record(OQCRecord(date=datetime(2026, 10, 6), month=10,
                                  customer=name, document_number=f"D-{i}",
                                  quantity=1, box_count=1))
    assert repo.list_customers() == ["乙", "甲", "丙"]


# ---------------------------------------------------------------- 單一實例
_HOLDER = r"""
import sys, time
sys.path.insert(0, sys.argv[1])
from src.utils.single_instance import acquire
lock = acquire(sys.argv[2])
print("LOCKED" if lock is not None else "BUSY", flush=True)
time.sleep(60)
"""


def _start_holder(key):
    p = subprocess.Popen([sys.executable, "-c", _HOLDER, ROOT, key],
                         stdout=subprocess.PIPE, text=True)
    assert p.stdout.readline().strip() == "LOCKED"
    return p


def test_second_instance_is_refused_and_stale_lock_recovers(tmp_path):
    key = str(tmp_path / "db" / "oqc.db")
    holder = _start_holder(key)
    try:
        assert single_instance.acquire(key) is None          # 已有人開著
        other = single_instance.acquire(str(tmp_path / "other.db"))
        assert other is not None and other.isLocked()        # 別的資料庫不受影響
        other.unlock()
    finally:
        holder.kill()                                         # 模擬當機(不解鎖)
        holder.wait()
    time.sleep(0.2)
    lock = single_instance.acquire(key)                       # 過期鎖可接手
    assert lock is not None and lock.isLocked()
    lock.unlock()


def test_lock_path_is_case_insensitive_on_windows(tmp_path):
    a = single_instance.lock_path_for(str(tmp_path / "Data" / "OQC.db"))
    b = single_instance.lock_path_for(str(tmp_path / "data" / "oqc.db"))
    if os.name == "nt":
        assert a == b
    assert os.path.dirname(a).endswith(single_instance.LOCK_DIR_NAME)


# ---------------------------------------------------------------- v1.10.2 公式注入
def test_export_stores_leading_equals_as_text(tmp_path):
    from datetime import datetime
    import openpyxl
    from src.models.oqc_record import OQCRecord
    from src.services import excel_exporter as ex
    rec = OQCRecord(date=datetime(2026, 11, 1), month=11, customer="=1+1",
                    company="力禾", document_number="=HYPERLINK(\"x\")",
                    shipment_type="國內", report_type="電子", quantity=5, box_count=1,
                    merged_box="@A")
    path = str(tmp_path / "out.xlsx")
    assert ex.export_records(path, [ex.ExportRow(rec)]) == 1
    wb = openpyxl.load_workbook(path)
    cells = [c for row in wb.active.iter_rows() for c in row]
    assert not [c.coordinate for c in cells if c.data_type == "f"]
    values = {c.value for c in cells}
    assert "=1+1" in values and "=HYPERLINK(\"x\")" in values   # 內容不變，只是存成文字
    wb.close()


def test_neutralize_counts_only_formula_cells():
    import openpyxl
    from src.utils import helpers
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["A2"], ws["A3"] = "=SUM(1,2)", "+1", 3
    assert helpers.neutralize_excel_formulas(wb) == 1
    assert ws["A1"].data_type == "s" and ws["A1"].value == "=SUM(1,2)"
    assert ws["A3"].value == 3


# ---------------------------------------------------------------- v1.10.3 月份欄排序
def test_records_month_column_sorts_by_date(tmp_path, qapp=None):
    from datetime import datetime
    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import QApplication
    from src.models.oqc_record import OQCRecord
    from src.services import sqlite_repository as sq
    from src.ui.app_context import AppContext
    from src.ui import records_page as rp
    QApplication.instance() or QApplication([])
    db = str(tmp_path / "data" / "t.db")
    sq.create_database(db)
    repo = sq.SqliteRecordRepository(db)
    for i, (m, d) in enumerate([(11, 2), (9, 9), (10, 1), (4, 22), (11, 16)]):
        repo.add_record(OQCRecord(date=datetime(2026, m, d), month=m, customer="客戶A",
                                  document_number=f"D-{i}", shipment_type="國內",
                                  quantity=1, box_count=1))
    s = sm.SettingsManager(str(tmp_path / "s.json"))
    s.set("db_file", db)
    ctx = AppContext(s)
    ctx.reload()
    page = rp.RecordsPage(ctx)
    page.refresh_data()
    for col in (rp.C_MONTH, rp.C_DATE):
        page.table.sortItems(col, Qt.AscendingOrder)
        dates = [page.table.item(i, rp.C_DATE).text() for i in range(page.table.rowCount())]
        assert dates == ["2026/04/22", "2026/09/09", "2026/10/01",
                         "2026/11/02", "2026/11/16"], (col, dates)


# ---------------------------------------------------------------- v1.10.4
def test_company_filter_follows_detector_rules(monkeypatch):
    from src.services import company_detector as cd
    from src.ui import records_page as rp
    assert rp.FILTER_KEYS[0] == "全部"
    assert sorted(rp.FILTER_KEYS[1:]) == sorted(cd.ALL_COMPANIES)
    assert rp.FILTER_KEYS[1:4] == ["力禾", "力垣", "健略"]      # 原本的顯示順序不變


def test_entry_clear_form_focuses_customer(tmp_path):
    from PySide6.QtWidgets import QApplication
    from src.ui.app_context import AppContext
    from src.ui.entry_page import EntryPage
    app = QApplication.instance() or QApplication([])
    s = sm.SettingsManager(str(tmp_path / "s.json"))
    s.set("db_file", str(tmp_path / "none.db"))
    page = EntryPage(AppContext(s))
    page.show()
    page.doc_edit.setFocus()
    page.clear_form()
    app.processEvents()
    assert page.customer_combo.hasFocus() or page.customer_combo.lineEdit().hasFocus()
    page.close()
