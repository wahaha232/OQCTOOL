"""出口運送方式(AIR/BOAT)測試：資料庫讀寫、Excel 匯入讀取、統計、僅出口。"""
import os
import sys
import datetime as dt

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl                                        # noqa: E402

from src.models.oqc_record import OQCRecord            # noqa: E402
from src.services.excel_service import ExcelService    # noqa: E402
from src.services.statistics_service import StatisticsService  # noqa: E402

HDRS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
        "報告類型(1紙本/2電子)", "數量", "箱數", "登錄時間", "運送方式", "刪除註記"]


def _rec(doc, ship="出口", transport=""):
    return OQCRecord(month=10, date=dt.datetime(2026, 10, 1), customer="客戶A",
                     company="力禾", document_number=doc, shipment_type=ship,
                     report_type="紙本", quantity=100, box_count=1,
                     transport=transport)


def test_db_transport_roundtrip(tmp_path):
    """運送方式存入資料庫後讀回不變(2026/11：原 Excel 讀寫測試改為資料庫)。"""
    from src.services.sqlite_repository import SqliteRecordRepository
    repo = SqliteRecordRepository.create(str(tmp_path / "t.db"))
    repo.add_record(_rec("S-AIR", transport="AIR"))
    repo.add_record(_rec("S-BOAT", transport="boat"))
    got = {r.document_number: r.transport for r in repo.list_records()}
    assert got["S-AIR"] == "AIR"
    assert got["S-BOAT"] == "BOAT"


def test_excel_transport_is_imported(tmp_path):
    """舊 Excel 的「運送方式」欄可被讀取(匯入用)。"""
    p = tmp_path / "t.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    for i, h in enumerate(HDRS, start=1):
        ws.cell(row=1, column=i).value = h
    ws.append([10, dt.datetime(2026, 10, 1), "客戶A", "力禾", "S-AIR", "出口", 1,
               100, 1, None, "air", None])
    wb.save(p)
    wb.close()
    svc = ExcelService(str(p), "NEW")
    svc.load()
    got = {r.document_number: r.transport for r in svc.read_all()}
    svc.close()
    assert got["S-AIR"] == "AIR"


def test_transport_counts_export_only():
    recs = [_rec("A", ship="出口", transport="AIR"),
            _rec("B", ship="出口", transport="AIR"),
            _rec("C", ship="出口", transport="BOAT"),
            _rec("D", ship="國內", transport="AIR"),   # 國內不計
            _rec("E", ship="出口", transport="")]      # 未填不計
    svc = StatisticsService(recs, today=dt.date(2026, 10, 15))
    assert svc.transport_counts() == {"AIR": 2, "BOAT": 1}
    assert svc.this_month_transport() == {"AIR": 2, "BOAT": 1}


def test_entry_clear_form_resets_ship_so_air_boat_selectable(tmp_path):
    """2026/11：存檔清空表單後，出口要真的取消勾選；再點出口即可選 AIR/BOAT。"""
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from src.ui.app_context import AppContext
    from src.ui.entry_page import EntryPage
    from src.utils.settings_manager import SettingsManager
    app = QApplication.instance() or QApplication([])  # noqa: F841
    page = EntryPage(AppContext(SettingsManager(str(tmp_path / "s.json"))))

    page.radio_export.click()
    page.radio_air.click()
    page.clear_form()
    assert not page.radio_export.isChecked()
    assert not page.radio_domestic.isChecked()
    assert not page.radio_air.isChecked() and not page.radio_air.isEnabled()

    page.radio_export.click()
    assert page.radio_air.isEnabled() and page.radio_boat.isEnabled()
    page.radio_boat.click()
    assert page.radio_boat.isChecked()
