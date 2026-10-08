"""端到端：設定頁「一鍵補欄」+ 快速登打存檔時自動補欄(需求 5、6 整合)。

執行： QT_QPA_PLATFORM=offscreen python tests/settings_auto_columns_e2e.py
僅在 temp 樣本 Excel 上操作。
"""
import json
import os
import shutil
import sys
import tempfile
from datetime import date, datetime

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import openpyxl                                   # noqa: E402
from PySide6.QtWidgets import QApplication        # noqa: E402

from src.models.oqc_record import OQCRecord       # noqa: E402
from src.services.excel_service import ExcelService  # noqa: E402
from src.ui.app_context import AppContext         # noqa: E402
from src.ui.entry_page import EntryPage           # noqa: E402
from src.ui.settings_page import SettingsPage     # noqa: E402
from src.utils.settings_manager import SettingsManager  # noqa: E402

HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
           "報告類型\n(1紙本/2電子)"]


def make_old_format(path: str, with_deleted_col: bool = True):
    """舊格式：沒有數量／箱數欄。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    for i, h in enumerate(HEADERS, start=1):
        ws.cell(row=1, column=i).value = h
    if with_deleted_col:
        ws.cell(row=1, column=9).value = "刪除註記"
    ws.cell(row=2, column=1).value = 9
    ws.cell(row=2, column=2).value = datetime(2026, 9, 20)
    ws.cell(row=2, column=3).value = "客戶A"
    ws.cell(row=2, column=4).value = "力禾"
    ws.cell(row=2, column=5).value = "SCO-900"
    ws.cell(row=2, column=6).value = "出口"
    ws.cell(row=2, column=7).value = 1
    if with_deleted_col:
        ws.cell(row=2, column=9).value = "DEL:2026/09/21"   # 既有標記
    wb.save(path)
    wb.close()


def headers_of(path):
    wb = openpyxl.load_workbook(path)
    ws = wb["NEW"]
    vals = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    wb.close()
    return vals


def make_ctx(tmp: str, excel: str):
    cfg = os.path.join(tmp, "settings.json")
    with open(cfg, "w", encoding="utf-8") as fh:
        json.dump({"excel_file": excel, "sheet_name": "NEW"}, fh)
    return AppContext(SettingsManager(cfg))



def check_settings_button(tmp: str):
    """設定頁按鈕：缺欄 → 補欄 → 重新讀取 → 狀態文字更新。"""
    app = QApplication.instance() or QApplication([])
    path = os.path.join(tmp, "settings_btn.xlsx")
    make_old_format(path)
    ctx = make_ctx(tmp, path)
    page = SettingsPage(ctx)
    page.refresh_data()
    assert "尚未有" in page.col_status_lbl.text(), page.col_status_lbl.text()

    added = page.ensure_optional_columns()
    assert added == ["數量", "箱數"], added
    page.refresh_data()
    assert "已有「數量」" in page.col_status_lbl.text(), \
        page.col_status_lbl.text()

    # 既有 DEL 標記不可被破壞
    wb = openpyxl.load_workbook(path)
    ws = wb["NEW"]
    marks = [str(ws.cell(row=r, column=c).value or "")
             for r in range(2, ws.max_row + 1)
             for c in range(1, ws.max_column + 1)
             if str(ws.cell(row=r, column=c).value or "").startswith("DEL:")]
    wb.close()
    assert marks == ["DEL:2026/09/21"], marks
    assert page.ensure_optional_columns() == []      # 已補過不再補
    page.hide()
    print("設定頁一鍵補欄 OK：", headers_of(path)[-4:])


def check_entry_auto_columns(tmp: str):
    """快速登打存檔時：缺欄自動補上，且數量/箱數寫入正確欄位。"""
    app = QApplication.instance() or QApplication([])
    path = os.path.join(tmp, "entry_auto.xlsx")
    make_old_format(path)
    ctx = make_ctx(tmp, path)
    page = EntryPage(ctx)
    svc = ctx.make_service()
    svc.load()
    assert svc.missing_columns() == ["數量", "箱數"]
    EntryPage._ensure_quantity_columns(svc, ctx)
    svc.add_record(OQCRecord(
        month=date.today().month, date=datetime.now(),
        customer="客戶E", company="力禾", document_number="SCO-777",
        shipment_type="國內", report_type="電子",
        quantity=250, box_count=8))
    svc.close()

    hdrs = headers_of(path)
    assert "數量" in hdrs and "箱數" in hdrs, hdrs
    svc2 = ExcelService(path, "NEW")
    svc2.load()
    hit = [r for r in svc2.read_all() if r.document_number == "SCO-777"]
    assert hit and hit[0].quantity == 250 and hit[0].box_count == 8
    # 既有(已軟刪除)那筆仍被排除、未受影響
    assert all(r.document_number != "SCO-900" for r in svc2.read_all())
    svc2.close()
    page.hide()
    print("登打存檔自動補欄 OK：", hdrs[-4:])


def check_toggle_off(tmp: str):
    """關閉開關後：不再自動補欄(維持舊格式，仍可正常存檔)。"""
    app = QApplication.instance() or QApplication([])
    path = os.path.join(tmp, "toggle_off.xlsx")
    make_old_format(path)
    ctx = make_ctx(tmp, path)
    ctx.settings.set("auto_add_columns", False)
    svc = ctx.make_service()
    svc.load()
    EntryPage._ensure_quantity_columns(svc, ctx)
    assert svc.missing_columns() == ["數量", "箱數"], "關閉後不應補欄"
    svc.add_record(OQCRecord(
        month=date.today().month, date=datetime.now(),
        customer="客戶F", company="力禾", document_number="SCO-888",
        shipment_type="出口", report_type="紙本",
        quantity=99, box_count=9))
    svc.close()
    hdrs = headers_of(path)
    assert "數量" not in hdrs and "箱數" not in hdrs, hdrs
    svc2 = ExcelService(path, "NEW")
    svc2.load()
    hit = [r for r in svc2.read_all() if r.document_number == "SCO-888"]
    assert hit and hit[0].quantity == 0 and hit[0].box_count == 0, "無欄時視為未填"
    svc2.close()
    print("關閉自動補欄 OK（舊格式仍可存檔，數量/箱數視為 0）")


def main():
    tmp = tempfile.mkdtemp(prefix="oqce2e_")
    try:
        check_settings_button(tmp)
        check_entry_auto_columns(tmp)
        check_toggle_off(tmp)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    print("SETTINGS + ENTRY AUTO-COLUMNS E2E OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
