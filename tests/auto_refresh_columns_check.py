"""需求 5、6 驗證：
  5. 寫入前自動為 Excel 補上「數量」「箱數」欄(不動既有資料、寫前備份)。
  6. 首頁自動刷新：間隔由設定頁決定、可啟用/關閉、失敗不中斷。

執行： QT_QPA_PLATFORM=offscreen python tests/auto_refresh_columns_check.py
僅在 temp 產生的樣本 Excel 上操作，不碰正式檔。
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
from src.ui.home_page import (DEFAULT_AUTO_REFRESH_SECS,  # noqa: E402
                              MIN_AUTO_REFRESH_SECS, HomePage)
from src.utils.settings_manager import SettingsManager  # noqa: E402

HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
           "報告類型\n(1紙本/2電子)"]


def make_sample(path: str):
    """建一個「舊格式」Excel：沒有數量／箱數欄，但有刪除註記欄。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    for i, h in enumerate(HEADERS, start=1):
        ws.cell(row=1, column=i).value = h
    # 刪除註記放在第 9 欄(中間留空，模擬正式檔)
    ws.cell(row=1, column=9).value = "刪除註記"
    rows = [("SCO-001", "客戶A", "力禾", "出口"),
            ("LIP-002", "客戶B", "力垣", "國內")]
    for i, (doc, cust, comp, ship) in enumerate(rows, start=2):
        ws.cell(row=i, column=1).value = 9
        ws.cell(row=i, column=2).value = datetime(2026, 9, 20)
        ws.cell(row=i, column=3).value = cust
        ws.cell(row=i, column=4).value = comp
        ws.cell(row=i, column=5).value = doc
        ws.cell(row=i, column=6).value = ship
        ws.cell(row=i, column=7).value = 1
    wb.save(path)
    wb.close()


def headers_of(path):
    wb = openpyxl.load_workbook(path)
    ws = wb["NEW"]
    vals = [ws.cell(row=1, column=c).value
            for c in range(1, ws.max_column + 1)]
    wb.close()
    return vals



def check_auto_add_columns(tmp: str):
    path = os.path.join(tmp, "old_format.xlsx")
    make_sample(path)
    before = headers_of(path)
    assert "數量" not in before and "箱數" not in before, before

    svc = ExcelService(path, "NEW")
    svc.load()
    assert svc.missing_columns() == ["數量", "箱數"], svc.missing_columns()
    # 既有資料列數需保留
    assert len(svc.read_all()) == 2

    added = svc.ensure_optional_columns()
    assert added == ["數量", "箱數"], added
    svc.add_record(OQCRecord(
        month=date.today().month, date=datetime.now(),
        customer="客戶C", company="力禾", document_number="SCO-003",
        shipment_type="出口", report_type="紙本",
        quantity=1234, box_count=56))
    svc.close()

    after = headers_of(path)
    # 補欄採「在刪除註記左側插入整欄」→ 數量/箱數在刪除註記之前
    assert after.index("數量") == after.index("刪除註記") - 2, after
    assert after.index("箱數") == after.index("刪除註記") - 1, after
    assert after.index("報告類型\n(1紙本/2電子)") == 6, after
    svc2 = ExcelService(path, "NEW")
    svc2.load()
    assert svc2.missing_columns() == []
    by_doc = {r.document_number: r for r in svc2.read_all()}
    assert by_doc["SCO-003"].quantity == 1234
    assert by_doc["SCO-003"].box_count == 56
    # 既有兩筆仍在且數量為 0(未填)
    assert by_doc["SCO-001"].quantity == 0 and by_doc["LIP-002"].quantity == 0
    assert by_doc["SCO-001"].customer == "客戶A"
    svc2.close()

    # 已補過欄 → 再呼叫不再重複補
    svc3 = ExcelService(path, "NEW")
    svc3.load()
    assert svc3.ensure_optional_columns() == []
    svc3.close()

    # 備份確實在寫入前產生
    bdir = os.path.join(tmp, "backup")
    assert os.path.isdir(bdir) and os.listdir(bdir), "應自動備份"
    print("需求5 自動補欄 OK：", added, "｜備份數:", len(os.listdir(bdir)))


def check_one_shot_helper(tmp: str):
    """ensure_optional_columns_in_file：整檔補欄(設定頁按鈕用)。"""
    path = os.path.join(tmp, "oneshot.xlsx")
    make_sample(path)
    added = ExcelService(path, "NEW").ensure_optional_columns_in_file()
    assert added == ["數量", "箱數"], added
    svc2 = ExcelService(path, "NEW")
    svc2.load()
    assert svc2.column_map.get("quantity") and svc2.column_map.get("box_count")
    svc2.close()
    # 再執行一次應為 []
    assert ExcelService(path, "NEW").ensure_optional_columns_in_file() == []
    print("需求5 一鍵補欄 OK")


def check_auto_refresh(tmp: str):
    """需求 6：首頁自動刷新(間隔由設定頁決定)。"""
    app = QApplication.instance() or QApplication([])
    cfg = os.path.join(tmp, "settings.json")
    with open(cfg, "w", encoding="utf-8") as fh:
        json.dump({"excel_file": os.path.join(tmp, "old_format.xlsx"),
                   "sheet_name": "NEW"}, fh)
    settings = SettingsManager(cfg)
    ctx = AppContext(settings)
    home = HomePage(ctx)

    # 預設關閉 → 維持原本手動刷新行為
    assert home.auto_lbl.text() == "自動刷新：關", home.auto_lbl.text()
    assert not home._auto_timer.isActive()

    # 啟用：間隔 30 秒
    settings.set("auto_refresh_enabled", True)
    settings.set("auto_refresh_secs", 30)
    assert home.apply_auto_refresh_settings() == 30
    assert home._auto_timer.isActive()
    assert home._auto_timer.interval() == 30_000
    assert "每 30 秒" in home.auto_lbl.text(), home.auto_lbl.text()

    # 觸發一次自動刷新：應讀到資料且不改變日期/範圍
    home._sync_range_edit(3)                    # 「全部」
    home.refresh_data()
    before_range = home.range_combo.currentIndex()
    ctx.current_records = []
    home._on_auto_tick()
    assert len(ctx.current_records) == 3, len(ctx.current_records)
    assert home.range_combo.currentIndex() == before_range
    assert home._last_refresh is not None

    # 間隔過小 → 自動回退為預設秒數
    settings.set("auto_refresh_secs", 1)
    assert home.apply_auto_refresh_settings() == DEFAULT_AUTO_REFRESH_SECS
    assert MIN_AUTO_REFRESH_SECS == 5

    # 設定檔被手改成文字也不中斷
    settings.set("auto_refresh_secs", "abc")
    assert home.apply_auto_refresh_settings() == DEFAULT_AUTO_REFRESH_SECS

    # 關閉 → 計時器停止
    settings.set("auto_refresh_enabled", False)
    settings.set("auto_refresh_secs", 60)
    assert home.apply_auto_refresh_settings() == 0
    assert not home._auto_timer.isActive()
    assert home.auto_lbl.text() == "自動刷新：關"

    # Excel 讀不到時：自動刷新失敗不中斷、只在狀態列提示
    settings.set("auto_refresh_enabled", True)
    home.apply_auto_refresh_settings()
    ctx.excel_path = os.path.join(tmp, "not_exist.xlsx")
    home._on_auto_tick()                        # 不應丟出例外
    assert "自動刷新失敗" in home.status_lbl.text(), home.status_lbl.text()
    home._on_auto_tick()                        # 第二次仍不中斷
    home.hide()
    print("需求6 自動刷新 OK：狀態列 =", home.status_lbl.text())


def main():
    tmp = tempfile.mkdtemp(prefix="oqcauto_")
    try:
        check_auto_add_columns(tmp)
        check_one_shot_helper(tmp)
        check_auto_refresh(tmp)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    print("AUTO REFRESH + COLUMNS CHECK OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
