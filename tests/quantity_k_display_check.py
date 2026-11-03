"""數量 K / KK 顯示檢查。

驗證「數量以 K/KK 呈現」的規則與各頁面整合，並確認
**只改顯示、不動資料**（Excel 仍存完整整數，統計加總不受影響）。

執行： QT_QPA_PLATFORM=offscreen python tests/quantity_k_display_check.py
"""
from __future__ import annotations

import os
import sys
import tempfile
from datetime import date, datetime

from openpyxl import Workbook

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)

if "QT_QPA_PLATFORM" not in os.environ:
    os.environ["QT_QPA_PLATFORM"] = "offscreen"

from PySide6.QtWidgets import QApplication          # noqa: E402

from src.services.excel_service import ExcelService  # noqa: E402
from src.ui.app_context import AppContext           # noqa: E402
from src.ui.entry_page import EntryPage             # noqa: E402
from src.ui.home_page import HomePage               # noqa: E402
from src.ui.record_edit_dialog import RecordEditDialog  # noqa: E402
from src.ui.records_page import RecordsPage         # noqa: E402
from src.ui.statistics_page import StatisticsPage   # noqa: E402
from src.utils import helpers                       # noqa: E402
from src.utils.settings_manager import SettingsManager  # noqa: E402

HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
           "報告類型(1紙本/2電子)", "刪除註記", "數量", "箱數"]


def make_sample(path: str, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "NEW"
    for i, h in enumerate(HEADERS, start=1):
        ws.cell(row=1, column=i).value = h
    for r in rows:
        ws.append(r)
    wb.save(path)
    wb.close()


def check_format_rules() -> list[str]:
    """format_qty 的 K / KK 規則（**不做四捨五入**，尾數完整保留）。"""
    cases = {
        0: "0", 9: "0.009K", 250: "0.25K", 999: "0.999K",
        600: "0.6K", 450: "0.45K", 50: "0.05K", 5: "0.005K", 1: "0.001K",
        1000: "1K", 1200: "1.2K", 2000: "2K", 4500: "4.5K",
        1500: "1.5K", 1250: "1.25K",
        # 修正重點：尾數不得被四捨五入(1788 以前會變成 1.79K)
        1777: "1.777K", 1788: "1.788K", 1234: "1.234K", 1001: "1.001K",
        1_000_000: "1KK", 2_000_000: "2KK", 3_000_000: "3KK",
        1_234_567: "1.234567KK", 4_500_000: "4.5KK", 1_000_001: "1.000001KK",
        -4500: "-4.5K", -1777: "-1.777K",
    }
    bad = []
    for raw, want in cases.items():
        got = helpers.format_qty(raw)
        if got != want:
            bad.append(f"{raw} → {got!r} (應為 {want!r})")
    if helpers.format_qty(0, blank_zero=True) != "":
        bad.append("blank_zero 未生效")
    if helpers.format_qty(None) != "0" or helpers.format_qty("") != "0":
        bad.append("空值未視為 0")
    # 字串千分位：經 to_int_number 正規化後即可正確換算(實際輸入路徑)
    if helpers.format_qty(helpers.to_int_number("2,000")) != "2K":
        bad.append("字串千分位未容錯")
    # 縮寫後的小數位必須能完整還原回原始整數(證明沒有被四捨五入截掉)
    for raw in (1777, 1788, 1234, 1001, 1_234_567, 1_000_001, 99_999_999,
                3_006_750, 600, 450, 999, 9, 1, 444):
        text = helpers.format_qty(raw)
        if text.endswith("KK"):
            back = int(round(float(text[:-2]) * 1_000_000))
        elif text.endswith("K"):
            back = int(round(float(text[:-1]) * 1_000))
        else:
            back = int(text)
        if back != raw:
            bad.append(f"{raw} → {text!r} 還原後為 {back}(尾數被截掉)")
    return bad


def main() -> int:
    app = QApplication.instance() or QApplication([])   # noqa: F841
    failures = 0

    # --- 1) 規則 ---
    bad = check_format_rules()
    if bad:
        failures += len(bad)
        for b in bad:
            print("  [BAD] format_qty", b)
    else:
        print("  [OK ] format_qty 規則（2000→2K / 4500→4.5K / 3000000→3KK）")

    today = date.today()
    tmp = tempfile.mkdtemp(prefix="oqctool_k_")
    xlsx = os.path.join(tmp, "sample.xlsx")
    make_sample(xlsx, [
        [today.month, datetime(today.year, today.month, today.day),
         "客戶A", "力禾", "SCO-001", "出口", "1", None, 2000, 2],
        [today.month, datetime(today.year, today.month, today.day),
         "客戶B", "力垣", "SCO-002", "國內", "2", None, 4500, 3],
        [today.month, datetime(today.year, today.month, today.day),
         "客戶C", "交邦", "SCO-003", "出口", "1+2", None, 3_000_000, 4],
        [today.month, datetime(today.year, today.month, today.day),
         "客戶D", "健略", "SCO-004", "國內", "2", None, 250, 1],
    ])

    cfg = os.path.join(tmp, "settings.json")
    sm = SettingsManager(cfg)
    sm.set("excel_file", xlsx)
    sm.set("sheet_name", "NEW")
    sm.save()

    ctx = AppContext(sm)
    ctx.reload()

    # --- 2) 資料層仍是完整整數 ---
    svc = ExcelService(xlsx, "NEW")
    svc.load()
    raw = {r.document_number: int(r.quantity) for r in svc.read_all()}
    svc.close()
    expect = {"SCO-001": 2000, "SCO-002": 4500,
              "SCO-003": 3_000_000, "SCO-004": 250}
    if raw == expect:
        print("  [OK ] Excel 讀出仍為完整整數", raw)
    else:
        failures += 1
        print("  [BAD] Excel 值不符", raw)
    return _rest(ctx, xlsx, failures)


def _rest(ctx, xlsx, failures: int) -> int:
    """各頁面顯示整合檢查(續 main)。"""
    total_qty = 2000 + 4500 + 3_000_000 + 250          # 3,006,750

    # --- 3) 首頁：卡片 K/KK + tooltip 完整數字；列表數量欄 K/KK ---
    home = HomePage(ctx)
    home.refresh_data()
    card = home.data_labels["quantity"].text()
    tip = home.data_labels["quantity"].toolTip()
    if card == helpers.format_qty(total_qty):
        print(f"  [OK ] 首頁 區間數量合計卡片 → {card}")
    else:
        failures += 1
        print(f"  [BAD] 首頁卡片 = {card!r} (應為 {helpers.format_qty(total_qty)!r})")
    if tip == f"{total_qty:,}":
        print(f"  [OK ] 首頁卡片 tooltip 完整數字 → {tip}")
    else:
        failures += 1
        print(f"  [BAD] 首頁卡片 tooltip = {tip!r}")
    boxes = home.data_labels["boxes"].text()
    if boxes == "10":
        print("  [OK ] 首頁 箱數合計維持完整數字 → 10")
    else:
        failures += 1
        print("  [BAD] 箱數合計不應改", boxes)

    if home.table.horizontalHeaderItem(6).text() == "數量（K）":
        print("  [OK ] 首頁列表欄位標題含單位 → 數量（K）")
    else:
        failures += 1
        print("  [BAD] 首頁欄位標題", home.table.horizontalHeaderItem(6).text())

    row_texts = {home.table.item(i, 3).text(): home.table.item(i, 6).text()
                 for i in range(home.table.rowCount())}
    want_rows = {"SCO-001": "2K", "SCO-002": "4.5K",
                 "SCO-003": "3KK", "SCO-004": "0.25K"}
    if row_texts == want_rows:
        print("  [OK ] 首頁列表數量欄 K/KK", row_texts)
    else:
        failures += 1
        print("  [BAD] 首頁列表數量欄", row_texts)

    # --- 4) 統計分析頁 ---
    stats = StatisticsPage(ctx)
    stats.refresh_data()
    if stats.cards["qty"].text() == helpers.format_qty(total_qty):
        print(f"  [OK ] 統計分析 本月數量合計卡片 → {stats.cards['qty'].text()}")
    else:
        failures += 1
        print("  [BAD] 統計卡片", stats.cards["qty"].text())
    if stats.cards["qty"].toolTip() == f"{total_qty:,}":
        print(f"  [OK ] 統計卡片 tooltip → {stats.cards['qty'].toolTip()}")
    else:
        failures += 1
        print("  [BAD] 統計卡片 tooltip", stats.cards["qty"].toolTip())

    # --- 5) 紀錄管理頁 ---
    recs = RecordsPage(ctx)
    recs.refresh_data()
    if recs.table.horizontalHeaderItem(7).text() == "數量（K）":
        print("  [OK ] 紀錄管理欄位標題含單位 → 數量（K）")
    else:
        failures += 1
        print("  [BAD] 紀錄管理欄位標題", recs.table.horizontalHeaderItem(7).text())
    cell = recs.table.item(2, 7).text()
    if cell == "3KK":
        print(f"  [OK ] 紀錄管理數量欄 3,000,000 → {cell}")
    else:
        failures += 1
        print(f"  [BAD] 紀錄管理數量欄 = {cell!r}")

    return _rest2(ctx, failures)


def _rest2(ctx, failures: int) -> int:
    """快速登打／編輯對話框／存檔整數驗證(續)。"""
    # --- 6) 快速登打：即時 K 提示 + 存檔摘要 ---
    entry = EntryPage(ctx)
    entry.quantity_edit.setValue(2000)
    hint = entry.quantity_hint.text()
    if hint == "= 2K":
        print(f"  [OK ] 快速登打即時提示 2000 → {hint}")
    else:
        failures += 1
        print(f"  [BAD] 快速登打提示 = {hint!r}")
    entry.quantity_edit.setValue(3_000_000)
    if entry.quantity_hint.text() == "= 3KK":
        print("  [OK ] 快速登打即時提示 3,000,000 → = 3KK")
    else:
        failures += 1
        print("  [BAD] 快速登打提示", entry.quantity_hint.text())
    entry.quantity_edit.clear()
    if entry.quantity_hint.text() == "":
        print("  [OK ] 未填時不顯示提示")
    else:
        failures += 1
        print("  [BAD] 未填仍有提示", entry.quantity_hint.text())

    entry.quantity_edit.setValue(4500)
    entry.box_edit.setValue(6)
    rec = entry._collect_record()
    summary = entry._num_summary(rec)
    if rec.quantity == 4500 and summary.endswith("數量：4.5K　箱數：6"):
        print(f"  [OK ] 存檔摘要 4500 → {summary.strip()}")
    else:
        failures += 1
        print(f"  [BAD] 存檔摘要 = {summary!r} (quantity={rec.quantity})")

    # --- 7) 編輯對話框：載入既有值顯示 K 提示 ---
    dlg = RecordEditDialog(rec, ctx)
    if dlg.quantity_hint.text() == "= 4.5K":
        print(f"  [OK ] 編輯對話框載入 4500 → {dlg.quantity_hint.text()}")
    else:
        failures += 1
        print(f"  [BAD] 編輯對話框提示 = {dlg.quantity_hint.text()!r}")
    if dlg.quantity_edit.value() == 4500:
        print("  [OK ] 編輯對話框 value() 仍為完整整數 4500")
    else:
        failures += 1
        print("  [BAD] 編輯對話框 value()", dlg.quantity_edit.value())
    dlg.quantity_edit.setValue(3_000_000)
    if dlg.quantity_hint.text() == "= 3KK":
        print("  [OK ] 編輯對話框即時提示 3,000,000 → = 3KK")
    else:
        failures += 1
        print("  [BAD] 編輯對話框提示", dlg.quantity_hint.text())

    # --- 8) 寫入 Excel 仍為原始整數(直接走 ExcelService，避開 GUI 彈窗) ---
    from src.models.oqc_record import OQCRecord
    from src.services.excel_service import ExcelService
    rec2 = rec
    rec2.document_number = "SCO-K-0001"
    rec2.quantity = 3_000_000
    rec2.box_count = 9
    svc2 = ExcelService(ctx.excel_path, ctx.sheet_name)
    svc2.load()
    svc2.add_record(rec2)
    svc2.close()
    svc3 = ExcelService(ctx.excel_path, ctx.sheet_name)
    svc3.load()
    hit = [r for r in svc3.read_all() if r.document_number == "SCO-K-0001"]
    svc3.close()
    if hit and hit[0].quantity == 3_000_000 and hit[0].box_count == 9:
        print(f"  [OK ] 存檔後 Excel 值仍為整數 → "
              f"{hit[0].quantity:,} / {hit[0].box_count}")
    else:
        failures += 1
        print("  [BAD] Excel 寫入值",
              (hit[0].quantity, hit[0].box_count) if hit else "(找不到)")

    if failures:
        print(f"\n結果: {failures} 失敗")
    else:
        print("\n數量 K/KK 顯示檢查: 全部通過")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
