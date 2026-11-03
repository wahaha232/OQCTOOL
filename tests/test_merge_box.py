"""併箱(合併一箱出貨)相關測試：箱數統計去重、Excel 讀寫、設定欄。

- helpers.effective_box_count / effective_box_count_by_shipment
- helpers.merged_box_conflict
- StatisticsService.total_box_count / box_count_by_shipment
- ExcelService 併箱欄 讀寫/自動補欄
"""
import os
import sys
import datetime as dt

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl                                        # noqa: E402

from src.models.oqc_record import OQCRecord            # noqa: E402
from src.services.excel_service import ExcelService    # noqa: E402
from src.services.statistics_service import StatisticsService  # noqa: E402
from src.utils import helpers                          # noqa: E402


def _rec(doc, customer="客戶A", box=1, merged="", ship="出口"):
    return OQCRecord(month=10, date=dt.datetime(2026, 10, 1), customer=customer,
                     company="力禾", document_number=doc, shipment_type=ship,
                     report_type="紙本", quantity=100, box_count=box,
                     merged_box=merged)


# ---------------------------------------------------------------- helpers
def test_effective_box_count_no_merge_is_sum():
    recs = [_rec("S1", box=1), _rec("S2", box=2)]
    assert helpers.effective_box_count(recs) == 3


def test_effective_box_count_single_group_counts_once():
    recs = [_rec("S1", box=1, merged="1"), _rec("S2", box=1, merged="1")]
    assert helpers.effective_box_count(recs) == 1


def test_effective_box_count_mixed():
    recs = [_rec("S1", box=1, merged="1"), _rec("S2", box=1, merged="1"),
            _rec("S3", box=1), _rec("S4", box=3)]
    assert helpers.effective_box_count(recs) == 1 + 1 + 3


def test_effective_box_count_same_code_diff_customer_is_two():
    recs = [_rec("S1", customer="A", merged="1"),
            _rec("S2", customer="B", merged="1")]
    assert helpers.effective_box_count(recs) == 2


def test_effective_box_count_by_shipment():
    recs = [_rec("S1", merged="1", ship="出口"), _rec("S2", merged="1", ship="出口"),
            _rec("S3", box=2, ship="國內")]
    assert helpers.effective_box_count_by_shipment(recs) == {"出口": 1, "國內": 2}


def test_merged_box_conflict_detects_diff_customer():
    existing = [_rec("S1", customer="A", merged="1")]
    assert helpers.merged_box_conflict(existing, _rec("S2", customer="A", merged="1")) == ""
    assert helpers.merged_box_conflict(existing, _rec("S2", customer="B", merged="1")) != ""
    assert helpers.merged_box_conflict(existing, _rec("S2", customer="B", merged="")) == ""


# ---------------------------------------------------------------- statistics
def test_statistics_box_count_dedup():
    recs = [_rec("S1", merged="1"), _rec("S2", merged="1"), _rec("S3", box=5)]
    svc = StatisticsService(recs, today=dt.date(2026, 10, 15))
    assert svc.total_box_count() == 1 + 5
    assert svc.total_box_count((2026, 10)) == 1 + 5
    assert svc.box_count_by_shipment() == {"出口": 1 + 5, "國內": 0}


# ---------------------------------------------------------------- excel io
HDRS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
        "報告類型(1紙本/2電子)", "數量", "箱數", "登錄時間", "併箱", "刪除註記"]


def test_excel_merge_box_roundtrip(tmp_path):
    p = tmp_path / "m.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    for i, h in enumerate(HDRS, start=1):
        ws.cell(row=1, column=i).value = h
    wb.save(p)
    wb.close()
    svc = ExcelService(str(p), "NEW")
    svc.load()
    svc.add_record(_rec("S-1", merged="9"))
    svc.close()
    svc2 = ExcelService(str(p), "NEW")
    svc2.load()
    hit = [r for r in svc2.read_all() if r.document_number == "S-1"][0]
    assert hit.merged_box == "9"
    svc2.close()


def test_excel_ensure_merge_box_column_added_on_save(tmp_path):
    p = tmp_path / "n.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    # 舊檔：無「併箱」欄
    for i, h in enumerate(["月份", "日期", "客戶名稱", "公司", "出通單號",
                           "出口/國內", "報告類型(1紙本/2電子)", "刪除註記"], start=1):
        ws.cell(row=1, column=i).value = h
    wb.save(p)
    wb.close()
    svc = ExcelService(str(p), "NEW")
    svc.load()
    assert svc.column_map.get("merged_box") is None
    svc.add_record(_rec("S-2", merged="2"), ensure_columns=True)
    svc.close()
    ws2 = openpyxl.load_workbook(p)["NEW"]
    headers = [ws2.cell(row=1, column=c).value for c in range(1, ws2.max_column + 1)]
    assert "併箱" in headers, headers


# ---------------------------------------------------------------- N-2 / md#2
def test_to_int_number_k_suffix():
    assert helpers.to_int_number("2K") == 2000
    assert helpers.to_int_number("1.5K") == 1500
    assert helpers.to_int_number("3KK") == 3_000_000
    assert helpers.to_int_number("2,000") == 2000
    assert helpers.to_int_number("1200 箱") == 1200
    assert helpers.to_int_number("12.0") == 12


def test_merged_group_is_per_date():
    a = _rec("S1", merged="1")
    b = OQCRecord(month=10, date=dt.datetime(2026, 10, 2), customer="客戶A",
                  company="力禾", document_number="S2", shipment_type="出口",
                  report_type="紙本", box_count=1, merged_box="1")
    assert helpers.effective_box_count([a, b]) == 2      # 跨日不併


def test_merged_case_insensitive():
    a = _rec("S1", customer="ABC", merged="a1")
    b = _rec("S2", customer="abc", merged="A1")
    assert helpers.effective_box_count([a, b]) == 1
    assert helpers.effective_box_count_by_shipment([a, b]) == {"出口": 1, "國內": 0}


def test_merged_conflict_cross_shipment():
    ex = [_rec("S1", customer="A", merged="1", ship="出口")]
    rec = _rec("S2", customer="A", merged="1", ship="國內")
    assert helpers.merged_box_conflict(ex, rec) != ""


def test_merged_conflict_skips_same_row_on_edit():
    ex = [_rec("S1", customer="A", merged="1")]
    ex[0].excel_row = 5
    rec = _rec("S1", customer="B", merged="1")     # 編輯同一列 → 換客戶
    rec.excel_row = 5
    assert helpers.merged_box_conflict(ex, rec) == ""


def test_box_display():
    assert helpers.box_display(0, "") == ""
    assert helpers.box_display(10, "") == "10"
    assert helpers.box_display(1, "A") == "1 [併:A]"
    assert helpers.box_display(0, "A") == "[併:A]"


# ---------------------------------------------------------------- N-1
def test_doc_at_row_ignores_deleted(tmp_path):
    p = tmp_path / "del.xlsx"
    _make_book_hdr(p)
    svc = ExcelService(str(p), "NEW")
    svc.load()
    # 第 2 列標為軟刪除
    dcol = svc.column_map.get("deleted")
    svc.worksheet.cell(row=2, column=dcol).value = "DEL:2026/10/01"
    assert svc._doc_at_row(2) == ""


def _make_book_hdr(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    for i, h in enumerate(HDRS, start=1):
        ws.cell(row=1, column=i).value = h
    ws.cell(row=2, column=5).value = "SCO-1"
    wb.save(path)
    wb.close()
