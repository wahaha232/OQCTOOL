"""併箱(合併一箱出貨)相關測試：箱數統計去重、資料庫讀寫、Excel 匯入讀取。

- helpers.effective_box_count / effective_box_count_by_shipment
- helpers.merged_box_conflict
- StatisticsService.total_box_count / box_count_by_shipment
- 併箱代號：資料庫讀寫、舊 Excel 匯入讀取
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


def test_db_merge_box_roundtrip(tmp_path):
    """併箱代號存入資料庫後讀回不變(2026/11：原 Excel 讀寫測試改為資料庫)。"""
    from src.services.sqlite_repository import SqliteRecordRepository
    repo = SqliteRecordRepository.create(str(tmp_path / "m.db"))
    repo.add_record(_rec("S-1", merged="9"))
    hit = [r for r in repo.list_records() if r.document_number == "S-1"][0]
    assert hit.merged_box == "9"


def test_excel_merge_box_is_imported(tmp_path):
    """舊 Excel 的「併箱」欄可被讀取(匯入用)。"""
    p = tmp_path / "m.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    for i, h in enumerate(HDRS, start=1):
        ws.cell(row=1, column=i).value = h
    ws.append([10, dt.datetime(2026, 10, 1), "客戶A", "力禾", "S-1", "出口", 1,
               100, 1, None, "9", None])
    wb.save(p)
    wb.close()
    svc = ExcelService(str(p), "NEW")
    svc.load()
    hit = [r for r in svc.read_all() if r.document_number == "S-1"][0]
    assert hit.merged_box == "9"
    svc.close()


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

def test_merged_box_conflict_excludes_self_by_record_id():
    """v1.10.2：從程式新增的紀錄沒有 excel_row，編輯時改客戶不應與「自己」衝突。"""
    import copy
    own = _rec("S1", customer="A", merged="M1")
    own.record_id = 7
    other = _rec("S2", customer="A", merged="M1")
    other.record_id = 8
    edited = copy.copy(own)
    edited.customer = "B"
    # 只有自己用這個代號 → 不衝突
    assert helpers.merged_box_conflict([own], edited) == ""
    # 另一筆(不同 record_id)用同代號且客戶不同 → 仍要提醒
    assert helpers.merged_box_conflict([own, other], edited) != ""
    # 新增中的紀錄(record_id 為 None)不會排除任何既有紀錄
    assert helpers.merged_box_conflict([own], _rec("S3", customer="B", merged="M1")) != ""
