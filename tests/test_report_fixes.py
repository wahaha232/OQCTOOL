"""改善報告修正項的回歸測試（純邏輯／服務，無 GUI）。

涵蓋：#8 數量含單位、#2 備份清理依檔名時間戳、#5/#7 軟刪除列、
#11 缺必要欄位、#14b 單號欄快掃。
"""
import os
import sys
import datetime as dt

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl                                        # noqa: E402

from src.models.oqc_record import OQCRecord            # noqa: E402
from src.services import excel_service as xs           # noqa: E402
from src.services.backup_service import BackupService  # noqa: E402
from src.services.excel_service import (ExcelService,  # noqa: E402
                                        BackupFailedError,
                                        ExcelSourceChangedError,
                                        MissingColumnError)
from src.utils import helpers                          # noqa: E402


# ---------------------------------------------------------------- #8
def test_to_int_number_with_unit():
    assert helpers.to_int_number("1200 箱") == 1200
    assert helpers.to_int_number("1,200") == 1200
    assert helpers.to_int_number("12.0") == 12
    assert helpers.to_int_number("abc") == 0
    assert helpers.to_int_number("") == 0
    assert helpers.to_int_number(None) == 0


# ---------------------------------------------------------------- #2
def test_backup_prune_keeps_newest_by_name(tmp_path):
    src = tmp_path / "OQC.xlsx"
    src.write_bytes(b"x")
    bdir = tmp_path / "backup"
    bdir.mkdir()
    names = [f"OQC_20260{i}01_090000_000.xlsx" for i in (1, 2, 3, 4)]
    for n in names:
        (bdir / n).write_bytes(b"b")
    # 故意把「較新檔名」的 mtime 設成最舊，證明排序看檔名非 mtime。
    old = dt.datetime(2000, 1, 1).timestamp()
    os.utime(bdir / names[-1], (old, old))

    BackupService(str(src), keep=2)._prune_old_backups()

    left = sorted(p.name for p in bdir.iterdir() if p.name != "OQC.xlsx")
    assert left == [names[2], names[3]], left


# ---------------------------------------------------------------- helpers
def _make_book(path, headers, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    for i, h in enumerate(headers, start=1):
        ws.cell(row=1, column=i).value = h
    for r, row in enumerate(rows, start=2):
        for c, v in enumerate(row, start=1):
            ws.cell(row=r, column=c).value = v
    wb.save(path)
    wb.close()


HDRS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
        "報告類型(1紙本/2電子)", "數量", "箱數", "登錄時間", "刪除註記"]


# ---------------------------------------------------------------- #5 / #14b
def test_all_document_numbers_skips_deleted(tmp_path):
    p = tmp_path / "a.xlsx"
    _make_book(p, HDRS, [
        [10, dt.datetime(2026, 10, 1), "A", "力禾", "SCO-1", "出口", "1", 1, 1, None, None],
        [10, dt.datetime(2026, 10, 1), "B", "力禾", "SCO-2", "出口", "1", 1, 1, None, "DEL:2026/10/01"],
        [10, dt.datetime(2026, 10, 1), "C", "力禾", "SCO-3", "出口", "1", 1, 1, None, None],
    ])
    svc = ExcelService(str(p), "NEW")
    svc.load()
    docs = svc.all_document_numbers()
    assert docs == ["SCO-1", "SCO-3"], docs
    # 軟刪除列不再被視為同單號重複
    assert svc._rows_with_document("SCO-2") == []
    svc.close()


# ---------------------------------------------------------------- #11
def test_missing_required_column_blocks_write(tmp_path):
    p = tmp_path / "b.xlsx"
    # 只有「出通單號」，缺「日期」「客戶名稱」
    _make_book(p, ["月份", "出通單號"], [[10, "SCO-1"]])
    svc = ExcelService(str(p), "NEW")
    svc.load()
    try:
        svc._prepare_write()
        assert False, "應拋 MissingColumnError"
    except MissingColumnError as exc:
        assert "日期" in str(exc) and "客戶名稱" in str(exc), str(exc)
    finally:
        svc.close()


# ---------------------------------------------------------------- #7
def test_forward_fill_across_deleted_row(tmp_path):
    p = tmp_path / "c.xlsx"
    _make_book(p, HDRS, [
        [10, dt.datetime(2026, 10, 1), "A", "力禾", "SCO-1", "出口", "1", None, None, None, None],
        # 軟刪除列帶日期 10/5
        [10, dt.datetime(2026, 10, 5), "B", "力禾", "SCO-2", "出口", "1", None, None, None, "DEL:2026/10/05"],
        # 日期空白 → 應沿用「刪除列之後」的 10/5，而非刪除列之前的 10/1
        [None, None, "C", "力禾", "SCO-3", "出口", "1", None, None, None, None],
    ])
    svc = ExcelService(str(p), "NEW")
    svc.load()
    recs = {r.document_number: r for r in svc.read_all()}
    assert recs["SCO-3"].date == dt.datetime(2026, 10, 5), recs["SCO-3"].date
    svc.close()


def _rec():
    return OQCRecord(month=10, date=dt.datetime(2026, 10, 2), customer="Z",
                     company="力禾", document_number="SCO-NEW", shipment_type="出口",
                     report_type="紙本", quantity=5, box_count=2)


# ---------------------------------------------------------------- #3
def test_backup_failure_aborts_write(tmp_path, monkeypatch):
    p = tmp_path / "d.xlsx"
    _make_book(p, HDRS, [
        [10, dt.datetime(2026, 10, 1), "A", "力禾", "SCO-1", "出口", "1", 1, 1, None, None]])
    svc = ExcelService(str(p), "NEW")
    svc.load()
    monkeypatch.setattr(xs.BackupService, "create_backup", lambda self: None)
    try:
        svc.add_record(_rec())
        assert False, "備份失敗應拋 BackupFailedError"
    except BackupFailedError:
        pass
    finally:
        svc.close()
    ws = openpyxl.load_workbook(p)["NEW"]
    assert ws.max_row == 2, "備份失敗時不得寫入新列"


# ---------------------------------------------------------------- #4
def test_missing_mtime_aborts_write(tmp_path):
    p = tmp_path / "e.xlsx"
    _make_book(p, HDRS, [
        [10, dt.datetime(2026, 10, 1), "A", "力禾", "SCO-1", "出口", "1", 1, 1, None, None]])
    svc = ExcelService(str(p), "NEW")
    svc.load()
    svc.loaded_mtime = None            # 模擬無法取得基準時間
    try:
        svc.add_record(_rec())
        assert False, "mtime 缺失應拋 ExcelSourceChangedError"
    except ExcelSourceChangedError:
        pass
    finally:
        svc.close()


# ---------------------------------------------------------------- #21
def test_report_type_cell_value_type():
    assert helpers.report_text_to_cell_value("紙本") == 1
    assert helpers.report_text_to_cell_value("電子") == 2
    assert helpers.report_text_to_cell_value("紙本＋電子") == "1+2"
    assert helpers.report_text_to_cell_value("") is None
    assert isinstance(helpers.report_text_to_cell_value("紙本"), int)


# ---------------------------------------------------------------- #22
def test_company_prefix_exact_match():
    from src.services import company_detector as cd
    assert cd.get_detect_company("SCO-221-26A0001") == "力禾"
    assert cd.get_detect_company("TON-221-26F8A0030") == "通盛"
    # 4 字母前綴不得誤判為 TON(通盛)
    assert cd.get_detect_company("TONY-1") is None
    assert cd.analyze("TONY-1").status == "unknown"


# ---------------------------------------------------------------- #26
def test_delete_record_identity(tmp_path):
    from src.services.excel_service import RecordRowMismatchError
    p = tmp_path / "f.xlsx"
    _make_book(p, HDRS, [
        [10, dt.datetime(2026, 10, 1), "A", "力禾", "SCO-1", "出口", "1", 1, 1, None, None]])
    svc = ExcelService(str(p), "NEW")
    svc.load()
    try:
        svc.delete_record(2, "WRONG-DOC")
        assert False, "單號不符應拋 RecordRowMismatchError"
    except RecordRowMismatchError:
        pass
    svc.delete_record(2, "SCO-1")              # 身分相符 → 清空該列
    assert svc.find_by_document("SCO-1") is None
    svc.close()
