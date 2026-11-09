"""RecordRepository(Excel 實作)測試 — DB 遷移第 1 天。

全部使用 tmp_path 內臨時建立的樣本 Excel，不碰正式檔。
涵蓋：新增讀回、重複單號、更新(含與其他筆重複)、軟刪除、檔案鎖定、
外部異動、例外繼承關係與「一次操作只讀一次 Excel」。
"""
from __future__ import annotations

import os
from datetime import datetime

import openpyxl
import pytest

from src.models.oqc_record import OQCRecord
from src.services import excel_service as xs
from src.services.record_repository import (DuplicateDocumentError,
                                            ExcelRecordRepository,
                                            RecordConflictError,
                                            RecordRepository, StorageError,
                                            StorageLockedError,
                                            StorageReadError)

HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
           "報告類型(1紙本/2電子)", "數量", "箱數", "併箱", "運送方式",
           "登錄時間", "刪除註記"]


def _make_book(path: str, docs: list[str]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(HEADERS)
    for i, doc in enumerate(docs):
        ws.append([9, datetime(2026, 9, 8), f"客戶{chr(65 + i)}", "力禾", doc,
                   "出口", "1", 1000, 1, None, "AIR",
                   datetime(2026, 9, 8, 9, 0, 0), None])
    wb.save(path)
    wb.close()


@pytest.fixture
def book(tmp_path, monkeypatch):
    # 備份寫到 tmp_path 底下，避免動到使用者設定的備份目錄
    monkeypatch.setattr(xs.BackupService, "create_backup",
                        lambda self: str(tmp_path / "bak.xlsx"))
    path = str(tmp_path / "sample.xlsx")
    _make_book(path, ["SCO-001", "SCO-002"])
    return path


def _repo(path: str, auto_add_columns: bool = True) -> ExcelRecordRepository:
    return ExcelRecordRepository.for_file(path, "NEW",
                                          auto_add_columns=auto_add_columns)


def _new(doc: str, customer: str = "客戶Z") -> OQCRecord:
    return OQCRecord(month=9, date=datetime(2026, 9, 9), customer=customer,
                     company="力禾", document_number=doc,
                     shipment_type="出口", report_type="紙本",
                     quantity=500, box_count=2, transport="BOAT")


# --------------------------------------------------------------------- #
def test_is_record_repository(book):
    assert isinstance(_repo(book), RecordRepository)


def test_list_records_sets_record_id(book):
    recs = _repo(book).list_records()
    assert [r.document_number for r in recs] == ["SCO-001", "SCO-002"]
    assert [r.record_id for r in recs] == [2, 3]
    assert all(r.record_id == r.excel_row for r in recs)


def test_list_customers(book):
    assert _repo(book).list_customers() == ["客戶A", "客戶B"]


def test_add_record_and_read_back(book):
    repo = _repo(book)
    rec = _new("SCO-NEW-1")
    rid = repo.add_record(rec)
    assert rid == 4
    assert rec.record_id == rid and rec.excel_row == rid
    back = {r.document_number: r for r in repo.list_records()}
    hit = back["SCO-NEW-1"]
    assert hit.record_id == rid
    assert hit.customer == "客戶Z"
    assert hit.quantity == 500 and hit.box_count == 2
    assert hit.transport == "BOAT"
    assert hit.created_at is not None          # 新增時自動記錄登錄時間


def test_add_duplicate_raises_without_writing(book):
    repo = _repo(book)
    before = os.path.getmtime(book)
    with pytest.raises(DuplicateDocumentError) as ei:
        repo.add_record(_new(" sco-001 "))      # 去空白、不分大小寫仍算重複
    assert "SCO-001" in str(ei.value)
    assert "已存在" in str(ei.value)
    assert ei.value.document_number == "SCO-001"
    assert os.path.getmtime(book) == before     # 完全沒有寫檔
    assert len(repo.list_records()) == 2


def test_add_duplicate_allowed_when_confirmed(book):
    repo = _repo(book)
    repo.add_record(_new("SCO-001"), allow_duplicate=True)
    docs = [r.document_number for r in repo.list_records()]
    assert docs.count("SCO-001") == 2


def test_add_loads_workbook_once(book, monkeypatch):
    counter = {"n": 0}
    orig = openpyxl.load_workbook

    def wrapper(*a, **k):
        counter["n"] += 1
        return orig(*a, **k)

    monkeypatch.setattr(openpyxl, "load_workbook", wrapper)
    _repo(book).add_record(_new("SCO-ONCE"))
    assert counter["n"] == 1                    # 重複檢查與寫入共用同一次載入


def test_update_record(book):
    repo = _repo(book)
    target = repo.list_records()[0]
    changed = _new("SCO-001-B", customer="客戶Y")
    repo.update_record(target.record_id, changed, expected_doc="SCO-001")
    back = {r.document_number: r for r in repo.list_records()}
    assert "SCO-001" not in back
    assert back["SCO-001-B"].customer == "客戶Y"
    assert back["SCO-001-B"].record_id == target.record_id


def test_update_same_doc_is_not_duplicate(book):
    repo = _repo(book)
    target = repo.list_records()[0]
    changed = _new("SCO-001", customer="客戶Y")   # 自己原本的單號不算重複
    repo.update_record(target.record_id, changed, expected_doc="SCO-001")
    assert repo.list_records()[0].customer == "客戶Y"


def test_update_duplicate_with_other_record(book):
    repo = _repo(book)
    target = repo.list_records()[0]
    before = os.path.getmtime(book)
    with pytest.raises(DuplicateDocumentError):
        repo.update_record(target.record_id, _new("SCO-002"),
                           expected_doc="SCO-001")
    assert os.path.getmtime(book) == before
    repo.update_record(target.record_id, _new("SCO-002"),
                       expected_doc="SCO-001", allow_duplicate=True)
    docs = [r.document_number for r in repo.list_records()]
    assert docs == ["SCO-002", "SCO-002"]


def test_update_wrong_identity_is_conflict(book):
    repo = _repo(book)
    with pytest.raises(RecordConflictError) as ei:
        repo.update_record(2, _new("SCO-X"), expected_doc="NOT-EXIST")
    assert isinstance(ei.value, xs.RecordRowMismatchError)
    assert ei.value.title == "資料已變動"


def test_soft_delete(book):
    repo = _repo(book)
    target = repo.list_records()[1]
    repo.soft_delete_record(target.record_id, target.document_number)
    docs = [r.document_number for r in repo.list_records()]
    assert docs == ["SCO-001"]
    wb = openpyxl.load_workbook(book)
    mark = wb["NEW"].cell(row=target.record_id, column=len(HEADERS)).value
    wb.close()
    assert str(mark).startswith("DEL:")        # 資料保留，只加刪除註記


def test_locked_file_raises_storage_locked(book, monkeypatch):
    monkeypatch.setattr(xs.ExcelService, "is_file_locked",
                        staticmethod(lambda path: True))
    repo = _repo(book)
    before = os.path.getmtime(book)
    with pytest.raises(StorageLockedError) as ei:
        repo.add_record(_new("SCO-LOCK"))
    assert isinstance(ei.value, xs.ExcelLockedError)
    assert "可能正在 Microsoft Excel 中開啟" in str(ei.value)
    with pytest.raises(StorageLockedError):
        repo.update_record(2, _new("SCO-001"), expected_doc="SCO-001")
    with pytest.raises(StorageLockedError):
        repo.soft_delete_record(2, "SCO-001")
    assert os.path.getmtime(book) == before


def test_external_change_is_conflict(book, monkeypatch):
    """載入後檔案被外部修改(R3) → RecordConflictError，且標題沿用原文字。"""
    orig = xs.ExcelService.ensure_save_columns

    def touch_after(self):
        out = orig(self)
        st = os.stat(book)
        os.utime(book, (st.st_atime, st.st_mtime + 100))
        return out

    monkeypatch.setattr(xs.ExcelService, "ensure_save_columns", touch_after)
    with pytest.raises(RecordConflictError) as ei:
        _repo(book).add_record(_new("SCO-R3"))
    assert isinstance(ei.value, xs.ExcelSourceChangedError)
    assert ei.value.title == "Excel 已被修改"


def test_missing_file_is_read_error(tmp_path):
    repo = _repo(str(tmp_path / "nope.xlsx"))
    with pytest.raises(StorageReadError) as ei:
        repo.add_record(_new("SCO-X"))
    assert "找不到 Excel 檔" in str(ei.value)
    with pytest.raises(FileNotFoundError):     # 讀取清單維持原本例外型別
        repo.list_records()


def test_exception_hierarchy():
    assert issubclass(xs.ExcelLockedError, StorageLockedError)
    assert issubclass(xs.ExcelSourceChangedError, RecordConflictError)
    assert issubclass(xs.RecordRowMismatchError, RecordConflictError)
    for cls in (StorageLockedError, RecordConflictError,
                DuplicateDocumentError, StorageReadError):
        assert issubclass(cls, StorageError)


def test_record_id_defaults_to_excel_row():
    assert OQCRecord(excel_row=7).record_id == 7
    assert OQCRecord(excel_row=7, record_id=9).record_id == 9
    assert OQCRecord().record_id is None
