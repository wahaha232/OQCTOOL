"""RecordRepository 共用介面契約測試 — DB 遷移第 1～2 天。

同一組測試同時跑 ExcelRecordRepository 與 SqliteRecordRepository(parametrize)，
確認兩者對 UI 的行為一致。只屬於單一實作的檢查(例如 Excel 的列號、檔案被
外部修改)以 backend.name 判斷或寫成獨立測試。

全部使用 tmp_path 內臨時建立的樣本檔，不碰正式 Excel 與正式資料庫。
"""
from __future__ import annotations

import contextlib
import hashlib
import os
import sqlite3
from datetime import datetime

import openpyxl
import pytest

from src.models.oqc_record import OQCRecord
from src.services import excel_service as xs
from src.services import sqlite_repository as sq
from src.services.record_repository import (DuplicateDocumentError,
                                            ExcelRecordRepository,
                                            RecordConflictError,
                                            RecordRepository, StorageError,
                                            StorageLockedError,
                                            StorageReadError)

HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
           "報告類型(1紙本/2電子)", "數量", "箱數", "併箱", "運送方式",
           "登錄時間", "刪除註記"]
INITIAL_DOCS = ["SCO-001", "SCO-002"]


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


def _seed_record(i: int, doc: str) -> OQCRecord:
    """與 _make_book 同內容的紀錄(SQLite 用)。"""
    return OQCRecord(month=9, date=datetime(2026, 9, 8),
                     customer=f"客戶{chr(65 + i)}", company="力禾",
                     document_number=doc, shipment_type="出口",
                     report_type="紙本", quantity=1000, box_count=1,
                     transport="AIR", created_at=datetime(2026, 9, 8, 9, 0, 0))


def _fingerprint(path: str) -> tuple:
    with open(path, "rb") as f:
        return os.path.getmtime(path), hashlib.sha256(f.read()).hexdigest()


class Backend:
    """一種儲存實作的測試轉接器。"""

    def __init__(self, name, path, make_repo, initial_ids, next_id, lock):
        self.name = name
        self.path = path
        self._make_repo = make_repo
        self.initial_ids = initial_ids
        self.next_id = next_id
        self.lock = lock

    def repo(self) -> RecordRepository:
        return self._make_repo(self.path)

    def fingerprint(self) -> tuple:
        return _fingerprint(self.path)


def _excel_backend(tmp_path, monkeypatch) -> Backend:
    # 備份寫到 tmp_path 底下，避免動到使用者設定的備份目錄
    monkeypatch.setattr(xs.BackupService, "create_backup",
                        lambda self: str(tmp_path / "bak.xlsx"))
    path = str(tmp_path / "sample.xlsx")
    _make_book(path, INITIAL_DOCS)

    @contextlib.contextmanager
    def lock():
        with monkeypatch.context() as m:
            m.setattr(xs.ExcelService, "is_file_locked",
                      staticmethod(lambda p: True))
            yield

    return Backend("excel", path,
                   lambda p: ExcelRecordRepository.for_file(p, "NEW"),
                   initial_ids=[2, 3], next_id=4, lock=lock)


def _sqlite_backend(tmp_path, monkeypatch) -> Backend:
    path = str(tmp_path / "sample.db")
    repo = sq.SqliteRecordRepository.create(path)
    for i, doc in enumerate(INITIAL_DOCS):
        repo.add_record(_seed_record(i, doc))
    monkeypatch.setattr(sq, "LOCK_TIMEOUT_SECS", 0.2)

    @contextlib.contextmanager
    def lock():
        other = sqlite3.connect(path, isolation_level=None)
        other.execute("BEGIN EXCLUSIVE")       # 模擬另一個程式正在寫入
        try:
            yield
        finally:
            other.execute("ROLLBACK")
            other.close()

    return Backend("sqlite", path, sq.SqliteRecordRepository,
                   initial_ids=[1, 2], next_id=3, lock=lock)


@pytest.fixture(params=["excel", "sqlite"])
def backend(request, tmp_path, monkeypatch) -> Backend:
    maker = _excel_backend if request.param == "excel" else _sqlite_backend
    return maker(tmp_path, monkeypatch)


def _new(doc: str, customer: str = "客戶Z") -> OQCRecord:
    return OQCRecord(month=9, date=datetime(2026, 9, 9), customer=customer,
                     company="力禾", document_number=doc,
                     shipment_type="出口", report_type="紙本",
                     quantity=500, box_count=2, transport="BOAT")


# --------------------------------------------------------------------- #
# 共用契約
# --------------------------------------------------------------------- #
def test_is_record_repository(backend):
    assert isinstance(backend.repo(), RecordRepository)


def test_list_records_sets_record_id(backend):
    recs = backend.repo().list_records()
    assert [r.document_number for r in recs] == INITIAL_DOCS
    assert [r.record_id for r in recs] == backend.initial_ids
    if backend.name == "excel":
        assert all(r.record_id == r.excel_row for r in recs)


def test_list_records_fields(backend):
    first = backend.repo().list_records()[0]
    assert first.month == 9
    assert first.date == datetime(2026, 9, 8)
    assert (first.customer, first.company) == ("客戶A", "力禾")
    assert (first.shipment_type, first.report_type) == ("出口", "紙本")
    assert (first.quantity, first.box_count) == (1000, 1)
    assert (first.merged_box, first.transport) == ("", "AIR")
    assert first.created_at == datetime(2026, 9, 8, 9, 0, 0)
    assert first.legacy_company == "力禾"


def test_list_customers(backend):
    assert backend.repo().list_customers() == ["客戶A", "客戶B"]


def test_add_record_and_read_back(backend):
    repo = backend.repo()
    rec = _new("SCO-NEW-1")
    rid = repo.add_record(rec)
    assert rid == backend.next_id
    assert rec.record_id == rid
    if backend.name == "excel":
        assert rec.excel_row == rid
    back = {r.document_number: r for r in repo.list_records()}
    hit = back["SCO-NEW-1"]
    assert hit.record_id == rid
    assert hit.customer == "客戶Z"
    assert hit.quantity == 500 and hit.box_count == 2
    assert hit.transport == "BOAT"
    assert hit.report_type == "紙本"
    assert hit.date == datetime(2026, 9, 9)
    assert hit.created_at is not None          # 新增時自動記錄登錄時間


def test_add_duplicate_raises_without_writing(backend):
    repo = backend.repo()
    before = backend.fingerprint()
    with pytest.raises(DuplicateDocumentError) as ei:
        repo.add_record(_new(" sco-001 "))      # 去空白、不分大小寫仍算重複
    assert "SCO-001" in str(ei.value)
    assert "已存在" in str(ei.value)
    assert ei.value.document_number == "SCO-001"
    assert backend.fingerprint() == before      # 完全沒有寫檔
    assert len(repo.list_records()) == 2


def test_add_duplicate_allowed_when_confirmed(backend):
    repo = backend.repo()
    repo.add_record(_new("SCO-001"), allow_duplicate=True)
    docs = [r.document_number for r in repo.list_records()]
    assert docs.count("SCO-001") == 2


def test_deleted_record_is_not_duplicate(backend):
    repo = backend.repo()
    target = repo.list_records()[1]
    repo.soft_delete_record(target.record_id, target.document_number)
    repo.add_record(_new("SCO-002"))            # 已刪除的單號不算重複
    docs = [r.document_number for r in repo.list_records()]
    assert docs == ["SCO-001", "SCO-002"]


def test_update_record(backend):
    repo = backend.repo()
    target = repo.list_records()[0]
    changed = _new("SCO-001-B", customer="客戶Y")
    repo.update_record(target.record_id, changed, expected_doc="SCO-001")
    back = {r.document_number: r for r in repo.list_records()}
    assert "SCO-001" not in back
    assert back["SCO-001-B"].customer == "客戶Y"
    assert back["SCO-001-B"].record_id == target.record_id


def test_update_same_doc_is_not_duplicate(backend):
    repo = backend.repo()
    target = repo.list_records()[0]
    changed = _new("SCO-001", customer="客戶Y")   # 自己原本的單號不算重複
    repo.update_record(target.record_id, changed, expected_doc="SCO-001")
    assert repo.list_records()[0].customer == "客戶Y"


def test_update_duplicate_with_other_record(backend):
    repo = backend.repo()
    target = repo.list_records()[0]
    before = backend.fingerprint()
    with pytest.raises(DuplicateDocumentError):
        repo.update_record(target.record_id, _new("SCO-002"),
                           expected_doc="SCO-001")
    assert backend.fingerprint() == before
    repo.update_record(target.record_id, _new("SCO-002"),
                       expected_doc="SCO-001", allow_duplicate=True)
    docs = [r.document_number for r in repo.list_records()]
    assert docs == ["SCO-002", "SCO-002"]


def test_update_wrong_identity_is_conflict(backend):
    repo = backend.repo()
    first_id = backend.initial_ids[0]
    with pytest.raises(RecordConflictError) as ei:
        repo.update_record(first_id, _new("SCO-X"), expected_doc="NOT-EXIST")
    if backend.name == "excel":
        assert isinstance(ei.value, xs.RecordRowMismatchError)
    assert ei.value.title == "資料已變動"


def test_soft_delete(backend):
    repo = backend.repo()
    target = repo.list_records()[1]
    repo.soft_delete_record(target.record_id, target.document_number)
    docs = [r.document_number for r in repo.list_records()]
    assert docs == ["SCO-001"]
    # 資料保留，只加刪除註記
    if backend.name == "excel":
        wb = openpyxl.load_workbook(backend.path)
        mark = wb["NEW"].cell(row=target.record_id, column=len(HEADERS)).value
        wb.close()
    else:
        conn = sqlite3.connect(backend.path)
        mark, deleted, doc = conn.execute(
            "SELECT deleted_note, deleted, document_number FROM records "
            "WHERE id = ?", (target.record_id,)).fetchone()
        conn.close()
        assert deleted == 1 and doc == "SCO-002"
    assert str(mark).startswith("DEL:")


def test_locked_storage_raises_storage_locked(backend):
    repo = backend.repo()
    before = backend.fingerprint()
    first_id = backend.initial_ids[0]
    with backend.lock():
        with pytest.raises(StorageLockedError) as ei:
            repo.add_record(_new("SCO-LOCK"))
        if backend.name == "excel":
            assert isinstance(ei.value, xs.ExcelLockedError)
            assert "可能正在 Microsoft Excel 中開啟" in str(ei.value)
        with pytest.raises(StorageLockedError):
            repo.update_record(first_id, _new("SCO-001"), expected_doc="SCO-001")
        with pytest.raises(StorageLockedError):
            repo.soft_delete_record(first_id, "SCO-001")
    assert backend.fingerprint() == before
    assert len(repo.list_records()) == 2


def test_missing_storage_is_read_error(backend, tmp_path):
    missing = str(tmp_path / ("nope.xlsx" if backend.name == "excel"
                              else "nope.db"))
    backend.path = missing
    repo = backend.repo()
    with pytest.raises(StorageReadError) as ei:
        repo.add_record(_new("SCO-X"))
    assert "找不到" in str(ei.value)
    with pytest.raises(FileNotFoundError):     # 讀取清單維持原本例外型別
        repo.list_records()
    assert not os.path.exists(missing)         # 不會自動建立空白檔


# --------------------------------------------------------------------- #
# 只屬於 Excel 實作
# --------------------------------------------------------------------- #
def test_excel_add_loads_workbook_once(tmp_path, monkeypatch):
    be = _excel_backend(tmp_path, monkeypatch)
    counter = {"n": 0}
    orig = openpyxl.load_workbook

    def wrapper(*a, **k):
        counter["n"] += 1
        return orig(*a, **k)

    monkeypatch.setattr(openpyxl, "load_workbook", wrapper)
    be.repo().add_record(_new("SCO-ONCE"))
    assert counter["n"] == 1                    # 重複檢查與寫入共用同一次載入


def test_excel_missing_file_message(tmp_path):
    repo = ExcelRecordRepository.for_file(str(tmp_path / "nope.xlsx"), "NEW")
    with pytest.raises(StorageReadError) as ei:
        repo.add_record(_new("SCO-X"))
    assert "找不到 Excel 檔" in str(ei.value)


def test_excel_external_change_is_conflict(tmp_path, monkeypatch):
    """載入後檔案被外部修改(R3) → RecordConflictError，且標題沿用原文字。"""
    be = _excel_backend(tmp_path, monkeypatch)
    orig = xs.ExcelService.ensure_save_columns

    def touch_after(self):
        out = orig(self)
        st = os.stat(be.path)
        os.utime(be.path, (st.st_atime, st.st_mtime + 100))
        return out

    monkeypatch.setattr(xs.ExcelService, "ensure_save_columns", touch_after)
    with pytest.raises(RecordConflictError) as ei:
        be.repo().add_record(_new("SCO-R3"))
    assert isinstance(ei.value, xs.ExcelSourceChangedError)
    assert ei.value.title == "Excel 已被修改"


# --------------------------------------------------------------------- #
# 與實作無關
# --------------------------------------------------------------------- #
def test_exception_hierarchy():
    assert issubclass(xs.ExcelLockedError, StorageLockedError)
    assert issubclass(xs.ExcelSourceChangedError, RecordConflictError)
    assert issubclass(xs.RecordRowMismatchError, RecordConflictError)
    assert issubclass(sq.RecordNotFoundError, RecordConflictError)
    for cls in (StorageLockedError, RecordConflictError,
                DuplicateDocumentError, StorageReadError):
        assert issubclass(cls, StorageError)


def test_record_id_defaults_to_excel_row():
    assert OQCRecord(excel_row=7).record_id == 7
    assert OQCRecord(excel_row=7, record_id=9).record_id == 9
    assert OQCRecord().record_id is None
