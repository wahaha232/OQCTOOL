"""RecordRepository 介面契約測試 — DB 遷移第 1～2 天建立，第 5 天整理。

原本同一組測試同時跑 Excel 版與 SQLite 版(parametrize)；第 5 天 Excel 寫入
程式移除後，只保留 SQLite 版(介面契約內容不變)。Excel 專屬的檢查
(列號、檔案被 Excel 鎖定、外部修改)已隨功能一併刪除。

全部使用 tmp_path 內臨時建立的樣本檔，不碰正式資料庫。
"""
from __future__ import annotations

import contextlib
import hashlib
import os
import sqlite3
from datetime import datetime

import pytest

from src.models.oqc_record import OQCRecord
from src.services import sqlite_repository as sq
from src.services.record_repository import (DuplicateDocumentError,
                                            RecordConflictError,
                                            RecordRepository, StorageError,
                                            StorageLockedError,
                                            StorageReadError)

INITIAL_DOCS = ["SCO-001", "SCO-002"]


def _seed_record(i: int, doc: str) -> OQCRecord:
    """初始資料。"""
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


@pytest.fixture
def backend(tmp_path, monkeypatch) -> Backend:
    return _sqlite_backend(tmp_path, monkeypatch)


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
    assert ei.value.title == "資料已變動"


def test_soft_delete(backend):
    repo = backend.repo()
    target = repo.list_records()[1]
    repo.soft_delete_record(target.record_id, target.document_number)
    docs = [r.document_number for r in repo.list_records()]
    assert docs == ["SCO-001"]
    # 資料保留，只加刪除註記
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
        assert "資料庫目前被其他程式使用中" in str(ei.value)
        with pytest.raises(StorageLockedError):
            repo.update_record(first_id, _new("SCO-001"), expected_doc="SCO-001")
        with pytest.raises(StorageLockedError):
            repo.soft_delete_record(first_id, "SCO-001")
    assert backend.fingerprint() == before
    assert len(repo.list_records()) == 2


def test_missing_storage_is_read_error(backend, tmp_path):
    missing = str(tmp_path / "nope.db")
    backend.path = missing
    repo = backend.repo()
    with pytest.raises(StorageReadError) as ei:
        repo.add_record(_new("SCO-X"))
    assert "找不到" in str(ei.value)
    with pytest.raises(FileNotFoundError):     # 讀取清單維持原本例外型別
        repo.list_records()
    assert not os.path.exists(missing)         # 不會自動建立空白檔


# --------------------------------------------------------------------- #
# 與實作無關
# --------------------------------------------------------------------- #
def test_exception_hierarchy():
    assert issubclass(sq.RecordNotFoundError, RecordConflictError)
    for cls in (StorageLockedError, RecordConflictError,
                DuplicateDocumentError, StorageReadError):
        assert issubclass(cls, StorageError)


def test_record_id_defaults_to_excel_row():
    assert OQCRecord(excel_row=7).record_id == 7
    assert OQCRecord(excel_row=7, record_id=9).record_id == 9
    assert OQCRecord().record_id is None
