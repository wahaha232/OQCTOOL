"""SqliteRecordRepository 專屬測試 — DB 遷移第 2 天。

共用行為在 test_record_repository.py(與 Excel 版同一組契約)；這裡只測
SQLite 特有的部分：結構版本、ISO 日期文字、交易回滾、已刪除紀錄的保護、
預設路徑與不安全位置判斷。資料庫一律建在 tmp_path(位於 %TEMP%)。
"""
from __future__ import annotations

import os
import sqlite3
from datetime import datetime

import pytest

from src.models.oqc_record import OQCRecord
from src.services import sqlite_repository as sq
from src.services.storage_errors import (RecordConflictError, StorageError,
                                         StorageReadError)
from src.utils import settings_manager as sm


def _rec(doc: str, **kw) -> OQCRecord:
    base = dict(month=10, date=datetime(2026, 10, 6), customer="客戶A",
                company="力禾", document_number=doc, shipment_type="國內",
                report_type="電子", quantity=12, box_count=3)
    base.update(kw)
    return OQCRecord(**base)


@pytest.fixture
def db(tmp_path):
    path = str(tmp_path / "t.db")
    sq.create_database(path)
    return path


def _raw(path, sql, params=()):
    conn = sqlite3.connect(path)
    try:
        return conn.execute(sql, params).fetchall()
    finally:
        conn.close()


def test_schema_version_and_columns(db):
    assert _raw(db, "PRAGMA user_version")[0][0] == sq.SCHEMA_VERSION
    cols = {r[1] for r in _raw(db, "PRAGMA table_info(records)")}
    for c in ("id", "month", "date", "customer", "company", "document_number",
              "shipment_type", "report_type", "quantity", "box_count",
              "merged_box", "transport", "created_at", "created_at_text",
              "deleted", "deleted_at", "deleted_note", "source_excel_row",
              "import_flags", "report_type_raw"):
        assert c in cols
    assert _raw(db, "PRAGMA journal_mode")[0][0].lower() == "delete"


def test_no_unique_constraint_on_document_number(db):
    """舊資料本來就有重複單號 → 資料庫層不可擋。"""
    idx = _raw(db, "PRAGMA index_list(records)")
    assert all(not row[2] for row in idx)        # 沒有 UNIQUE 索引


def test_newer_schema_is_rejected(db):
    conn = sqlite3.connect(db)
    conn.execute(f"PRAGMA user_version = {sq.SCHEMA_VERSION + 1}")
    conn.close()
    with pytest.raises(StorageReadError) as ei:
        sq.SqliteRecordRepository(db).list_records()
    assert "版本" in str(ei.value)


def test_dates_stored_as_iso_text(db):
    repo = sq.SqliteRecordRepository(db)
    rid = repo.add_record(_rec("A-1", created_at=datetime(2026, 10, 6, 9, 41, 22, 600000)))
    d, c = _raw(db, "SELECT date, created_at FROM records WHERE id=?", (rid,))[0]
    assert d == "2026-10-06"
    assert c == "2026-10-06 09:41:23"            # 四捨五入到秒
    back = repo.list_records()[0]
    assert back.date == datetime(2026, 10, 6)
    assert back.created_at == datetime(2026, 10, 6, 9, 41, 23)


def test_date_time_part_is_dropped(db):
    repo = sq.SqliteRecordRepository(db)
    repo.add_record(_rec("A-2", date=datetime(2026, 10, 6, 15, 30)))
    assert _raw(db, "SELECT date FROM records")[0][0] == "2026-10-06"


def test_created_at_text_round_trip(db):
    """手動輸入的登錄時間原文保留；created_at 為解析結果(與 Excel 版一致)。"""
    repo = sq.SqliteRecordRepository(db)
    rec = repo.list_records()  # 空
    assert rec == []
    rid = repo.add_record(_rec("A-3"))
    edited = _rec("A-3", created_at_text="2026/10/06 09:41")
    repo.update_record(rid, edited, expected_doc="A-3")
    back = repo.list_records()[0]
    assert back.created_at_text == "2026/10/06 09:41"
    assert back.created_at == datetime(2026, 10, 6, 9, 41)


def test_unknown_report_type_is_blank(db):
    """與 Excel 寫入規則一致：無法辨識的報告類型不寫入。"""
    repo = sq.SqliteRecordRepository(db)
    repo.add_record(_rec("A-4", report_type="紙本+電子"))
    repo.add_record(_rec("A-5", report_type="亂寫"))
    got = {r.document_number: r.report_type for r in repo.list_records()}
    assert got == {"A-4": "紙本＋電子", "A-5": ""}


def test_failed_write_rolls_back(db, monkeypatch):
    repo = sq.SqliteRecordRepository(db)
    repo.add_record(_rec("B-1"))

    def boom(_record):
        raise RuntimeError("寫到一半失敗")

    monkeypatch.setattr(sq, "record_to_row", boom)
    with pytest.raises(RuntimeError):
        repo.add_record(_rec("B-2"))
    monkeypatch.undo()
    assert [r.document_number for r in repo.list_records()] == ["B-1"]
    # 交易已結束(沒有殘留鎖)：可以正常再寫
    repo.add_record(_rec("B-3"))
    assert len(repo.list_records()) == 2


def test_update_and_delete_on_deleted_record_conflict(db):
    repo = sq.SqliteRecordRepository(db)
    rid = repo.add_record(_rec("C-1"))
    repo.soft_delete_record(rid, "C-1")
    with pytest.raises(RecordConflictError):
        repo.update_record(rid, _rec("C-1"), expected_doc="C-1")
    with pytest.raises(RecordConflictError):
        repo.soft_delete_record(rid, "C-1")
    with pytest.raises(RecordConflictError):
        repo.update_record(9999, _rec("C-9"))
    assert repo.get_record(rid) is None
    deleted, note, at = _raw(db, "SELECT deleted, deleted_note, deleted_at "
                                 "FROM records WHERE id=?", (rid,))[0]
    assert deleted == 1 and note.startswith("DEL:") and at


def test_record_without_document_number_can_be_edited(db):
    """SQLite 以紀錄編號識別，單號空白的舊資料也能修改(Excel 版無法)。"""
    repo = sq.SqliteRecordRepository(db)
    rid = repo.add_record(_rec(""))
    repo.update_record(rid, _rec("", customer="客戶B"), expected_doc="")
    assert repo.list_records()[0].customer == "客戶B"


def test_record_id_is_stable_after_delete(db):
    repo = sq.SqliteRecordRepository(db)
    a = repo.add_record(_rec("D-1"))
    b = repo.add_record(_rec("D-2"))
    repo.soft_delete_record(a, "D-1")
    c = repo.add_record(_rec("D-3"))
    assert c > b > a                              # AUTOINCREMENT 不重用編號
    assert [r.record_id for r in repo.list_records()] == [b, c]


def test_not_a_database_is_read_error(tmp_path):
    bad = tmp_path / "bad.db"
    bad.write_bytes(b"this is not sqlite" * 100)
    repo = sq.SqliteRecordRepository(str(bad))
    with pytest.raises(StorageError):
        repo.add_record(_rec("E-1"))
    with pytest.raises(StorageReadError):
        repo.list_records()


# --------------------------------------------------------------------- #
# 預設位置
# --------------------------------------------------------------------- #
def test_default_db_path_next_to_config():
    path = sm.default_db_path()
    if not sm.is_unsafe_db_location(os.path.join(sm.runtime_base_dir(), "data", "x.db")):
        assert os.path.dirname(os.path.dirname(path)) == \
            os.path.dirname(os.path.dirname(sm.default_config_path()))
        assert path.endswith(os.path.join("data", "oqc_records.db"))


@pytest.mark.parametrize("p", [
    r"\\server\share\data\oqc_records.db",
    r"C:\Users\u\OneDrive\OQC\data\oqc_records.db",
    r"C:\Users\u\OneDrive - 公司A\OQC\oqc_records.db",
    r"C:\Users\u\Dropbox\oqc_records.db",
    r"C:\Users\u\Google Drive\oqc_records.db",
])
def test_unsafe_locations(p):
    assert sm.is_unsafe_db_location(p)


def test_local_folder_is_safe(tmp_path):
    assert not sm.is_unsafe_db_location(str(tmp_path / "oqc_records.db"))


def test_default_db_path_falls_back_to_localappdata(monkeypatch, tmp_path):
    monkeypatch.setattr(sm, "runtime_base_dir",
                        lambda: r"C:\Users\u\OneDrive\OQCTOOL")
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path))
    assert sm.default_db_path() == os.path.join(
        str(tmp_path), "OQCTOOL", "data", "oqc_records.db")
