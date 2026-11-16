"""SQLite 資料庫備份測試 — DB 遷移第 3 天(資料皆為假資料)。"""
from __future__ import annotations

import os
import sqlite3
from datetime import datetime, timedelta

import pytest

from src.models.oqc_record import OQCRecord
from src.services import backup_service as bs
from src.services import sqlite_repository as sq
from src.services.storage_errors import BackupFailedError


@pytest.fixture
def db(tmp_path):
    path = str(tmp_path / "oqc_records.db")
    repo = sq.SqliteRecordRepository.create(path)
    for i in range(3):
        repo.add_record(OQCRecord(customer=f"客戶{i}", document_number=f"SCO-{i:03d}",
                                  quantity=10 * (i + 1), box_count=1))
    return path


def test_backup_opens_and_complete(db):
    svc = bs.SqliteBackupService(db, keep=5)
    path = svc.create_backup()
    assert path and os.path.exists(path)
    assert os.path.dirname(path) == os.path.join(os.path.dirname(db), "backup")
    assert os.path.basename(path).startswith("oqc_records_backup_")
    a = sq.SqliteRecordRepository(db).list_records()
    b = sq.SqliteRecordRepository(path).list_records()
    assert [(r.document_number, r.quantity) for r in a] == \
        [(r.document_number, r.quantity) for r in b]
    conn = sqlite3.connect(path)
    assert conn.execute("PRAGMA integrity_check").fetchone()[0] == "ok"
    conn.close()
    assert not [f for f in os.listdir(svc.backup_dir) if f.endswith(".partial")]


def test_backup_while_connection_open(db):
    # 另一個連線開著(含未提交交易)時仍可備份，且只含已提交資料
    conn = sq.connect(db)
    conn.execute("BEGIN")
    conn.execute("UPDATE records SET quantity = 999")
    try:
        path = bs.SqliteBackupService(db, keep=5).create_backup()
    finally:
        conn.execute("ROLLBACK")
        conn.close()
    assert path
    qs = [r.quantity for r in sq.SqliteRecordRepository(path).list_records()]
    assert 999 not in qs


def test_rotation_keeps_n(db):
    svc = bs.SqliteBackupService(db, keep=3)
    made = [svc.create_backup() for _ in range(5)]
    labeled = svc.create_backup(label="before_rebuild")
    left = svc.list_backups()
    assert len(left) == 3 and left == made[-3:]
    assert os.path.exists(labeled)                    # 特殊備份不計入輪替
    svc.create_backup()
    assert os.path.exists(labeled) and len(svc.list_backups()) == 3


def test_keep_zero_never_deletes(db):
    svc = bs.SqliteBackupService(db, keep=0)
    for _ in range(4):
        svc.create_backup()
    assert len(svc.list_backups()) == 4


def test_keep_from_settings(db, tmp_path):
    """使用者設定的保留份數由 AppContext 傳入備份服務(v1.10.4)。"""
    from src.ui.app_context import AppContext
    from src.utils.settings_manager import SettingsManager
    s = SettingsManager(str(tmp_path / "s.json"))
    s.set("db_file", db)
    s.set("keep_backups", 2)
    svc = AppContext(s).make_backup_service()
    for _ in range(4):
        svc.create_backup()
    assert svc.keep == 2 and len(svc.list_backups()) == 2


def test_does_not_touch_excel_backups(db, tmp_path):
    # 同一個 backup 資料夾裡的其他備份不會被資料庫輪替誤刪
    bdir = os.path.join(os.path.dirname(db), "backup")
    os.makedirs(bdir, exist_ok=True)
    other = os.path.join(bdir, "oqc_records_20261101_080000_000.db")
    open(other, "wb").close()
    svc = bs.SqliteBackupService(db, keep=1)
    svc.create_backup()
    svc.create_backup()
    assert os.path.exists(other)


def test_backup_if_due(db):
    svc = bs.SqliteBackupService(db, keep=10, interval_minutes=30)
    due, path = svc.backup_if_due()
    assert due and path
    assert svc.backup_if_due() == (False, None)
    later = datetime.now() + timedelta(minutes=31)
    due, path2 = svc.backup_if_due(now=later)
    assert due and path2 and path2 != path
    earlier = datetime.now() - timedelta(days=1)       # 時鐘往回調 → 視為需要
    assert svc.is_backup_due(now=earlier)


def test_missing_source_returns_none(tmp_path):
    svc = bs.SqliteBackupService(str(tmp_path / "none.db"), keep=3)
    assert svc.create_backup() is None


def test_repository_auto_backup_throttled(db):
    svc = bs.SqliteBackupService(db, keep=10, interval_minutes=30)
    repo = sq.SqliteRecordRepository(db, backup_service=svc)
    for i in range(5):
        repo.add_record(OQCRecord(customer="客戶X", document_number=f"SCO-1{i:02d}",
                                  quantity=1))
    assert len(svc.list_backups()) == 1                # 連續存 5 筆只備份 1 次
    # 備份內容是「第一次寫入前」的狀態
    assert len(sq.SqliteRecordRepository(svc.list_backups()[0]).list_records()) == 3


def test_repository_backup_failure_aborts_write(db, monkeypatch):
    svc = bs.SqliteBackupService(db, keep=10)
    monkeypatch.setattr(bs.SqliteBackupService, "create_backup",
                        lambda self, label=None: None)
    repo = sq.SqliteRecordRepository(db, backup_service=svc)
    with pytest.raises(BackupFailedError):
        repo.add_record(OQCRecord(customer="客戶X", document_number="SCO-200", quantity=1))
    assert len(repo.list_records()) == 3
