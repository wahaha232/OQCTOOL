"""正式匯入工具測試 — DB 遷移第 3 天(樣本皆為假資料)。"""
from __future__ import annotations

import glob
import os
import sqlite3

import pytest

from src.models.oqc_record import OQCRecord
from src.services import excel_importer as imp
from src.services import formal_import as fi
from src.services import sqlite_repository as sq
from src.services.storage_errors import BackupFailedError
from tests._import_samples import N_ACTIVE, N_DELETED, N_TOTAL, make_book


@pytest.fixture
def env(tmp_path, monkeypatch):
    # 保險：正式匯入流程不可寫入設定檔
    from src.utils import settings_manager as sm

    def _no_save(*a, **k):
        raise AssertionError("正式匯入不可寫入 settings.json")
    monkeypatch.setattr(sm.SettingsManager, "save", _no_save)
    xdir = tmp_path / "excel"
    xdir.mkdir()
    xlsx = str(xdir / "OQC.xlsx")
    make_book(xlsx)
    db = str(tmp_path / "data" / "oqc_records.db")
    return xlsx, db


def _rows(db):
    conn = sqlite3.connect(db)
    try:
        cols = [r[1] for r in conn.execute("PRAGMA table_info(records)")
                if r[1] != "updated_at"]
        return [tuple(r) for r in conn.execute(
            f"SELECT {', '.join(cols)} FROM records ORDER BY id")]
    finally:
        conn.close()


def _read(path):
    with open(path, "rb") as f:
        return f.read()


def _leftovers(db):
    d = os.path.dirname(db)
    return glob.glob(os.path.join(d, "*.importing_*")) + \
        glob.glob(os.path.join(d, "*.partial"))


def test_formal_import_ok(env):
    xlsx, db = env
    before = _read(xlsx)
    steps = []
    out = fi.run_formal_import(xlsx, "NEW", db,
                               progress=lambda p, t: steps.append(p))
    assert out.ok, out.message
    assert out.verify_result.ok
    assert (out.import_result.total_rows, out.import_result.deleted_rows) == (N_TOTAL, N_DELETED)
    assert len(sq.SqliteRecordRepository(db).list_records()) == N_ACTIVE
    # Excel 未被修改；備份與來源內容相同、放在 Excel 同層 backup、不計入輪替
    assert _read(xlsx) == before
    assert _read(out.excel_backup_path) == before
    assert os.path.dirname(out.excel_backup_path) == os.path.join(os.path.dirname(xlsx), "backup")
    assert "_before_import_" in os.path.basename(out.excel_backup_path)
    # 報告
    text = open(out.report_path, encoding="utf-8-sig").read()
    assert "一致，已啟用新資料庫" in text and "第 3 列" in text
    assert os.path.dirname(out.report_path) == os.path.dirname(db)
    assert os.path.basename(out.report_path).startswith("import_report_")
    assert not _leftovers(db) and out.failed_db_path is None
    assert steps[0] == 0 and steps[-1] == 100 and steps == sorted(steps)


def test_flags_for_new_anomalies(env):
    xlsx, db = env
    out = fi.run_formal_import(xlsx, "NEW", db)
    fc = out.import_result.flag_counts
    for code in ("duplicate_doc", "duplicate_doc_with_deleted", "date_blank",
                 "date_unparsed", "date_had_time", "quantity_text",
                 "quantity_unparsed", "box_text", "box_unparsed",
                 "report_type_unexpected", "customer_blank", "doc_blank"):
        assert fc[code] >= 1, code
    conn = sqlite3.connect(db)
    q, flags = conn.execute("SELECT quantity, import_flags FROM records "
                            "WHERE source_excel_row = 3").fetchone()
    conn.close()
    assert q == 1200 and "quantity_text" in flags


def test_refuses_target_with_data(env):
    xlsx, db = env
    repo = sq.SqliteRecordRepository.create(db)
    repo.add_record(OQCRecord(customer="客戶Z", document_number="SCO-999", quantity=1))
    before = _read(db)
    with pytest.raises(fi.TargetNotEmptyError):
        fi.run_formal_import(xlsx, "NEW", db)
    assert _read(db) == before
    # 前置檢查失敗時連 Excel 備份都還沒做
    assert not os.path.exists(os.path.join(os.path.dirname(xlsx), "backup"))


def test_empty_existing_target_allowed(env):
    xlsx, db = env
    sq.create_database(db)
    out = fi.run_formal_import(xlsx, "NEW", db)
    assert out.ok and out.db_backup_path is None


def test_rebuild_backs_up_old_db(env):
    xlsx, db = env
    first = fi.run_formal_import(xlsx, "NEW", db)
    rows_first = _rows(db)
    sq.SqliteRecordRepository(db).add_record(
        OQCRecord(customer="客戶Z", document_number="SCO-999", quantity=1))
    out = fi.run_formal_import(xlsx, "NEW", db, rebuild=True)
    assert first.ok and out.ok
    assert _rows(db) == rows_first                    # 重建後與第一次完全相同
    old = sq.SqliteRecordRepository(out.db_backup_path).list_records()
    assert "SCO-999" in [r.document_number for r in old]
    assert "_backup_before_rebuild_" in os.path.basename(out.db_backup_path)


def test_repeatable_same_result(env, tmp_path):
    xlsx, db = env
    db2 = str(tmp_path / "other" / "oqc_records.db")
    assert fi.run_formal_import(xlsx, "NEW", db).ok
    assert fi.run_formal_import(xlsx, "NEW", db2).ok
    assert _rows(db) == _rows(db2)


def _break_verify(monkeypatch):
    orig = imp.verify_import

    def broken(*a, **k):
        v = orig(*a, **k)
        v.diffs["quantity"] += 1
        v.diff_rows.append((3, "quantity"))
        return v
    monkeypatch.setattr(imp, "verify_import", broken)


def test_mismatch_not_activated(env, monkeypatch):
    xlsx, db = env
    _break_verify(monkeypatch)
    out = fi.run_formal_import(xlsx, "NEW", db)
    assert not out.ok
    assert not os.path.exists(db)                     # 目標未建立
    assert out.failed_db_path and os.path.exists(out.failed_db_path)
    text = open(out.report_path, encoding="utf-8-sig").read()
    assert "核對不一致" in text and "第 3 列：quantity" in text
    assert not _leftovers(db)


def test_mismatch_on_rebuild_keeps_old_db(env, monkeypatch):
    xlsx, db = env
    repo = sq.SqliteRecordRepository.create(db)
    repo.add_record(OQCRecord(customer="客戶Z", document_number="SCO-999", quantity=1))
    before = _read(db)
    _break_verify(monkeypatch)
    out = fi.run_formal_import(xlsx, "NEW", db, rebuild=True)
    assert not out.ok and _read(db) == before


def test_recount_mismatch_checked_before_replace(env, monkeypatch):
    """v1.10.2：最後的筆數檢查在取代前做；不符時舊資料庫不動、匯入結果保留供檢查。"""
    xlsx, db = env
    repo = sq.SqliteRecordRepository.create(db)
    repo.add_record(OQCRecord(customer="客戶Z", document_number="SCO-999", quantity=1))
    before = _read(db)
    orig = sq.SqliteRecordRepository.list_records
    orig_verify = imp.verify_import
    state = {"verified": False}

    def verify(*a, **k):                              # 核對照常通過
        v = orig_verify(*a, **k)
        state["verified"] = True
        return v

    def short(self, *a, **k):                         # 核對之後的重新讀取少一筆
        rows = orig(self, *a, **k)
        return rows[:-1] if state["verified"] and ".importing_" in self.db_path else rows
    monkeypatch.setattr(imp, "verify_import", verify)
    monkeypatch.setattr(sq.SqliteRecordRepository, "list_records", short)
    out = fi.run_formal_import(xlsx, "NEW", db, rebuild=True)
    assert not out.ok
    assert _read(db) == before                        # 正式資料庫未被取代
    assert out.failed_db_path and os.path.exists(out.failed_db_path)
    assert "筆數不符" in out.message
    assert not _leftovers(db)


def test_unreadable_target_refused_even_with_rebuild(env):
    xlsx, db = env
    os.makedirs(os.path.dirname(db))
    with open(db, "wb") as f:
        f.write(b"this is not a sqlite database" * 100)
    with pytest.raises(fi.TargetUnusableError):
        fi.run_formal_import(xlsx, "NEW", db, rebuild=True)


def test_import_error_leaves_nothing(env, monkeypatch):
    xlsx, db = env

    def boom(row):
        raise RuntimeError("中途失敗")
    monkeypatch.setattr(imp, "build_flags", boom)
    with pytest.raises(imp.ExcelImportError):
        fi.run_formal_import(xlsx, "NEW", db)
    assert not os.path.exists(db) and not _leftovers(db)


def test_excel_backup_failure_aborts(env, monkeypatch):
    xlsx, db = env
    from src.services import backup_service as bs
    monkeypatch.setattr(bs.BackupService, "create_backup", lambda self, label=None: None)
    with pytest.raises(BackupFailedError):
        fi.run_formal_import(xlsx, "NEW", db)
    assert not os.path.exists(db)


def test_missing_excel(env):
    _, db = env
    with pytest.raises(Exception):
        fi.run_formal_import("Z:/not/exist.xlsx", "NEW", db)
