"""第五份審查修正的測試(v1.10.5)：表頭別名/位置、零筆保護、報告寫入失敗、
備份序號、文字 0 標記、打包驗證缺腳本。樣本皆為假資料。"""
from __future__ import annotations

import os
from datetime import datetime as D

import openpyxl
import pytest

from src.services import excel_importer as imp
from src.services import formal_import as fi
from tests._import_samples import HEADERS, N_ACTIVE, ROWS, make_book


def _book(path, header_row=1, doc_header="出通單號", rows=ROWS, drop=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    for _ in range(header_row - 1):
        ws.append(["OQC 紀錄表(標題列)"])
    headers = [doc_header if h == "出通單號" else h for h in HEADERS]
    if drop:
        headers = ["" if h == drop else h for h in headers]
    ws.append(headers)
    for r in rows:
        ws.append(r)
    wb.save(path)
    wb.close()


# ---------------------------------------------------------------- P1-1
@pytest.mark.parametrize("header_row", [1, 3, 12])
@pytest.mark.parametrize("doc_header", ["出通單號", "出貨單號", "單號"])
def test_header_aliases_and_positions(tmp_path, header_row, doc_header):
    x = str(tmp_path / "a.xlsx")
    _book(x, header_row, doc_header)
    res = imp.import_excel(x, "NEW", str(tmp_path / "a.db"))
    assert res.active_rows == N_ACTIVE


def test_missing_required_column_fails(tmp_path):
    x = str(tmp_path / "a.xlsx")
    _book(x, drop="公司")
    db = str(tmp_path / "a.db")
    with pytest.raises(imp.ExcelImportError, match="必要欄位"):
        imp.import_excel(x, "NEW", db)
    assert not os.path.exists(db)


def test_header_only_sheet_imports_as_empty(tmp_path):
    """只有表頭的空表仍可匯入成空資料庫(首次使用、測試樣本)。"""
    x = str(tmp_path / "a.xlsx")
    _book(x, rows=[])
    assert imp.import_excel(x, "NEW", str(tmp_path / "a.db")).total_rows == 0


def test_zero_rows_never_reported_as_success(tmp_path):
    """有資料，但表頭在第 13 列(超出搜尋範圍)讀不到 → 停止，不是成功。"""
    x = str(tmp_path / "a.xlsx")
    _book(x, header_row=13)
    db = str(tmp_path / "data" / "oqc.db")
    with pytest.raises(imp.ExcelImportError, match="找不到必要欄位|讀不到任何資料列"):
        fi.run_formal_import(x, "NEW", db)          # 停止匯入(畫面顯示錯誤)，不是成功
    assert not os.path.exists(db)                    # 正式資料庫不會被空資料建立/覆蓋


# ---------------------------------------------------------------- P1-2
def test_report_failure_after_switch_keeps_success(tmp_path, monkeypatch):
    x = str(tmp_path / "excel" / "a.xlsx")
    os.makedirs(os.path.dirname(x))
    make_book(x)
    db = str(tmp_path / "data" / "oqc.db")

    def boom(*a, **k):
        raise OSError(28, "No space left on device")
    monkeypatch.setattr(fi, "_write_report", boom)
    out = fi.run_formal_import(x, "NEW", db)
    assert out.ok                                    # 資料庫已啟用 → 仍是成功
    assert os.path.exists(db)
    assert out.report_error and "No space" in out.report_error
    assert out.report_path is None
    assert "報告" in out.message


def test_report_failure_when_not_activated_is_still_failure(tmp_path, monkeypatch):
    x = str(tmp_path / "a.xlsx")
    _book(x, rows=ROWS)
    db = str(tmp_path / "data" / "oqc.db")
    orig = imp.verify_import

    def broken(*a, **k):
        v = orig(*a, **k)
        v.diffs["quantity"] += 1
        return v
    monkeypatch.setattr(imp, "verify_import", broken)
    monkeypatch.setattr(fi, "_write_report",
                        lambda *a, **k: (_ for _ in ()).throw(PermissionError("denied")))
    out = fi.run_formal_import(x, "NEW", db)
    assert not out.ok and not os.path.exists(db)
    assert out.report_error


# ---------------------------------------------------------------- P2-1
@pytest.mark.parametrize("keep", [1, 2, 3])
def test_same_millisecond_backups_never_return_missing_path(tmp_path, monkeypatch, keep):
    from src.services import backup_service as bs
    src = tmp_path / "OQC.xlsx"
    src.write_bytes(b"x")

    class _Fixed(D):
        @classmethod
        def now(cls, tz=None):
            return D(2026, 11, 16, 9, 0, 0, 123000)
    monkeypatch.setattr(bs, "datetime", _Fixed)
    svc = bs.BackupService(str(src), str(tmp_path / "backup"), keep=keep)
    seen = []
    for _ in range(10):
        p = svc.create_backup()
        assert p and os.path.exists(p), p            # 回傳的路徑一定存在
        assert p not in seen                         # 不重用已用過的檔名
        seen.append(p)
        assert len(svc.list_backups()) <= keep


# ---------------------------------------------------------------- P2-2 / P3-01(v1.10.8 補強)
@pytest.mark.parametrize("text,value,kind", [
    ("0", 0, "text"), ("100", 100, "text"), ("1,200", 1200, "text"),
    ("1.5K", 1500, "text"), ("ABC", 0, "unparsed"), ("  ", 0, None),
    ("=B5*2", 0, "unparsed")])
def test_text_quantity_value_and_flags(tmp_path, text, value, kind):
    """文字數量/箱數：檢查轉出的數值，以及 *_text／*_unparsed 標記完全正確。"""
    row = [9, D(2026, 9, 1), "客戶A", "力禾", "SCO-1", "出口", 1, text, text,
           None, None, None, None]
    x = str(tmp_path / "a.xlsx")
    _book(x, rows=[row])
    parsed, _ = imp.read_excel_rows(x, "NEW")
    rec = parsed[0].record
    assert (rec.quantity, rec.box_count) == (value, value), text
    flags, _raw = imp.build_flags(parsed[0])
    for prefix in ("quantity", "box"):
        got = {f for f in flags if f.startswith(prefix + "_")}
        assert got == ({f"{prefix}_{kind}"} if kind else set()), (text, flags)


# ---------------------------------------------------------------- P2-3(v1.10.8 補強)
def _verify_project(tmp_path, monkeypatch, present):
    """建立最小專案：bump_version.py 存在且檢查成功，必要驗證腳本只放 present 指定的。"""
    import subprocess
    import sys
    from pathlib import Path
    sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(
        os.path.abspath(__file__))), "tools"))
    import make_portable as mp
    root = tmp_path / "proj"
    exe = root / "dist" / mp.PORTABLE_DIR / mp.APP_EXE_NAME
    exe.parent.mkdir(parents=True)
    exe.write_bytes(b"MZ")
    (root / "tools").mkdir()
    (root / "tests").mkdir()
    (root / "tools" / "bump_version.py").write_text("", encoding="utf-8")
    for name in present:
        (root / "tests" / name).write_text("", encoding="utf-8")
    ran = []

    class _Ok:
        returncode = 0

    def fake_run(cmd, **kw):
        ran.append(os.path.basename(str(cmd[3])))
        return _Ok()
    monkeypatch.setattr(subprocess, "run", fake_run)
    return mp, Path(root), ran


A, B = "_verify_build_contains.py", "_verify_runtime_date_guard.py"


@pytest.mark.parametrize("present,missing", [([B], [A]), ([A], [B]), ([], [A, B])])
def test_verify_fails_when_required_script_missing(tmp_path, monkeypatch, capsys,
                                                    present, missing):
    mp, root, ran = _verify_project(tmp_path, monkeypatch, present)
    rc = mp.run_verify(root)
    out = capsys.readouterr().out
    assert rc != 0
    assert "找不到必要的驗證腳本" in out
    for name in missing:
        assert name in out
    assert "全部通過" not in out
    assert ran == ["bump_version.py"]             # 有走過版本檢查，才停在缺腳本


def test_verify_passes_only_when_all_scripts_ran(tmp_path, monkeypatch, capsys):
    mp, root, ran = _verify_project(tmp_path, monkeypatch, [A, B])
    assert mp.run_verify(root) == 0
    assert "全部通過" in capsys.readouterr().out
    assert ran == ["bump_version.py", A, B]


# ---------------------------------------------------------------- v1.10.6 首頁排序
def test_home_sort_covers_all_columns():
    """每一欄都要真的能排序(先前出口/國內、報告類型、登錄時間點了不會動)。"""
    from src.models.oqc_record import OQCRecord
    from src.ui import home_page as hp

    def rec(i, ship, transport, report, created, text=""):
        r = OQCRecord(date=D(2026, 11, 16), month=11, customer="客戶A", company="力禾",
                      document_number=f"SCO-{i}", shipment_type=ship, transport=transport,
                      report_type=report, quantity=1, box_count=1, created_at=created)
        r.record_id, r.created_at_text = i, text
        return r
    rows = [rec(1, "國內", "", "電子", D(2026, 11, 16, 9, 0)),
            rec(2, "出口", "BOAT", "紙本", None, "2026/11/01 舊資料"),
            rec(3, "出口", "AIR", "紙本＋電子", D(2026, 11, 16, 8, 0)),
            rec(4, "國內", "", "電子", None)]
    key = lambda col: hp.HomePage._sort_key(None, col)          # noqa: E731
    order = lambda col, desc=False: [r.record_id for r in        # noqa: E731
                                     sorted(rows, key=key(col), reverse=desc)]
    assert order(hp.COL_SHIP) == [3, 2, 1, 4]                  # 出口(AIR,BOAT)→國內
    assert order(hp.COL_REPORT) == [2, 3, 1, 4]                # 紙本→紙本＋電子→電子
    assert order(hp.COL_CREATED) == [4, 2, 3, 1]               # 無→只有文字→依時間
    assert order(hp.COL_REPORT, desc=True) == [4, 1, 3, 2]     # 同值也跟著反過來
    for col in range(len(hp.HEADERS)):                         # 每欄的排序都會改變順序
        assert order(col) != order(col, desc=True), col


# ---------------------------------------------------------------- v1.10.7
def test_formula_cells_not_parsed_as_numbers(tmp_path):
    """「=B5*2」不得被讀成 5：以 0 匯入並標記無法解析。"""
    row = [9, D(2026, 9, 1), "客戶A", "力禾", "SCO-1", "出口", 1, "=B5*2", "=C3*D3",
           None, None, None, None]
    x = str(tmp_path / "a.xlsx")
    _book(x, rows=[row])
    parsed, _ = imp.read_excel_rows(x, "NEW")
    rec = parsed[0].record
    assert rec.quantity == 0 and rec.box_count == 0
    flags, _raw = imp.build_flags(parsed[0])
    assert "quantity_unparsed" in flags and "box_unparsed" in flags


@pytest.mark.parametrize("kind", ["zero_bytes", "foreign_sqlite"])
def test_broken_or_foreign_db_is_not_auto_initialized(tmp_path, kind):
    import sqlite3
    from src.services import sqlite_repository as sq
    from src.services.storage_errors import StorageReadError
    db = str(tmp_path / "oqc.db")
    if kind == "zero_bytes":
        open(db, "wb").close()
    else:
        c = sqlite3.connect(db)
        c.execute("CREATE TABLE other(x)")
        c.commit()
        c.close()
    before = open(db, "rb").read()
    with pytest.raises(StorageReadError):
        sq.SqliteRecordRepository(db).list_records()
    assert open(db, "rb").read() == before            # 檔案完全沒被改(沒有自動建表)


def test_portable_verify_rejects_user_data(tmp_path, capsys):
    import sys
    from pathlib import Path
    sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(
        os.path.abspath(__file__))), "tools"))
    import make_portable as mp
    target = tmp_path / "dist" / mp.PORTABLE_DIR
    (target / "data" / "backup").mkdir(parents=True)
    (target / "data" / "oqc_records.db").write_bytes(b"SQLite")
    (target / mp.APP_EXE_NAME).write_bytes(b"MZ")
    found = mp.find_user_data(target)
    assert any(p.name == "oqc_records.db" for p in found)
    rc = mp.run_verify(Path(tmp_path))
    assert rc != 0 and "使用者資料" in capsys.readouterr().out


# ---------------------------------------------------------------- v1.10.8 備份暫存檔
@pytest.mark.parametrize("fail_at", ["backup", "quick_check", "replace"])
def test_sqlite_backup_failure_leaves_no_partial(tmp_path, monkeypatch, fail_at):
    import glob
    import sqlite3
    from src.services import backup_service as bs
    from src.services import sqlite_repository as sq
    db = str(tmp_path / "oqc.db")
    sq.create_database(db)
    bdir = str(tmp_path / "backup")
    svc = bs.SqliteBackupService(db, bdir, keep=5)
    real_connect = sqlite3.connect

    class _Conn:
        def __init__(self, c):
            self._c = c

        def backup(self, dst):
            if fail_at == "backup":
                raise sqlite3.OperationalError("disk I/O error")
            return self._c.backup(dst._c if isinstance(dst, _Conn) else dst)

        def execute(self, sql, *a):
            if fail_at == "quick_check" and "quick_check" in sql:
                class _R:
                    def fetchone(self):
                        return ("*** in database main ***",)
                return _R()
            return self._c.execute(sql, *a)

        def close(self):
            self._c.close()
    monkeypatch.setattr(bs.sqlite3, "connect", lambda *a, **k: _Conn(real_connect(*a, **k)))
    if fail_at == "replace":
        def bad_replace(a, b):
            raise OSError(28, "No space left on device")
        monkeypatch.setattr(bs.os, "replace", bad_replace)
    assert svc.create_backup() is None
    assert not glob.glob(os.path.join(bdir, "*.partial"))
    assert svc.list_backups() == []
    monkeypatch.undo()
    ok = bs.SqliteBackupService(db, bdir, keep=5).create_backup()   # 正常備份仍可用
    assert ok and os.path.exists(ok)


# ---------------------------------------------------------------- v1.10.8 表頭比對
@pytest.mark.parametrize("before", [True, False])
def test_exact_header_wins_over_prefix(tmp_path, before):
    """「公司備註」「出通單號備註」不論在正式欄位前後，都要對到正式欄位。"""
    from src.services.excel_service import ExcelService
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    extra = ["公司備註", "出通單號備註"]
    headers = (extra + HEADERS) if before else (HEADERS + extra)
    ws.append(headers)
    row = dict(zip(HEADERS, ROWS[0]))
    ws.append([("備註" if h in extra else row[h]) for h in headers])
    x = str(tmp_path / "a.xlsx")
    wb.save(x)
    wb.close()
    svc = ExcelService(x, "NEW")
    svc.load()
    try:
        assert headers[svc.column_map["company"] - 1] == "公司"
        assert headers[svc.column_map["document_number"] - 1] == "出通單號"
        assert svc.ambiguous_columns == {}
    finally:
        svc.close()
    parsed, _ = imp.read_excel_rows(x, "NEW")
    assert parsed[0].record.company == "力禾"
    assert parsed[0].record.document_number == "SCO-001"


def test_ambiguous_prefix_headers_stop_import(tmp_path):
    """沒有完全相同的「公司」欄，卻有兩欄開頭是公司 → 停止並列出欄名。"""
    headers = [("公司別" if h == "公司" else h) for h in HEADERS] + ["公司備註"]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(headers)
    ws.append(list(ROWS[0]) + ["備註"])
    x = str(tmp_path / "a.xlsx")
    wb.save(x)
    wb.close()
    with pytest.raises(imp.ExcelImportError, match="公司別.*公司備註"):
        imp.import_excel(x, "NEW", str(tmp_path / "a.db"))
    assert not os.path.exists(str(tmp_path / "a.db"))
