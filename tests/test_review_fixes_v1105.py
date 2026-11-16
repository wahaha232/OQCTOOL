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


# ---------------------------------------------------------------- P2-2
@pytest.mark.parametrize("text,flag", [("0", None), ("100", None), ("1,200", "text"),
                                       ("1.5K", "text"), ("ABC", "unparsed"), ("  ", None)])
def test_text_zero_is_not_unparsed(tmp_path, text, flag):
    row = [9, D(2026, 9, 1), "客戶A", "力禾", "SCO-1", "出口", 1, text, text,
           None, None, None, None]
    x = str(tmp_path / "a.xlsx")
    _book(x, rows=[row])
    parsed, _ = imp.read_excel_rows(x, "NEW")
    flags, _raw = imp.build_flags(parsed[0])
    for prefix in ("quantity", "box"):
        assert (f"{prefix}_unparsed" in flags) == (flag == "unparsed"), (text, flags)


# ---------------------------------------------------------------- P2-3
def test_verify_fails_when_required_script_missing(tmp_path, monkeypatch, capsys):
    import shutil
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
    rc = mp.run_verify(Path(root))
    out = capsys.readouterr().out
    assert rc != 0
    assert "全部通過" not in out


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
