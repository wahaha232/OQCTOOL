"""Excel → SQLite 匯入與核對測試 — DB 遷移第 2 天。

樣本 Excel 涵蓋第 1 天掃描到的各類舊資料狀況(皆為假資料)：
日期/月份空白、已刪除列、重複單號、報告類型備註文字、客戶/公司空白、單號空白。
"""
from __future__ import annotations

import os
import sqlite3
from datetime import datetime

import openpyxl
import pytest

from src.services import excel_importer as imp
from src.services import sqlite_repository as sq
from src.services.excel_service import ExcelService

HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
           "報告類型(1紙本/2電子)", "數量", "箱數", "併箱", "運送方式",
           "登錄時間", "刪除註記"]

D = datetime
ROWS = [
    # 月份 日期 客戶 公司 單號 出口/國內 報告 數量 箱數 併箱 運送 登錄 刪除
    [9, D(2026, 9, 1), "客戶A", "力禾", "SCO-001", "出口", 1, 100, 1, None, "AIR", D(2026, 9, 1, 8, 0, 0), None],
    [None, None, "客戶B", "力禾", "SCO-002", "國內", 2, 200, 2, "A", None, None, None],          # 日期/月份空白
    [None, None, None, None, "SCO-003", None, "1+2", 300, 3, "A", None, "2026/09/01 10:11", None],  # 客戶/公司空白
    [None, D(2026, 9, 2), "客戶C", "力禾", "SCO-001", "出口", "補寄報告", 0, 0, None, "boat", None, None],  # 重複＋備註
    [None, None, "客戶D", "力禾", "SCO-004", "出口", 1, 50, 1, None, None, None, "DEL:2026/09/03"],  # 已刪除
    [10, D(2026, 10, 1), "客戶E", "力禾", "SCO-004", "國內", 1, 60, 1, None, None, None, None],     # 只與已刪除重複
    [None, None, "客戶F", "力禾", None, "國內", 1, 70, 1, None, None, None, None],                  # 單號空白
]


def _book(path: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(HEADERS)
    for r in ROWS:
        ws.append(r)
    wb.create_sheet("OTHER").append(["不匯入"])
    wb.save(path)
    wb.close()


@pytest.fixture
def paths(tmp_path):
    xlsx = str(tmp_path / "src.xlsx")
    _book(xlsx)
    return xlsx, str(tmp_path / "out.db")


def _flags(db):
    conn = sqlite3.connect(db)
    try:
        return {row: (flags.split(",") if flags else [])
                for row, flags in conn.execute(
                    "SELECT source_excel_row, import_flags FROM records")}
    finally:
        conn.close()


def test_import_counts_and_verify(paths):
    xlsx, db = paths
    with open(xlsx, "rb") as f:
        before = f.read()
    res = imp.import_excel(xlsx, "NEW", db)
    assert (res.total_rows, res.active_rows, res.deleted_rows) == (7, 6, 1)
    v = imp.verify_import(xlsx, "NEW", db)
    assert v.ok, v.diffs
    assert v.rows_compared == 7
    assert v.expected_diffs["報告類型原文另存"] == 1
    with open(xlsx, "rb") as f:
        assert f.read() == before                  # 來源 Excel 完全沒動


def test_active_records_match_excel_read_all(paths):
    xlsx, db = paths
    imp.import_excel(xlsx, "NEW", db)
    svc = ExcelService(xlsx, "NEW")
    svc.load()
    excel = svc.read_all()
    svc.close()
    got = sq.SqliteRecordRepository(db).list_records()
    assert [r.document_number for r in got] == [r.document_number for r in excel]
    assert [r.date for r in got] == [r.date for r in excel]      # 沿用上一列後的值
    assert [r.month for r in got] == [r.month for r in excel]
    assert sum(r.quantity for r in got) == sum(r.quantity for r in excel)


def test_flags(paths):
    xlsx, db = paths
    imp.import_excel(xlsx, "NEW", db)
    f = _flags(db)
    assert "duplicate_doc" in f[2] and "duplicate_doc" in f[5]
    assert {"date_blank", "month_blank"} <= set(f[3])
    assert {"customer_blank", "company_blank"} <= set(f[4])
    assert "report_type_unexpected" in f[5]
    assert "duplicate_doc_with_deleted" in f[6] and "duplicate_doc_with_deleted" in f[7]
    assert "doc_blank" in f[8]
    assert f[2] == ["duplicate_doc"]                # 只有重複，沒有其他標記


def test_deleted_row_kept(paths):
    xlsx, db = paths
    imp.import_excel(xlsx, "NEW", db)
    conn = sqlite3.connect(db)
    row = conn.execute("SELECT deleted, deleted_at, deleted_note, customer "
                       "FROM records WHERE source_excel_row = 6").fetchone()
    conn.close()
    assert row == (1, "2026-09-03 00:00:00", "DEL:2026/09/03", "客戶D")


def test_report_raw_kept(paths):
    xlsx, db = paths
    imp.import_excel(xlsx, "NEW", db)
    conn = sqlite3.connect(db)
    rep, raw = conn.execute("SELECT report_type, report_type_raw FROM records "
                            "WHERE source_excel_row = 5").fetchone()
    conn.close()
    assert (rep, raw) == ("", "補寄報告")


def test_refuses_existing_db(paths):
    xlsx, db = paths
    sq.create_database(db)
    with pytest.raises(imp.ExcelImportError):
        imp.import_excel(xlsx, "NEW", db)


def test_failure_rolls_back_and_removes_db(paths, monkeypatch):
    xlsx, db = paths
    calls = {"n": 0}
    orig = imp.build_flags

    def flaky(row):
        calls["n"] += 1
        if calls["n"] == 4:
            raise RuntimeError("中途失敗")
        return orig(row)

    monkeypatch.setattr(imp, "build_flags", flaky)
    with pytest.raises(imp.ExcelImportError):
        imp.import_excel(xlsx, "NEW", db)
    assert not os.path.exists(db)


def test_schema_failure_leaves_no_half_db(paths, monkeypatch):
    """v1.10.2：建立資料表失敗時不留半成品 .db(否則下次匯入會被拒絕)。"""
    xlsx, db = paths

    def broken_schema(conn):
        raise sqlite3.OperationalError("disk I/O error")
    monkeypatch.setattr(sq, "ensure_schema", broken_schema)
    with pytest.raises(imp.ExcelImportError):
        imp.import_excel(xlsx, "NEW", db)
    assert not os.path.exists(db)
    monkeypatch.undo()
    imp.import_excel(xlsx, "NEW", db)                 # 修好後可直接重新匯入
    assert os.path.exists(db)


def test_verify_detects_difference(paths):
    xlsx, db = paths
    imp.import_excel(xlsx, "NEW", db)
    conn = sqlite3.connect(db)
    conn.execute("UPDATE records SET quantity = quantity + 1 WHERE source_excel_row = 2")
    conn.execute("UPDATE records SET customer = '客戶X' WHERE source_excel_row = 6")
    conn.commit()
    conn.close()
    v = imp.verify_import(xlsx, "NEW", db)
    assert not v.ok
    assert v.diffs["quantity"] == 1 and v.diffs["customer"] == 1
    assert not v.qty_equal
