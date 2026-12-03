"""
v1.12.3 全面 Code Review 修正之回歸測試
======================================
驗證資料復原、SQLite 儲存、Excel 匯入匯出、工具函式、統計、關鍵字與 UI 修正。
"""
from __future__ import annotations

import os
import sqlite3
from datetime import date, datetime

import openpyxl
import pytest

from src.models.oqc_record import OQCRecord
from src.services import company_detector as cd
from src.services import db_restore
from src.services import excel_exporter
from src.services import excel_importer
from src.services import keyword_service as kws
from src.services import sqlite_repository as sq
from src.services import statistics_exporter
from src.services import validation_service as vs
from src.services.backup_service import SqliteBackupService
from src.services.excel_service import ExcelService
from src.services.statistics_service import StatisticsService
from src.services.storage_errors import DuplicateDocumentError
from src.utils import helpers


# ---------------------------------------------------------------------- #
# 1. 資料庫還原：壞掉的資料庫可救回、缺檔丟 RestoreError
# ---------------------------------------------------------------------- #
def test_restore_corrupt_database_succeeds(tmp_path):
    db = str(tmp_path / "oqc_records.db")
    repo = sq.SqliteRecordRepository.create(db)
    repo.add_record(OQCRecord(
        month=11, date=datetime(2026, 11, 10), customer="測試客戶",
        company="力禾", document_number="SCO-RES-001", shipment_type="出口",
        quantity=100, box_count=1))
    bak = SqliteBackupService(db, keep=0).create_backup()
    assert bak and os.path.isfile(bak)

    # 模擬正式資料庫檔案頭損毀（非 0 bytes）
    with open(db, "wb") as f:
        f.write(b"corrupted header bytes" * 40)

    before = db_restore.restore_from_backup(db, bak)
    assert before and os.path.isfile(before)
    recs = sq.SqliteRecordRepository(db).list_records()
    assert len(recs) == 1
    assert recs[0].document_number == "SCO-RES-001"


def test_restore_missing_backup_raises_restore_error(tmp_path):
    db = str(tmp_path / "oqc_records.db")
    with pytest.raises(db_restore.RestoreError):
        db_restore.restore_from_backup(db, str(tmp_path / "nonexistent.db"))


# ---------------------------------------------------------------------- #
# 2. helpers：to_int_number / neutralize / format_qty / 日期 / 併箱
# ---------------------------------------------------------------------- #
def test_to_int_number_k_suffix_and_edge_cases():
    assert helpers.to_int_number("100 PACK") == 100
    assert helpers.to_int_number("1200 OK") == 1200
    assert helpers.to_int_number("2K 箱") == 2000
    assert helpers.to_int_number("２Ｋ") == 2000
    assert helpers.to_int_number("1.5K pcs") == 1500
    assert helpers.to_int_number("3KK") == 3_000_000
    assert helpers.to_int_number("BOX-10") == 10
    assert helpers.to_int_number("-50") == -50


def test_neutralize_excel_formulas_quote_prefix():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "=SUM(1,2)"
    ws["A2"] = "+1+2"
    ws["A3"] = "@cmd"
    ws["A4"] = "normal"
    changed = helpers.neutralize_excel_formulas(wb)
    assert changed == 1
    assert ws["A1"].data_type == "s" and ws["A1"].quotePrefix is True
    assert ws["A2"].quotePrefix is True
    assert ws["A3"].quotePrefix is True
    assert not ws["A4"].quotePrefix
    wb.close()


def test_format_qty_exact_large_int_and_bool_inf():
    big = 9_007_199_254_740_993  # > 2^53
    assert helpers.format_qty(big) == "9007199254.740993KK"
    assert helpers.format_qty(True) == "0"
    assert helpers.format_qty(float("inf")) == "0"


def test_parse_datetime_string_ms_and_negative_tz():
    dt1 = helpers.parse_datetime_string("2026-10-06T09:41:23.123456")
    assert dt1 == datetime(2026, 10, 6, 9, 41, 23)
    dt2 = helpers.parse_datetime_string("2026-10-06T09:41:23-05:00")
    assert dt2 == datetime(2026, 10, 6, 9, 41, 23)
    assert helpers.excel_date_to_datetime(True) is None
    assert helpers.excel_date_to_datetime(0) is None
    assert helpers.parse_date_string("2026-9-8T09:41:23") == datetime(2026, 9, 8)


def test_merged_box_conflict_ignores_different_dates():
    r1 = OQCRecord(date=datetime(2026, 11, 1), customer="客戶A",
                   shipment_type="出口", merged_box="A1", record_id=1)
    r2_diff_day = OQCRecord(date=datetime(2026, 11, 2), customer="客戶B",
                            shipment_type="出口", merged_box="A1")
    r2_same_day = OQCRecord(date=datetime(2026, 11, 1), customer="客戶B",
                            shipment_type="出口", merged_box="A1")
    assert helpers.merged_box_conflict([r1], r2_diff_day) == ""
    assert helpers.merged_box_conflict([r1], r2_same_day) != ""


# ---------------------------------------------------------------------- #
# 3. company_detector / validation_service / keyword_service
# ---------------------------------------------------------------------- #
def test_company_detector_fullwidth_prefix():
    res_known = cd.analyze("ＳＣＯ-12345")
    assert res_known.status == "known" and res_known.company == "力禾"
    res_unk = cd.analyze("ＸＹＺ-12345")
    assert res_unk.status == "unknown" and res_unk.company is None


def test_validation_service_non_negative_and_no_mutation_on_error():
    rec = OQCRecord(date=datetime(2026, 11, 10), customer="",
                    company="", document_number="  sco-001 ",
                    shipment_type="出口", quantity=-5, box_count=-1)
    res = vs.validate_for_save(rec, is_new=True)
    assert res.has_error
    assert rec.document_number == "  sco-001 "
    assert "數量不可為負數" in res.error_text()
    assert "箱數不可為負數" in res.error_text()


def test_keyword_service_fullwidth_match_and_rollback():
    rule = kws.new_rule(scope="報告類型", keyword="紙本＋電子", match="exact")
    rec = OQCRecord(report_type="紙本+電子")
    assert kws.match_rule(rule, rec) is not None

    class _FailSettings:
        def __init__(self):
            self.data = {kws.SETTINGS_KEY_RULES: [rule]}
        def get(self, k, d=None):
            return self.data.get(k, d)
        def set(self, k, v):
            self.data[k] = v
        def save(self, force=False):
            return False

    fs = _FailSettings()
    assert kws.save_rules(fs, []) is False
    assert len(fs.get(kws.SETTINGS_KEY_RULES)) == 1


# ---------------------------------------------------------------------- #
# 4. SQLite / Excel float month & report / DEL round-trip
# ---------------------------------------------------------------------- #
def test_sqlite_add_failure_no_mutation_and_update_clears_report_raw(tmp_path):
    db = str(tmp_path / "test.db")
    repo = sq.SqliteRecordRepository.create(db)
    r1 = OQCRecord(month=11, date=datetime(2026, 11, 10), customer="A",
                   company="力禾", document_number="SCO-DUP-1", shipment_type="出口")
    rid = repo.add_record(r1)

    r2 = OQCRecord(month=11, date=datetime(2026, 11, 10), customer="B",
                   company="力禾", document_number="SCO-DUP-1", shipment_type="出口")
    with pytest.raises(DuplicateDocumentError):
        repo.add_record(r2)
    assert r2.created_at is None
    assert r2.record_id is None

    # 寫入 report_type_raw 後透過 update_record 更新，應清除舊 report_type_raw
    conn = sqlite3.connect(db)
    conn.execute("UPDATE records SET report_type_raw = '舊異常' WHERE id = ?", (rid,))
    conn.commit()
    conn.close()
    repo.update_record(rid, r1)
    rows = repo.list_export_rows()
    assert rows[0].report_type_raw == ""


def test_excel_float_month_report_and_del_roundtrip(tmp_path):
    xlsx = str(tmp_path / "float_test.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
               "報告類型", "數量", "箱數", "刪除註記"])
    ws.append([9.0, datetime(2026, 9, 10), "A", "力禾", "SCO-FLT-1", "出口", 1.0, 100, 1, None])
    ws.append([9.0, datetime(2026, 9, 11), "B", "力禾", "SCO-FLT-2", "出口", " 紙本 ", 100, 1, "DEL"])
    wb.save(xlsx)
    wb.close()

    svc = ExcelService(xlsx, sheet_name="NEW")
    svc.load()
    rows = svc.iter_parsed_rows(include_deleted=True)
    svc.close()
    assert rows[0].record.month == 9
    assert rows[0].record.report_type == "紙本"
    assert rows[1].deleted is True
    assert rows[1].record.report_type == "紙本"
    flags0, raw0 = excel_importer.build_flags(rows[0])
    assert "month_unparsed" not in flags0
    assert "report_type_unexpected" not in flags0
    assert raw0 == ""

    # 匯出已刪除且無註記時輸出 "DEL:"
    out_vals = excel_exporter.row_values(
        excel_exporter.ExportRow(record=rows[1].record, deleted=True, deleted_note=""),
        include_deleted=True)
    assert out_vals[-1] == "DEL:"


# ---------------------------------------------------------------------- #
# 5. StatisticsService & StatisticsExporter
# ---------------------------------------------------------------------- #
def test_statistics_period_merged_groups_and_exporter_safety(tmp_path):
    recs = [
        OQCRecord(date=datetime(2026, 10, 1), customer="Acme", company="力禾",
                  document_number="SCO-1", shipment_type="出口"),
        OQCRecord(date=datetime(2026, 11, 1), customer="ACME", company=" 力禾 ",
                  document_number="SCO-2", shipment_type=" 出口 "),
    ]
    s = StatisticsService(recs, today=date(2026, 11, 15))
    # 顛倒起訖應自動對調
    s.set_period(date(2026, 11, 30), date(2026, 11, 1))
    assert s.period_start == date(2026, 11, 1)
    assert s.period_end == date(2026, 11, 30)
    # 11 月內只有一種寫法 "ACME"，不應回報為當期已合併
    assert s.merged_customer_groups() == []
    assert s.company_summary()[0][0] == "力禾"
    assert s.shipment_stats()["出口"] == 1

    # 空 transport 的 StatsSnapshot 不會 KeyError，且自動建立父目錄
    snap = statistics_exporter.StatsSnapshot(
        period_key="自訂", period_text="2026/11/01～…", prev_text="",
        start=date(2026, 11, 1), end=None)
    assert statistics_exporter.default_filename(snap) == "OQC統計_20261101起.xlsx"
    out_path = str(tmp_path / "nested" / "stats.xlsx")
    statistics_exporter.write_workbook(out_path, snap)
    assert os.path.isfile(out_path)
