"""匯出 Excel(從資料庫)單元測試：欄位順序、型別、空值、含已刪除、報告類型原文。"""
import os
import sys
from datetime import datetime

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from src.models.oqc_record import OQCRecord                     # noqa: E402
from src.services import excel_exporter as ex                   # noqa: E402
from src.services.sqlite_repository import SqliteRecordRepository  # noqa: E402
from src.utils.settings_manager import SettingsManager          # noqa: E402
from tests._db_helpers import make_db, sample_record            # noqa: E402


def _read(path):
    ws = openpyxl.load_workbook(path)["NEW"]
    return ws, [[c.value for c in row] for row in ws.iter_rows()]


def test_types_and_blanks(tmp_path):
    db = make_db(tmp_path, [
        sample_record(0, report_type="紙本+電子", merged_box="A1", transport="AIR"),
        sample_record(1, month=0, quantity=0, box_count=0, report_type="",
                      created_at=None, created_at_text="2026/10/06 09:41:23"),
    ])
    rows = SqliteRecordRepository(db).list_export_rows()
    out = str(tmp_path / "out.xlsx")
    assert ex.export_records(out, rows) == 2
    ws, data = _read(out)
    assert data[0] == [t for t, _ in ex.EXPORT_COLUMNS]
    first, second = data[1], data[2]
    assert first[0] == 9 and isinstance(first[1], datetime)
    assert first[6] == "1+2" and first[9] == "A1" and first[10] == "AIR"
    assert first[7] == 1000 and first[8] == 1
    assert isinstance(first[11], datetime)
    # 手動原文可解析 → 存成真正的日期時間
    assert second[11] == datetime(2026, 10, 6, 9, 41, 23)
    # v1.12.1：月份欄空白但有日期 → 匯出日期的月份(與紀錄管理畫面一致)
    assert second[0] == 9 and second[6] is None
    assert second[7] is None and second[8] is None
    assert ws.freeze_panes == "A2"
    assert ws.cell(row=2, column=2).number_format == ex.DATE_FORMAT
    assert ws.cell(row=3, column=12).number_format == ex.DATETIME_FORMAT


def test_paper_report_is_number(tmp_path):
    db = make_db(tmp_path, [sample_record(0, report_type="紙本"),
                            sample_record(1, report_type="電子")])
    out = str(tmp_path / "out.xlsx")
    ex.export_records(out, SqliteRecordRepository(db).list_export_rows())
    _, data = _read(out)
    assert data[1][6] == 1 and data[2][6] == 2


def test_include_deleted_adds_note_column(tmp_path):
    db = make_db(tmp_path, [sample_record(0), sample_record(1)])
    repo = SqliteRecordRepository(db)
    repo.soft_delete_record(repo.list_records()[0].record_id)
    assert len(repo.list_export_rows()) == 1
    rows = repo.list_export_rows(include_deleted=True)
    out = str(tmp_path / "out.xlsx")
    ex.export_records(out, rows, include_deleted=True)
    _, data = _read(out)
    assert data[0][-1] == "刪除註記"
    assert str(data[1][-1]).startswith("DEL:") and data[2][-1] is None


def test_raw_report_text_kept(tmp_path):
    rec = OQCRecord(month=9, date=datetime(2026, 9, 8), customer="客戶A",
                    company="力禾", document_number="SCO-RAW")
    row = ex.ExportRow(record=rec, report_type_raw="備註文字")
    assert ex.row_values(row, False)[6] == "備註文字"


def test_set_and_save_reverts_on_failure(tmp_path):
    sm = SettingsManager(str(tmp_path / "settings.json"))
    assert sm.set_and_save("keep_backups", 12) is True
    assert SettingsManager(str(tmp_path / "settings.json")).get_int("keep_backups") == 12
    sm.save = lambda force=False: False
    assert sm.set_and_save("keep_backups", 40) is False
    assert sm.get_int("keep_backups") == 12
    assert sm.set_and_save("keep_backups", 12) is True      # 值沒變不寫檔
