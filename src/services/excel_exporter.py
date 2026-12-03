"""
ExcelExporter — 從資料庫匯出 OQC 紀錄表 Excel(2026/11 DB 遷移第 4 天)
======================================================================
匯出一律「產生新檔」，不寫回任何既有 Excel。

欄位順序與標題沿用原本的 OQC 紀錄表(月份、日期、客戶名稱、公司、出通單號、
出口/國內、報告類型(1紙本/2電子)、數量、箱數、併箱、運送方式、登錄時間)，
選擇「含已刪除」時最後再加「刪除註記」欄。

型別：日期、登錄時間寫成 Excel 真正的日期時間值(含顯示格式)；月份、數量、
箱數寫成數值；沒填的留空白儲存格(None)，讓使用者能直接排序、篩選、加總。
登錄時間只有無法解析的手動原文時才以文字寫入。
"""
from __future__ import annotations

import os
from dataclasses import dataclass
from datetime import date, datetime

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from src.models.oqc_record import OQCRecord
from src.utils import helpers

DATE_FORMAT = "yyyy/mm/dd"
DATETIME_FORMAT = "yyyy/mm/dd hh:mm:ss"
SHEET_TITLE = "NEW"

# (標題, 欄寬)
EXPORT_COLUMNS = [
    ("月份", 6), ("日期", 12), ("客戶名稱", 28), ("公司", 8),
    ("出通單號", 20), ("出口/國內", 10), ("報告類型(1紙本/2電子)", 12),
    ("數量", 12), ("箱數", 8), ("併箱", 8), ("運送方式", 10),
    ("登錄時間", 21),
]
DELETED_COLUMN = ("刪除註記", 16)


@dataclass
class ExportRow:
    """匯出用的一筆資料：紀錄＋資料庫才有的欄位。"""
    record: OQCRecord
    deleted: bool = False
    deleted_note: str = ""
    report_type_raw: str = ""


def _as_datetime(value) -> datetime | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    return None


def _report_cell(row: ExportRow):
    value = helpers.report_text_to_cell_value(row.record.report_type)
    if value is None and row.report_type_raw:
        return row.report_type_raw          # 匯入時非預期的原文，照原樣匯出
    return value


def _created_cell(rec: OQCRecord):
    dt = _as_datetime(rec.created_at)
    if dt is not None:
        return dt.replace(microsecond=0)
    text = (rec.created_at_text or "").strip()
    return text or None


def export_month(rec: OQCRecord) -> int | None:
    """匯出的月份與紀錄管理畫面一致(依日期；v1.12.1)。"""
    return helpers.display_month(rec)


def row_values(row: ExportRow, include_deleted: bool) -> list:
    rec = row.record
    values = [
        export_month(rec),
        _as_datetime(rec.date),
        rec.customer or None,
        rec.company or None,
        rec.document_number or None,
        rec.shipment_type or None,
        _report_cell(row),
        int(rec.quantity) if rec.quantity else None,
        int(rec.box_count) if rec.box_count else None,
        rec.merged_box or None,
        rec.transport or None,
        _created_cell(rec),
    ]
    if include_deleted:
        values.append((row.deleted_note or ("DEL:" if row.deleted else "")) or None)
    return values


def export_records(path: str, rows: list[ExportRow],
                   include_deleted: bool = False) -> int:
    """把 rows 寫成新的 .xlsx；回傳寫入筆數。

    先寫到同資料夾的暫存檔再改名，失敗時不留下半個檔案。
    """
    columns = list(EXPORT_COLUMNS)
    if include_deleted:
        columns.append(DELETED_COLUMN)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET_TITLE
    ws.append([title for title, _ in columns])
    bold = Font(bold=True)
    for c in range(1, len(columns) + 1):
        ws.cell(row=1, column=c).font = bold
    for i, (_, width) in enumerate(columns, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    date_col, created_col = 2, 12
    for r, row in enumerate(rows, start=2):
        ws.append(row_values(row, include_deleted))
        if ws.cell(row=r, column=date_col).value is not None:
            ws.cell(row=r, column=date_col).number_format = DATE_FORMAT
        cell = ws.cell(row=r, column=created_col)
        if isinstance(cell.value, datetime):
            cell.number_format = DATETIME_FORMAT
    ws.freeze_panes = "A2"
    folder = os.path.dirname(os.path.abspath(path))
    os.makedirs(folder, exist_ok=True)
    import tempfile
    fd, tmp = tempfile.mkstemp(dir=folder, prefix="~oqc_", suffix=".xlsx")
    os.close(fd)
    try:
        helpers.neutralize_excel_formulas(wb)      # 防公式注入
        wb.save(tmp)
        wb.close()
        os.replace(tmp, path)
    finally:
        try:
            wb.close()
        except Exception:
            pass
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
    return len(rows)
