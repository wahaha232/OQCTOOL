"""
Excel → SQLite 匯入(2026/11，DB 遷移第 2 天)
=============================================
讀取 Excel(沿用 ExcelService.iter_parsed_rows 的解析規則，與畫面讀到的完全一致)，
寫入指定的 SQLite 檔。只讀 Excel，不會修改來源檔。

處理原則(2026/11 DB 遷移時的使用者決定；原文件 docs/DB遷移進度.md 已移除，可從 git 歷史查看)：
  - 全部匯入、不丟棄任何一筆；異常寫入 import_flags(逗號分隔代碼)。
  - 重複單號：全部保留，標記 duplicate_doc(未刪除之間重複)／
    duplicate_doc_with_deleted(只有算入已刪除列才重複)。
  - 已刪除列：匯入並保留 deleted=1、刪除日期、刪除註記原文。
  - 日期／月份空白：寫入「沿用上一列」後的實際值，標記 date_blank／month_blank。
  - 客戶空白：原樣空白匯入(使用者確認不是「同上」)，標記 customer_blank。
  - 公司空白：原樣保留，標記 company_blank；不依單號補。
  - 出口/國內空白：原樣保留空白(不標記)。
  - 報告類型非預期值：原文存 report_type_raw，report_type 留空，標記 report_type_unexpected。
  - 單號空白：標記 doc_blank；無前綴單號且公司不在清單：標記 company_not_in_list。
  - 數量/箱數為文字：照畫面相同規則轉數字，標記 quantity_text／box_text；
    轉不出數字(以 0 匯入)標記 quantity_unparsed／box_unparsed。(第 3 天新增)
  - 只匯入設定的工作表。

匯入在單一交易內完成；任何錯誤整筆回滾並刪除這次新建的資料庫檔。
"""
from __future__ import annotations

import os
import re
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime

from src.models.oqc_record import OQCRecord
from src.services import company_detector as cd
from src.services import sqlite_repository as sq
from src.services.excel_service import ExcelService, ParsedRow
from src.services.storage_errors import StorageError
from src.utils import helpers
from src.utils.logger import get_logger

log = get_logger("importer")

# 匯入異常標記代碼 → 中文說明(報告用)
FLAG_LABELS = {
    "duplicate_doc": "出通單號重複(未刪除之間)",
    "duplicate_doc_with_deleted": "出通單號只與已刪除列重複",
    "date_blank": "日期原本空白(已沿用上一列)",
    "date_unparsed": "日期無法解析(已沿用上一列)",
    "date_had_time": "日期含時間(已只保留日期)",
    "month_blank": "月份原本空白(已沿用上一列)",
    "month_unparsed": "月份無法解析(已沿用上一列)",
    "customer_blank": "客戶名稱空白",
    "company_blank": "公司別空白",
    "doc_blank": "出通單號空白",
    "company_not_in_list": "無前綴單號且公司別不在清單",
    "report_type_unexpected": "報告類型為非預期文字(原文另存)",
    "deleted_date_unparsed": "刪除註記日期無法解析",
    "quantity_text": "數量原為文字(已轉成數字)",
    "quantity_unparsed": "數量為無法辨識的文字(以 0 匯入)",
    "box_text": "箱數原為文字(已轉成數字)",
    "box_unparsed": "箱數為無法辨識的文字(以 0 匯入)",
}

REPORT_OK_TEXT = {"", "紙本", "電子", "紙本＋電子", "紙本+電子"}
_DEL_DATE = re.compile(r"DEL:\s*(\d{4})[/-](\d{1,2})[/-](\d{1,2})")


class ExcelImportError(StorageError):
    """匯入失敗(已回滾，未留下半成品資料庫)。"""


@dataclass
class ImportResult:
    db_path: str
    sheet_name: str
    total_rows: int = 0
    active_rows: int = 0
    deleted_rows: int = 0
    flag_counts: Counter = field(default_factory=Counter)


def _blank(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


def _parse_deleted_at(mark) -> str | None:
    m = _DEL_DATE.search(str(mark or ""))
    if not m:
        return None
    try:
        d = datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None
    return d.strftime(sq.DATETIME_FMT)


def build_flags(row: ParsedRow) -> tuple[list[str], str]:
    """回傳(標記清單, 報告類型原文)。重複單號標記另外處理。"""
    rec = row.record
    raw = row.raw
    flags: list[str] = []
    if _blank(raw.get("date")):
        flags.append("date_blank")
    else:
        parsed = helpers.excel_date_to_datetime(raw.get("date"))
        if parsed is None and isinstance(raw.get("date"), str):
            parsed = helpers.parse_date_string(raw.get("date"))
        if parsed is None:
            flags.append("date_unparsed")
        elif parsed.hour or parsed.minute or parsed.second:
            flags.append("date_had_time")
    if _blank(raw.get("month")):
        flags.append("month_blank")
    elif not ExcelService.parse_month_cell(raw.get("month")):
        flags.append("month_unparsed")
    if not rec.customer:
        flags.append("customer_blank")
    if not rec.company:
        flags.append("company_blank")
    if not rec.document_number:
        flags.append("doc_blank")
    else:
        det = cd.analyze(rec.document_number)
        if det.status == "no_prefix" and rec.company \
                and rec.company not in cd.ALL_COMPANIES:
            flags.append("company_not_in_list")
    report_raw = ""
    if rec.report_type not in REPORT_OK_TEXT:
        report_raw = str(raw.get("report_type") if raw.get("report_type")
                         is not None else rec.report_type)
        flags.append("report_type_unexpected")
    if row.deleted and _parse_deleted_at(raw.get("deleted_mark")) is None:
        flags.append("deleted_date_unparsed")
    for key, value, prefix in (("quantity", rec.quantity, "quantity"),
                               ("box_count", rec.box_count, "box")):
        cell = raw.get(key)
        if isinstance(cell, str) and cell.strip():
            # v1.10.5：以「是否解析成功」判斷，不用數值真假(文字「0」是有效的 0)。
            ok = (not helpers.is_formula_text(cell)        # 公式一律視為無法解析
                  and helpers.to_int_number(cell, default=None) is not None)
            flags.append(f"{prefix}_text" if ok else f"{prefix}_unparsed")
    return flags, report_raw


def _duplicate_flags(rows: list[ParsedRow]) -> dict[int, str]:
    """excel 列號 → 重複標記。"""
    active = Counter(sq.doc_key(r.record.document_number)
                     for r in rows if not r.deleted)
    every = Counter(sq.doc_key(r.record.document_number) for r in rows)
    out: dict[int, str] = {}
    for r in rows:
        key = sq.doc_key(r.record.document_number)
        if not key:
            continue
        if not r.deleted and active[key] > 1:
            out[r.record.excel_row] = "duplicate_doc"
        elif every[key] > 1:
            out[r.record.excel_row] = "duplicate_doc_with_deleted"
    return out


def read_excel_rows(xlsx_path: str, sheet_name: str | None) -> tuple[list[ParsedRow], str]:
    svc = ExcelService(xlsx_path, sheet_name=sheet_name)
    try:
        svc.load()
        # v1.10.5：工作表有內容，卻對不到必要欄位或讀到 0 筆 → 停止，
        # 避免「0 筆對 0 筆」被判成一致。只有表頭(或全空)的空表仍可匯入成空資料庫。
        has_data = svc.has_data_below_header()
        # v1.10.8：多個表頭都像同一個欄位(例「數量備註」「數量合計」)又沒有完全相同的 → 停止
        if svc.ambiguous_columns:
            detail = "；".join("、".join(f"「{h}」" for h in names)
                              for names in svc.ambiguous_columns.values())
            raise ExcelImportError(
                f"工作表「{svc.sheet_name}」有表頭無法判斷是哪一欄：{detail}。\n"
                "請把正式欄位的表頭改成標準名稱(例：公司、出通單號、數量)後再匯入。")
        missing = svc.missing_required_columns()
        if missing and has_data:
            raise ExcelImportError(
                f"工作表「{svc.sheet_name}」找不到必要欄位：{'、'.join(missing)}。\n"
                "請確認選對工作表，且表頭在前 12 列內。")
        rows = svc.iter_parsed_rows(include_deleted=True)
        if not rows and has_data:
            raise ExcelImportError(
                f"工作表「{svc.sheet_name}」讀不到任何資料列，已停止匯入。\n"
                "請確認選對工作表與表頭位置。")
        return rows, svc.sheet_name
    finally:
        try:
            svc.close()
        except Exception:
            pass


def import_excel(xlsx_path: str, sheet_name: str | None, db_path: str,
                 progress=None) -> ImportResult:
    """把 Excel 匯入到「新的」SQLite 檔(檔案已存在則拒絕，避免覆蓋)。

    progress：可選的 callback(已處理筆數, 總筆數)。
    """
    if os.path.exists(db_path):
        raise ExcelImportError(f"資料庫檔已存在，為避免覆蓋已中止：{db_path}")
    rows, actual_sheet = read_excel_rows(xlsx_path, sheet_name)
    dups = _duplicate_flags(rows)
    result = ImportResult(db_path=db_path, sheet_name=actual_sheet)
    now = sq.datetime_to_text(datetime.now())

    conn = None
    try:
        # 建立資料表也放在 try 內(v1.10.2)：失敗時一併清掉半成品 .db，
        # 否則下次匯入會因「資料庫檔已存在」被拒絕。
        sq.create_database(db_path)
        conn = sq.connect(db_path)
        conn.execute("BEGIN IMMEDIATE")
        for row in rows:
            rec: OQCRecord = row.record
            flags, report_raw = build_flags(row)
            if rec.excel_row in dups:
                flags.insert(0, dups[rec.excel_row])
            values = sq.record_to_row(rec)
            if report_raw:
                values["report_type"] = ""
            values.update({
                "report_type_raw": report_raw,
                "deleted": 1 if row.deleted else 0,
                "deleted_at": _parse_deleted_at(row.raw.get("deleted_mark"))
                if row.deleted else None,
                "deleted_note": str(row.raw.get("deleted_mark") or "").strip()
                if row.deleted else "",
                "source_excel_row": rec.excel_row,
                "import_flags": ",".join(flags),
                "updated_at": now,
            })
            cols = ", ".join(values)
            marks = ", ".join("?" for _ in values)
            # sqlite3 參數化查詢；cols/marks 皆來自程式內部固定鍵名（非使用者輸入）
            conn.execute(f"INSERT INTO records ({cols}) VALUES ({marks})",  # nosemgrep: python.sqlalchemy.security.sqlalchemy-execute-raw-query.sqlalchemy-execute-raw-query
                         list(values.values()))
            result.total_rows += 1
            if row.deleted:
                result.deleted_rows += 1
            else:
                result.active_rows += 1
            result.flag_counts.update(flags)
            if progress is not None and (result.total_rows % 100 == 0
                                         or result.total_rows == len(rows)):
                progress(result.total_rows, len(rows))
        conn.execute("COMMIT")
    except BaseException as exc:
        if conn is not None:
            try:
                conn.execute("ROLLBACK")
            except Exception:
                pass
            conn.close()
            conn = None
        _remove_db_files(db_path)
        if isinstance(exc, Exception):
            raise ExcelImportError(f"匯入失敗，已全部取消：{exc}") from exc
        raise
    finally:
        if conn is not None:
            conn.close()
    log.info("匯入完成：%d 筆(未刪除 %d、已刪除 %d)", result.total_rows,
             result.active_rows, result.deleted_rows)
    return result


def _remove_db_files(db_path: str) -> None:
    from src.services.formal_import import remove_db_files
    remove_db_files(db_path)


# ---------------------------------------------------------------------- #
# 核對
# ---------------------------------------------------------------------- #
@dataclass
class VerifyResult:
    excel_active: int = 0
    db_active: int = 0
    excel_deleted: int = 0
    db_deleted: int = 0
    qty_equal: bool = False
    box_equal: bool = False
    rows_compared: int = 0
    # 差異類型 → 筆數(非預期差異；任一非 0 即不一致)
    diffs: Counter = field(default_factory=Counter)
    # 依使用者決定而刻意不同的地方(例：報告類型原文另存) → 筆數
    expected_diffs: Counter = field(default_factory=Counter)
    # 非預期差異明細：(Excel 列號, 差異類型)，供核對報告列出(不含資料內容)
    diff_rows: list = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return (self.excel_active == self.db_active
                and self.excel_deleted == self.db_deleted
                and self.qty_equal and self.box_equal
                and not self.diffs)


def _date_only(v):
    if v is None:
        return None
    return (v.year, v.month, v.day)


def _sec(v):
    return sq.datetime_to_text(v) if v is not None else None


def compare_record(excel: OQCRecord, db: OQCRecord, report_raw: str,
                   result: VerifyResult) -> None:
    pairs = {
        "month": (excel.month, db.month),
        "date": (_date_only(excel.date), _date_only(db.date)),
        "customer": (excel.customer, db.customer),
        "company": (excel.company, db.company),
        "document_number": (excel.document_number, db.document_number),
        "shipment_type": (excel.shipment_type, db.shipment_type),
        "quantity": (excel.quantity, db.quantity),
        "box_count": (excel.box_count, db.box_count),
        "merged_box": (excel.merged_box, db.merged_box),
        "transport": (excel.transport, db.transport),
        "created_at": (_sec(excel.created_at), _sec(db.created_at)),
        "created_at_text": (excel.created_at_text, db.created_at_text),
    }
    # 報告類型：Excel「1/2/1+2」轉成的文字需一致；全形/半形加號視為相同
    ex_rep = excel.report_type.replace("+", "＋")
    db_rep = db.report_type.replace("+", "＋")
    if report_raw:
        if db.report_type == "" and report_raw.strip() == str(excel.report_type).strip():
            result.expected_diffs["報告類型原文另存"] += 1
        else:
            result.diffs["report_type"] += 1
            result.diff_rows.append((excel.excel_row, "report_type"))
    elif ex_rep != db_rep:
        result.diffs["report_type"] += 1
        result.diff_rows.append((excel.excel_row, "report_type"))
    for name, (a, b) in pairs.items():
        if a != b:
            result.diffs[name] += 1
            result.diff_rows.append((excel.excel_row, name))
    if excel.date is not None and (excel.date.hour or excel.date.minute
                                   or excel.date.second):
        result.expected_diffs["日期時間部分捨棄"] += 1


def verify_import(xlsx_path: str, sheet_name: str | None,
                  db_path: str) -> VerifyResult:
    """逐筆核對 Excel 與資料庫。

    - Excel 使用 read_excel_rows()（iter_parsed_rows(include_deleted=True)）
      一次讀出未刪除與已刪除列。
    - 資料庫未刪除列用 SqliteRecordRepository.list_records()，已刪除列直接查表，
      兩者皆依來源列號配對核對。
    """
    result = VerifyResult()
    rows, _ = read_excel_rows(xlsx_path, sheet_name)
    excel_active = [r.record for r in rows if not r.deleted]
    excel_deleted = [r.record for r in rows if r.deleted]
    result.excel_active = len(excel_active)
    result.excel_deleted = len(excel_deleted)

    repo = sq.SqliteRecordRepository(db_path)
    db_active = repo.list_records()
    result.db_active = len(db_active)

    conn = sq.connect(db_path)
    try:
        meta = {r["id"]: r for r in conn.execute(
            "SELECT id, source_excel_row, report_type_raw, deleted FROM records")}
        deleted_rows = conn.execute(
            "SELECT * FROM records WHERE deleted = 1 ORDER BY id").fetchall()
    finally:
        conn.close()
    result.db_deleted = len(deleted_rows)

    result.qty_equal = (sum(r.quantity for r in excel_active)
                        == sum(r.quantity for r in db_active))
    result.box_equal = (sum(r.box_count for r in excel_active)
                        == sum(r.box_count for r in db_active))

    by_row = {meta[r.record_id]["source_excel_row"]: r for r in db_active}
    for ex in excel_active:
        db = by_row.get(ex.excel_row)
        if db is None:
            result.diffs["資料庫缺少此列"] += 1
            result.diff_rows.append((ex.excel_row, "資料庫缺少此列"))
            continue
        compare_record(ex, db, meta[db.record_id]["report_type_raw"], result)
        result.rows_compared += 1
    if len(by_row) != len(db_active):
        result.diffs["來源列號重複"] += 1
    extra = set(by_row) - {r.excel_row for r in excel_active}
    if extra:
        result.diffs["資料庫多出此列"] += len(extra)
        result.diff_rows.extend((r, "資料庫多出此列") for r in sorted(extra))

    del_by_row = {r["source_excel_row"]: r for r in deleted_rows}
    for ex in excel_deleted:
        row = del_by_row.get(ex.excel_row)
        if row is None:
            result.diffs["資料庫缺少已刪除列"] += 1
            result.diff_rows.append((ex.excel_row, "資料庫缺少已刪除列"))
            continue
        compare_record(ex, sq.row_to_record(row), row["report_type_raw"], result)
        result.rows_compared += 1
    if len(del_by_row) != len(deleted_rows):
        result.diffs["已刪除來源列號重複"] += 1
    extra_del = set(del_by_row) - {r.excel_row for r in excel_deleted}
    if extra_del:
        result.diffs["資料庫多出已刪除列"] += len(extra_del)
        result.diff_rows.extend((r, "資料庫多出已刪除列") for r in sorted(extra_del))
    return result
