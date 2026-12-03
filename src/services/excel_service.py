"""
ExcelService(唯讀解析)
=====================
2026/11 DB 遷移後，正式資料存在內建 SQLite 資料庫；本模組只剩「讀取舊的
OQC 紀錄表 Excel」的功能，供「從 Excel 匯入」(excel_importer / formal_import)
與舊資料掃描工具使用。**不會寫入任何 Excel**(匯出新 Excel 見 excel_exporter)。

負責：
  - 載入 workbook 並定位目標工作表(依實際表頭名稱對應欄位，不硬編欄位 A~G)
  - 逐列解析紀錄；空白月份/日期於記憶體中沿用上一列(§25)，不改寫原檔
  - 軟刪除列(刪除註記 DEL:)可選擇是否一併輸出，供匯入保留刪除狀態
"""
from __future__ import annotations

import os
from dataclasses import dataclass
from dataclasses import field as dc_field
from datetime import date, datetime

import openpyxl

from src.models.oqc_record import OQCRecord
from src.utils import helpers
from src.utils.logger import get_logger

log = get_logger("excel")

# 目標欄位之 header 候選名稱(可依實際 Excel 微調)
FIELD_HEADER_CANDIDATES = {
    "month": ["月份"],
    "date": ["日期"],
    "customer": ["客戶名稱", "客戶"],
    "company": ["公司"],
    "document_number": ["出通單號", "出貨單號", "單號"],
    "shipment_type": ["出口/國內", "出口／國內", "出口或國內"],
    "report_type": ["報告類型(1紙本/2電子)", "報告類型"],
    "quantity": ["數量"],
    "box_count": ["箱數", "箱量", "總箱數"],
    "merged_box": ["併箱", "併箱代號", "併箱號"],
    "transport": ["運送方式", "運輸方式", "空海運", "運送"],
    "created_at": ["登錄時間", "登錄日期", "建檔時間", "建立時間", "登錄時間戳"],
    "deleted": ["刪除註記"],   # 軟刪除標記欄(可為空=未刪除)
}


@dataclass
class ParsedRow:
    """iter_parsed_rows 的單列結果：解析後紀錄＋是否軟刪除＋原始儲存格值。"""
    record: OQCRecord
    deleted: bool = False
    raw: dict = dc_field(default_factory=dict)


class ExcelService:
    """唯讀：載入 OQC 紀錄表 Excel 並解析紀錄。"""

    def __init__(self, file_path: str, sheet_name: str | None = None):
        self.file_path = file_path
        self.sheet_name = sheet_name
        self.workbook: openpyxl.Workbook | None = None
        self.worksheet = None
        self.column_map: dict[str, int] = {}
        self.ambiguous_columns: dict[str, list[str]] = {}   # 欄位 → 都像它的表頭
        self.header_row = 1

    # ------------------------------------------------------------------ #
    # 載入
    # ------------------------------------------------------------------ #
    def load(self, sheet_name: str | None = None):
        if not os.path.exists(self.file_path):
            raise FileNotFoundError(f"找不到 Excel 檔：{self.file_path}")
        if self.workbook is not None:
            self.close()
        if sheet_name:
            self.sheet_name = sheet_name
        self.workbook = openpyxl.load_workbook(self.file_path, data_only=False)
        if not self.sheet_name or self.sheet_name not in self.workbook.sheetnames:
            ws = self.workbook.worksheets[0]
            self.sheet_name = ws.title
        else:
            ws = self.workbook[self.sheet_name]
        self.worksheet = ws
        self.header_row = self._find_header_row()
        self._locate_columns()

    @staticmethod
    def parse_month_cell(value) -> int:
        """解析月份儲存格（支援 int、整數型 float 如 9.0、與對應字串）；無效回 0。"""
        if value is None or isinstance(value, bool):
            return 0
        if isinstance(value, int):
            return value if 1 <= value <= 12 else (value if value > 0 else 0)
        if isinstance(value, float):
            if value.is_integer() and value > 0:
                return int(value)
            return 0
        s = str(value).strip()
        if not s:
            return 0
        try:
            v = int(s)
            return v if v > 0 else 0
        except ValueError:
            try:
                f = float(s)
                if f.is_integer() and f > 0:
                    return int(f)
            except ValueError:
                pass
            return 0

    @staticmethod
    def _match_field(val: str) -> str | None:
        """表頭文字 → 欄位名稱(與 _locate_columns 共用 FIELD_HEADER_CANDIDATES)。"""
        for field, cands in FIELD_HEADER_CANDIDATES.items():
            for cand in cands:
                if val == cand or val.startswith(cand):
                    return field
        return None

    def _find_header_row(self):
        """找表頭列(前 12 列)：須同時對到日期或月份、客戶、公司、單號欄。

        v1.10.5：改用 FIELD_HEADER_CANDIDATES 判斷(先前硬寫「出通單號」，
        單號欄寫「出貨單號」「單號」時找不到表頭，會讀成 0 筆)。
        """
        ws = self.worksheet
        if ws is None:
            return 1
        for r in range(1, min(ws.max_row, 12) + 1):
            fields = set()
            for c in range(1, min(ws.max_column, 20) + 1):
                val = str(ws.cell(row=r, column=c).value or "").strip()
                if val:
                    f = self._match_field(val)
                    if f:
                        fields.add(f)
            if fields & {"date", "month"} and \
                    {"customer", "company", "document_number"} <= fields:
                return r
        return 1

    def has_data_below_header(self) -> bool:
        """表頭以下是否還有任何非空白儲存格(用來分辨「空表」與「讀錯欄位」)。"""
        ws = self.worksheet
        if ws is None:
            return False
        for row in ws.iter_rows(min_row=self.header_row + 1, values_only=True):
            if any(v is not None and str(v).strip() for v in row):
                return True
        return False

    def missing_required_columns(self) -> list[str]:
        """匯入必要欄位中沒有對應到的(回傳中文表頭名稱)。"""
        need = {"date": "日期", "customer": "客戶名稱", "company": "公司",
                "document_number": "出通單號"}
        return [name for key, name in need.items() if key not in self.column_map]

    def _locate_columns(self):
        ws = self.worksheet
        if ws is None:
            return
        headers: dict[int, str] = {}
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=self.header_row, column=c)
            if not cell.value:
                continue        # 空欄(含「反白複製出來但沒有值」的假欄位)
            val = str(cell.value).strip()
            if val:
                headers[c] = val
        # v1.10.8：先找「名稱完全相同」的欄位，再用「開頭相同」補沒找到的欄位。
        # 先前只要開頭相同就先到先贏，「公司備註」排在「公司」前面時會對錯欄。
        found: dict[str, int] = {}
        for c, val in headers.items():
            for field, cands in FIELD_HEADER_CANDIDATES.items():
                if field not in found and val in cands:
                    found[field] = c
                    break
        used = set(found.values())
        self.ambiguous_columns = {}
        for field, cands in FIELD_HEADER_CANDIDATES.items():
            if field in found:
                continue
            hits = [c for c, val in headers.items() if c not in used
                    and any(val.startswith(cand) for cand in cands)]
            if len(hits) == 1:
                found[field] = hits[0]
                used.add(hits[0])
            elif len(hits) > 1:      # 無法判斷是哪一欄 → 不猜，留給匯入時說明並停止
                self.ambiguous_columns[field] = [headers[c] for c in hits]
        self.column_map = found
        # 欄位對應屬「正常操作不需要」的診斷細節 → DEBUG，
        # 讓 INFO 只保留 startup / 寫入 / 刪除 / 備份 / 錯誤等真正有用的訊息。
        log.debug("工作表 [%s] 欄位對應: %s", self.sheet_name, found)
    # ------------------------------------------------------------------ #
    # 讀取
    # ------------------------------------------------------------------ #
    def read_all(self) -> list[OQCRecord]:
        return [row.record for row in self.iter_parsed_rows()
                if not row.deleted]

    def iter_parsed_rows(self, include_deleted: bool = False):
        """逐列解析工作表(read_all 與 DB 匯入共用同一套解析規則)。

        回傳 ParsedRow 清單；include_deleted=False 時不含軟刪除列。
        軟刪除列也會照同一規則解析(日期/月份沿用)，供匯入保留刪除狀態。
        ParsedRow.raw 保留原始儲存格值(月份/日期/報告類型/刪除註記/數量/箱數)，供匯入標記。
        """
        ws = self.worksheet
        if ws is None:
            raise RuntimeError("尚未載入 Excel")
        cmap = self.column_map
        records: list[ParsedRow] = []
        last_month = 0
        last_date = None
        start = self.header_row + 1

        c_month = cmap.get("month")
        c_date = cmap.get("date")
        c_cust = cmap.get("customer")
        c_comp = cmap.get("company")
        c_doc = cmap.get("document_number")
        c_ship = cmap.get("shipment_type")
        c_rep = cmap.get("report_type")
        c_qty = cmap.get("quantity")
        c_box = cmap.get("box_count")
        c_mbox = cmap.get("merged_box")
        c_transport = cmap.get("transport")
        c_created = cmap.get("created_at")
        c_del = cmap.get("deleted")

        for r in range(start, ws.max_row + 1):
            # 修正(2026/10)：先前遇到軟刪除列直接 continue，導致其日期/月份
            # 未更新 last_*，其後空白列會沿用到「刪除列之前」的值。改為先算
            # 出日期/月份並更新 last_*，最後才決定是否跳過(不輸出)。
            mark_raw = ws.cell(row=r, column=c_del).value if c_del else None
            mark_str = str(mark_raw).strip() if mark_raw is not None else ""
            is_deleted = mark_str == "DEL" or mark_str.startswith("DEL:")
            cells = {
                "date": ws.cell(row=r, column=c_date).value if c_date else None,
                "customer": ws.cell(row=r, column=c_cust).value if c_cust else None,
                "company": ws.cell(row=r, column=c_comp).value if c_comp else None,
                "doc": ws.cell(row=r, column=c_doc).value if c_doc else None,
                "ship": ws.cell(row=r, column=c_ship).value if c_ship else None,
            }
            if all(v is None or str(v).strip() == "" for v in cells.values()):
                continue

            # -- 日期 (支援 datetime / date / 序列數 / 字串) --
            date_val = cells["date"]
            parsed = helpers.excel_date_to_datetime(date_val) if date_val is not None else None
            if parsed is None and isinstance(date_val, str):
                parsed = helpers.parse_date_string(date_val)

            # -- 月份 --
            month_raw = ws.cell(row=r, column=c_month).value if c_month else None
            month_int = self.parse_month_cell(month_raw)

            # 記憶體中沿用前一個有效月份/日期（§25）
            eff_date = parsed if parsed is not None else last_date
            eff_month = month_int if month_int else last_month
            if eff_date is not None:
                last_date = eff_date
            if eff_month:
                last_month = eff_month
            if eff_date is not None and not month_int and last_month == 0:
                eff_month = eff_date.month
                last_month = eff_month

            if is_deleted and not include_deleted:
                continue  # 軟刪除列：資料保留但不輸出(已更新 last_* 供後續沿用)

            company = str(cells["company"] or "").strip()

            rec = OQCRecord(
                month=eff_month,
                date=eff_date,
                customer=str(cells["customer"] or "").strip(),
                company=company,
                document_number=str(cells["doc"] or "").strip(),
                shipment_type=str(cells["ship"] or "").strip(),
                report_type="",
                excel_row=r,
                record_id=r,          # Excel 實作：紀錄編號 = 列號
                legacy_company=company,
            )
            rep = ws.cell(row=r, column=c_rep).value if c_rep else None
            if c_rep:
                rec.report_type = helpers.report_value_to_text(rep)
            qty_raw = ws.cell(row=r, column=c_qty).value if c_qty else None
            box_raw = ws.cell(row=r, column=c_box).value if c_box else None
            # 公式儲存格(以「=」開頭的文字)不從公式裡抓數字(v1.10.7)：
            # 例「=B5*2」先前會被讀成 5；改以 0 匯入並由匯入標記為無法解析。
            if c_qty:
                rec.quantity = (0 if helpers.is_formula_text(qty_raw)
                                else helpers.to_int_number(qty_raw))
            if c_box:
                rec.box_count = (0 if helpers.is_formula_text(box_raw)
                                 else helpers.to_int_number(box_raw))
            if c_mbox:
                raw_mbox = ws.cell(row=r, column=c_mbox).value
                rec.merged_box = ("" if raw_mbox in (None, "")
                                  else str(raw_mbox).strip())
            if c_transport:
                raw_tr = ws.cell(row=r, column=c_transport).value
                rec.transport = ("" if raw_tr in (None, "")
                                 else str(raw_tr).strip().upper())
            if c_created:
                raw_created = ws.cell(row=r, column=c_created).value
                if raw_created not in (None, ""):
                    if isinstance(raw_created, (datetime, date)):
                        rec.created_at = raw_created
                    else:
                        text = str(raw_created).strip()
                        rec.created_at_text = text
                        rec.created_at = helpers.parse_datetime_string(text)
            records.append(ParsedRow(
                record=rec, deleted=is_deleted,
                raw={"month": month_raw, "date": date_val, "report_type": rep,
                     "deleted_mark": mark_raw, "quantity": qty_raw,
                     "box_count": box_raw}))
        return records

    def close(self):
        try:
            if self.workbook:
                self.workbook.close()
        except Exception:
            pass

