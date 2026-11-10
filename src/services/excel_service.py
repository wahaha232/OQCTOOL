"""
ExcelService
============
唯一正式資料來源 = 指定的 Excel 檔案(提示詞 §2/§3/§19-28/§49/§51)。

負責：
  - 定位/載入 workBook 與目標工作表(依實際 header 對應欄位，不硬編欄位 A~G)
  - 讀取所有紀錄，並對「空白月份/日期」於記憶體中向前沿用(§25)，不改寫歷史空白格
  - 依實際 header 名稱自動對應欄位
  - 新增/修改/刪除：確認未鎖定→備份→改動→儲存後重新讀取(§49)
  - 複製前一列格式(Font/Fill/Border/Alignment/Number)避免錯亂(§27)

注意：不把任何其他 DB/JSON/CSV 當正式資料源，一切以 Excel 為準。
"""
from __future__ import annotations

import os
from dataclasses import dataclass
from dataclasses import field as dc_field
from datetime import date, datetime

import openpyxl

from src.models.oqc_record import OQCRecord
from src.services.backup_service import BackupService
from src.services.storage_errors import (BackupFailedError,  # noqa: F401 (舊匯入路徑相容)
                                         RecordConflictError, StorageError,
                                         StorageLockedError)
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
FIELD_ORDER = ["month", "date", "customer", "company",
               "document_number", "shipment_type", "report_type",
               "quantity", "box_count", "merged_box", "transport", "created_at"]

# 可由程式自動補建的欄位(表頭名稱 → 顯示寬度)；順序即補欄的先後。
# 只會補在「刪除註記」欄之前、其他欄之後，不動既有欄位位置。
AUTO_ADDABLE_COLUMNS = [("數量", 12), ("箱數", 12)]

# 「登錄時間」(2026/10 新增)：記錄「按下儲存的那一刻」。
# 與數量／箱數不同，這一欄**不會自動補建**到 Excel；
# 使用者若要在 Excel 看到，可在［設定］勾選建立(見 ensure_created_at_column)。
CREATED_AT_HEADER = "登錄時間"
MERGED_BOX_HEADER = "併箱"           # 併箱代號(2026/10)；同代號+同客戶=同一箱
TRANSPORT_HEADER = "運送方式"         # 出口運送方式(2026/10)：AIR / BOAT
CREATED_AT_WIDTH = 21
CREATED_AT_NUMBER_FORMAT = "yyyy/mm/dd hh:mm:ss"


class ExcelLockedError(StorageLockedError):
    """檔案被 Excel 或其他程式鎖定時拋出。"""


class RecordRowMismatchError(RecordConflictError):
    """快取列號與 Excel 現況不符、且無法安全重新定位時拋出。

    情境：畫面讀取後，使用者(或他人)在 Excel 手動插列/排序/刪列，
    使得 OQCRecord.excel_row 指向的已不是同一筆資料。
    此時**絕不直接寫入**，以免靜默改錯列。
    """

    title = "資料已變動"


class ExcelSourceChangedError(RecordConflictError):
    """Excel 自上回載入後已被其他程式修改時拋出（R3）。

    情境：載入 workbook 後到按下儲存之間，另一個人/程式存了同一個檔案。
    若仍以記憶體中的舊內容整檔寫回，會蓋掉對方的修改。
    此時**絕不覆蓋**，要求使用者重新載入後再操作。
    """

    title = "Excel 已被修改"


class MissingColumnError(StorageError):
    """工作表缺少寫入必要的欄位時拋出（避免靜默只寫部分欄位）。"""


@dataclass
class ParsedRow:
    """iter_parsed_rows 的單列結果：解析後紀錄＋是否軟刪除＋原始儲存格值。"""
    record: OQCRecord
    deleted: bool = False
    raw: dict = dc_field(default_factory=dict)


class ExcelService:
    def __init__(self, file_path: str, sheet_name: str | None = None):
        self.file_path = file_path
        self.sheet_name = sheet_name
        self.workbook: openpyxl.Workbook | None = None
        self.worksheet = None
        self.column_map: dict[str, int] = {}
        self.header_row = 1
        # 載入當下的檔案 mtime（R3）：寫入前比對，避免用過期內容覆蓋
        # 其他程式在這段期間對 Excel 所做的修改。
        self.loaded_mtime: float | None = None

    # ------------------------------------------------------------------ #
    # 鎖定偵測 / 存在性
    # ------------------------------------------------------------------ #
    @staticmethod
    def is_file_locked(path: str) -> bool:
        if not os.path.exists(path):
            return False
        try:
            with open(path, "r+b"):
                pass
            return False
        except OSError:
            return True

    def ensure_writable(self):
        if not os.path.exists(self.file_path):
            raise ExcelLockedError(
                f"找不到 Excel 檔：{os.path.basename(self.file_path)}。\n"
                "請在［設定］選擇正確的 Excel 檔案。")
        if self.is_file_locked(self.file_path):
            raise ExcelLockedError(
                f"無法寫入 Excel：{os.path.basename(self.file_path)} "
                "可能正在 Microsoft Excel 中開啟。\n請關閉 Excel 後再重新儲存。")
        self.ensure_source_unchanged()

    def ensure_source_unchanged(self):
        """R3：寫入前確認 Excel 自上回載入後未被其他程式修改。

        workbook 是載入當下的快照，之後才寫回檔案；若這段期間 Excel 已被
        別人存檔，直接覆寫會蓋掉對方剛完成、而我們記憶體裡沒有的修改
        （ensure_writable 只檢查檔案是否被鎖定，檢查不出內容已改變）。
        因此在實際寫檔前用 mtime 比對，一旦不符就中止，交由使用者重新載入。
        """
        if self.workbook is None or not os.path.exists(self.file_path):
            return                           # 尚未載入(無基準可比較)
        if self.loaded_mtime is None:
            # 已載入卻無法取得基準 mtime(例如載入期間被外部改寫) → 不放行，
            # 避免用不明狀態覆蓋他人修改。
            raise ExcelSourceChangedError(
                "無法確認 Excel 自上回載入後未被修改（缺少基準時間）。\n"
                "為避免覆蓋他人的修改，已中止本次寫入，請重新載入後再操作。")
        try:
            current = os.path.getmtime(self.file_path)
        except OSError:                      # pragma: no cover - 防禦性
            return
        if current == self.loaded_mtime:
            return
        mtime_text = datetime.fromtimestamp
        raise ExcelSourceChangedError(
            f"Excel 檔在操作期間已被其他程式修改：\n{self.file_path}\n\n"
            f"　載入時間：{mtime_text(self.loaded_mtime):%Y/%m/%d %H:%M:%S}\n"
            f"　目前時間：{mtime_text(current):%Y/%m/%d %H:%M:%S}\n\n"
            "為避免覆蓋他人的修改，已中止本次寫入。\n"
            "請重新載入資料後再操作。")

    def _prepare_write(self):
        """所有寫入 Excel 前的統一前置檢查（鎖定 + 必要欄位 + 外部修改）。"""
        if self.worksheet is None:
            raise RuntimeError("尚未載入 Excel")
        missing = self.required_missing()
        if missing:
            # 修正(2026/10)：缺必要欄位時先前仍會寫入(只寫有的欄位並回報成功)，
            # 可能覆蓋錯列；改為明確中止並列出缺少欄位。
            raise MissingColumnError(
                "工作表缺少必要欄位：" + "、".join(missing)
                + "；為避免寫入錯誤，已中止本次操作。")
        self.ensure_writable()

    def _backup_or_abort(self):
        """寫入前備份；備份失敗(None)一律中止，不讓「以為有備份、實際沒有」。"""
        if BackupService(self.file_path).create_backup() is None:
            raise BackupFailedError(
                "無法建立備份（備份目錄可能不可寫或空間不足），"
                "為避免無法還原，已中止本次寫入。")

    # ------------------------------------------------------------------ #
    # 載入
    # ------------------------------------------------------------------ #
    def load(self, sheet_name: str | None = None):
        if not os.path.exists(self.file_path):
            raise FileNotFoundError(f"找不到 Excel 檔：{self.file_path}")
        if sheet_name:
            self.sheet_name = sheet_name
        # R3：先記錄載入前的檔案時間，載入完成後再取一次；兩者相同才代表
        # 這份 workbook 確實反映目前磁碟內容（載入期間若有外部寫入，
        # 內容可能不完整，開頭就不放行寫入）。
        mtime_before = os.path.getmtime(self.file_path)
        self.workbook = openpyxl.load_workbook(self.file_path, data_only=False)
        mtime_after = os.path.getmtime(self.file_path)
        self.loaded_mtime = mtime_after if mtime_after == mtime_before else None
        if not self.sheet_name or self.sheet_name not in self.workbook.sheetnames:
            ws = self.workbook.worksheets[0]
            self.sheet_name = ws.title
        else:
            ws = self.workbook[self.sheet_name]
        self.worksheet = ws
        self.header_row = self._find_header_row()
        self._locate_columns()

    def sheet_names(self) -> list[str]:
        if self.workbook is None:
            self.load()
        return list(self.workbook.sheetnames)

    def _find_header_row(self):
        ws = self.worksheet
        if ws is None:
            return 1
        for r in range(1, min(ws.max_row, 12) + 1):
            rowvals = [str(ws.cell(row=r, column=c).value or "").strip()
                       for c in range(1, min(ws.max_column, 15) + 1)]
            joined = "|".join(rowvals)
            if ("月份" in joined or "日期" in joined) and \
               ("客戶" in joined and "公司" in joined and "出通單號" in joined):
                return r
        return 1

    def _locate_columns(self):
        ws = self.worksheet
        if ws is None:
            return
        found: dict[str, int] = {}
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=self.header_row, column=c)
            if not cell.value:
                continue        # 空欄(含「反白複製出來但沒有值」的假欄位)
            val = str(cell.value).strip()
            if not val:
                continue
            for field, cands in FIELD_HEADER_CANDIDATES.items():
                if field in found:
                    continue
                for cand in cands:
                    if val == cand or val.startswith(cand):
                        found[field] = c
                        break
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
            is_deleted = mark_raw is not None and str(mark_raw).strip().startswith("DEL:")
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
            month_int = 0
            if month_raw not in (None, ""):
                try:
                    month_int = int(str(month_raw).strip())
                except (TypeError, ValueError):
                    month_int = 0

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
            if c_qty:
                rec.quantity = helpers.to_int_number(qty_raw)
            if c_box:
                rec.box_count = helpers.to_int_number(box_raw)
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

    def all_document_numbers(self) -> list[str]:
        """只掃「出通單號」欄取得全部單號（略過軟刪除列）。

        修正(2026/10)：先前走 read_all() 解析整表所有欄位，只是為了取得單號
        （供重複檢查），在大表上是明顯的額外成本；改為只讀單一欄位。
        """
        ws = self.worksheet
        col = self.column_map.get("document_number")
        if ws is None or not col:
            return []
        out: list[str] = []
        for r in range(self.header_row + 1, ws.max_row + 1):
            if self._is_row_deleted(r):
                continue
            v = ws.cell(row=r, column=col).value
            if v is not None and str(v).strip() != "":
                out.append(str(v).strip())
        return out

    def all_customers(self) -> list[str]:
        seen: list[str] = []
        for r in self.read_all():
            if r.customer and r.customer not in seen:
                seen.append(r.customer)
        return seen

    def find_by_document(self, doc: str) -> OQCRecord | None:
        target = helpers.clean_text(doc, upper=True)
        for r in self.read_all():
            if helpers.clean_text(r.document_number, upper=True) == target:
                return r
        return None
    # ------------------------------------------------------------------ #
    # 自動補欄(數量／箱數) — 需求 5：讓正式 Excel 自動長出這兩個欄位
    # ------------------------------------------------------------------ #
    def _insert_column_before(self, col: int) -> int:
        """在 col 這一欄「前面」插入一整欄(儲存格右移)。

        注意：openpyxl 的 insert_cols 會右移儲存格(含其樣式)，但**不會**可靠地
        搬移欄寬、合併儲存格、公式參照或自動篩選範圍；因此補欄後另以
        _style_header_like() 補表頭樣式、並明確設定欄寬(見 ensure_created_at_column)。

        回傳「要寫表頭的欄號」。插入後會重新對應欄位，讓 column_map 指向位移後
        的正確欄號；若 col 已在最右側(無從插起)，直接回傳右邊第一格空欄。
        """
        ws = self.worksheet
        if col <= ws.max_column:
            ws.insert_cols(col)
            for fld, c in list(self.column_map.items()):
                if c >= col:
                    self.column_map[fld] = c + 1
        return col

    def _style_header_like(self, col: int) -> None:
        """把表頭儲存格樣式比照左鄰欄(字型/對齊/填滿/框線)，維持表格外觀。"""
        ws = self.worksheet
        if col <= 1:
            return
        src = ws.cell(row=self.header_row, column=col - 1)
        if not getattr(src, "has_style", False):
            return
        dst = ws.cell(row=self.header_row, column=col)
        try:
            dst.font = src.font.copy()
            dst.fill = src.fill.copy()
            dst.border = src.border.copy()
            dst.alignment = src.alignment.copy()
        except Exception as exc:              # pragma: no cover
            log.warning("複製表頭樣式失敗(欄 %d): %s", col, exc)

    def required_missing(self) -> list[str]:
        """缺少的「寫入必要欄位」中文名稱（定位/身分/探測列所必需）。"""
        need = {"document_number": "出通單號", "date": "日期", "customer": "客戶名稱"}
        return [label for fld, label in need.items() if fld not in self.column_map]

    def missing_columns(self) -> list[str]:
        """回傳「尚未對應到」的可自動補欄位中文表頭(數量／箱數)。"""
        need = []
        for header, _width in AUTO_ADDABLE_COLUMNS:
            fld = self._field_of_header(header)
            if fld and not self.column_map.get(fld):
                need.append(header)
        return need

    def has_created_at_column(self) -> bool:
        """Excel 是否已有「登錄時間」欄(舊檔通常沒有)。"""
        return bool(self.column_map.get("created_at"))

    def missing_all_columns(self) -> list[str]:
        """「一鍵補欄」涵蓋且尚未存在的欄位中文表頭。

        2026/10：一鍵補欄擴大為 數量／箱數／登錄時間／併箱／運送方式。
        """
        need = [("quantity", "數量"), ("box_count", "箱數"),
                ("created_at", CREATED_AT_HEADER),
                ("merged_box", MERGED_BOX_HEADER),
                ("transport", TRANSPORT_HEADER)]
        return [label for fld, label in need if fld not in self.column_map]

    @staticmethod
    def _field_of_header(header: str) -> str | None:
        for fld, cands in FIELD_HEADER_CANDIDATES.items():
            if header in cands:
                return fld
        return None

    def _refresh_column_map_from_sheet(self) -> None:
        """依工作表目前的表頭重新對應欄位(插入欄後欄號會位移，需重新定位)。"""
        self._locate_columns()

    def ensure_optional_columns(self) -> list[str]:
        """確保「數量」「箱數」欄存在；缺少就自動補在「刪除註記」左側。

        回傳實際新增的表頭名稱清單(已存在則為空)。
        只調整表頭、完全不動既有資料；寫檔前會自動備份。
        若 Excel 正被鎖定，會丟出 ExcelLockedError 交由呼叫端提示。
        """
        ws = self.worksheet
        if ws is None:
            raise RuntimeError("尚未載入 Excel")
        added: list[str] = []
        for header, width in AUTO_ADDABLE_COLUMNS:
            fld = self._field_of_header(header)
            if not fld or self.column_map.get(fld):
                continue
            # 每次都重新定位：前一次插入欄已讓所有欄號位移。
            self._refresh_column_map_from_sheet()
            col = self.column_map.get("deleted") or (ws.max_column + 1)
            col = self._insert_column_before(col)
            ws.cell(row=self.header_row, column=col).value = header
            self._style_header_like(col)
            try:
                ws.column_dimensions[
                    openpyxl.utils.get_column_letter(col)].width = width
            except Exception:                 # pragma: no cover - 寬度非必要
                pass
            self.column_map[fld] = col
            added.append(header)
        if added:
            self._refresh_column_map_from_sheet()
        return added

    def ensure_save_columns(self) -> list[str]:
        """儲存前確保「數量」「箱數」「登錄時間」欄都存在。

        與 ensure_optional_columns() 的差異：
          - ensure_optional_columns() 只處理 AUTO_ADDABLE_COLUMNS(數量／箱數)，
            供［設定］頁的「一鍵補欄」沿用，行為完全不變。
          - 本方法在其後追加「登錄時間」欄，讓**一般儲存流程**也能自動長出
            這一欄；否則 Excel 沒有此欄時，_write_record_at() 會靜默跳過
            不寫入，使用者會覺得「儲存時沒有出現登錄時間」。

        回傳實際新增的表頭清單；兩個階段都不新增時為 []。
        只調整表頭、完全不動既有資料(沿用同一套插入與樣式複製邏輯)。
        """
        added = self.ensure_optional_columns()
        # 「登錄時間」不放在 AUTO_ADDABLE_COLUMNS，避免［設定］頁的補欄
        # 說明文字與既有測試語意(僅數量/箱數)被改變。
        if not self.column_map.get("created_at") \
                and self.ensure_created_at_column():
            added.append(CREATED_AT_HEADER)
        # 「併箱」欄(2026/10)：與登錄時間同樣只在此自動補，不納入設定頁一鍵補欄。
        if not self.column_map.get("merged_box") \
                and self.ensure_merged_box_column():
            added.append(MERGED_BOX_HEADER)
        # 「運送方式」欄(2026/10，僅出口用)。
        if not self.column_map.get("transport") \
                and self.ensure_transport_column():
            added.append(TRANSPORT_HEADER)
        return added

    def ensure_merged_box_column(self) -> int | None:
        """確保「併箱」欄存在；缺欄則補在「刪除註記」左側(或最右)。

        回傳新增的欄號；已存在或無法建立回 None。
        只動表頭與欄寬，完全不影響既有資料。
        """
        ws = self.worksheet
        if ws is None:
            raise RuntimeError("尚未載入 Excel")
        if self.column_map.get("merged_box"):
            return None
        col = self.column_map.get("deleted") or (ws.max_column + 1)
        col = self._insert_column_before(col)
        ws.cell(row=self.header_row, column=col).value = MERGED_BOX_HEADER
        self._style_header_like(col)
        try:
            ws.column_dimensions[
                openpyxl.utils.get_column_letter(col)].width = 10
        except Exception:                     # pragma: no cover - 寬度非必要
            pass
        self._refresh_column_map_from_sheet()
        return col

    def ensure_transport_column(self) -> int | None:
        """確保「運送方式」欄存在；缺欄則補在「刪除註記」左側(或最右)。

        回傳新增的欄號；已存在或無法建立回 None。只動表頭與欄寬。
        """
        ws = self.worksheet
        if ws is None:
            raise RuntimeError("尚未載入 Excel")
        if self.column_map.get("transport"):
            return None
        col = self.column_map.get("deleted") or (ws.max_column + 1)
        col = self._insert_column_before(col)
        ws.cell(row=self.header_row, column=col).value = TRANSPORT_HEADER
        self._style_header_like(col)
        try:
            ws.column_dimensions[
                openpyxl.utils.get_column_letter(col)].width = 10
        except Exception:                     # pragma: no cover - 寬度非必要
            pass
        self._refresh_column_map_from_sheet()
        return col

    def ensure_optional_columns_in_file(self, backup: bool = True) -> list[str]:
        """讀取檔案 → 缺欄則補上 → 存回。供［設定］頁一鍵補欄使用。

        回傳新增的表頭清單；檔案不存在或無法開啟會直接往外拋。
        """
        if not os.path.exists(self.file_path):
            raise FileNotFoundError(f"找不到 Excel 檔：{self.file_path}")
        self.ensure_writable()
        self.load()
        if not self.missing_columns():
            self.close()
            return []
        if backup:
            self._backup_or_abort()
        added = self.ensure_optional_columns()
        if added:
            self._store()
            log.debug("已在工作表 [%s] 自動補欄: %s",
                      self.sheet_name, "、".join(added))
        self.close()
        return added

    def ensure_save_columns_in_file(self, backup: bool = True) -> list[str]:
        """讀檔 → 補上「儲存流程」會用到的所有欄位(數量/箱數/登錄時間/併箱/運送方式)
        → 存回。供［設定］頁「一鍵補欄」使用。

        與 ensure_optional_columns_in_file() 的差異：後者只補 AUTO_ADDABLE_COLUMNS
        (數量/箱數)；本方法等同「儲存一筆」時會自動長出的欄位，讓使用者不必先存一筆。
        回傳新增的表頭清單；檔案不存在或無法開啟會直接往外拋。
        """
        if not os.path.exists(self.file_path):
            raise FileNotFoundError(f"找不到 Excel 檔：{self.file_path}")
        self.ensure_writable()
        self.load()
        if not self.missing_all_columns():
            self.close()
            return []
        if backup:
            self._backup_or_abort()
        added = self.ensure_save_columns()
        if added:
            self._store()
            log.debug("已在工作表 [%s] 一鍵補欄: %s",
                      self.sheet_name, "、".join(added))
        self.close()
        return added

    def ensure_created_at_column(self) -> int | None:
        """確保「登錄時間」欄存在；缺欄則補在「刪除註記」左側(或最右)。

        回傳新增的欄號；已存在或無法建立回 None。
        只動表頭與欄寬，完全不影響既有資料；呼叫端負責備份與存檔。
        """
        ws = self.worksheet
        if ws is None:
            raise RuntimeError("尚未載入 Excel")
        if self.column_map.get("created_at"):
            return None
        col = self.column_map.get("deleted") or (ws.max_column + 1)
        col = self._insert_column_before(col)
        ws.cell(row=self.header_row, column=col).value = CREATED_AT_HEADER
        self._style_header_like(col)
        try:
            ws.column_dimensions[
                openpyxl.utils.get_column_letter(col)].width = CREATED_AT_WIDTH
        except Exception:                     # pragma: no cover - 寬度非必要
            pass
        self._refresh_column_map_from_sheet()
        return col

    def ensure_created_at_column_in_file(self, backup: bool = True
                                         ) -> list[str]:
        """讀取檔案 → 缺「登錄時間」欄就補上 → 存回。

        供［設定］頁「建立登錄時間欄」使用；回傳新增的表頭清單。
        """
        if not os.path.exists(self.file_path):
            raise FileNotFoundError(f"找不到 Excel 檔：{self.file_path}")
        self.ensure_writable()
        self.load()
        if self.has_created_at_column():
            self.close()
            return []
        if backup:
            self._backup_or_abort()
        col = self.ensure_created_at_column()
        added = [CREATED_AT_HEADER] if col else []
        if added:
            self._store()
            log.debug("已在工作表 [%s] 補上「%s」欄(第 %d 欄)",
                      self.sheet_name, CREATED_AT_HEADER, col)
        self.close()
        return added

    # ------------------------------------------------------------------ #
    # 寫入位置
    # ------------------------------------------------------------------ #
    def _next_write_row(self) -> int:
        ws = self.worksheet
        cmap = self.column_map
        probe_cols = [cmap.get("document_number"), cmap.get("customer"),
                      cmap.get("date")]
        probe_cols = [c for c in probe_cols if c]
        last_row = self.header_row
        for r in range(ws.max_row, self.header_row, -1):
            for c in probe_cols:
                v = ws.cell(row=r, column=c).value
                if v is not None and str(v).strip() != "":
                    last_row = r
                    break
            if last_row > self.header_row:
                break
        return last_row + 1

    # ------------------------------------------------------------------ #
    # 寫入前定位驗證（防止 Excel 被外部插列/排序後「改錯列」）
    # ------------------------------------------------------------------ #
    def _is_row_deleted(self, row: int) -> bool:
        """該列是否為軟刪除列（刪除註記以 DEL: 開頭）。"""
        ws = self.worksheet
        col = self.column_map.get("deleted")
        if ws is None or not col:
            return False
        v = ws.cell(row=row, column=col).value
        return v is not None and str(v).strip().startswith("DEL:")

    def _doc_at_row(self, row: int) -> str:
        """讀取指定列目前的出通單號（該列已軟刪除則回空）。

        N-1(2026/10)：與 _rows_with_document 一致，軟刪除列不算有效單號，
        避免 resolve_row_for 在列位移時把更新寫進已刪除的舊列。
        """
        ws = self.worksheet
        col = self.column_map.get("document_number")
        if ws is None or not col or self._is_row_deleted(row):
            return ""
        return str(ws.cell(row=row, column=col).value or "").strip()

    def _rows_with_document(self, document_number: str) -> list[int]:
        """掃描工作表，回傳所有「出通單號 == document_number」且**未被軟刪除**
        的列號。

        修正(2026/10)：軟刪除列仍在工作表上，先前會被計入單號重複，造成
        「軟刪除後重打同單號再編輯」被誤判為多筆而中止；改為排除。
        """
        ws = self.worksheet
        col = self.column_map.get("document_number")
        target = helpers.clean_text(document_number, upper=True)
        if ws is None or not col or not target:
            return []
        hits: list[int] = []
        for r in range(self.header_row + 1, ws.max_row + 1):
            if self._is_row_deleted(r):
                continue
            raw = ws.cell(row=r, column=col).value
            if helpers.clean_text(str(raw or "").strip(), upper=True) == target:
                hits.append(r)
        return hits

    def resolve_row_for(self, excel_row: int | None,
                        document_number: str) -> int:
        """寫入前確認 excel_row 仍指向同一筆資料，回傳可安全寫入的列號。

        - 該列單號與 document_number 相同 → 直接用原列號。
        - 不同 → 依單號在整張表重新定位：
            找到「剛好一筆」→ 回傳該列號（列被插/刪/排序後仍能命中）。
            找不到、或出現多筆 → 丟出 RecordRowMismatchError，中止寫入。
        絕不在無法確認身分時寫入。
        """
        doc = (document_number or "").strip()
        if not doc:
            raise RecordRowMismatchError(
                "此筆紀錄沒有出通單號，無法在寫入前確認目標列，已中止操作。")

        if excel_row and self._doc_at_row(excel_row) == doc:
            return excel_row

        hits = self._rows_with_document(doc)
        if len(hits) == 1:
            if excel_row != hits[0]:
                log.warning("列號變動：單號 %s 由列 %s 重新定位至列 %d",
                            doc, excel_row, hits[0])
            return hits[0]
        if not hits:
            raise RecordRowMismatchError(
                f"在 Excel 中找不到出通單號「{doc}」的資料列。\n"
                "可能該筆已被他人刪除或修改；為避免寫錯資料，"
                "已中止本次操作。\n請重新整理後再試。")
        raise RecordRowMismatchError(
            f"Excel 中有多筆出通單號「{doc}」（列 {hits}），"
            "無法確定要修改哪一列。\n為避免寫錯資料，已中止本次操作。\n"
            "請先在 Excel 確認單號後再試。")

    # ------------------------------------------------------------------ #
    # 新增 / 修改 / 刪除(確認未鎖定→備份→寫入→儲存)
    # ------------------------------------------------------------------ #
    def add_record(self, record: OQCRecord, ensure_columns: bool = False) -> int:
        self._prepare_write()
        self._backup_or_abort()
        # #20：補欄改在「通過鎖定/必要欄位/mtime 檢查且已備份」之後才動記憶體，
        # 確保補欄前的原始檔已被備份，且檢查失敗時不會留下半改動的記憶體狀態。
        if ensure_columns:
            self.ensure_save_columns()
        # 登錄時間：新增時自動以「按下儲存的當下」記錄(呼叫端未帶才補)
        if record.created_at is None and not (record.created_at_text or "").strip():
            record.created_at = datetime.now()
        # 若該物件是由既有紀錄複製而來（同一次操作曾被 update_record 用過），
        # 會殘留原列手動輸入的 created_at_text；新增列必須寫入自己的時間，
        # 否則會沿用上一列的手動文字(Excel 端看起來就像沒記錄到)。
        if record.created_at_text and record.created_at:
            record.created_at_text = ""
        row = self._next_write_row()
        prev = max(self.header_row + 1, row - 1)
        self._write_record_at(record, row, copy_from=prev)
        self._store()
        log.info("新增列 %d: %s (公司=%s, 登錄=%s)", row, record.document_number,
                 record.company, helpers.format_created_at(record.created_at, "-"))
        return row

    def update_record(self, excel_row: int, record: OQCRecord,
                      expected_doc: str | None = None,
                      ensure_columns: bool = False) -> None:
        """更新既有列。

        expected_doc（R1 修正）：**編輯前的原始出通單號**，只用來確認
        excel_row 目前仍是同一筆。record.document_number 是使用者修改後的
        新單號，只負責寫入新值，不參與身分驗證——否則「把單號 A 改成 B」
        會因為原列單號仍是 A 而永遠被判定為列號不符。
        未帶 expected_doc 時退回用 record.document_number（相容舊呼叫）。
        """
        self._prepare_write()
        # 寫入前驗證：此列是否仍為同一筆(防止 Excel 被外部插列/排序後改錯列)
        identity_doc = expected_doc if expected_doc is not None \
            else record.document_number
        row = self.resolve_row_for(excel_row, identity_doc)
        self._backup_or_abort()
        # #20：補欄在備份後、寫入前處理(見 add_record 說明)。
        if ensure_columns:
            self.ensure_save_columns()
        self._write_record_at(record, row, copy_from=row)
        self._store()
        log.info("更新列 %d: %s (公司=%s, 登錄=%s)", row,
                 record.document_number, record.company,
                 helpers.format_created_at(record.created_at, "-"))

    def _deleted_col(self) -> int | None:
        """回傳「刪除註記」欄號；若尚未建欄則回 None。"""
        if self.worksheet is None:
            return None
        return self.column_map.get("deleted")

    def _ensure_delete_marker_col(self) -> int:
        """確保存在「刪除註記」欄；若缺則在 header 最右側補一欄並寫欄名。

        只新增最右側一格欄標題，完全不會動到既有資料欄的位置與版式。
        回傳欄號。
        """
        ws = self.worksheet
        existing = self._deleted_col()
        if existing:
            return existing
        col = ws.max_column + 1
        ws.cell(row=self.header_row, column=col).value = "刪除註記"
        if self.column_map.get("deleted") != col:
            self.column_map["deleted"] = col
        return col

    def soft_delete_record(self, excel_row: int,
                           document_number: str | None = None) -> None:
        """軟刪除：確認未鎖定→備份→在「刪除註記」欄該列標記 DEL:yyyy/mm/dd。

        資料列其餘欄位與版式完全保留；由 read_all 依標記自動排除該列。
        帶入 document_number 時，會先驗證該列仍為同一筆（見 resolve_row_for），
        避免 Excel 被外部插列/排序後標記到錯誤的列。
        """
        if self.worksheet is None:
            raise RuntimeError("尚未載入 Excel")
        self._prepare_write()
        row = excel_row
        if document_number is not None:
            row = self.resolve_row_for(excel_row, document_number)
        self._backup_or_abort()
        col = self._ensure_delete_marker_col()
        if col:
            stamp = datetime.now().strftime("%Y/%m/%d")
            self.worksheet.cell(row=row, column=col).value = f"DEL:{stamp}"
        self._store()
        log.info("軟刪除列 %d (標記 DEL:%s)", row, datetime.now().strftime("%Y/%m/%d"))

    def delete_record(self, excel_row: int,
                      document_number: str | None = None) -> None:
        """硬刪除(把已知欄位清為 None)。

        #26(2026/10)：新增 document_number 參數；帶入時先以 resolve_row_for
        確認該列仍為同一筆(與 soft_delete_record 一致)，避免 Excel 被外部插列/
        排序後清到錯誤的列。未帶時維持舊行為(相容既有呼叫/測試)。UI 目前一律
        走軟刪除，此方法僅保留作為內部/測試用途。
        """
        if self.worksheet is None:
            raise RuntimeError("尚未載入 Excel")
        self._prepare_write()
        row = excel_row
        if document_number is not None:
            row = self.resolve_row_for(excel_row, document_number)
        self._backup_or_abort()
        for fld in FIELD_ORDER:
            c = self.column_map.get(fld)
            if c:
                self.worksheet.cell(row=row, column=c).value = None
        self._store()
        log.info("刪除列 %d", row)

    @staticmethod
    def _pure_date(value) -> datetime | None:
        """把 datetime/date 標準化為「不含時分秒」的日期(datetime)，避免寫入 00:00:00。

        只回傳末段為 00:00:00 的 datetime；None/空值原樣回傳。
        """
        if value is None or isinstance(value, str) and not str(value).strip():
            return None
        if isinstance(value, datetime):
            return datetime(value.year, value.month, value.day)
        if isinstance(value, date):
            return datetime(value.year, value.month, value.day)
        # openpyxl 序列數／其他型別無法可靠轉型，直接放回 openpyxl 判斷
        return value

    # ------------------------------------------------------------------ #
    # 登錄時間
    # ------------------------------------------------------------------ #
    @staticmethod
    def _write_stamp(record: OQCRecord):
        """決定「登錄時間」欄要寫入的值。

        - 使用者手動編輯過(created_at_text 有值) → 原樣寫回文字，不覆蓋。
        - 否則寫回 created_at(由呼叫端保證有值；通常為按下儲存的當下時間)。
        """
        text = (record.created_at_text or "").strip()
        if text:
            return text
        return record.created_at

    def _write_record_at(self, record: OQCRecord, row: int, copy_from: int) -> None:
        ws = self.worksheet
        cmap = self.column_map
        if cmap.get("document_number"):
            ws.cell(row=row, column=cmap["document_number"]).value = record.document_number
        if cmap.get("customer"):
            ws.cell(row=row, column=cmap["customer"]).value = record.customer
        if cmap.get("company"):
            ws.cell(row=row, column=cmap["company"]).value = record.company
        if cmap.get("shipment_type"):
            ws.cell(row=row, column=cmap["shipment_type"]).value = record.shipment_type
        if cmap.get("report_type"):
            ws.cell(row=row, column=cmap["report_type"]).value = \
                helpers.report_text_to_cell_value(record.report_type)
        # 數量／箱數：Excel 無此欄時略過(相容舊格式)；0 視為未填(留白)
        if cmap.get("quantity"):
            ws.cell(row=row, column=cmap["quantity"]).value = \
                int(record.quantity or 0) or None
        if cmap.get("box_count"):
            ws.cell(row=row, column=cmap["box_count"]).value = \
                int(record.box_count or 0) or None
        # 併箱代號(2026/10)：空白＝不併箱；同代號+同客戶名稱視為同一箱
        if cmap.get("merged_box"):
            ws.cell(row=row, column=cmap["merged_box"]).value = \
                (str(record.merged_box).strip() or None)
        # 運送方式(2026/10，僅出口)：AIR / BOAT；國內或未填留白
        if cmap.get("transport"):
            tr = str(getattr(record, "transport", "") or "").strip().upper()
            ws.cell(row=row, column=cmap["transport"]).value = (tr or None)
        # 登錄時間：按下儲存的那一刻(含時分秒)，成為寫入時間戳；
        # Excel 無此欄時略過(相容舊格式)。
        if cmap.get("created_at"):
            ws.cell(row=row, column=cmap["created_at"]).value = \
                self._write_stamp(record)
        if cmap.get("date"):
            # 日期只紀錄 YYYY/MM/DD，不帶時間(00:00:00)。以純日期 datetime 寫入。
            ws.cell(row=row, column=cmap["date"]).value = self._pure_date(record.date)
        if cmap.get("month"):
            ws.cell(row=row, column=cmap["month"]).value = record.month
        self._copy_row_format(copy_from, row)
        # 經由前一列格式拷貝後，日期欄可能又帶上含時間的顯示格式；
        # 於最後強制設為「純日期」格式，避免出現如 2026/9/8 0:00 的時間尾巴。
        if cmap.get("date"):
            date_cell = ws.cell(row=row, column=cmap["date"])
            date_cell.value = self._pure_date(record.date)
            date_cell.number_format = "yyyy/mm/dd"
        if cmap.get("created_at"):
            # 格式拷貝可能把「日期」格式帶過來，這裡確定為含時分秒的格式；
            # 若該筆是手動輸入的文字，維持文字(不動)。
            stamp_cell = ws.cell(row=row, column=cmap["created_at"])
            if isinstance(stamp_cell.value, datetime):
                stamp_cell.number_format = CREATED_AT_NUMBER_FORMAT

    def _copy_row_format(self, src_row: int, dst_row: int) -> None:
        ws = self.worksheet
        if src_row <= 0 or dst_row <= 0 or src_row == dst_row:
            return
        try:
            for c in range(1, ws.max_column + 1):
                sc = ws.cell(row=src_row, column=c)
                if not getattr(sc, "has_style", False):
                    continue
                dc = ws.cell(row=dst_row, column=c)
                if sc.font is not None:
                    dc.font = sc.font.copy()
                if sc.fill is not None:
                    dc.fill = sc.fill.copy()
                if sc.border is not None:
                    dc.border = sc.border.copy()
                if sc.alignment is not None:
                    dc.alignment = sc.alignment.copy()
                if sc.number_format is not None:
                    dc.number_format = sc.number_format
        except Exception as exc:            # pragma: no cover
            log.warning("複製格式失敗(%d→%d): %s", src_row, dst_row, exc)

    def _store(self):
        # 寫入前「最後一次」確認檔案未被外部修改(#20 之後補欄改在檢查後才動記憶體，
        # 故在真正寫檔前再比對一次 mtime，確保整段操作期間都沒有被他人改寫)。
        self.ensure_source_unchanged()
        # 修正(2026/10)：改為原子寫入(寫同目錄暫存檔 → os.replace 覆蓋)，
        # 避免直接覆寫時若中斷(斷電/當機)造成正式 Excel 損毀。
        tmp = f"{self.file_path}.tmp"
        try:
            self.workbook.save(tmp)
            os.replace(tmp, self.file_path)
        except PermissionError as exc:
            self._cleanup_tmp(tmp)
            raise ExcelLockedError(
                f"無法寫入 Excel：{os.path.basename(self.file_path)} "
                "可能正在 Microsoft Excel 中開啟，請關閉後重試。") from exc
        except OSError:
            self._cleanup_tmp(tmp)
            raise
        # R3：這次寫入是「我們自己」造成的變更；寫完立即更新基準 mtime，
        # 否則同一份 workbook 後續的寫入會被誤判為外部修改而遭擋下。
        try:
            self.loaded_mtime = os.path.getmtime(self.file_path)
        except OSError:                      # pragma: no cover - 防禦性
            self.loaded_mtime = None

    @staticmethod
    def _cleanup_tmp(tmp: str) -> None:
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except OSError:                      # pragma: no cover - 防禦性
            pass

    def close(self):
        try:
            if self.workbook:
                self.workbook.close()
        except Exception:
            pass

