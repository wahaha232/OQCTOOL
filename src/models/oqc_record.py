"""
OQCRecord Model
===============
資料模型(提示詞 §45)。

欄位：month:int, date:datetime, customer:str, company:str,
      document_number:str, shipment_type:str, report_type:str,
      quantity:int, box_count:int

新增(2026/09)：quantity(數量)、box_count(箱數)
  - 供首頁統計與快速登打使用；舊 Excel 沒有對應欄位時匯入為 0。
  - 讀取時空白 → 0；寫入時 0 視為空白不留值。

新增(2026/10)：created_at(登錄時間)、created_at_text(原始文字)
  - 「登錄時間」= 使用者按下儲存的那一刻(datetime.now())。
  - created_at_text 保留使用者在編輯對話框手動輸入的原文(顯示優先)。
  - 舊 Excel 沒有對應欄位時匯入為 None(完全相容舊檔)。

注意：company 不由 UI 直接輸入，改由 CompanyDetector 依 document_number 產生。
本 Model 純粹為資料容器，不負責判別或儲存(儲存見 RecordRepository)。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime


@dataclass
class OQCRecord:
    month: int = 0                 # 數字月份，例如 9
    date: datetime | None = None   # 日期(含時分)
    customer: str = ""
    company: str = ""
    document_number: str = ""
    shipment_type: str = ""        # '出口' 或 '國內'
    report_type: str = ""          # 提示詞以文字儲存: '紙本'/'電子'/'紙本+電子'
    quantity: int = 0              # 數量(0=未填)
    box_count: int = 0             # 箱數(0=未填)
    merged_box: str = ""           # 併箱代號(2026/10)；同代號且同客戶名稱 = 同一箱
    transport: str = ""            # 運送方式(2026/10，僅出口)：'AIR'/'BOAT'/''
    created_at: datetime | None = None      # 登錄時間(程式自動記錄)
    created_at_text: str = ""               # 登錄時間原始文字(手動編輯時)

    # 內部輔助：excel_row = 從 Excel 匯入時的來源列號(匯入核對用)；
    # legacy_company = 原 company，供「編輯既有資料」比對用。
    excel_row: int | None = None
    legacy_company: str = field(default="", repr=False)
    # 紀錄編號(2026/11，DB 遷移)：儲存層用來識別「哪一筆」的編號。
    # 內建資料庫(SQLite)的資料表主鍵。
    record_id: int | None = None

    def __post_init__(self):
        # 相容舊呼叫：只帶 excel_row 時，紀錄編號沿用列號。
        if self.record_id is None and self.excel_row is not None:
            self.record_id = self.excel_row

    # ------------------------------------------------------------------ #
    # 簡單存取值域檢查(不包含 是否判別 等業務規則，那些在 ValidationService)
    # ------------------------------------------------------------------ #
    @property
    def display_date(self) -> str:
        if self.date is None:
            return ""
        return self.date.strftime("%Y/%m/%d")

    @property
    def display_created_at(self) -> str:
        """登錄時間顯示文字；無資料回空字串(由 UI 顯示「—」)。"""
        if self.created_at_text:
            return self.created_at_text
        if self.created_at is None:
            return ""
        # 純日期(00:00)不硬塞 00:00:00，看起來像日期就只顯示日期
        if (self.created_at.hour or self.created_at.minute
                or self.created_at.second):
            return self.created_at.strftime("%Y/%m/%d %H:%M:%S")
        return self.created_at.strftime("%Y/%m/%d")

