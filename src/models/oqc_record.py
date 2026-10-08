"""
OQCRecord Model
===============
資料模型(提示詞 §45)。

欄位：month:int, date:datetime, customer:str, company:str,
      document_number:str, shipment_type:str, report_type:str,
      quantity:int, box_count:int

新增(2026/09)：quantity(數量)、box_count(箱數)
  - 供首頁統計與快速登打使用；Excel 若無對應欄位則不寫入(相容舊檔)。
  - 讀取時空白 → 0；寫入時 0 視為空白不留值。

新增(2026/10)：created_at(登錄時間)、created_at_text(原始文字)
  - 「登錄時間」= 使用者按下儲存的那一刻(datetime.now())。
  - created_at_text 保留使用者在編輯對話框手動輸入的原文(顯示優先)。
  - Excel 若無對應欄位則不寫入、讀取為 None(完全相容舊檔)。

注意：company 不由 UI 直接輸入，改由 CompanyDetector 依 document_number 產生。
本 Model 純粹為資料容器，不負責判別或寫入 Excel。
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
    created_at: datetime | None = None      # 登錄時間(程式自動記錄)
    created_at_text: str = ""               # 登錄時間原始文字(手動編輯時)

    # 內部輔助：記錄此筆在 Excel 中的(列號、原 company)，供「編輯既有資料」比對用。
    # 不會寫入 Excel。
    excel_row: int | None = None
    legacy_company: str = field(default="", repr=False)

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

    def to_excel_tuple(self):
        """回傳依實際欄位順序之值，供 ExcelService 寫入。

        欄位順序由實際 Excel 決定；寫入時月份/日期依沿用規則另行處理，
        故此行不直接代表 Excel 列。
        """
        return {
            "month": self.month,
            "date": self.date,
            "customer": self.customer,
            "company": self.company,
            "document_number": self.document_number,
            "shipment_type": self.shipment_type,
            "report_type": self.report_type,
            "quantity": self.quantity,
            "box_count": self.box_count,
            "created_at": self.created_at,
        }
