"""
ValidationService
=================
資料驗證與防呆(提示詞 §20-§23、§11、Test7)。確保"不走錯誤、不自欺"。

對象 is OQCRecord，需交由呼叫端補齊 company(由 CompanyDetector)與 date。
原則放行/阻斷的準則：
  - 新增資料：company 一律須由 CompanyDetector 產生並寫入(§28/§52)。
  - 未知公司代碼不可儲存(§11, Test7)。
  - 出口/國內必選其一(§22)；報告類型非必填(並非每家客戶都隨貨附報告，可留空 §23)。
  - 客戶名稱必填；出通單號必填(§20)。
  重複出通單號單獨處理(需比對現有資料，由呼叫端帶入)。
"""
from __future__ import annotations

from src.models.oqc_record import OQCRecord
from src.services import company_detector as cd
from src.utils import helpers


class ValidationError(Exception):
    """儲存/驗證失敗時拋出，message 含使用者友善中文說明。"""


class ValidationResult:
    """驗證結果，容許一次取得多個問題。"""

    def __init__(self):
        self.errors: list[str] = []
        self.warnings: list[str] = []
        self.company: str | None = None
        self.company_status: str = ""

    @property
    def has_error(self) -> bool:
        return bool(self.errors)

    def error_text(self) -> str:
        return "；".join(self.errors)


def validate_for_save(record: OQCRecord,
                      is_new: bool = True,
                      existing_document_numbers: list[str] | None = None,
                      existing_company_override: str | None = None,
                      allow_unknown_company: bool = False) -> ValidationResult:
    """驗證一筆紀錄是否可儲存。

    Params:
        is_new: True 為新增(company 須由出通單號判別)；False 為編輯既有列
                (既有列的 company 因歷史原因可能與現規則不同，見 §16/§52)。
        existing_document_numbers: 目前 Excel 中所有出通單號；用於檢查重複。
                (不含本筆欲編輯之列本身)
        existing_company_override: 編輯既有資料時，可傳入該列原本的 company，
                以免偵測後與"舊值"衝突誤擋。
        allow_unknown_company: 供特定編輯情境放行；一般新增必須拒否未知代碼。
    """
    result = ValidationResult()
    problems = result.errors

    # ---------- 基本必填 ----------
    if not record.customer or not str(record.customer).strip():
        problems.append("請輸入客戶名稱")
    if helpers.record_date(record) is None:
        problems.append("請選擇有效日期")
    ship = helpers.clean_text(record.shipment_type)
    if not ship:
        problems.append("請選擇出口／國內")
    elif ship not in helpers.SHIPMENT_TYPES:
        problems.append(f"出口／國內只能為 {'或'.join(helpers.SHIPMENT_TYPES)}")

    doc = helpers.clean_text(record.document_number, upper=True)
    if not doc:
        problems.append("請輸入出通單號")

    # ---------- 數值非負防呆 ----------
    if (record.quantity or 0) < 0:
        problems.append("數量不可為負數")
    if (record.box_count or 0) < 0:
        problems.append("箱數不可為負數")

    # ---------- 報告類型 (非必填) ----------
    # 並非每家客戶都要求隨貨附報告，故允許留空；僅在非空時做合法值檢查。
    rep = helpers.clean_text(record.report_type)
    if rep and rep not in ("紙本", "電子", "紙本＋電子", "紙本+電子"):
        problems.append("報告類型只能為 紙本／電子／紙本＋電子")

    # ---------- 公司判別 ----------
    detection = cd.analyze(doc) if doc else cd.CompanyDetectionResult(None, None, "empty")
    result.company_status = detection.status
    chosen = helpers.clean_text(record.company)
    resolved_company: str | None = None

    if not doc:
        # 出單號未輸入時已被要求；不重複報公司
        result.company = None
    elif detection.status == "unknown":
        result.company = None
        if not is_new and allow_unknown_company:
            # 特殊編輯情境：保留既有值不重判
            resolved_company = chosen or existing_company_override or ""
            result.company = resolved_company
        else:
            problems.append(f"未知公司代碼 {detection.prefix}，無法判別公司，請退回修改")
    elif detection.status == "known":
        # 已知英文字前綴：公司別唯一且確定，一律以判別結果為準
        resolved_company = detection.company
        result.company = detection.company
    elif detection.status == "no_prefix":
        candidates = cd.ALL_COMPANIES
        if is_new:
            # 新增：數字開頭／無英文字前綴(原始 fallback 為健略)，
            # 依決策容許使用者指定正確公司(如 220-26T4Axxxx → 力禾)，
            # 但必須屬於公司清單之一(UI 已帶入可修改)。
            if chosen not in candidates:
                problems.append(
                    f"此出通單號無英文字前綴，請為其選擇公司別（{'、'.join(candidates)}）")
            else:
                resolved_company = chosen
                result.company = chosen
        else:
            # 編輯既有列：保留既有值豁免，但不可為空；若改為新公司須屬於公司清單
            final_comp = chosen or helpers.clean_text(existing_company_override)
            if not final_comp:
                problems.append(
                    f"此出通單號無英文字前綴，請為其選擇公司別（{'、'.join(candidates)}）")
            elif chosen and chosen != helpers.clean_text(existing_company_override) \
                    and chosen not in candidates:
                problems.append(
                    f"公司別無效，請選擇（{'、'.join(candidates)}）")
            else:
                resolved_company = final_comp
                result.company = final_comp

    # 僅在驗證無錯誤時回寫正規化欄位，避免驗證失敗就地汙染呼叫端物件
    if not result.has_error:
        record.document_number = doc
        record.shipment_type = ship
        record.report_type = rep
        if resolved_company is not None:
            record.company = resolved_company

    # ---------- 重複單號檢查 ----------
    if doc and existing_document_numbers:
        if any(helpers.clean_text(d, upper=True) == doc
               for d in existing_document_numbers):
            result.warnings.append(f"出通單號 {doc} 已存在紀錄中，請確認是否重複登打")

    return result
