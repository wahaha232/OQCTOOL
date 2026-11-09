"""
RecordRepository
================
OQC 紀錄的資料存取介面(2026/11，DB 遷移第 1 天)。

以「業務操作」為單位：每個方法自己負責開啟/關閉資料來源，UI 不再呼叫
load()/close()，也不需要知道底下是 Excel 還是 SQLite。

  list_records()                     目前所有未刪除的紀錄
  list_customers()                   出現過的客戶名稱(依首次出現順序、不重複)
  add_record(record)                 新增；同一次操作內檢查單號重複並寫入，回傳紀錄編號
  update_record(record_id, record)   修改；含「與其他筆單號重複」檢查
  soft_delete_record(record_id, ...) 軟刪除(資料保留，只是不再列出)

重複單號：預設拋出 DuplicateDocumentError(訊息即原本詢問視窗的文字)；
使用者確認「仍要儲存」後，以 allow_duplicate=True 再呼叫一次即可。

目前唯一實作為 ExcelRecordRepository(包裝既有 ExcelService，行為不變)。
"""
from __future__ import annotations

from abc import ABC, abstractmethod
from typing import Callable

from src.models.oqc_record import OQCRecord
from src.services.excel_service import (ExcelLockedError,  # noqa: F401 (再匯出)
                                        ExcelService,
                                        ExcelSourceChangedError,
                                        RecordRowMismatchError)
from src.services.storage_errors import (DuplicateDocumentError,
                                         RecordConflictError, StorageError,
                                         StorageLockedError, StorageReadError)
from src.utils import helpers

__all__ = [
    "RecordRepository", "ExcelRecordRepository",
    "StorageError", "StorageReadError", "StorageLockedError",
    "RecordConflictError", "DuplicateDocumentError",
    "duplicate_message",
]


def duplicate_message(document_number: str) -> str:
    """重複單號的說明文字(與 ValidationService 原本的警告文字一致)。"""
    return f"出通單號 {document_number} 已存在 Excel 中，請確認是否重複登打"


def _find_duplicate(document_number: str, existing: list[str]) -> str | None:
    """existing 中若有與 document_number 相同(去空白、不分大小寫)的單號，回傳正規化單號。"""
    doc = helpers.clean_text(document_number, upper=True)
    if not doc:
        return None
    for d in existing:
        if helpers.clean_text(d, upper=True) == doc:
            return doc
    return None


class RecordRepository(ABC):
    """OQC 紀錄資料存取介面。"""

    @abstractmethod
    def list_records(self) -> list[OQCRecord]:
        """回傳所有未刪除的紀錄。"""

    @abstractmethod
    def list_customers(self) -> list[str]:
        """回傳出現過的客戶名稱(不重複，依首次出現順序)。"""

    @abstractmethod
    def add_record(self, record: OQCRecord, *,
                   allow_duplicate: bool = False) -> int:
        """新增一筆並回傳紀錄編號。

        單號已存在且 allow_duplicate=False → DuplicateDocumentError(不寫入)。
        """

    @abstractmethod
    def update_record(self, record_id: int, record: OQCRecord, *,
                      expected_doc: str | None = None,
                      allow_duplicate: bool = False) -> None:
        """修改指定紀錄。

        expected_doc：編輯前的原始單號，用來確認 record_id 仍指向同一筆。
        新單號與「其他筆」重複且 allow_duplicate=False → DuplicateDocumentError。
        """

    @abstractmethod
    def soft_delete_record(self, record_id: int,
                           document_number: str | None = None) -> None:
        """軟刪除指定紀錄；帶 document_number 時先確認身分再刪。"""


class ExcelRecordRepository(RecordRepository):
    """以既有 ExcelService 實作的資料存取(行為與改版前完全相同)。

    service_factory：每次操作呼叫一次，取得一個新的 ExcelService。
    auto_add_columns：新增/修改時是否自動補「數量/箱數/登錄時間/併箱/運送方式」欄。
    備份、鎖定檢查、外部異動檢查(R3)、列號身分保護(R1/R2)、軟刪除皆沿用 ExcelService。
    """

    def __init__(self, service_factory: Callable[[], ExcelService],
                 auto_add_columns: bool = True):
        self._factory = service_factory
        self.auto_add_columns = auto_add_columns
        # 最近一次讀取時實際使用的工作表名稱(找不到指定工作表時會改用第一張)
        self.sheet_name: str | None = None

    @classmethod
    def for_file(cls, file_path: str, sheet_name: str | None = None,
                 auto_add_columns: bool = True) -> "ExcelRecordRepository":
        return cls(lambda: ExcelService(file_path, sheet_name=sheet_name),
                   auto_add_columns=auto_add_columns)

    # ------------------------------------------------------------------ #
    @staticmethod
    def _close(svc) -> None:
        try:
            svc.close()
        except Exception:
            pass

    def _open_for_write(self) -> ExcelService:
        """寫入前的讀取階段：任何失敗都轉為 StorageReadError(訊息不變)。"""
        try:
            svc = self._factory()
        except Exception as exc:
            raise StorageReadError(str(exc)) from exc
        try:
            svc.load()
        except Exception as exc:
            self._close(svc)
            raise StorageReadError(str(exc)) from exc
        return svc

    # ------------------------------------------------------------------ #
    # 讀取
    # ------------------------------------------------------------------ #
    def list_records(self) -> list[OQCRecord]:
        svc = self._factory()
        try:
            svc.load()
            records = svc.read_all()
            self.sheet_name = getattr(svc, "sheet_name", None)
            return records
        finally:
            # 成功或失敗都要關閉，避免 workbook 留在記憶體(檔案 handle)
            self._close(svc)

    def list_customers(self) -> list[str]:
        seen: list[str] = []
        for r in self.list_records():
            if r.customer and r.customer not in seen:
                seen.append(r.customer)
        return seen

    # ------------------------------------------------------------------ #
    # 寫入(單號重複檢查與寫入共用同一份已載入的 workbook → 一次操作只讀一次 Excel)
    # ------------------------------------------------------------------ #
    def add_record(self, record: OQCRecord, *,
                   allow_duplicate: bool = False) -> int:
        svc = self._open_for_write()
        try:
            if not allow_duplicate:
                try:
                    existing = svc.all_document_numbers()
                except Exception as exc:
                    raise StorageReadError(str(exc)) from exc
                dup = _find_duplicate(record.document_number, existing)
                if dup:
                    raise DuplicateDocumentError(duplicate_message(dup), dup)
            row = svc.add_record(record, ensure_columns=self.auto_add_columns)
            record.excel_row = row
            record.record_id = row
            return row
        finally:
            self._close(svc)

    def update_record(self, record_id: int, record: OQCRecord, *,
                      expected_doc: str | None = None,
                      allow_duplicate: bool = False) -> None:
        svc = self._open_for_write()
        try:
            if not allow_duplicate:
                try:
                    others = [r.document_number for r in svc.read_all()
                              if r.excel_row != record_id]
                except Exception as exc:
                    raise StorageReadError(str(exc)) from exc
                dup = _find_duplicate(record.document_number, others)
                if dup:
                    raise DuplicateDocumentError(duplicate_message(dup), dup)
            svc.update_record(record_id, record, expected_doc=expected_doc,
                              ensure_columns=self.auto_add_columns)
        finally:
            self._close(svc)

    def soft_delete_record(self, record_id: int,
                           document_number: str | None = None) -> None:
        svc = self._factory()
        try:
            svc.load()
            svc.soft_delete_record(record_id, document_number)
        finally:
            self._close(svc)
