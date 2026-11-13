"""
RecordRepository
================
OQC 紀錄的資料存取介面(2026/11，DB 遷移)。

以「業務操作」為單位：每個方法自己負責開啟/關閉資料來源，UI 不需要知道
底下的儲存方式。目前唯一實作為 SqliteRecordRepository(內建資料庫)。

  list_records()                     目前所有未刪除的紀錄
  list_customers()                   出現過的客戶名稱(依首次出現順序、不重複)
  add_record(record)                 新增；同一個交易內檢查單號重複並寫入，回傳紀錄編號
  update_record(record_id, record)   修改；含「與其他筆單號重複」檢查
  soft_delete_record(record_id, ...) 軟刪除(資料保留，只是不再列出)

重複單號：預設拋出 DuplicateDocumentError(訊息即詢問視窗的文字)；
使用者確認「仍要儲存」後，以 allow_duplicate=True 再呼叫一次即可。
"""
from __future__ import annotations

from abc import ABC, abstractmethod

from src.models.oqc_record import OQCRecord
from src.utils import helpers
from src.services.storage_errors import (DuplicateDocumentError,
                                         RecordConflictError, StorageError,
                                         StorageLockedError, StorageReadError)

__all__ = [
    "RecordRepository",
    "StorageError", "StorageReadError", "StorageLockedError",
    "RecordConflictError", "DuplicateDocumentError",
    "duplicate_message", "doc_key", "find_duplicate_in",
]


def duplicate_message(document_number: str) -> str:
    """重複單號的說明文字(與 ValidationService 的警告文字一致)。"""
    return f"出通單號 {document_number} 已存在紀錄中，請確認是否重複登打"


def doc_key(document_number) -> str:
    """單號比對鍵(去頭尾空白、不分大小寫)。

    存檔時的重複單號檢查(資料庫 doc_key 欄)與快速登打的即時重複提示
    都用這個函式，確保兩邊判斷一致。
    """
    return helpers.clean_text(document_number, upper=True)


def find_duplicate_in(records, document_number,
                      exclude_id: int | None = None) -> OQCRecord | None:
    """在已載入的紀錄中找出與 document_number 重複的第一筆；沒有回 None。

    比對規則與 SqliteRecordRepository._check_duplicate 相同(doc_key)。
    """
    key = doc_key(document_number)
    if not key:
        return None
    for rec in records or ():
        if exclude_id is not None and rec.record_id == exclude_id:
            continue
        if doc_key(rec.document_number) == key:
            return rec
    return None


class RecordRepository(ABC):
    """OQC 紀錄資料存取介面。"""

    @abstractmethod
    def list_records(self) -> list[OQCRecord]:
        """回傳所有未刪除的紀錄。"""

    @abstractmethod
    def list_customers(self) -> list[str]:
        """回傳出現過的客戶名稱(不重複，依首次出現順序)。"""

    def find_duplicate(self, document_number: str,
                       exclude_id: int | None = None) -> OQCRecord | None:
        """唯讀查詢：回傳與單號重複的一筆(不寫入、不備份)；沒有回 None。"""
        return find_duplicate_in(self.list_records(), document_number,
                                 exclude_id)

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
