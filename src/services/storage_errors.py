"""
儲存層通用例外
==============
與實際儲存方式無關的例外階層(目前實作為內建 SQLite)，UI 只需捕捉這些通用例外。

  StorageError                 所有儲存層錯誤的共同基底
  ├─ StorageReadError          讀取/開啟資料來源失敗(新增/修改前的讀取階段)
  ├─ StorageLockedError        資料來源被鎖定或無法寫入
  ├─ RecordConflictError       紀錄已不存在或已變動，無法安全寫入(UI 應重新載入)
  ├─ DuplicateDocumentError    出通單號重複(UI 詢問使用者是否仍要儲存)
  └─ BackupFailedError         寫入前整檔備份失敗(中止寫入)

(2026/11：Excel 寫入相關的例外類別已隨 Excel 寫入功能一併移除。)
"""
from __future__ import annotations


class StorageError(Exception):
    """儲存層錯誤的共同基底。"""


class StorageReadError(StorageError):
    """讀取資料來源失敗(例如找不到檔案、檔案毀損、資料庫版本過新)。"""


class StorageLockedError(StorageError):
    """資料來源被其他程式鎖定、或目前無法寫入。"""


class RecordConflictError(StorageError):
    """資料自讀取後已被外部變動，為避免寫錯資料而中止。

    title：UI 警告視窗標題(各子類別沿用原本的標題文字)。
    """

    title = "資料已變動"


class DuplicateDocumentError(StorageError):
    """出通單號已存在。訊息為原本「重複單號」詢問視窗的說明文字。"""

    def __init__(self, message: str, document_number: str = ""):
        super().__init__(message)
        self.document_number = document_number


class BackupFailedError(StorageError):
    """寫入前的整檔備份失敗時拋出。

    備份是唯一的還原手段；備份失敗仍寫入會讓使用者以為有備份、實際沒有，
    因此一律中止該次寫入。
    """
