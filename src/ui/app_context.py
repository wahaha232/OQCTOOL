"""
AppContext
==========
跨頁面共享的執行狀態：目前使用的資料庫路徑與一組已讀取的紀錄。

資料存放(2026/11 DB 遷移後)：內建 SQLite 資料庫是唯一正本(設定鍵 db_file，
預設 data\\oqc_records.db)。設定裡的 excel_file / sheet_name 只用來預帶
「從 Excel 匯入」的來源，不再當資料來源。
"""
from __future__ import annotations

import os
import sqlite3
from pathlib import Path

from src.services.backup_service import DEFAULT_KEEP_BACKUPS, SqliteBackupService
from src.services.record_repository import RecordRepository
from src.services.sqlite_repository import (SqliteRecordRepository,
                                            create_database)
from src.utils.settings_manager import default_db_path

NO_DATABASE_MESSAGE = ("尚未建立資料庫：請到［設定］按「從 Excel 匯入」，"
                       "或「建立空白資料庫」後再開始登打。")


class AppContext:
    def __init__(self, settings):
        self.settings = settings
        # 匯入來源(只供預帶路徑，不當資料來源)
        self.excel_path = settings.get("excel_file") or ""
        self.sheet_name = settings.get("sheet_name") or "NEW"
        self.db_path = settings.get("db_file") or default_db_path()
        self.current_records = []          # list[OQCRecord]
        self.last_error: str | None = None

    # ------------------------------------------------------------------ #
    # 設定
    # ------------------------------------------------------------------ #
    def set_db_path(self, path: str) -> bool:
        """改用指定的資料庫並寫入設定；回傳是否存檔成功(失敗時不切換)。

        若主程式持有單實例鎖且切換到不同資料庫，會先對新路徑取得鎖再釋放舊鎖，
        避免兩個視窗透過中途切換同時操作同一份資料庫。
        """
        path = os.path.abspath(path)
        new_lock = None
        app = None
        old_lock = None
        if os.path.normcase(path) != os.path.normcase(os.path.abspath(self.db_path or "")):
            try:
                from PySide6.QtWidgets import QApplication
                app = QApplication.instance()
                old_lock = getattr(app, "_oqc_instance_lock", None) if app is not None else None
            except Exception:
                old_lock = None
            if old_lock is not None:
                from src.utils.single_instance import acquire
                new_lock = acquire(path)
                if new_lock is None:
                    self.last_error = "目標資料庫已被另一個程式視窗開啟，無法切換。"
                    return False

        old = self.settings.get("db_file")
        self.settings.set("db_file", path)
        if not self.settings.save(force=True):
            self.settings.set("db_file", old)
            if new_lock is not None:
                try:
                    new_lock.unlock()
                except Exception:
                    pass
            return False
        if new_lock is not None and app is not None:
            try:
                old_lock.unlock()
            except Exception:
                pass
            app._oqc_instance_lock = new_lock
        self.db_path = path
        return True

    def set_theme(self, theme: str) -> bool:
        """設定主題並存檔；存檔失敗回 False(設定值維持原本的主題)。"""
        theme = theme if theme in ("light", "dark") else "light"
        return self.settings.set_and_save("theme", theme)

    # ------------------------------------------------------------------ #
    # 資料庫狀態
    # ------------------------------------------------------------------ #
    def has_database(self) -> bool:
        return bool(self.db_path) and os.path.isfile(self.db_path)

    def record_count(self) -> int | None:
        """資料庫內紀錄總數(含已刪除)；不存在或無法讀取回 None。唯讀開啟。"""
        if not self.has_database():
            return None
        try:
            uri = Path(os.path.abspath(self.db_path)).as_uri() + "?mode=ro"
            conn = sqlite3.connect(uri, uri=True)
            try:
                row = conn.execute("SELECT COUNT(*) FROM records").fetchone()
            finally:
                conn.close()
            return int(row[0]) if row else 0
        except Exception:
            return None

    def needs_import(self) -> bool:
        """首次啟動判斷：資料庫不存在或是空的 → 引導使用者匯入/建立。

        若資料庫檔案存在但無法讀取（損毀／版本過新），record_count() 回 None，
        此時不視為需要首次匯入，避免誤導使用者覆寫損毀的資料庫。
        """
        cnt = self.record_count()
        if cnt is None:
            return not self.has_database()
        return cnt == 0

    def create_empty_database(self) -> None:
        """在目前 db_path 建立空白資料庫(已存在時只檢查結構)。"""
        create_database(self.db_path)

    def make_backup_service(self) -> SqliteBackupService:
        keep = self.settings.get_int("keep_backups", DEFAULT_KEEP_BACKUPS)
        return SqliteBackupService(self.db_path, keep=keep)

    def make_repository(self) -> RecordRepository:
        """取得資料存取物件(UI 一律透過它讀寫紀錄)。

        每次呼叫都讀取目前設定(資料庫路徑、備份保留份數)，確保變更即時生效。
        寫入前自動備份資料庫(距上次備份滿 30 分鐘才備份)。
        """
        backup = self.make_backup_service() if self.has_database() else None
        return SqliteRecordRepository(self.db_path, backup_service=backup)

    def reload(self) -> bool:
        """重新讀取紀錄 → 更新 current_records。失敗回 False 並設 last_error。

        資料庫尚未建立時清空 current_records(各頁顯示「尚無資料」)，不會崩潰。
        """
        if not self.has_database():
            self.current_records = []
            self.last_error = NO_DATABASE_MESSAGE
            return False
        try:
            self.current_records = SqliteRecordRepository(
                self.db_path).list_records()
            self.last_error = None
            return True
        except Exception as exc:
            self.last_error = f"讀取資料庫失敗：{exc}"
            return False
