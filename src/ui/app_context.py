"""
AppContext
==========
跨頁面共享的執行狀態：目前設定的 Excel 路徑、工作表與一組已讀取的紀錄。
UI 依此 Refresh；不在此存放任何正式資料庫。
"""
from __future__ import annotations

from src.services.excel_service import ExcelService
from src.services.record_repository import (ExcelRecordRepository,
                                            RecordRepository)
from src.utils.settings_manager import SettingsManager


class AppContext:
    def __init__(self, settings: SettingsManager):
        self.settings = settings
        self.excel_path = settings.get("excel_file") or ""
        self.sheet_name = settings.get("sheet_name") or "NEW"
        self.current_records = []          # list[OQCRecord]
        self.last_error: str | None = None

    def configure(self, excel_path: str, sheet_name: str | None = None):
        self.excel_path = excel_path
        if sheet_name:
            self.sheet_name = sheet_name
        self.settings.set("excel_file", excel_path)
        self.settings.set("sheet_name", self.sheet_name)
        self.settings.save()

    def set_theme(self, theme: str):
        theme = theme if theme in ("light", "dark") else "light"
        self.settings.set("theme", theme)
        self.settings.save()
        return theme

    def make_service(self) -> ExcelService:
        return ExcelService(self.excel_path, sheet_name=self.sheet_name)

    def make_repository(self) -> RecordRepository:
        """取得資料存取物件(UI 一律透過它讀寫紀錄，不直接操作 ExcelService)。

        每次呼叫都讀取目前設定，確保「自動補欄」等選項即時生效。
        """
        return ExcelRecordRepository(
            self.make_service,
            auto_add_columns=self.settings.get_bool("auto_add_columns", True))

    def reload(self) -> bool:
        """重新讀取紀錄 → 更新 current_records。失敗回 False 並設 last_error。"""
        if not self.excel_path:
            self.last_error = "尚未選擇 Excel 檔，請先至［設定］選擇。"
            return False
        try:
            repo = self.make_repository()
            # list_records 成功或失敗都會自行關閉 workbook(檔案 handle／資源)。
            self.current_records = repo.list_records()
            # 確保工作表名以實際為準
            actual = getattr(repo, "sheet_name", None)
            if actual:
                self.sheet_name = actual
                self.settings.set("sheet_name", actual)
                self.settings.save()
            self.last_error = None
            return True
        except Exception as exc:
            self.last_error = f"讀取 Excel 失敗：{exc}"
            return False
