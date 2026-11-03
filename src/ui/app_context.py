"""
AppContext
==========
跨頁面共享的執行狀態：目前設定的 Excel 路徑、工作表與一組已讀取的紀錄。
UI 依此 Refresh；不在此存放任何正式資料庫。
"""
from __future__ import annotations

from src.services.excel_service import ExcelService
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

    def reload(self) -> bool:
        """重新讀取 Excel → 更新 current_records。失敗回 False 並設 last_error。"""
        if not self.excel_path:
            self.last_error = "尚未選擇 Excel 檔，請先至［設定］選擇。"
            return False
        svc = None
        try:
            svc = self.make_service()
            svc.load()
            self.current_records = svc.read_all()
            # 確保工作表名以實際為準
            self.sheet_name = svc.sheet_name
            self.settings.set("sheet_name", svc.sheet_name)
            self.settings.save()
            self.last_error = None
            return True
        except Exception as exc:
            self.last_error = f"讀取 Excel 失敗：{exc}"
            return False
        finally:
            # 成功或失敗都要關閉：load/read_all 例外時若沒 close，
            # workbook 會留在記憶體中未釋放(檔案 handle／資源)。
            if svc is not None:
                try:
                    svc.close()
                except Exception:
                    pass
