"""
SettingsManager
===============
讀寫 config/settings.json(提示詞 §35/§44)。集中管理 Excel 路徑、工作表、主題。
不會把正式資料另存 DB：此檔僅為 UI 偏好與檔案路徑。
"""
from __future__ import annotations

import json
import os
import sys

DEFAULT_CONFIG_DIR_NAME = "config"
DEFAULT_CONFIG_FILE_NAME = "settings.json"


def runtime_base_dir() -> str:
    """執行基礎目錄：developer=專案根；frozen=exe 所在資料夾。"""
    if getattr(sys, "frozen", False):           # 已打包成 .exe
        return os.path.dirname(os.path.abspath(sys.executable))
    # 原始碼：src/utils/settings_manager.py 上三層 = 專案根
    return os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def default_config_path() -> str:
    return os.path.join(runtime_base_dir(), DEFAULT_CONFIG_DIR_NAME, DEFAULT_CONFIG_FILE_NAME)

DEFAULTS = {
    "excel_file": "",
    "sheet_name": "NEW",
    "backup_dir": "",
    "keep_backups": 30,
    "theme": "light",
    "auto_refresh_enabled": False,   # 首頁自動刷新(讀取 Excel)
    "auto_refresh_secs": 60,         # 自動刷新間隔秒數(0=不自動)
    "auto_add_columns": True,        # 寫入前自動補「數量／箱數」欄
}


class SettingsManager:
    def __init__(self, file_path: str | None = None):
        self.file_path = file_path or default_config_path()
        self.data = dict(DEFAULTS)
        self.load()

    def load(self):
        if os.path.exists(self.file_path):
            try:
                with open(self.file_path, "r", encoding="utf-8") as f:
                    stored = json.load(f)
                if isinstance(stored, dict):
                    self.data.update(stored)
            except (json.JSONDecodeError, OSError):
                pass

    def save(self):
        os.makedirs(os.path.dirname(self.file_path), exist_ok=True)
        with open(self.file_path, "w", encoding="utf-8") as f:
            json.dump(self.data, f, ensure_ascii=False, indent=2)

    def get(self, key: str, default=None):
        return self.data.get(key, default)

    def get_int(self, key: str, default: int = 0) -> int:
        """取得整數設定值；無法轉換時回 default(設定檔被手改成文字也不中斷)。"""
        try:
            return int(self.data.get(key, default))
        except (TypeError, ValueError):
            return default

    def get_bool(self, key: str, default: bool = False) -> bool:
        """取得布林設定值；容忍 "true"/"1"/"yes" 等字串寫法。"""
        val = self.data.get(key, default)
        if isinstance(val, bool):
            return val
        if isinstance(val, str):
            return val.strip().lower() in ("1", "true", "yes", "on")
        try:
            return bool(int(val))
        except (TypeError, ValueError):
            return bool(default)

    def set(self, key: str, value):
        self.data[key] = value

    @staticmethod
    def suggest_excel_path() -> list[str]:
        """依常見位置尋找可能的 OQC Excel 檔，供初次選擇(不必 hard-code)。"""
        candidates = []
        cwd = os.getcwd()
        base_dirs = [cwd]
        home = os.path.expanduser("~")
        base_dirs += [os.path.join(home, "Desktop"),
                      os.path.join(home, "Downloads"),
                      os.path.join(home, "Documents"),
                      "C:\\OQC", "C:\\"]
        seen = set()
        for d in base_dirs:
            if not d or not os.path.isdir(d):
                continue
            try:
                for name in os.listdir(d):
                    low = name.lower()
                    if (("oqc" in low and name.endswith((".xlsx", ".xlsm")))
                            or name.startswith("OQC紀錄表")):
                        p = os.path.join(d, name)
                        if os.path.isfile(p) and os.path.abspath(p) not in seen:
                            seen.add(os.path.abspath(p))
                            candidates.append(p)
            except OSError:
                continue
        return candidates
