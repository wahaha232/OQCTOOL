"""
SettingsManager
===============
讀寫 config/settings.json(提示詞 §35/§44)。集中管理資料庫路徑、主題等偏好。
此檔僅為 UI 偏好與檔案路徑；正式資料存在內建 SQLite 資料庫(db_file)。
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


# ---------------------------------------------------------------------- #
# 內建資料庫(SQLite，2026/11 DB 遷移)預設位置
# ---------------------------------------------------------------------- #
DEFAULT_DATA_DIR_NAME = "data"
DEFAULT_DB_FILE_NAME = "oqc_records.db"
APP_DIR_NAME = "OQCTOOL"
# 雲端同步資料夾的常見名稱(路徑任一層符合即視為雲端同步，不放資料庫)
CLOUD_SYNC_MARKERS = ("onedrive", "dropbox", "google drive", "googledrive",
                      "icloud drive", "iclouddrive", "box sync", "nextcloud",
                      "seafile", "pcloud")


def _is_network_drive(path: str) -> bool:
    """UNC 路徑或對應的網路磁碟機 → True(Windows 才判斷磁碟機類型)。"""
    full = os.path.abspath(path)
    if full.startswith("\\\\") or full.startswith("//"):
        return True
    if os.name != "nt":
        return False
    drive = os.path.splitdrive(full)[0]
    if not drive:
        return False
    try:
        import ctypes
        drive_remote = 4
        return ctypes.windll.kernel32.GetDriveTypeW(drive + "\\") == drive_remote
    except Exception:
        return False


def _is_cloud_synced(path: str) -> bool:
    parts = os.path.abspath(path).replace("/", "\\").lower().split("\\")
    for part in parts:
        for marker in CLOUD_SYNC_MARKERS:
            # 例：OneDrive、OneDrive - 公司名稱、Dropbox (Personal)
            if part == marker or part.startswith(marker + " ") \
                    or part.startswith(marker + "-"):
                return True
    return False


def is_unsafe_db_location(path: str) -> bool:
    """資料庫不適合放的位置：網路磁碟／UNC／雲端同步資料夾。

    SQLite 的檔案鎖在網路磁碟上不可靠；雲端同步會在寫入途中複製檔案，
    兩者都可能讓資料庫損毀，所以預設位置一律避開。
    """
    return _is_network_drive(path) or _is_cloud_synced(path)


def default_db_path() -> str:
    """資料庫預設路徑：與 config 同層的 data\\oqc_records.db。

    與 default_config_path 相同以 runtime_base_dir 為準(打包後 = exe 所在資料夾)。
    若該位置在網路磁碟或雲端同步資料夾，改用本機
    %LOCALAPPDATA%\\OQCTOOL\\data\\oqc_records.db。
    """
    preferred = os.path.join(runtime_base_dir(), DEFAULT_DATA_DIR_NAME,
                             DEFAULT_DB_FILE_NAME)
    if not is_unsafe_db_location(preferred):
        return preferred
    local = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return os.path.join(local, APP_DIR_NAME, DEFAULT_DATA_DIR_NAME,
                        DEFAULT_DB_FILE_NAME)

# 舊版設定鍵(讀到時忽略，不會出錯)：auto_refresh_enabled、auto_refresh_secs
# (首頁自動刷新，改用資料庫後移除)、auto_add_columns(Excel 自動補欄)。
DEFAULTS = {
    "db_file": "",                   # 資料庫路徑(空白 = default_db_path())
    "excel_file": "",                # 只供「從 Excel 匯入」預帶來源路徑
    "sheet_name": "NEW",             # 同上：匯入來源工作表
    "backup_dir": "",
    "keep_backups": 30,
    "theme": "light",
    "keyword_warning_enabled": True, # 關鍵字警告總開關(規則清單為空時無影響)
    "keyword_warnings": [],          # 關鍵字警告規則清單(list[dict])，見 keyword_service
}


class SettingsManager:
    def __init__(self, file_path: str | None = None):
        self.file_path = file_path or default_config_path()
        self.data = dict(DEFAULTS)
        self._saved_snapshot: str | None = None
        self.load()

    def load(self):
        if os.path.exists(self.file_path):
            try:
                with open(self.file_path, "r", encoding="utf-8") as f:
                    stored = json.load(f)
                if isinstance(stored, dict):
                    self.data.update(stored)
            except (json.JSONDecodeError, OSError):
                # 修正(2026/10)：設定檔損毀時，先前會靜默以預設值繼續、並在
                # 下次存檔覆蓋原檔，使用者無法追查。改為先把壞檔保留為 .bad。
                try:
                    bad = self.file_path + ".bad"
                    if os.path.exists(bad):
                        os.remove(bad)
                    os.replace(self.file_path, bad)
                except OSError:
                    pass
        self._saved_snapshot = self._serialize()

    def _serialize(self) -> str:
        return json.dumps(self.data, ensure_ascii=False, indent=2, sort_keys=True)

    def save(self, force: bool = False) -> bool:
        """原子寫入 settings.json；內容未變時不寫檔。

        為什麼要原子寫入：
        直接 open(...,"w") 會先截斷原檔再寫入，若此時斷電/當機，
        使用者會得到一個「空的或不完整」的 settings.json，所有偏好遺失。
        改為：寫入同目錄暫存檔 → 內容 fsync 落地 → os.replace() 原子替換，
        任何中斷都只會影響暫存檔，正式檔永遠是完整可解析的 JSON。

        為什麼要跳過未變更的存檔：
        設定頁「變更即存檔」與主題切換可能重複呼叫 save()，
        內容沒變時寫檔只是白白磨損磁碟與製造 I/O。內容相同時直接回 False（代表「未寫入」）。

        回傳 True = 有實際寫入；False = 內容未變、略過。
        """
        payload = self._serialize()
        if not force and payload == self._saved_snapshot:
            return False
        directory = os.path.dirname(self.file_path)
        os.makedirs(directory, exist_ok=True)
        tmp_path = f"{self.file_path}.tmp"
        try:
            with open(tmp_path, "w", encoding="utf-8") as f:
                f.write(payload)
                f.flush()
                os.fsync(f.fileno())
            os.replace(tmp_path, self.file_path)
        except OSError:
            # 寫入失敗不得讓呼叫端崩潰；清掉半成品暫存檔後放棄本次寫入。
            try:
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)
            except OSError:
                pass
            return False
        self._saved_snapshot = payload
        return True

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

    def set_and_save(self, key: str, value) -> bool:
        """設定單一值並立即存檔(設定頁「變更即生效」用)。

        值沒有變 → 不寫檔、回 True；存檔失敗 → 還原成原本的值並回 False，
        讓呼叫端把畫面控制項也還原成實際生效的值。
        """
        missing = key not in self.data
        old = self.data.get(key)
        self.data[key] = value
        if self._serialize() == self._saved_snapshot:
            return True
        if self.save():
            return True
        if missing:
            self.data.pop(key, None)
        else:
            self.data[key] = old
        return False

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
                    if (("oqc" in low and name.endswith(".xlsx"))
                            or name.startswith("OQC紀錄表")):
                        p = os.path.join(d, name)
                        if os.path.isfile(p) and os.path.abspath(p) not in seen:
                            seen.add(os.path.abspath(p))
                            candidates.append(p)
            except OSError:
                continue
        return candidates
