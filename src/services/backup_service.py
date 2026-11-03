"""
BackupService
============
自動備份(提示詞 §36、§四十九、§59)。
新增/修改/刪除(即每次「寫入主 Excel」)前將整支主檔複製一份至 backup/ 。

保留策略：keep=0 (KEEP_BACKUPS_FOREVER) = 每個版本都獨立累積、永不刪除；keep>0 =
保留最近 keep 份、超出刪除最舊。程式內寫入時採「呼叫端傳入的 keep」，
未指定時退回 settings 的 keep_backups（預設 30），避免備份無限累積。

清理時只認「檔名符合本檔備份樣式」的檔案，並依檔名內的時間戳排序，
不使用 startswith 前綴比對，也不依賴 mtime（copy2 會保留來源檔時間）。
"""
from __future__ import annotations

import os
import re
import shutil
from datetime import datetime

from src.utils.logger import get_logger

# keep=0 代表「永不刪除、全部保留」。僅在呼叫端明確要求時使用。
KEEP_BACKUPS_FOREVER = 0
# 未指定 keep 時的預設保留份數（與 settings DEFAULTS 的 keep_backups 一致）。
DEFAULT_KEEP_BACKUPS = 30
log = get_logger("backup")


def settings_keep_backups() -> int:
    """讀取設定檔的 keep_backups（預設 30）。

    為什麼不直接在服務層 import SettingsManager：
    BackupService 是純檔案服務，不應依賴 UI 設定模組；此處以最小方式
    取得使用者設定，且任何讀取失敗都退回預設值，不影響備份流程。
    """
    try:
        from src.utils.settings_manager import SettingsManager
        return SettingsManager().get_int("keep_backups", DEFAULT_KEEP_BACKUPS)
    except Exception:                       # pragma: no cover - 防禦性
        return DEFAULT_KEEP_BACKUPS


class BackupService:
    def __init__(self, source_path: str, backup_dir: str | None = None,
                 keep: int | None = None):
        self.source_path = source_path
        self.backup_dir = backup_dir or self._default_backup_dir(source_path)
        # keep: None = 依 settings.keep_backups；0 = 全留永不刪；>0 = 只留最近 keep 份。
        if keep is None:
            keep = settings_keep_backups()
        self.keep = max(0, int(keep))
        os.makedirs(self.backup_dir, exist_ok=True)

    @staticmethod
    def _default_backup_dir(source_path: str) -> str:
        # 預設與 Excel 同層之 backup 子資料夾
        base = os.path.dirname(os.path.abspath(source_path))
        return os.path.join(base, "backup")

    def create_backup(self) -> str | None:
        """建立一份獨立的整檔備份；永不覆寫既有備份。失敗回 None(記 log)。"""
        if not os.path.exists(self.source_path):
            log.warning("備份來源不存在: %s", self.source_path)
            return None
        name = os.path.basename(self.source_path)
        stem, ext = os.path.splitext(name)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
        # 確保該秒/毫秒內重複寫入不致互相覆寫：撞名就自動加後綴 .2/.3/...
        target = os.path.join(self.backup_dir, f"{stem}_{stamp}{ext}")
        suffix = 2
        while os.path.exists(target):
            target = os.path.join(
                self.backup_dir, f"{stem}_{stamp}_{suffix}{ext}")
            suffix += 1
        try:
            shutil.copy2(self.source_path, target)
        except Exception as exc:            # pragma: no cover - 依賴環境
            log.error("備份失敗 %s -> %s: %s", self.source_path, target, exc)
            return None
        log.info("已建立備份: %s", target)
        if self.keep > 0:                   # keep=0：永不刪除，全部保留
            self._prune_old_backups()
        return target

    def _prune_old_backups(self):
        """只在 self.keep>0 時保留最近 self.keep 份同基底檔之備份，超出刪最舊。"""
        if self.keep <= 0:
            return                            # keep=0：永不刪除
        source_base = os.path.basename(self.source_path)
        pattern = self._backup_name_pattern(source_base)
        try:
            candidates = []
            for entry in os.scandir(self.backup_dir):
                if not entry.is_file():
                    continue
                if entry.name == source_base:
                    continue                  # 正式來源檔永不列入
                match = pattern.match(entry.name)
                if match:
                    candidates.append((entry.path, match.groups()))
        except OSError:
            return
        # 依「檔名內的時間戳＋序號」排序（由舊到新），而非檔案 mtime：
        # shutil.copy2() 會保留來源檔的 mtime，用 mtime 排會誤判備份新舊。
        # 修正(2026/10)：先前 sort key 為 match.groups()，但樣式無捕獲群組
        # → 恆為空 tuple，等於沒排序，可能刪到較新的備份。改為以捕獲到的
        # 數字欄位組出可比較的 tuple。
        candidates.sort(key=lambda t: self._sort_key(t[1]))
        to_delete = candidates[:max(0, len(candidates) - self.keep)]
        for path, _ in to_delete:
            try:
                os.remove(path)
                log.info("已刪除超過保留數量之舊備份: %s", path)
            except OSError as exc:
                log.warning("無法刪除舊備份 %s: %s", path, exc)

    @staticmethod
    def _sort_key(groups) -> tuple:
        """檔名時間戳的可比較鍵：(日期, 時間, 毫秒, 序號)。"""
        date_s, time_s, ms_s = groups[0], groups[1], groups[2]
        seq = groups[3] if len(groups) > 3 and groups[3] else "0"
        try:
            return (date_s, time_s, int(ms_s), int(seq))
        except (TypeError, ValueError):           # pragma: no cover - 防禦性
            return (date_s, time_s, 0, 0)

    @staticmethod
    def _backup_name_pattern(base_name: str) -> re.Pattern:
        """只認「本檔自己」的備份檔名（R2 修正）。

        備份檔名格式（見 create_backup）：
            {stem}_{YYYYMMDD}_{HHMMSS}_{mmm}{ext}
            同名衝突時再加上 _{序號}
        以精確樣式比對，不使用 startswith(stem)——否則 OQC.xlsx 的清理會把
        OQC_2025.xlsx 的備份也當成自己的，造成誤刪。
        時間戳各段以捕獲群組包住，供 _sort_key 依數字排序。
        """
        stem, ext = os.path.splitext(base_name)
        return re.compile(
            rf"^{re.escape(stem)}_(\d{{8}})_(\d{{6}})_(\d{{3}})(?:_(\d+))?"
            rf"{re.escape(ext)}$")

