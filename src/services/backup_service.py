"""
BackupService
============
自動備份(提示詞 §36、§四十九、§59)。
BackupService：整檔複製備份(目前用於「從 Excel 匯入」前備份來源 Excel)。
SqliteBackupService：資料庫備份(寫入前自動備份、設定頁「立即備份」)。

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
import sqlite3
from datetime import datetime, timedelta
from pathlib import Path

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
        # 備份檔名的基底(stem/ext)；子類別可改(例：資料庫備份用 xxx_backup)
        stem, ext = os.path.splitext(os.path.basename(source_path))
        self._name_stem, self._name_ext = self._backup_stem(stem), ext
        os.makedirs(self.backup_dir, exist_ok=True)

    @staticmethod
    def _backup_stem(stem: str) -> str:
        return stem

    @staticmethod
    def _default_backup_dir(source_path: str) -> str:
        # 預設與 Excel 同層之 backup 子資料夾
        base = os.path.dirname(os.path.abspath(source_path))
        return os.path.join(base, "backup")

    def create_backup(self, label: str | None = None) -> str | None:
        """建立一份獨立的整檔備份；永不覆寫既有備份。失敗回 None(記 log)。

        label：給特殊時機的備份(例 before_import)。檔名變成
        {stem}_{label}_{時間}{ext}，不符合輪替樣式 → 不計入保留份數、永不自動刪除。
        """
        if not os.path.exists(self.source_path):
            log.warning("備份來源不存在: %s", self.source_path)
            return None
        stem, ext = self._name_stem, self._name_ext
        if label:
            stem = f"{stem}_{label}"
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
        # 確保該秒/毫秒內重複寫入不致互相覆寫：撞名就自動加後綴 .2/.3/...
        target = os.path.join(self.backup_dir, f"{stem}_{stamp}{ext}")
        suffix = 2
        while os.path.exists(target):
            target = os.path.join(
                self.backup_dir, f"{stem}_{stamp}_{suffix}{ext}")
            suffix += 1
        try:
            self._copy_to(target)
        except Exception as exc:            # pragma: no cover - 依賴環境
            log.error("備份失敗 %s -> %s: %s", self.source_path, target, exc)
            return None
        log.info("已建立備份: %s", target)
        if self.keep > 0 and not label:     # keep=0：永不刪除，全部保留
            self._prune_old_backups()
        return target

    def _copy_to(self, target: str) -> None:
        shutil.copy2(self.source_path, target)

    def _prune_old_backups(self):
        """只在 self.keep>0 時保留最近 self.keep 份同基底檔之備份，超出刪最舊。"""
        if self.keep <= 0:
            return                            # keep=0：永不刪除
        source_base = os.path.basename(self.source_path)
        pattern = self._backup_name_pattern(self._name_stem + self._name_ext)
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



    def list_backups(self) -> list[str]:
        """目前備份資料夾內、符合輪替樣式的備份檔(由舊到新)。"""
        pattern = self._backup_name_pattern(self._name_stem + self._name_ext)
        found = []
        try:
            for entry in os.scandir(self.backup_dir):
                m = pattern.match(entry.name) if entry.is_file() else None
                if m:
                    found.append((self._sort_key(m.groups()), entry.path))
        except OSError:
            return []
        return [p for _, p in sorted(found)]


# ---------------------------------------------------------------------- #
# SQLite 資料庫備份(DB 遷移第 3 天)
# ---------------------------------------------------------------------- #
# 寫入前自動備份的最短間隔：最新一份輪替備份比這個還新就不再備份。
DEFAULT_DB_BACKUP_INTERVAL_MINUTES = 30


class SqliteBackupService(BackupService):
    """用 sqlite3 的 backup API 備份資料庫(不直接複製正在使用的 .db 檔)。

    - 檔名：{資料庫檔名}_backup_{YYYYMMDD}_{HHMMSS}_{毫秒}.db
      (例 oqc_records_backup_20261110_093000_123.db)，預設放資料庫同層的 backup 資料夾。
    - 保留份數與輪替規則沿用 BackupService(keep=None → settings.keep_backups；
      0 = 永不刪除；>0 = 只留最近 keep 份)。
    - 先寫到 .partial 暫存檔、通過 quick_check 後才改成正式檔名；失敗不留半成品。
    - backup_if_due()：給「寫入前自動備份」用，距離最新一份備份未滿
      interval_minutes 就略過，避免每存一筆就產生一個備份檔。
    """

    def __init__(self, db_path: str, backup_dir: str | None = None,
                 keep: int | None = None,
                 interval_minutes: int = DEFAULT_DB_BACKUP_INTERVAL_MINUTES):
        super().__init__(db_path, backup_dir, keep)
        self.interval_minutes = max(0, int(interval_minutes))

    @staticmethod
    def _backup_stem(stem: str) -> str:
        return f"{stem}_backup"

    def _copy_to(self, target: str) -> None:
        partial = target + ".partial"
        src_uri = Path(os.path.abspath(self.source_path)).as_uri() + "?mode=ro"
        src = sqlite3.connect(src_uri, uri=True, timeout=10)
        try:
            dst = sqlite3.connect(partial)
            try:
                src.backup(dst)
                ok = dst.execute("PRAGMA quick_check").fetchone()[0]
            finally:
                dst.close()
        finally:
            src.close()
        if str(ok).lower() != "ok":
            os.remove(partial)
            raise sqlite3.DatabaseError(f"備份檔檢查未通過：{ok}")
        os.replace(partial, target)

    def latest_backup_time(self) -> datetime | None:
        files = self.list_backups()
        if not files:
            return None
        m = self._backup_name_pattern(self._name_stem + self._name_ext).match(
            os.path.basename(files[-1]))
        try:
            return datetime.strptime(m.group(1) + m.group(2), "%Y%m%d%H%M%S")
        except (AttributeError, ValueError):     # pragma: no cover - 防禦性
            return None

    def is_backup_due(self, now: datetime | None = None) -> bool:
        last = self.latest_backup_time()
        if last is None:
            return True
        now = now or datetime.now()
        # 時鐘被往回調(最新備份在「未來」)時也視為需要備份
        return last > now or now - last >= timedelta(minutes=self.interval_minutes)

    def backup_if_due(self, now: datetime | None = None) -> tuple[bool, str | None]:
        """需要時建立備份。回傳(是否需要備份, 備份路徑或 None=失敗)。"""
        if not self.is_backup_due(now):
            return False, None
        return True, self.create_backup()
