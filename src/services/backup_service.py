"""
BackupService
============
自動備份(提示詞 §36、§四十九、§59)。
新增/修改/刪除(即每次「寫入主 Excel」)前將整支主檔複製一份至 backup/ 。

保留策略：keep=0 (KEEP_BACKUPS_FOREVER) = 每個版本都獨立累積、永不刪除；keep>0 =
保留最近 keep 份、超出刪除最舊。程式內每次寫入皆以 keep=0 建立，確保能回溯歷史。
"""
from __future__ import annotations

import os
import shutil
from datetime import datetime

from src.utils.logger import get_logger

# keep=0 代表「永不刪除、全部保留」(程式寫入之預設)。
KEEP_BACKUPS_FOREVER = 0
log = get_logger("backup")


class BackupService:
    def __init__(self, source_path: str, backup_dir: str | None = None,
                 keep: int = KEEP_BACKUPS_FOREVER):
        self.source_path = source_path
        self.backup_dir = backup_dir or self._default_backup_dir(source_path)
        # keep: 0 = 全留永不刪；>0 = 只留最近 keep 份。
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
        stem = os.path.splitext(source_base)[0]
        try:
            candidates = []
            for entry in os.scandir(self.backup_dir):
                if not entry.is_file():
                    continue
                ename = entry.name
                if ename.startswith(stem) and ename != source_base:
                    candidates.append((entry.path, os.path.getmtime(entry.path)))
        except OSError:
            return
        candidates.sort(key=lambda t: t[1])          # 由舊到新
        to_delete = candidates[:max(0, len(candidates) - self.keep)]
        for path, _ in to_delete:
            try:
                os.remove(path)
                log.info("已刪除超過保留數量之舊備份: %s", path)
            except OSError as exc:
                log.warning("無法刪除舊備份 %s: %s", path, exc)

