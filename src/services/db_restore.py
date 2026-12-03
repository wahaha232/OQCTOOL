"""
db_restore
==========
從備份還原資料庫(v1.12.0)。

流程(任何一步失敗，正式資料庫都維持原狀)：
    1. 檢查選定的備份：可開啟、完整性檢查(quick_check)通過、是本程式的資料庫。
    2. 先把「目前的資料庫」另存一份 before_restore 備份(不計入輪替、不會被自動刪除)，
       還原後若發現選錯，可以再從這份還原回來。
    3. 用 SQLite 備份 API 把選定的備份複製到同資料夾的暫存檔，再檢查一次，
       最後以 os.replace 一次換成正式檔名。
"""
from __future__ import annotations

import os
import re
import shutil
import sqlite3
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from src.services.backup_service import SqliteBackupService
from src.services.sqlite_repository import SCHEMA_VERSION, has_records_table
from src.services.storage_errors import StorageError
from src.utils.logger import get_logger

log = get_logger("restore")

# 備份檔名中的標記 → 畫面上的說明
LABELS = {
    "": "自動／手動備份",
    "after_import": "匯入完成後",
    "before_rebuild": "重新匯入前",
    "before_restore": "還原前",
    "before_import": "匯入前",
}


class RestoreError(StorageError):
    """還原失敗(正式資料庫未被修改)。"""


@dataclass
class BackupInfo:
    path: str
    time: datetime | None          # 備份時間(取自檔名，取不到用修改時間)
    label: str                     # 說明(LABELS)
    size: int
    active: int | None = None      # 有效筆數(None = 無法讀取)
    deleted: int | None = None
    ok: bool = False               # 可用來還原
    problem: str = ""


def backup_dir_for(db_path: str) -> str:
    return os.path.join(os.path.dirname(os.path.abspath(db_path)), "backup")


def _newer_schema_text(conn) -> str:
    """資料庫結構版本比目前程式新時回傳說明，否則回空字串。"""
    version = conn.execute("PRAGMA user_version").fetchone()[0]
    if version > SCHEMA_VERSION:
        return (f"來自較新版本的程式(資料庫版本 {version}，目前程式只支援到 "
                f"{SCHEMA_VERSION})，請更新程式後再還原")
    return ""


def _inspect(path: str) -> tuple[bool, str, int | None, int | None]:
    """唯讀檢查一個備份檔：(可用, 問題說明, 有效筆數, 已刪除筆數)。"""
    try:
        if not os.path.isfile(path):
            return False, "找不到備份檔", None, None
        if os.path.getsize(path) == 0:
            return False, "檔案是空的", None, None
    except OSError as exc:
        return False, f"無法存取備份檔：{exc}", None, None
    uri = Path(os.path.abspath(path)).as_uri() + "?mode=ro"
    try:
        conn = sqlite3.connect(uri, uri=True, timeout=5)
    except sqlite3.Error as exc:
        return False, f"無法開啟：{exc}", None, None
    try:
        if (conn.execute("PRAGMA user_version").fetchone()[0] == 0
                or not has_records_table(conn)):
            return False, "不是本程式的資料庫", None, None
        # v1.12.2：較新版本程式產生的備份，目前程式讀不了 → 不可還原(否則換上後畫面空白)
        newer = _newer_schema_text(conn)
        if newer:
            return False, newer, None, None
        check = conn.execute("PRAGMA quick_check").fetchone()[0]
        if str(check).lower() != "ok":
            return False, f"完整性檢查未通過：{check}", None, None
        active, deleted = conn.execute(
            "SELECT SUM(deleted = 0), SUM(deleted = 1) FROM records").fetchone()
        return True, "", int(active or 0), int(deleted or 0)
    except sqlite3.Error as exc:
        return False, f"無法讀取：{exc}", None, None
    finally:
        conn.close()


def list_backups(db_path: str) -> list[BackupInfo]:
    """資料庫備份資料夾內的所有備份(最新的在前)，含筆數與是否可用。"""
    folder = backup_dir_for(db_path)
    stem = os.path.splitext(os.path.basename(db_path))[0]
    pat = re.compile(rf"^{re.escape(stem)}_backup_(?:([a-z_]+?)_)?"
                     r"(\d{8})_(\d{6})_\d{3}(?:_\d+)?\.db$")
    out: list[BackupInfo] = []
    if not os.path.isdir(folder):
        return out
    for entry in os.scandir(folder):
        m = pat.match(entry.name) if entry.is_file() else None
        if not m:
            continue
        try:
            st = entry.stat()
        except OSError:
            continue
        label_key = m.group(1) or ""
        try:
            when = datetime.strptime(m.group(2) + m.group(3), "%Y%m%d%H%M%S")
        except ValueError:                            # pragma: no cover - 防禦性
            when = datetime.fromtimestamp(st.st_mtime)
        info = BackupInfo(path=entry.path, time=when,
                          label=LABELS.get(label_key, label_key),
                          size=st.st_size)
        info.ok, info.problem, info.active, info.deleted = _inspect(entry.path)
        out.append(info)
    out.sort(key=lambda b: (b.time or datetime.min, b.path), reverse=True)
    return out


def restore_from_backup(db_path: str, backup_path: str) -> str:
    """把 backup_path 還原成正式資料庫；回傳「還原前」備份的路徑。失敗丟 RestoreError。"""
    ok, problem, _a, _d = _inspect(backup_path)
    if not ok:
        raise RestoreError(f"這份備份不能用來還原：{problem}")
    # v1.12.1：與正式匯入相同的檢查(-journal/-wal/-shm 暫存檔、試著獨佔鎖定一次)
    # 壞掉的資料庫允許放行，讓後續 shutil.copy2 留底並以正常備份取代。
    from src.services.formal_import import (_ensure_replaceable, _unique,
                                            remove_db_files)
    try:
        _ensure_replaceable(db_path, allow_corrupt=True)
    except StorageError as exc:
        raise RestoreError(f"資料庫正在被使用，請稍後再試：{exc}") from exc

    # 1. 先備份目前的資料庫(壞掉的檔案也照原樣複製一份，留作紀錄)
    before = None
    if os.path.exists(db_path):
        svc = SqliteBackupService(db_path, backup_dir_for(db_path), keep=0)
        before = svc.create_backup(label="before_restore")
        if before is None:
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
            stem = os.path.splitext(os.path.basename(db_path))[0]
            before = _unique(os.path.join(
                backup_dir_for(db_path),
                f"{stem}_backup_before_restore_{stamp}.db"))
            partial_before = before + ".partial"
            try:
                os.makedirs(os.path.dirname(before), exist_ok=True)
                shutil.copy2(db_path, partial_before)
                os.replace(partial_before, before)
            except OSError as exc:
                try:
                    if os.path.exists(partial_before):
                        os.remove(partial_before)
                except OSError:
                    pass
                raise RestoreError(f"無法先備份目前的資料庫，已中止還原：{exc}") from exc

    # 2. 複製到暫存檔 → 檢查 → 換成正式檔名
    staging = f"{db_path}.restoring_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}"
    done = False
    try:
        src = sqlite3.connect(Path(os.path.abspath(backup_path)).as_uri() + "?mode=ro",
                              uri=True, timeout=10)
        try:
            dst = sqlite3.connect(staging)
            try:
                src.backup(dst)
                check = dst.execute("PRAGMA quick_check").fetchone()[0]
                # 換上前再確認一次結構(避免檢查後備份檔被換掉)
                newer = _newer_schema_text(dst)
                foreign = not has_records_table(dst)
            finally:
                dst.close()
        finally:
            src.close()
        if str(check).lower() != "ok":
            raise RestoreError(f"還原後的檔案檢查未通過：{check}")
        if newer or foreign:
            raise RestoreError("這份備份不能用來還原："
                               + (newer or "不是本程式的資料庫"))
        try:
            _ensure_replaceable(db_path, allow_corrupt=True)
        except StorageError as exc:
            raise RestoreError(f"資料庫正在被使用，請稍後再試：{exc}") from exc
        os.replace(staging, db_path)
        done = True
    except RestoreError:
        raise
    except (OSError, sqlite3.Error) as exc:
        raise RestoreError(f"還原失敗，正式資料庫未被修改：{exc}") from exc
    finally:
        if not done:
            remove_db_files(staging)
    log.info("已從備份還原資料庫：%s（還原前備份：%s）", backup_path, before)
    return before or ""
