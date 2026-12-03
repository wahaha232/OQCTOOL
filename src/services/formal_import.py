"""
正式匯入工具(DB 遷移第 3 天)
============================
給使用者「切換當天」自己按的 Excel → SQLite 正式匯入流程：

  1. 檢查目標資料庫：不存在／空白 → 可匯入；已有資料 → 拒絕，
     除非呼叫端明確指定 rebuild=True(重建)。
  2. 先把來源 Excel 備份一份(backup\\{檔名}_before_import_{時間}.xlsx，
     不計入輪替、不會被自動刪除)。之後的匯入與核對都讀這份備份，
     確保「備份、匯入、核對」用的是同一份內容(使用者同時改 Excel 也不受影響)。
  3. 重建時先用 sqlite3 backup API 備份舊資料庫
     (backup\\{資料庫}_backup_before_rebuild_{時間}.db，永不自動刪除)。
  4. 匯入到同資料夾的暫存檔(xxx.importing_{時間}.db)，每次都從空資料庫開始。
  5. 逐筆核對；把核對報告寫成 import_report_{時間}.txt(資料庫同層)。
  6. 核對一致 → 暫存檔換成正式目標檔；不一致 → 目標檔完全不動，
     暫存檔改名為 {資料庫}_import_failed_{時間}.db 留給使用者檢查。

本模組**不會寫入 config/settings.json**；是否改用新資料庫由呼叫端
(第 4 天的設定頁)依 outcome.ok 決定。
"""
from __future__ import annotations

import os
import sqlite3
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from src.services import excel_importer as imp
from src.services import sqlite_repository as sq
from src.services.backup_service import BackupService, SqliteBackupService
from src.services.storage_errors import BackupFailedError, StorageError
from src.utils.logger import get_logger

log = get_logger("formal_import")


class TargetNotEmptyError(StorageError):
    """目標資料庫已有資料，且未選擇重建。"""


class TargetUnusableError(StorageError):
    """目標檔無法當成資料庫開啟，或正被使用中，無法安全取代。"""


@dataclass
class TargetState:
    status: str            # missing / empty / has_data / unreadable
    record_count: int = 0  # 含已刪除
    detail: str = ""


@dataclass
class FormalImportOutcome:
    ok: bool = False                       # 核對一致且已成為正式資料庫
    db_path: str = ""                      # 目標資料庫
    report_path: str | None = None
    excel_backup_path: str | None = None
    db_backup_path: str | None = None      # 重建前的舊資料庫備份
    failed_db_path: str | None = None      # 不一致時保留的匯入結果
    report_error: str | None = None        # 核對報告寫入失敗的原因(與 ok 分開判斷)
    import_result: imp.ImportResult | None = None
    verify_result: imp.VerifyResult | None = None
    message: str = ""
    steps: list = field(default_factory=list)


def inspect_target(db_path: str) -> TargetState:
    """唯讀檢查目標資料庫狀態。"""
    if not os.path.exists(db_path):
        return TargetState("missing")
    if os.path.getsize(db_path) == 0:
        return TargetState("empty")
    uri = Path(os.path.abspath(db_path)).as_uri() + "?mode=ro"
    try:
        conn = sqlite3.connect(uri, uri=True, timeout=sq.LOCK_TIMEOUT_SECS)
        try:
            version = conn.execute("PRAGMA user_version").fetchone()[0]
            if version > sq.SCHEMA_VERSION:
                return TargetState(
                    "unreadable",
                    detail=(f"來自較新版本的程式(資料庫版本 {version}，"
                            f"目前只支援到 {sq.SCHEMA_VERSION})"))
            has_table = conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='records'"
            ).fetchone()
            if not has_table:
                other = conn.execute(
                    "SELECT COUNT(*) FROM sqlite_master WHERE type='table'"
                ).fetchone()[0]
                if other:
                    return TargetState("unreadable", detail="不是本程式的資料庫")
                return TargetState("empty")
            n = conn.execute("SELECT COUNT(*) FROM records").fetchone()[0]
        finally:
            conn.close()
    except sqlite3.Error as exc:
        return TargetState("unreadable", detail=str(exc))
    return TargetState("has_data" if n else "empty", record_count=int(n))


def _side_files(db_path: str) -> list[str]:
    return [db_path + s for s in ("-journal", "-wal", "-shm")
            if os.path.exists(db_path + s)]


def _ensure_replaceable(db_path: str, *, allow_corrupt: bool = False) -> None:
    """確認目標檔沒有殘留日誌、也沒被其他程式使用，才可以被取代。

    allow_corrupt=True（備份還原用）：目標檔本身毀損時（非 locked/busy）允許繼續，
    讓還原流程能用 shutil.copy2 留底並以正常備份取代。
    """
    if not os.path.exists(db_path):
        return
    if _side_files(db_path):
        raise TargetUnusableError(
            "目標資料庫旁有未完成的交易紀錄檔(-journal/-wal)，可能正被使用或上次異常結束。\n"
            "請先關閉所有使用此資料庫的程式後再試。")
    if os.path.getsize(db_path) == 0:
        return
    try:
        conn = sqlite3.connect(db_path, timeout=1, isolation_level=None)
        try:
            conn.execute("BEGIN EXCLUSIVE")
            conn.execute("ROLLBACK")
        finally:
            conn.close()
    except sqlite3.Error as exc:
        msg = str(exc).lower()
        is_locked = isinstance(exc, sqlite3.OperationalError) and (
            "locked" in msg or "busy" in msg)
        if allow_corrupt and isinstance(exc, sqlite3.DatabaseError) and not is_locked:
            return
        raise TargetUnusableError(f"目標資料庫正被使用中，無法取代：{exc}") from exc


def _stamp(now: datetime) -> str:
    return now.strftime("%Y%m%d_%H%M%S")


def _unique(path: str) -> str:
    base, ext = os.path.splitext(path)
    n, out = 2, path
    while os.path.exists(out):
        out = f"{base}_{n}{ext}"
        n += 1
    return out


def run_formal_import(xlsx_path: str, sheet_name: str | None, db_path: str, *,
                      rebuild: bool = False, progress=None,
                      excel_backup_dir: str | None = None,
                      db_backup_dir: str | None = None) -> FormalImportOutcome:
    """執行正式匯入。前置條件不符(目標已有資料、備份失敗…)時拋 StorageError，
    什麼都不會改動；匯入完成後不論核對結果都回傳 outcome(看 outcome.ok)。

    progress：可選 callback(百分比 0~100, 說明文字)。
    """
    def report(pct: int, text: str) -> None:
        out.steps.append(text)
        log.info("[%d%%] %s", pct, text)
        if progress is not None:
            progress(pct, text)

    db_path = os.path.abspath(db_path)
    out = FormalImportOutcome(db_path=db_path)
    now = datetime.now()
    stamp = _stamp(now)
    db_dir = os.path.dirname(db_path)
    db_stem = os.path.splitext(os.path.basename(db_path))[0]

    # 1. 前置檢查(此階段不改動任何檔案)
    report(0, "檢查來源 Excel 與目標資料庫")
    if not xlsx_path or not os.path.isfile(xlsx_path):
        raise StorageError(f"找不到來源 Excel：{xlsx_path}")
    state = inspect_target(db_path)
    if state.status == "unreadable":
        raise TargetUnusableError(
            f"目標檔無法當成本程式的資料庫使用（{state.detail}）。\n"
            "為避免覆蓋不明檔案，請改選其他位置，或先自行把這個檔案移走。")
    if state.status == "has_data" and not rebuild:
        raise TargetNotEmptyError(
            f"目標資料庫已有 {state.record_count} 筆資料，為避免覆蓋已中止。\n"
            "若確定要捨棄這個資料庫、重新從 Excel 匯入，請勾選「重建」"
            "（重建前會先備份舊資料庫）。")
    if state.status != "missing":
        _ensure_replaceable(db_path)

    # 2. 備份 Excel(匯入與核對都讀這份備份)
    report(5, "備份來源 Excel")
    xbak = BackupService(xlsx_path, excel_backup_dir, keep=0).create_backup(
        label="before_import")
    if xbak is None:
        raise BackupFailedError("無法備份來源 Excel，為安全起見已中止匯入。")
    out.excel_backup_path = xbak

    # 3. 重建：先備份舊資料庫
    if state.status == "has_data":
        report(10, "重建：備份舊資料庫")
        dbak = SqliteBackupService(db_path, db_backup_dir, keep=0).create_backup(
            label="before_rebuild")
        if dbak is None:
            raise BackupFailedError("無法備份舊資料庫，為安全起見已中止重建。")
        out.db_backup_path = dbak

    # 4. 匯入到暫存檔(每次從空資料庫開始)
    os.makedirs(db_dir, exist_ok=True)
    staging = _unique(os.path.join(db_dir, f"{db_stem}.importing_{stamp}.db"))
    report(15, "匯入資料中")

    def row_progress(done: int, total: int) -> None:
        if progress is not None and total:
            progress(15 + int(55 * done / total), f"匯入資料中（{done}/{total}）")

    try:
        out.import_result = imp.import_excel(xbak, sheet_name, staging,
                                             progress=row_progress)
        report(70, "逐筆核對中")
        out.verify_result = imp.verify_import(xbak, sheet_name, staging)
    except Exception:
        _remove_db(staging)
        raise

    # 5. 核對報告
    report(90, "寫入核對報告")
    out.report_path = _unique(os.path.join(db_dir, f"import_report_{stamp}.txt"))
    verified = out.verify_result.ok

    # 6. 啟用或保留
    if verified:
        try:
            # 先在暫存檔上確認筆數，再取代(v1.10.2)：先前取代後才檢查，
            # 不符時新檔已在目標位置、暫存檔已不在，無法保留供檢查。
            count = len(sq.SqliteRecordRepository(staging).list_records())
            if count != out.verify_result.db_active:
                raise StorageError(
                    f"匯入結果重新讀取筆數不符（{count}／{out.verify_result.db_active}）")
            _ensure_replaceable(db_path)
            os.replace(staging, db_path)
            out.ok = True
            out.message = "核對一致，匯入完成。"
        except Exception as exc:
            log.error("取代正式資料庫失敗：%s", exc)
            if os.path.exists(staging):
                try:
                    out.failed_db_path = _keep_failed(staging, db_dir, db_stem, stamp)
                except OSError as keep_exc:
                    log.error("保留匯入暫存檔失敗：%s", keep_exc)
                    out.failed_db_path = staging
            out.message = f"核對一致，但未能啟用匯入結果：{exc}"
    else:
        out.failed_db_path = _keep_failed(staging, db_dir, db_stem, stamp)
        out.message = "核對不一致，匯入結果未啟用；請查看核對報告。"
    # v1.10.5：報告寫入失敗與「資料庫是否已啟用」分開。先前報告寫入的例外會讓
    # 整個匯入被當成失敗，畫面還會說資料庫未被修改，與實際已切換不符。
    try:
        _write_report(out, xlsx_path, sheet_name, rebuild, state, now)
    except Exception as exc:
        log.error("寫入核對報告失敗：%s", exc)
        out.report_error = str(exc)
        try:                                   # 寫到一半的報告不保留(避免誤以為完整)
            if out.report_path and os.path.exists(out.report_path):
                os.remove(out.report_path)
        except OSError:
            pass
        out.report_path = None
        out.message += f"（但核對報告未建立：{exc}）"
    report(100, out.message)
    return out


def _keep_failed(staging: str, db_dir: str, db_stem: str, stamp: str) -> str:
    target = _unique(os.path.join(db_dir, f"{db_stem}_import_failed_{stamp}.db"))
    os.replace(staging, target)
    return target


def remove_db_files(path: str) -> None:
    """刪除指定 SQLite 資料庫檔及其可能殘留的日誌檔（-journal/-wal/-shm）。"""
    for s in ("", "-journal", "-wal", "-shm"):
        try:
            if os.path.exists(path + s):
                os.remove(path + s)
        except OSError:
            pass


_remove_db = remove_db_files


def _flag_rows(db_path: str) -> list[tuple[int, str, int]]:
    uri = Path(os.path.abspath(db_path)).as_uri() + "?mode=ro"
    conn = sqlite3.connect(uri, uri=True, timeout=sq.LOCK_TIMEOUT_SECS)
    try:
        return [(r[0], r[1], r[2]) for r in conn.execute(
            "SELECT source_excel_row, import_flags, deleted FROM records "
            "WHERE import_flags <> '' ORDER BY source_excel_row")]
    finally:
        conn.close()


def _write_report(out: FormalImportOutcome, xlsx_path: str,
                  sheet_name: str | None, rebuild: bool, state: TargetState,
                  now: datetime) -> None:
    res, v = out.import_result, out.verify_result
    yes = lambda b: "一致" if b else "不一致"          # noqa: E731
    lines = [
        "OQC紀錄表登打小幫手 — Excel 匯入核對報告",
        "=" * 40,
        f"執行時間：{now.strftime('%Y-%m-%d %H:%M:%S')}",
        f"來源 Excel：{xlsx_path}",
        f"工作表：{res.sheet_name}" + ("" if not sheet_name or res.sheet_name == sheet_name
                                     else f"（找不到設定的「{sheet_name}」，改用第一張）"),
        f"Excel 備份（匯入與核對都讀這份）：{out.excel_backup_path}",
        f"目標資料庫：{out.db_path}",
        f"目標原狀態：{ {'missing': '不存在', 'empty': '空白', 'has_data': f'已有 {state.record_count} 筆'}.get(state.status, state.status) }"
        + ("（重建）" if rebuild and state.status == "has_data" else ""),
    ]
    if out.db_backup_path:
        lines.append(f"舊資料庫備份：{out.db_backup_path}")
    lines += [
        "",
        "【總結】" + ("一致，已啟用新資料庫" if out.ok else out.message),
        "",
        "【筆數核對】",
        f"匯入總筆數：{res.total_rows}（未刪除 {res.active_rows}、已刪除 {res.deleted_rows}）",
        f"有效筆數 Excel／資料庫：{v.excel_active}／{v.db_active}　{yes(v.excel_active == v.db_active)}",
        f"已刪除筆數 Excel／資料庫：{v.excel_deleted}／{v.db_deleted}　{yes(v.excel_deleted == v.db_deleted)}",
        f"數量合計：{yes(v.qty_equal)}",
        f"箱數合計：{yes(v.box_equal)}",
        f"逐筆比對筆數：{v.rows_compared}",
        "",
        "【非預期差異】" + ("無" if not v.diffs else ""),
    ]
    for k, n in sorted(v.diffs.items()):
        lines.append(f"  - {k}：{n} 筆")
    if v.diff_rows:
        lines.append("  明細（Excel 列號：差異欄位）：")
        for row, name in sorted(v.diff_rows, key=lambda t: (t[0] or 0, t[1])):
            lines.append(f"    第 {row} 列：{name}")
    lines += ["", "【依處理規則刻意不同的地方】" + ("無" if not v.expected_diffs else "")]
    for k, n in sorted(v.expected_diffs.items()):
        lines.append(f"  - {k}：{n} 筆")
    lines += ["", "【匯入異常標記統計】" + ("無" if not res.flag_counts else "")]
    for code, n in sorted(res.flag_counts.items()):
        lines.append(f"  - {imp.FLAG_LABELS.get(code, code)}（{code}）：{n} 筆")
    db_for_flags = out.db_path if out.ok else out.failed_db_path
    if db_for_flags and os.path.exists(db_for_flags):
        rows = _flag_rows(db_for_flags)
        lines += ["", f"【異常列明細】共 {len(rows)} 列（Excel 列號：標記）"]
        for row, flags, deleted in rows:
            labels = "、".join(imp.FLAG_LABELS.get(c, c) for c in flags.split(","))
            lines.append(f"  第 {row} 列{'（已刪除）' if deleted else ''}：{labels}")
    if out.failed_db_path:
        lines += ["", f"未啟用的匯入結果（供檢查）：{out.failed_db_path}"]
    lines += ["", "處理規則：全部匯入、不丟棄；異常只標記(import_flags)，不自動修正資料。"]
    with open(out.report_path, "w", encoding="utf-8-sig") as f:
        f.write("\n".join(lines) + "\n")
