"""
SqliteRecordRepository
======================
以 Python 內建 sqlite3 實作的 RecordRepository(2026/11，DB 遷移第 2 天)。

這是程式唯一的正式資料存放處(第 4 天起畫面全部改走這裡)。

設計重點
--------
- 資料表 records：OQCRecord 全部欄位＋軟刪除(deleted/deleted_at/deleted_note)＋
  匯入來源列號(source_excel_row)＋匯入異常標記(import_flags)。
- 版本管理：PRAGMA user_version(目前 SCHEMA_VERSION=1)；日後加欄位在
  _MIGRATIONS 補一段升級即可。資料庫版本比程式新時拒絕開啟(避免舊程式寫壞新資料)。
- 日期一律存 ISO 文字：日期 YYYY-MM-DD；登錄時間 YYYY-MM-DD HH:MM:SS(四捨五入到秒)。
- 單號重複規則與 Excel 版一致：去頭尾空白＋不分大小寫比對、略過已刪除的紀錄；
  重複時拋 DuplicateDocumentError，使用者確認後以 allow_duplicate=True 再寫入。
  舊資料本來就有重複單號(使用者決定全部保留)，所以單號**不設 UNIQUE**，
  只對正規化單號(doc_key)建一般索引加速查詢。
- 每次寫入都在單一交易內完成(BEGIN IMMEDIATE：先取得寫入鎖再檢查重複 → 寫入)，
  任何錯誤整筆回滾。
- 單機單人使用：journal_mode 維持預設 DELETE(不用 WAL，資料庫只有一個檔案、
  備份/搬移單純)；synchronous=FULL；foreign_keys=ON(目前無外鍵，開著無成本、
  日後加關聯表可直接生效)。
- 資料庫檔不存在時**不會**自動建立空白資料庫(避免路徑設錯時默默從零開始)；
  需明確呼叫 create_database()。
"""
from __future__ import annotations

import os
import sqlite3
from datetime import date, datetime, timedelta

from src.models.oqc_record import OQCRecord
from src.services.record_repository import (RecordRepository, doc_key,
                                            duplicate_message)
from src.services.storage_errors import (BackupFailedError,
                                         DuplicateDocumentError,
                                         RecordConflictError, StorageError,
                                         StorageLockedError, StorageReadError)
from src.utils import helpers
from src.utils.logger import get_logger

log = get_logger("sqlite")

SCHEMA_VERSION = 1
LOCK_TIMEOUT_SECS = 5.0

DATE_FMT = "%Y-%m-%d"
DATETIME_FMT = "%Y-%m-%d %H:%M:%S"

_SCHEMA_V1 = """
CREATE TABLE records (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    month            INTEGER NOT NULL DEFAULT 0,          -- 月份
    date             TEXT,                                 -- 日期 YYYY-MM-DD
    customer         TEXT    NOT NULL DEFAULT '',          -- 客戶
    company          TEXT    NOT NULL DEFAULT '',          -- 公司
    document_number  TEXT    NOT NULL DEFAULT '',          -- 出通單號(原樣)
    doc_key          TEXT    NOT NULL DEFAULT '',          -- 單號比對鍵(去空白、大寫)
    shipment_type    TEXT    NOT NULL DEFAULT '',          -- 出口/國內
    report_type      TEXT    NOT NULL DEFAULT '',          -- 報告類型(顯示文字)
    report_type_raw  TEXT    NOT NULL DEFAULT '',          -- 匯入時非預期的報告類型原文
    quantity         INTEGER NOT NULL DEFAULT 0,           -- 數量(0=未填)
    box_count        INTEGER NOT NULL DEFAULT 0,           -- 箱數(0=未填)
    merged_box       TEXT    NOT NULL DEFAULT '',          -- 併箱
    transport        TEXT    NOT NULL DEFAULT '',          -- 運送方式 AIR/BOAT
    created_at       TEXT,                                 -- 登錄時間 YYYY-MM-DD HH:MM:SS
    created_at_text  TEXT    NOT NULL DEFAULT '',          -- 登錄時間原文
    deleted          INTEGER NOT NULL DEFAULT 0 CHECK (deleted IN (0, 1)),
    deleted_at       TEXT,                                 -- 刪除日期時間
    deleted_note     TEXT    NOT NULL DEFAULT '',          -- 刪除註記原文(例 DEL:2026/11/09)
    source_excel_row INTEGER,                              -- 匯入來源 Excel 列號
    import_flags     TEXT    NOT NULL DEFAULT '',          -- 匯入異常標記(逗號分隔)
    updated_at       TEXT                                  -- 最後修改時間
);
CREATE INDEX idx_records_doc_key ON records(doc_key);
CREATE INDEX idx_records_date ON records(date);
"""

# 版本升級：{目標版本: SQL}；從目前 user_version 依序執行到 SCHEMA_VERSION。
_MIGRATIONS: dict[int, str] = {
    1: _SCHEMA_V1,
}


class RecordNotFoundError(RecordConflictError):
    """指定的紀錄不存在、已刪除，或單號與預期不符(已被變動)。"""

    title = "資料已變動"


# ---------------------------------------------------------------------- #
# 轉換
# ---------------------------------------------------------------------- #
def date_to_text(value) -> str | None:
    if value is None or value == "":
        return None
    if isinstance(value, (datetime, date)):
        return value.strftime(DATE_FMT)
    parsed = helpers.parse_date_string(str(value))
    return parsed.strftime(DATE_FMT) if parsed else None


def text_to_date(text) -> datetime | None:
    if not text:
        return None
    try:
        return datetime.strptime(text, DATE_FMT)
    except ValueError:
        return helpers.parse_date_string(text)


def datetime_to_text(value) -> str | None:
    """datetime → 'YYYY-MM-DD HH:MM:SS'(四捨五入到秒，避免 Excel 小數誤差)。"""
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        dt = value
    elif isinstance(value, date):
        dt = datetime(value.year, value.month, value.day)
    else:
        dt = helpers.parse_datetime_string(str(value))
        if dt is None:
            return None
    if dt.microsecond:
        dt = (dt + timedelta(microseconds=500_000)).replace(microsecond=0)
    return dt.strftime(DATETIME_FMT)


def text_to_datetime(text) -> datetime | None:
    if not text:
        return None
    try:
        return datetime.strptime(text, DATETIME_FMT)
    except ValueError:
        return helpers.parse_datetime_string(text)


def record_to_row(record: OQCRecord) -> dict:
    """OQCRecord → 資料表欄位值(與 Excel 版寫入規則一致)。"""
    text = (record.created_at_text or "").strip()
    created = record.created_at
    if text:
        # Excel 版：手動文字原樣寫回，讀回時 created_at = 解析該文字
        created = helpers.parse_datetime_string(text)
    return {
        "month": int(record.month or 0),
        "date": date_to_text(record.date),
        "customer": (record.customer or "").strip(),
        "company": (record.company or "").strip(),
        "document_number": (record.document_number or "").strip(),
        "doc_key": doc_key(record.document_number),
        "shipment_type": (record.shipment_type or "").strip(),
        # 只存可辨識的報告類型(與 Excel 寫入 report_text_to_cell_value 一致)
        "report_type": helpers.report_value_to_text(
            helpers.report_text_to_value(record.report_type) or None),
        "quantity": int(record.quantity or 0),
        "box_count": int(record.box_count or 0),
        "merged_box": str(record.merged_box or "").strip(),
        "transport": str(record.transport or "").strip().upper(),
        "created_at": datetime_to_text(created),
        "created_at_text": text,
    }


def row_to_record(row: sqlite3.Row) -> OQCRecord:
    company = row["company"] or ""
    rec = OQCRecord(
        month=int(row["month"] or 0),
        date=text_to_date(row["date"]),
        customer=row["customer"] or "",
        company=company,
        document_number=row["document_number"] or "",
        shipment_type=row["shipment_type"] or "",
        report_type=row["report_type"] or "",
        quantity=int(row["quantity"] or 0),
        box_count=int(row["box_count"] or 0),
        merged_box=row["merged_box"] or "",
        transport=row["transport"] or "",
        created_at=text_to_datetime(row["created_at"]),
        created_at_text=row["created_at_text"] or "",
        record_id=int(row["id"]),
        legacy_company=company,
    )
    return rec


def _is_locked(exc: Exception) -> bool:
    msg = str(exc).lower()
    return "locked" in msg or "busy" in msg


def _locked_error(path: str) -> StorageLockedError:
    return StorageLockedError(
        f"資料庫目前被其他程式使用中，暫時無法寫入：\n{path}\n"
        "請稍候再試；若持續發生，請關閉其他開啟此資料庫的程式。")


# ---------------------------------------------------------------------- #
# 連線與結構
# ---------------------------------------------------------------------- #
def connect(path: str, *, enforce_delete_journal: bool = False) -> sqlite3.Connection:
    """開啟資料庫連線(autocommit 模式，交易由呼叫端以 BEGIN 控制)。

    enforce_delete_journal=True（建庫與寫入用）：確保日誌為 DELETE（單一檔案），
    避免純讀取時嘗試切換 journal_mode 觸發寫入鎖定。
    """
    conn = sqlite3.connect(path, timeout=LOCK_TIMEOUT_SECS,
                           isolation_level=None)
    conn.row_factory = sqlite3.Row
    try:
        conn.execute("PRAGMA foreign_keys = ON")
        conn.execute("PRAGMA synchronous = FULL")
        if enforce_delete_journal:
            mode = conn.execute("PRAGMA journal_mode").fetchone()[0]
            if str(mode).lower() != "delete":
                conn.execute("PRAGMA journal_mode = DELETE")
    except Exception:
        conn.close()
        raise
    return conn


def has_records_table(conn: sqlite3.Connection) -> bool:
    """是否有本程式的 records 資料表(用來辨識「不是本程式的資料庫」)。"""
    return conn.execute("SELECT 1 FROM sqlite_master WHERE type = 'table' "
                        "AND name = 'records'").fetchone() is not None


def ensure_schema(conn: sqlite3.Connection) -> None:
    """依 user_version 建立或升級資料表；版本比程式新時拒絕使用。"""
    version = conn.execute("PRAGMA user_version").fetchone()[0]
    if version > SCHEMA_VERSION:
        raise StorageReadError(
            f"資料庫版本({version})比程式支援的版本({SCHEMA_VERSION})新，"
            "請更新程式後再開啟。")
    if version == SCHEMA_VERSION:
        return
    conn.execute("BEGIN IMMEDIATE")
    try:
        version = conn.execute("PRAGMA user_version").fetchone()[0]
        if version > SCHEMA_VERSION:
            raise StorageReadError(
                f"資料庫版本({version})比程式支援的版本({SCHEMA_VERSION})新，"
                "請更新程式後再開啟。")
        for target in range(version + 1, SCHEMA_VERSION + 1):
            for stmt in _split_sql(_MIGRATIONS[target]):
                conn.execute(stmt)
            # sqlite3 PRAGMA 僅接受整數字面值，target 為 range 整數常數
            conn.execute(f"PRAGMA user_version = {int(target)}")  # nosemgrep: python.sqlalchemy.security.sqlalchemy-execute-raw-query.sqlalchemy-execute-raw-query
        conn.execute("COMMIT")
    except Exception:
        try:
            conn.execute("ROLLBACK")
        except sqlite3.Error:
            pass
        raise


def _split_sql(script: str) -> list[str]:
    """把多句 SQL 拆開(不使用 executescript，以免它自動 COMMIT 破壞交易)。"""
    lines = []
    for line in script.splitlines():
        cut = line.split("--", 1)[0]
        lines.append(cut)
    return [s.strip() for s in "\n".join(lines).split(";") if s.strip()]


def create_database(path: str) -> None:
    """建立新的空白資料庫(含資料表)；檔案已存在時只做結構檢查/升級。"""
    folder = os.path.dirname(os.path.abspath(path))
    os.makedirs(folder, exist_ok=True)
    conn = connect(path, enforce_delete_journal=True)
    try:
        ensure_schema(conn)
    finally:
        conn.close()


# ---------------------------------------------------------------------- #
class SqliteRecordRepository(RecordRepository):
    """SQLite 版資料存取(RecordRepository 的正式實作)。"""

    def __init__(self, db_path: str, backup_service=None):
        """backup_service：SqliteBackupService；有給時每次寫入前呼叫
        backup_if_due()(距上次備份未滿間隔就略過)，需要備份卻失敗 → 中止寫入。
        不給(預設)＝不自動備份(測試、匯入工具內部使用)。"""
        self.db_path = db_path
        self.backup_service = backup_service

    @classmethod
    def create(cls, db_path: str) -> "SqliteRecordRepository":
        """建立(或沿用)資料庫檔並回傳 repository。"""
        create_database(db_path)
        return cls(db_path)

    # ------------------------------------------------------------------ #
    def _open(self, *, for_write: bool = False) -> sqlite3.Connection:
        if not os.path.exists(self.db_path):
            raise FileNotFoundError(f"找不到資料庫檔：{self.db_path}")
        # v1.10.7：0 位元組或沒有本程式結構的檔案，不可在這裡自動建表(只有
        # create_database 能建)；否則損壞的資料庫會被當成空資料庫繼續使用，
        # 自動備份輪替還會逐步取代原本正常的備份。
        if os.path.getsize(self.db_path) == 0:
            raise StorageReadError(
                f"資料庫檔是空的(0 位元組)，可能已損壞：{self.db_path}\n"
                "請從備份還原，或在［設定］重新指定資料庫。")
        try:
            conn = connect(self.db_path, enforce_delete_journal=for_write)
        except sqlite3.Error as exc:
            if _is_locked(exc):
                raise _locked_error(self.db_path) from exc
            raise StorageReadError(f"無法開啟資料庫：{exc}") from exc
        try:
            # v1.12.1：版本號之外也要有 records 資料表(別的軟體的 SQLite 檔版本號可能也是 1)
            if (conn.execute("PRAGMA user_version").fetchone()[0] == 0
                    or not has_records_table(conn)):
                raise StorageReadError(
                    f"這個檔案不是本程式的資料庫(或結構已損壞)：{self.db_path}")
            ensure_schema(conn)
        except sqlite3.DatabaseError as exc:
            conn.close()
            if _is_locked(exc):
                raise _locked_error(self.db_path) from exc
            raise StorageReadError(f"無法讀取資料庫：{exc}") from exc
        except Exception:
            conn.close()
            raise
        return conn

    def _open_for_write(self) -> sqlite3.Connection:
        try:
            return self._open(for_write=True)
        except StorageError:
            raise
        except Exception as exc:
            raise StorageReadError(str(exc)) from exc

    def _run_read(self, work):
        """執行唯讀查詢，統一處理連線關閉與 sqlite3 例外轉譯。"""
        conn = self._open(for_write=False)
        try:
            return work(conn)
        except sqlite3.Error as exc:
            if _is_locked(exc):
                raise _locked_error(self.db_path) from exc
            raise StorageReadError(f"讀取資料庫失敗：{exc}") from exc
        finally:
            conn.close()

    def _begin(self, conn: sqlite3.Connection) -> None:
        try:
            conn.execute("BEGIN IMMEDIATE")      # 先取得寫入鎖：檢查與寫入不被插隊
        except sqlite3.OperationalError as exc:
            if _is_locked(exc):
                raise _locked_error(self.db_path) from exc
            raise

    def _backup_before_write(self) -> None:
        if self.backup_service is None or not os.path.exists(self.db_path):
            return
        due, path = self.backup_service.backup_if_due()
        if due and path is None:
            raise BackupFailedError(
                "無法建立資料庫備份（備份目錄可能不可寫或空間不足），"
                "為避免無法還原，已中止本次寫入。")

    def _run_write(self, work) -> object:
        """在單一交易內執行 work(conn)；任何例外整筆回滾。"""
        self._backup_before_write()
        conn = self._open_for_write()
        try:
            self._begin(conn)
            try:
                result = work(conn)
                conn.execute("COMMIT")
                return result
            except BaseException:
                try:
                    conn.execute("ROLLBACK")
                except sqlite3.Error:
                    pass
                raise
        except sqlite3.OperationalError as exc:
            if _is_locked(exc):
                raise _locked_error(self.db_path) from exc
            raise StorageError(f"資料庫寫入失敗：{exc}") from exc
        except sqlite3.Error as exc:
            raise StorageError(f"資料庫寫入失敗：{exc}") from exc
        finally:
            conn.close()

    # ------------------------------------------------------------------ #
    # 讀取
    # ------------------------------------------------------------------ #
    def list_records(self) -> list[OQCRecord]:
        rows = self._run_read(lambda conn: conn.execute(
            "SELECT * FROM records WHERE deleted = 0 ORDER BY id").fetchall())
        return [row_to_record(r) for r in rows]

    def list_customers(self) -> list[str]:
        rows = self._run_read(lambda conn: conn.execute(
            "SELECT customer FROM records WHERE deleted = 0 "
            "AND customer <> '' ORDER BY id").fetchall())
        # 依首次出現順序去重(dict 保留插入順序，查找為常數時間)。
        return list(dict.fromkeys(name for (name,) in rows))

    def list_export_rows(self, include_deleted: bool = False) -> list:
        """匯出 Excel 用：紀錄＋刪除註記＋報告類型原文(依紀錄編號排序)。"""
        from src.services.excel_exporter import ExportRow
        sql = "SELECT * FROM records"
        if not include_deleted:
            sql += " WHERE deleted = 0"
        # sqlite3 固定常數字串拼接（無任何外部輸入）
        rows = self._run_read(
            lambda conn: conn.execute(sql + " ORDER BY id").fetchall())  # nosemgrep: python.sqlalchemy.security.sqlalchemy-execute-raw-query.sqlalchemy-execute-raw-query
        return [ExportRow(record=row_to_record(r), deleted=bool(r["deleted"]),
                          deleted_note=r["deleted_note"] or "",
                          report_type_raw=r["report_type_raw"] or "")
                for r in rows]

    def get_record(self, record_id: int) -> OQCRecord | None:
        """依紀錄編號取得一筆(含已刪除者回 None)。"""
        row = self._run_read(lambda conn: conn.execute(
            "SELECT * FROM records WHERE id = ? AND deleted = 0",
            (record_id,)).fetchone())
        return row_to_record(row) if row else None

    # ------------------------------------------------------------------ #
    # 寫入
    # ------------------------------------------------------------------ #
    @staticmethod
    def _duplicate_row(conn, document_number: str,
                       exclude_id: int | None = None):
        """與單號重複的第一筆(未刪除)；比對鍵為 doc_key。沒有回 None。"""
        key = doc_key(document_number)
        if not key:
            return None
        sql = "SELECT * FROM records WHERE deleted = 0 AND doc_key = ?"
        params: list = [key]
        if exclude_id is not None:
            sql += " AND id <> ?"
            params.append(exclude_id)
        # sqlite3 參數化查詢，僅附加固定條件字面值
        return conn.execute(sql + " ORDER BY id LIMIT 1", params).fetchone()  # nosemgrep: python.sqlalchemy.security.sqlalchemy-execute-raw-query.sqlalchemy-execute-raw-query

    @classmethod
    def _check_duplicate(cls, conn, document_number: str,
                         exclude_id: int | None = None) -> None:
        if cls._duplicate_row(conn, document_number, exclude_id) is not None:
            key = doc_key(document_number)
            raise DuplicateDocumentError(duplicate_message(key), key)

    def find_duplicate(self, document_number: str,
                       exclude_id: int | None = None) -> OQCRecord | None:
        """唯讀查詢重複單號(存檔前彙整確認用)：不寫入、不觸發備份。"""
        row = self._run_read(
            lambda conn: self._duplicate_row(conn, document_number, exclude_id))
        return row_to_record(row) if row is not None else None

    def add_record(self, record: OQCRecord, *,
                   allow_duplicate: bool = False) -> int:
        # 登錄時間：未帶時以「按下儲存的當下」記錄；寫入成功後才回寫至 record，
        # 避免寫入失敗（如重複單號、備份失敗）時汙染呼叫端的物件。
        auto_created = None
        if record.created_at is None and not (record.created_at_text or "").strip():
            auto_created = datetime.now().replace(microsecond=0)

        def work(conn):
            if not allow_duplicate:
                self._check_duplicate(conn, record.document_number)
            values = record_to_row(record)
            if auto_created is not None:
                values["created_at"] = datetime_to_text(auto_created)
                values["created_at_text"] = ""
            values["updated_at"] = datetime_to_text(datetime.now())
            cols = ", ".join(values)
            marks = ", ".join("?" for _ in values)
            # sqlite3 參數化查詢；cols/marks 皆來自 record_to_row 內部固定鍵名
            cur = conn.execute(f"INSERT INTO records ({cols}) VALUES ({marks})",  # nosemgrep: python.sqlalchemy.security.sqlalchemy-execute-raw-query.sqlalchemy-execute-raw-query
                               list(values.values()))
            return int(cur.lastrowid)

        rid = self._run_write(work)
        if auto_created is not None:
            record.created_at = auto_created
        record.record_id = rid
        log.info("新增紀錄 #%d: %s (公司=%s)", rid, record.document_number,
                 record.company)
        return rid

    @staticmethod
    def _verify_identity(conn, record_id: int, identity_doc: str | None) -> None:
        row = conn.execute(
            "SELECT document_number, deleted FROM records WHERE id = ?",
            (record_id,)).fetchone()
        if row is None or row["deleted"]:
            raise RecordNotFoundError(
                "找不到這筆紀錄(可能已被刪除)。\n為避免寫錯資料，已中止本次操作。\n"
                "請重新整理後再試。")
        if identity_doc is None:
            return
        current = (row["document_number"] or "").strip()
        if current != (identity_doc or "").strip():
            raise RecordNotFoundError(
                f"這筆紀錄的出通單號已不是「{(identity_doc or '').strip()}」，"
                "可能已被修改。\n為避免寫錯資料，已中止本次操作。\n請重新整理後再試。")

    def update_record(self, record_id: int, record: OQCRecord, *,
                      expected_doc: str | None = None,
                      allow_duplicate: bool = False) -> None:
        identity_doc = expected_doc if expected_doc is not None \
            else record.document_number

        def work(conn):
            self._verify_identity(conn, record_id, identity_doc)
            if not allow_duplicate:
                self._check_duplicate(conn, record.document_number,
                                      exclude_id=record_id)
            values = record_to_row(record)
            # 經由系統編輯後一律清除舊匯入殘留的 report_type_raw，避免清空報告類型時舊異常文字復活
            values["report_type_raw"] = ""
            values["updated_at"] = datetime_to_text(datetime.now())
            assigns = ", ".join(f"{c} = ?" for c in values)
            # sqlite3 參數化查詢；assigns 欄位名皆來自 record_to_row 內部固定鍵名
            conn.execute(f"UPDATE records SET {assigns} WHERE id = ?",  # nosemgrep: python.sqlalchemy.security.sqlalchemy-execute-raw-query.sqlalchemy-execute-raw-query
                         [*values.values(), record_id])

        self._run_write(work)
        record.record_id = record_id
        log.info("更新紀錄 #%d: %s (公司=%s)", record_id,
                 record.document_number, record.company)

    def soft_delete_record(self, record_id: int,
                           document_number: str | None = None) -> None:
        now = datetime.now()

        def work(conn):
            self._verify_identity(conn, record_id, document_number)
            conn.execute(
                "UPDATE records SET deleted = 1, deleted_at = ?, "
                "deleted_note = ?, updated_at = ? WHERE id = ?",
                (datetime_to_text(now), f"DEL:{now.strftime('%Y/%m/%d')}",
                 datetime_to_text(now), record_id))

        self._run_write(work)
        log.info("軟刪除紀錄 #%d", record_id)

    # ------------------------------------------------------------------ #
    # 已刪除紀錄(v1.12.0：紀錄管理可查看並還原)
    # ------------------------------------------------------------------ #
    def list_deleted_records(self) -> list[OQCRecord]:
        """已刪除(軟刪除)的紀錄，最近刪除的在前。

        每筆額外帶 `deleted_note`(例 DEL:2026/11/16)與 `deleted_at_text` 屬性供畫面顯示。
        """
        rows = self._run_read(lambda conn: conn.execute(
            "SELECT * FROM records WHERE deleted = 1 "
            "ORDER BY deleted_at DESC, id DESC").fetchall())
        out = []
        for r in rows:
            rec = row_to_record(r)
            rec.deleted_note = r["deleted_note"] or ""
            rec.deleted_at_text = r["deleted_at"] or ""
            out.append(rec)
        return out

    def restore_record(self, record_id: int, document_number: str | None = None,
                       *, allow_duplicate: bool = False) -> None:
        """還原已刪除的紀錄(deleted 改回 0、清除刪除註記)。

        還原後若與其他未刪除紀錄的出通單號重複 → DuplicateDocumentError(可確認後
        以 allow_duplicate=True 再呼叫)；紀錄不存在、未刪除或單號不符 → RecordNotFoundError。
        """
        def work(conn):
            row = conn.execute(
                "SELECT document_number, deleted FROM records WHERE id = ?",
                (record_id,)).fetchone()
            if row is None or not row["deleted"]:
                raise RecordNotFoundError(
                    "找不到這筆已刪除的紀錄(可能已被還原)。\n請重新整理後再試。")
            if document_number is not None and \
                    (row["document_number"] or "").strip() != document_number.strip():
                raise RecordNotFoundError(
                    "這筆紀錄的出通單號與畫面不同，為避免還原錯誤已中止。\n請重新整理後再試。")
            if not allow_duplicate:
                self._check_duplicate(conn, row["document_number"] or "",
                                      exclude_id=record_id)
            conn.execute(
                "UPDATE records SET deleted = 0, deleted_at = NULL, deleted_note = '', "
                "updated_at = ? WHERE id = ?",
                (datetime_to_text(datetime.now()), record_id))

        self._run_write(work)
        log.info("還原已刪除紀錄 #%d", record_id)
