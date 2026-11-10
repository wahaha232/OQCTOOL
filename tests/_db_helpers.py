"""測試共用：建立暫存 SQLite 資料庫與設定檔(2026/11 DB 遷移後)。

所有資料皆為假資料，放在呼叫端給的暫存資料夾，不碰正式設定與資料。
"""
from __future__ import annotations

import os
from datetime import datetime

from src.models.oqc_record import OQCRecord
from src.services.sqlite_repository import SqliteRecordRepository
from src.utils.settings_manager import SettingsManager


def sample_record(i: int = 0, **kw) -> OQCRecord:
    base = dict(month=9, date=datetime(2026, 9, 8), customer=f"客戶{i}",
                company="力禾", document_number=f"SCO-T{i:03d}",
                shipment_type="出口", report_type="紙本",
                quantity=1000 + i, box_count=i + 1,
                created_at=datetime(2026, 9, 8, 9, 0, i % 60))
    base.update(kw)
    return OQCRecord(**base)


def make_db(folder, records=None, name: str = "oqc_test.db") -> str:
    """在 folder 建立資料庫並寫入 records(OQCRecord 清單)；回傳路徑。"""
    path = os.path.join(str(folder), name)
    repo = SqliteRecordRepository.create(path)
    for rec in records or []:
        repo.add_record(rec, allow_duplicate=True)
    return path


def make_settings(folder, db_path: str | None = None, **values) -> SettingsManager:
    sm = SettingsManager(os.path.join(str(folder), "settings.json"))
    if db_path:
        sm.set("db_file", db_path)
    for k, v in values.items():
        sm.set(k, v)
    sm.save(force=True)
    return sm


def make_context(folder, records=None, **values):
    """建立含資料庫的 AppContext(已 reload)。"""
    from src.ui.app_context import AppContext
    db = make_db(folder, records)
    ctx = AppContext(make_settings(folder, db, **values))
    ctx.reload()
    return ctx


def use_excel_as_db(ctx, xlsx: str, sheet: str | None = "NEW") -> str:
    """檢查腳本用：把樣本 Excel 匯入成旁邊的暫存資料庫並讓 ctx 改用它。

    取代舊版 ctx.configure(xlsx)；樣本 Excel 本身不會被修改。回傳資料庫路徑。
    """
    from src.services.excel_importer import import_excel
    db = os.path.splitext(xlsx)[0] + ".db"
    if os.path.exists(db):
        os.remove(db)
    import_excel(xlsx, sheet, db)
    ctx.excel_path = xlsx
    ctx.set_db_path(db)
    ctx.reload()
    return db


def db_records(ctx_or_path, include_deleted: bool = False):
    """直接從資料庫讀回紀錄(驗證寫入結果用)。"""
    path = getattr(ctx_or_path, "db_path", ctx_or_path)
    repo = SqliteRecordRepository(path)
    if include_deleted:
        return [row.record for row in repo.list_export_rows(include_deleted=True)]
    return repo.list_records()


def find_doc(ctx_or_path, doc: str):
    for r in db_records(ctx_or_path):
        if r.document_number == doc:
            return r
    return None
