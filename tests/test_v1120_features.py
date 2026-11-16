"""v1.12.0 新功能測試：已刪除紀錄還原、從備份還原、關閉前提醒、
編輯保留登錄時間(見 test_phase1_regressions)、公司清單、月份欄顯示。樣本皆為假資料。"""
from __future__ import annotations

import os
from datetime import datetime

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication, QMessageBox  # noqa: E402

from tests._db_helpers import make_context, sample_record  # noqa: E402


@pytest.fixture(scope="module")
def qapp():
    return QApplication.instance() or QApplication([])


def _yes(monkeypatch):
    monkeypatch.setattr(QMessageBox, "question", lambda *a, **k: QMessageBox.Yes)
    monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: None)
    monkeypatch.setattr(QMessageBox, "warning", lambda *a, **k: None)


# ---------------------------------------------------------------- 已刪除紀錄還原
def test_repository_list_and_restore_deleted(tmp_path):
    from src.services.record_repository import DuplicateDocumentError
    ctx = make_context(tmp_path, [sample_record(0), sample_record(1)])
    repo = ctx.make_repository()
    rid = ctx.current_records[0].record_id
    repo.soft_delete_record(rid)
    deleted = repo.list_deleted_records()
    assert [r.record_id for r in deleted] == [rid]
    assert deleted[0].deleted_note.startswith("DEL:")
    repo.restore_record(rid, deleted[0].document_number)
    assert repo.list_deleted_records() == []
    assert len(repo.list_records()) == 2
    # 還原後與現有紀錄單號重複 → 需確認
    repo.soft_delete_record(rid)
    from src.models.oqc_record import OQCRecord  # noqa: F401
    repo.add_record(sample_record(5, document_number=deleted[0].document_number),
                    allow_duplicate=True)
    with pytest.raises(DuplicateDocumentError):
        repo.restore_record(rid)
    repo.restore_record(rid, allow_duplicate=True)
    assert len(repo.list_records()) == 3


def test_records_page_shows_and_restores_deleted(qapp, tmp_path, monkeypatch):
    from src.ui.records_page import RecordsPage
    _yes(monkeypatch)
    ctx = make_context(tmp_path, [sample_record(0), sample_record(1)])
    page = RecordsPage(ctx)
    page.refresh_data()
    page.select_record_id(ctx.current_records[0].record_id)
    page.delete_selected()
    assert len(ctx.current_records) == 1
    page.show_deleted_chk.setChecked(True)
    assert len(page._rows) == 1 and "已刪除" in page.count_lbl.text()
    assert page.restore_btn.isVisibleTo(page) and not page.delete_btn.isVisibleTo(page)
    assert not page.edit_btn.isEnabled()
    page.table.setCurrentCell(0, 0)
    page.restore_selected()
    assert len(ctx.current_records) == 2 and page._rows == []
    page.show_deleted_chk.setChecked(False)
    assert len(page._rows) == 2 and page.delete_btn.isVisibleTo(page)


# ---------------------------------------------------------------- 從備份還原
def test_restore_from_backup_roundtrip(tmp_path):
    from src.services import db_restore
    ctx = make_context(tmp_path, [sample_record(0), sample_record(1)])
    svc = ctx.make_backup_service()
    good = svc.create_backup()
    repo = ctx.make_repository()
    repo.add_record(sample_record(2))                      # 備份之後又新增 1 筆
    infos = db_restore.list_backups(ctx.db_path)
    assert infos[0].path == good and infos[0].ok and infos[0].active == 2
    before = db_restore.restore_from_backup(ctx.db_path, good)
    assert len(repo.list_records()) == 2                    # 回到備份時的狀態
    assert os.path.exists(before) and "before_restore" in before
    labels = {b.label for b in db_restore.list_backups(ctx.db_path)}
    assert "還原前" in labels
    db_restore.restore_from_backup(ctx.db_path, before)     # 選錯了可以再還原回來
    assert len(repo.list_records()) == 3


def test_restore_rejects_bad_backup_and_keeps_db(tmp_path):
    from src.services import db_restore
    ctx = make_context(tmp_path, [sample_record(0)])
    folder = db_restore.backup_dir_for(ctx.db_path)
    os.makedirs(folder, exist_ok=True)
    stem = os.path.splitext(os.path.basename(ctx.db_path))[0]
    bad = os.path.join(folder, f"{stem}_backup_20261116_090000_000.db")
    open(bad, "wb").close()
    before = open(ctx.db_path, "rb").read()
    info = db_restore.list_backups(ctx.db_path)[0]
    assert not info.ok and "空" in info.problem
    with pytest.raises(db_restore.RestoreError):
        db_restore.restore_from_backup(ctx.db_path, bad)
    assert open(ctx.db_path, "rb").read() == before
    assert not [f for f in os.listdir(os.path.dirname(ctx.db_path)) if ".restoring_" in f]


def test_restore_dialog_and_settings_reload(qapp, tmp_path, monkeypatch):
    from src.ui.restore_dialog import RestoreDialog
    _yes(monkeypatch)
    ctx = make_context(tmp_path, [sample_record(0)])
    ctx.make_backup_service().create_backup()
    ctx.make_repository().add_record(sample_record(1))
    dlg = RestoreDialog(ctx.db_path)
    assert dlg.table.rowCount() == 1 and dlg.restore_btn.isEnabled()
    assert dlg.restore_selected(confirm=False) and dlg.restored
    ctx.reload()
    assert len(ctx.current_records) == 1


# ---------------------------------------------------------------- 關閉前提醒
def test_entry_unsaved_detection(qapp, tmp_path):
    from src.ui.entry_page import EntryPage
    ctx = make_context(tmp_path, [])
    page = EntryPage(ctx)
    page.clear_form()
    assert not page.has_unsaved_input()
    page.doc_edit.setText("SCO-123")
    assert page.has_unsaved_input()
    page.clear_form()
    page.keep_fields_chk.setChecked(True)
    page.customer_combo.setCurrentText("客戶A")             # 刻意保留的客戶不算
    assert not page.has_unsaved_input()
    page.quantity_edit.setValue(5)
    assert page.has_unsaved_input()


def test_main_window_close_asks_when_unsaved(qapp, tmp_path, monkeypatch):
    from PySide6.QtGui import QCloseEvent
    from src.ui.main_window import MainWindow
    ctx = make_context(tmp_path, [])
    win = MainWindow(ctx)
    asked = []
    monkeypatch.setattr(MainWindow, "confirm_discard_unsaved",
                        lambda self: asked.append(1) or False)
    ev = QCloseEvent()
    win.closeEvent(ev)
    assert asked and not ev.isAccepted()                    # 選「返回登打」→ 不關閉
    monkeypatch.undo()
    win.entry.clear_form()
    ev2 = QCloseEvent()
    win.closeEvent(ev2)                                     # 沒有未存內容 → 直接關閉
    assert ev2.isAccepted()


# ---------------------------------------------------------------- 公司清單、月份欄
def test_entry_company_choices_popup(qapp, tmp_path):
    from src.services import company_detector as cd
    from src.ui.entry_page import EntryPage
    ctx = make_context(tmp_path, [])
    page = EntryPage(ctx)
    page.show()
    page.doc_edit.setText("220-26T4A0001")                  # 沒有英文前綴 → 可選公司
    assert not page.company_display.isReadOnly()
    page.show_company_choices()
    model = page._company_completer.completionModel()
    assert [model.index(i, 0).data() for i in range(model.rowCount())] == \
        list(cd.COMPANIES_DISPLAY)
    page.close()


def test_records_month_cell_follows_date():
    from src.models.oqc_record import OQCRecord
    from src.ui.records_page import _month_cell
    assert _month_cell(OQCRecord(month=4, date=datetime(2026, 6, 3))) == "6"
    assert _month_cell(OQCRecord(month=4, date=None)) == "4"
    assert _month_cell(OQCRecord(month=0, date=None)) == "—"


# ---------------------------------------------------------------- v1.12.1
def test_display_month_and_export_follow_date(tmp_path):
    from src.services import excel_exporter as ex
    from src.utils import helpers
    from src.models.oqc_record import OQCRecord
    assert helpers.display_month(OQCRecord(month=4, date=datetime(2026, 8, 1))) == 8
    assert helpers.display_month(OQCRecord(month=4, date=None)) == 4
    assert helpers.display_month(OQCRecord(month=0, date=None)) is None
    row = ex.ExportRow(OQCRecord(month=4, date=datetime(2026, 8, 1), customer="客戶A",
                                 document_number="SCO-1"))
    assert ex.row_values(row, False)[0] == 8


def test_foreign_sqlite_with_version_is_rejected(tmp_path):
    import sqlite3
    from src.services import db_restore
    from src.services import sqlite_repository as sq
    from src.services.storage_errors import StorageReadError
    db = str(tmp_path / "other.db")
    c = sqlite3.connect(db)
    c.execute("CREATE TABLE things(x)")
    c.execute("PRAGMA user_version = 1")                    # 版本號剛好也是 1
    c.commit()
    c.close()
    with pytest.raises(StorageReadError, match="不是本程式的資料庫"):
        sq.SqliteRecordRepository(db).list_records()
    ok, problem, _a, _d = db_restore._inspect(db)
    assert not ok and problem == "不是本程式的資料庫"


def test_restore_refuses_when_side_files_exist(tmp_path):
    from src.services import db_restore
    ctx = make_context(tmp_path, [sample_record(0)])
    good = ctx.make_backup_service().create_backup()
    before = open(ctx.db_path, "rb").read()
    open(ctx.db_path + "-shm", "wb").close()               # 有其他程式開著(WAL 共用記憶體檔)
    with pytest.raises(db_restore.RestoreError, match="正在被使用"):
        db_restore.restore_from_backup(ctx.db_path, good)
    assert open(ctx.db_path, "rb").read() == before
    os.remove(ctx.db_path + "-shm")


def test_close_flag_is_reset(qapp, tmp_path):
    from PySide6.QtGui import QCloseEvent
    from src.ui.main_window import MainWindow
    win = MainWindow(make_context(tmp_path, []))
    win._quit_confirmed = True
    win.closeEvent(QCloseEvent())
    assert win._quit_confirmed is False


# ---------------------------------------------------------------- v1.12.2
def test_restore_rejects_newer_schema_backup(tmp_path):
    """較新版本程式的備份：清單標示不可用，強行還原也會被擋，正式資料庫不動。"""
    import sqlite3
    from src.services import db_restore
    from src.services import sqlite_repository as sq
    ctx = make_context(tmp_path, [sample_record(0)])
    newer = ctx.make_backup_service().create_backup()
    c = sqlite3.connect(newer)
    c.execute(f"PRAGMA user_version = {sq.SCHEMA_VERSION + 1}")
    c.commit()
    c.close()
    info = [b for b in db_restore.list_backups(ctx.db_path) if b.path == newer][0]
    assert not info.ok and "較新版本" in info.problem
    before = open(ctx.db_path, "rb").read()
    with pytest.raises(db_restore.RestoreError, match="較新版本"):
        db_restore.restore_from_backup(ctx.db_path, newer)
    assert open(ctx.db_path, "rb").read() == before
    assert len(ctx.make_repository().list_records()) == 1


def test_fallback_before_restore_backup_is_listed(tmp_path, monkeypatch):
    """一般備份方式失敗時改用檔案複製的「還原前」備份，也要出現在清單裡。"""
    from src.services import backup_service as bs
    from src.services import db_restore
    ctx = make_context(tmp_path, [sample_record(0)])
    good = ctx.make_backup_service().create_backup()
    monkeypatch.setattr(bs.SqliteBackupService, "create_backup",
                        lambda self, label=None: None)
    before = db_restore.restore_from_backup(ctx.db_path, good)
    monkeypatch.undo()
    listed = {b.path: b for b in db_restore.list_backups(ctx.db_path)}
    assert before in listed and listed[before].label == "還原前" and listed[before].ok


def test_settings_warns_when_restored_db_unreadable(qapp, tmp_path, monkeypatch):
    from src.ui import restore_dialog
    from src.ui.settings_page import SettingsPage
    ctx = make_context(tmp_path, [sample_record(0)])
    page = SettingsPage(ctx)
    warned = []
    monkeypatch.setattr(QMessageBox, "warning", lambda *a, **k: warned.append(a[2]))

    class _Fake:
        restored = True

        def __init__(self, *a, **k):
            pass

        def exec(self):
            open(ctx.db_path, "wb").close()             # 模擬還原後讀不到
    monkeypatch.setattr(restore_dialog, "RestoreDialog", _Fake)
    page.open_restore_dialog()
    assert warned and "還原前" in warned[0]
