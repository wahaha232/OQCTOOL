"""Phase 2B — 讀寫精簡 回歸測試(方案 A~D)。

2026/11 DB 遷移後改為對 SQLite 版測試同樣的行為：
  方案 A  RecordsPage.refresh_data() 只用快取、不重讀；reload_data() 讀一次並更新快取
  方案 B  SettingsPage.refresh_data() 不讀取全部紀錄(只查資料庫狀態)
  方案 C  RecordEditDialog 編輯只寫入一次；紀錄已被刪除時擋下、不覆蓋
(原「load_sheets 會關閉 workbook」測試隨 Excel 工作表選單移除而刪除。)

全程使用暫存資料庫，不觸碰正式資料。
"""
import os
import sys
from datetime import datetime
from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from src.models.oqc_record import OQCRecord               # noqa: E402
from tests._db_helpers import make_context, sample_record  # noqa: E402


@pytest.fixture(scope="module")
def qapp():
    from PySide6.QtWidgets import QApplication
    return QApplication.instance() or QApplication([])


def _patch_dialogs(monkeypatch):
    from PySide6.QtWidgets import QMessageBox
    monkeypatch.setattr(QMessageBox, "information",
                        staticmethod(lambda *a, **k: QMessageBox.Ok))
    monkeypatch.setattr(QMessageBox, "warning",
                        staticmethod(lambda *a, **k: QMessageBox.Ok))
    monkeypatch.setattr(QMessageBox, "critical",
                        staticmethod(lambda *a, **k: QMessageBox.Ok))
    monkeypatch.setattr(QMessageBox, "question",
                        staticmethod(lambda *a, **k: QMessageBox.Yes))


# --------------------------------------------------------------------- #
# 方案 A
# --------------------------------------------------------------------- #
def test_records_refresh_data_uses_cache_without_reading(qapp):
    from src.ui.records_page import RecordsPage

    recs = [OQCRecord(month=9, date=datetime(2026, 9, 8), customer="A",
                      company="力禾", document_number="SCO-1", quantity=1000),
            OQCRecord(month=9, date=datetime(2026, 9, 8), customer="B",
                      company="力垣", document_number="SCO-2", quantity=2000)]

    def boom():
        raise AssertionError("refresh_data 不應讀取資料庫")

    ctx = SimpleNamespace(current_records=recs, has_database=lambda: True,
                          make_repository=boom)
    page = RecordsPage(ctx)
    page.refresh_data()
    assert page.table.rowCount() == 2


def test_records_reload_data_reads_and_updates_cache(qapp):
    from src.ui.records_page import RecordsPage

    recs = [OQCRecord(month=9, date=datetime(2026, 9, 8), customer="A",
                      company="力禾", document_number="SCO-1", quantity=1000)]
    called = {"n": 0}

    class _Repo:
        def list_records(self):
            called["n"] += 1
            return list(recs)

    ctx = SimpleNamespace(current_records=[], has_database=lambda: True,
                          make_repository=_Repo)
    page = RecordsPage(ctx)
    page.reload_data()
    assert called["n"] == 1
    assert ctx.current_records == recs
    assert page.table.rowCount() == 1


def test_refresh_all_pages_calls_refresh_data_only(monkeypatch):
    import src.ui.main_window as mw
    monkeypatch.setattr(mw, "log", MagicMock())

    pages = [SimpleNamespace(refresh_data=MagicMock()) for _ in range(5)]
    win = SimpleNamespace(pages=pages)

    mw.MainWindow.refresh_all_pages(win)

    assert all(p.refresh_data.called for p in pages)   # 五頁皆被刷新


# --------------------------------------------------------------------- #
# 方案 B
# --------------------------------------------------------------------- #
def test_settings_refresh_data_does_not_read_records(qapp, tmp_path, monkeypatch):
    from src.services.sqlite_repository import SqliteRecordRepository
    from src.ui.settings_page import SettingsPage

    ctx = make_context(tmp_path, [sample_record(0)])
    page = SettingsPage(ctx)
    counter = {"n": 0}
    orig = SqliteRecordRepository.list_records

    def wrapper(self):
        counter["n"] += 1
        return orig(self)

    monkeypatch.setattr(SqliteRecordRepository, "list_records", wrapper)
    page.refresh_data()
    assert counter["n"] == 0, f"refresh_data 不應讀全部紀錄，實際 {counter['n']}"
    assert "共 1 筆" in page.db_status_lbl.text()


# --------------------------------------------------------------------- #
# 方案 C
# --------------------------------------------------------------------- #
def test_edit_writes_once(qapp, tmp_path, monkeypatch):
    from src.services.sqlite_repository import SqliteRecordRepository
    from src.ui.record_edit_dialog import RecordEditDialog

    _patch_dialogs(monkeypatch)
    ctx = make_context(tmp_path, [sample_record(0, document_number="SCO-EDIT-1"),
                                  sample_record(1, document_number="SCO-EDIT-2")])
    rec = ctx.current_records[0]
    counter = {"n": 0}
    orig = SqliteRecordRepository.update_record

    def wrapper(self, *a, **k):
        counter["n"] += 1
        return orig(self, *a, **k)

    monkeypatch.setattr(SqliteRecordRepository, "update_record", wrapper)
    dlg = RecordEditDialog(rec, ctx)
    dlg.customer_edit.setText("客戶甲")
    dlg._validate_and_accept()
    assert counter["n"] == 1, f"編輯應只寫入一次，實際 {counter['n']}"
    assert any(r.customer == "客戶甲" for r in ctx.current_records)


def test_edit_blocked_when_record_deleted_meanwhile(qapp, tmp_path, monkeypatch):
    """原 R3(Excel 被外部修改)的資料庫版：編輯期間紀錄已被刪除 → 擋下不寫入。"""
    from src.services.sqlite_repository import SqliteRecordRepository
    from src.ui.record_edit_dialog import RecordEditDialog

    _patch_dialogs(monkeypatch)
    ctx = make_context(tmp_path, [sample_record(0, document_number="SCO-EDIT-1"),
                                  sample_record(1, document_number="SCO-EDIT-2")])
    rec = ctx.current_records[0]
    dlg = RecordEditDialog(rec, ctx)
    SqliteRecordRepository(ctx.db_path).soft_delete_record(rec.record_id)

    accepted = {"n": 0}
    monkeypatch.setattr(RecordEditDialog, "accept",
                        lambda self: accepted.__setitem__("n", accepted["n"] + 1))
    dlg.customer_edit.setText("客戶乙")
    dlg._validate_and_accept()             # 不得拋出例外

    assert accepted["n"] == 0              # 擋下 → 未 accept
    left = SqliteRecordRepository(ctx.db_path).list_records()
    assert [r.document_number for r in left] == ["SCO-EDIT-2"]
    assert all(r.customer != "客戶乙" for r in left)
