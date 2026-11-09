"""Phase 2B — Excel I/O 精簡 回歸測試(方案 A~D)。

涵蓋：
  方案 A  RecordsPage.refresh_from_cache() 不重讀 Excel；MainWindow 優先使用它
  方案 D  delete 成功／mismatch 路徑改以快取重繪
  方案 B  SettingsPage.refresh_data() 只載入 Excel 一次；load_sheets() 會關閉
  方案 C  RecordEditDialog 編輯流程只使用單一 service，且 R3 仍生效

全程使用 temporary Excel，不觸碰正式資料。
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

HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
           "報告類型(1紙本/2電子)", "刪除註記", "數量", "箱數", "登錄時間"]


@pytest.fixture(scope="module")
def qapp():
    from PySide6.QtWidgets import QApplication
    return QApplication.instance() or QApplication([])


def _make_book(path, docs):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(HEADERS)
    for i, doc in enumerate(docs):
        ws.append([9, datetime(2026, 9, 8), f"客戶{i}", "力禾", doc,
                   "出口", "1", None, 1000 + i, i, datetime(2026, 9, 8, 9, 0, i)])
    wb.save(path)
    wb.close()


def _settings(tmp_path, xlsx):
    from src.utils.settings_manager import SettingsManager
    sm = SettingsManager(str(tmp_path / "settings.json"))
    sm.set("excel_file", xlsx)
    sm.set("sheet_name", "NEW")
    sm.save()
    return sm


def _count_load_workbook(monkeypatch):
    import openpyxl
    counter = {"n": 0}
    orig = openpyxl.load_workbook

    def wrapper(*a, **k):
        counter["n"] += 1
        return orig(*a, **k)

    monkeypatch.setattr(openpyxl, "load_workbook", wrapper)
    return counter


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
        raise AssertionError("refresh_data 不應呼叫 make_service()")

    ctx = SimpleNamespace(current_records=recs, excel_path="x", make_service=boom)
    page = RecordsPage(ctx)
    page.refresh_data()
    assert page.table.rowCount() == 2


def test_records_reload_data_reads_and_updates_cache(qapp):
    from src.ui.records_page import RecordsPage

    recs = [OQCRecord(month=9, date=datetime(2026, 9, 8), customer="A",
                      company="力禾", document_number="SCO-1", quantity=1000)]

    class _Svc:
        def load(self):
            return None

        def read_all(self):
            return list(recs)

        def close(self):
            return None

    called = {"n": 0}

    def make_service():
        called["n"] += 1
        return _Svc()

    # 2026/11(DB 遷移)：UI 改經由 make_repository() 讀取；
    # 仍以同一個 make_service 為底，驗證「呼叫一次、更新快取」的預期不變。
    from src.services.record_repository import ExcelRecordRepository
    ctx = SimpleNamespace(current_records=[], excel_path="x",
                          make_service=make_service,
                          make_repository=lambda: ExcelRecordRepository(
                              make_service))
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
def test_settings_refresh_data_loads_workbook_once(qapp, tmp_path, monkeypatch):
    xlsx = str(tmp_path / "s.xlsx")
    _make_book(xlsx, ["SCO-1"])
    from src.ui.app_context import AppContext
    from src.ui.settings_page import SettingsPage

    counter = _count_load_workbook(monkeypatch)
    sm = _settings(tmp_path, xlsx)
    page = SettingsPage(AppContext(sm))
    counter["n"] = 0                        # 排除建構期間
    page.refresh_data()
    assert counter["n"] == 1, f"refresh_data 應只載入一次，實際 {counter['n']}"


def test_settings_load_sheets_closes_service(qapp, tmp_path, monkeypatch):
    xlsx = str(tmp_path / "s.xlsx")
    _make_book(xlsx, ["SCO-1"])
    from src.services.excel_service import ExcelService
    from src.ui.app_context import AppContext
    from src.ui.settings_page import SettingsPage

    closed = {"n": 0}
    orig_close = ExcelService.close

    def tracked(self):
        closed["n"] += 1
        return orig_close(self)

    monkeypatch.setattr(ExcelService, "close", tracked)
    sm = _settings(tmp_path, xlsx)
    page = SettingsPage(AppContext(sm))
    page.load_sheets()
    assert closed["n"] >= 1                 # 不再洩漏 workbook


# --------------------------------------------------------------------- #
# 方案 C
# --------------------------------------------------------------------- #
def _edit_env(tmp_path, monkeypatch):
    xlsx = str(tmp_path / "e.xlsx")
    _make_book(xlsx, ["SCO-EDIT-1", "SCO-EDIT-2"])
    from src.services.excel_service import ExcelService
    svc = ExcelService(xlsx, "NEW")
    svc.load()
    rec = svc.find_by_document("SCO-EDIT-1")
    svc.close()
    from src.ui.app_context import AppContext
    ctx = AppContext(_settings(tmp_path, xlsx))
    ctx.reload()
    return xlsx, ctx, rec


def test_edit_uses_single_load(qapp, tmp_path, monkeypatch):
    from src.ui.record_edit_dialog import RecordEditDialog

    _patch_dialogs(monkeypatch)
    xlsx, ctx, rec = _edit_env(tmp_path, monkeypatch)
    counter = _count_load_workbook(monkeypatch)

    dlg = RecordEditDialog(rec, ctx)
    counter["n"] = 0
    dlg._validate_and_accept()
    # 1 = 對話框單一 service 的 load；1 = 結束後 context.reload()。舊流程為 3。
    assert counter["n"] == 2, f"編輯應載入 2 次(含 reload)，實際 {counter['n']}"


def test_edit_r3_blocks_write_when_file_changes(qapp, tmp_path, monkeypatch):
    from src.services.excel_service import ExcelService
    from src.ui.record_edit_dialog import RecordEditDialog

    _patch_dialogs(monkeypatch)
    xlsx, ctx, rec = _edit_env(tmp_path, monkeypatch)
    before = os.path.getsize(xlsx)

    # 在 load 後、update_record 前模擬外部修改(改 mtime)→ R3 應擋下寫入
    orig_ensure = ExcelService.ensure_save_columns

    def touch_after(self):
        out = orig_ensure(self)
        st = os.stat(xlsx)
        os.utime(xlsx, (st.st_atime, st.st_mtime + 100))
        return out

    monkeypatch.setattr(ExcelService, "ensure_save_columns", touch_after)

    accepted = {"n": 0}
    monkeypatch.setattr(RecordEditDialog, "accept",
                        lambda self: accepted.__setitem__("n", accepted["n"] + 1))

    dlg = RecordEditDialog(rec, ctx)
    dlg._validate_and_accept()             # 不得拋出例外

    assert accepted["n"] == 0              # R3 擋下 → 未 accept
    # 內容未被覆蓋(僅 mtime 被動過，檔案大小不變)
    assert os.path.getsize(xlsx) == before
