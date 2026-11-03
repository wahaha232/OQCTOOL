"""Phase 1 低風險修正 — 回歸測試(TASK 1~5)。

涵蓋：
  TASK 1  RecordsPage 數量/箱數欄以真實數值排序(顯示格式不變)
  TASK 2  備份保留政策 UI 文案與 BackupService 保留行為一致
  TASK 3  編輯路徑使用 ensure_save_columns()，缺必要欄位時可正確補齊
  TASK 4  refresh_all_pages() 不再靜默吞例外，仍會留下錯誤紀錄
  TASK 5  AppContext.reload() 於 load/read_all 例外時仍會 close()

全程使用 temporary Excel / settings，不觸碰正式資料。
"""
import os
import sys
from datetime import datetime
from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

# 需在 import PySide6 之前設定，避免測試環境無顯示裝置時崩潰。
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from src.models.oqc_record import OQCRecord                       # noqa: E402
from src.services.backup_service import BackupService             # noqa: E402
from src.services.excel_service import (CREATED_AT_HEADER,        # noqa: E402
                                        ExcelService)
from src.utils.settings_manager import SettingsManager             # noqa: E402


@pytest.fixture(scope="module")
def qapp():
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    yield app


# --------------------------------------------------------------------- #
# TASK 1 — RecordsPage 數值排序
# --------------------------------------------------------------------- #
class _Ctx:
    """RecordsPage 排序測試用的最小 context。"""
    def __init__(self, records):
        self.current_records = records
        self.excel_path = ""


def _records_by_col(values, *, qty=True):
    recs = []
    for i, v in enumerate(values):
        rec = OQCRecord(month=9, date=datetime(2026, 9, 8),
                        customer=f"客戶{i}", company="力禾",
                        document_number=f"SCO-{i:03d}", shipment_type="出口",
                        report_type="紙本")
        if qty:
            rec.quantity = v
        else:
            rec.box_count = v
        recs.append(rec)
    return recs


def test_quantity_column_sorts_numerically(qapp):
    from PySide6.QtCore import Qt
    from src.ui.records_page import C_QTY, RecordsPage

    raw = [99, 100, 999, 1000, 1200]
    page = RecordsPage(_Ctx(_records_by_col(raw)))
    page.apply_filter()
    page.table.sortItems(C_QTY, Qt.AscendingOrder)

    texts = [page.table.item(i, C_QTY).text() for i in range(page.table.rowCount())]
    # 顯示格式維持 K 縮寫；排序依實際數值(舊行為會得到 1000,1200,100,99,999 等)
    assert texts == ["0.099K", "0.1K", "0.999K", "1K", "1.2K"], texts

    page.table.sortItems(C_QTY, Qt.DescendingOrder)
    texts_desc = [page.table.item(i, C_QTY).text()
                  for i in range(page.table.rowCount())]
    assert texts_desc == ["1.2K", "1K", "0.999K", "0.1K", "0.099K"], texts_desc


def test_quantity_column_keeps_display_and_tooltip(qapp):
    from src.ui.records_page import C_QTY, RecordsPage

    page = RecordsPage(_Ctx(_records_by_col([1200])))
    page.apply_filter()
    item = page.table.item(0, C_QTY)
    assert item.text() == "1.2K"          # 顯示格式不變
    assert item.toolTip() == "1,200"      # 完整數量 tooltip 仍在


def test_box_column_sorts_numerically(qapp):
    from PySide6.QtCore import Qt
    from src.ui.records_page import C_BOX, RecordsPage

    page = RecordsPage(_Ctx(_records_by_col([999, 1000, 100], qty=False)))
    page.apply_filter()
    page.table.sortItems(C_BOX, Qt.AscendingOrder)

    texts = [page.table.item(i, C_BOX).text() for i in range(page.table.rowCount())]
    # 千分位顯示不變，排序依數值(舊行為 1,000 會排在最前)
    assert texts == ["100", "999", "1,000"], texts


# --------------------------------------------------------------------- #
# TASK 2 — 備份保留政策
# --------------------------------------------------------------------- #
def _make_source(tmp_path) -> str:
    src = str(tmp_path / "oqc.xlsx")
    with open(src, "wb") as f:
        f.write(b"PK\x03\x04 fake xlsx payload")
    return src


def test_default_keep_is_30_and_prunes(tmp_path):
    sm = SettingsManager(str(tmp_path / "settings.json"))
    assert sm.get_int("keep_backups") == 30          # 預設值未被改動

    src = _make_source(tmp_path)
    bdir = str(tmp_path / "backup")
    svc = BackupService(src, bdir, keep=30)
    for _ in range(35):
        svc.create_backup()

    backups = [n for n in os.listdir(bdir) if n.endswith(".xlsx")]
    assert len(backups) == 30                         # 超過保留數量即被清理
    assert os.path.exists(src)                        # 正式來源檔永不刪除


def test_backup_note_reflects_retention(qapp, tmp_path):
    from src.ui.app_context import AppContext
    from src.ui.settings_page import SettingsPage

    sm = SettingsManager(str(tmp_path / "settings.json"))
    assert sm.get_int("keep_backups") == 30
    page = SettingsPage(AppContext(sm))
    text = page.backup_note.text()
    assert "30" in text
    assert "自動刪除" in text                          # 不再是「永久保留」
    assert "永久保留" not in text


# --------------------------------------------------------------------- #
# TASK 3 — 編輯路徑補齊必要欄位
# --------------------------------------------------------------------- #
_EDIT_HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
                 "報告類型(1紙本/2電子)"]


def _make_book_without_optional(path: str):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(_EDIT_HEADERS)
    ws.append([9, datetime(2026, 9, 8), "晶睿", "力禾", "SCO-EDIT-001", "出口", "1"])
    wb.save(path)
    wb.close()


def test_ensure_optional_columns_does_not_add_created_at(tmp_path):
    """確認 Review 的差異成立：ensure_optional_columns() 不會補「登錄時間」。"""
    path = str(tmp_path / "old.xlsx")
    _make_book_without_optional(path)
    svc = ExcelService(path, "NEW")
    svc.load()
    added = svc.ensure_optional_columns()
    assert "數量" in added and "箱數" in added
    assert CREATED_AT_HEADER not in added
    assert not svc.column_map.get("created_at")
    svc.close()


def test_edit_path_creates_required_columns_and_preserves_values(tmp_path):
    path = str(tmp_path / "old.xlsx")
    _make_book_without_optional(path)

    svc = ExcelService(path, "NEW")
    svc.load()
    original = svc.read_all()[0]
    assert not svc.column_map.get("created_at")     # 舊檔沒有登錄時間欄

    # 模擬編輯路徑：ensure_save_columns() → update_record()
    added = svc.ensure_save_columns()
    assert "數量" in added and "箱數" in added
    assert CREATED_AT_HEADER in added
    assert svc.column_map.get("created_at")

    stamp = datetime(2026, 10, 8, 9, 41, 23)
    newrec = OQCRecord(
        month=9, date=datetime(2026, 9, 8), customer="晶睿", company="力禾",
        document_number="SCO-EDIT-001", shipment_type="出口", report_type="紙本",
        quantity=1234, box_count=7,
        excel_row=original.excel_row, legacy_company="力禾")
    newrec.created_at = stamp
    svc.update_record(newrec.excel_row, newrec, expected_doc="SCO-EDIT-001")
    svc.close()

    check = ExcelService(path, "NEW")
    check.load()
    rec = check.find_by_document("SCO-EDIT-001")
    assert rec is not None
    assert rec.quantity == 1234          # 數量未被破壞
    assert rec.box_count == 7            # 箱數未被破壞
    assert rec.created_at is not None    # 登錄時間已正確建立並寫入
    assert rec.display_created_at.startswith("2026/10/08")
    check.close()


# --------------------------------------------------------------------- #
# TASK 4 — refresh_all_pages 不靜默吞例外
# --------------------------------------------------------------------- #
def test_refresh_all_pages_logs_and_continues(monkeypatch):
    import src.ui.main_window as mw

    fake_log = MagicMock()
    monkeypatch.setattr(mw, "log", fake_log)

    bad = SimpleNamespace(refresh_data=MagicMock(side_effect=RuntimeError("boom")))
    good = SimpleNamespace(refresh_data=MagicMock())
    win = SimpleNamespace(pages=[bad, good])

    mw.MainWindow.refresh_all_pages(win)      # 不得拋出例外

    assert fake_log.error.called              # 有留下錯誤紀錄
    assert good.refresh_data.called           # 單頁失敗不中斷後續刷新


# --------------------------------------------------------------------- #
# TASK 5 — AppContext.reload 例外時仍 close
# --------------------------------------------------------------------- #
class _FakeService:
    def __init__(self, *, fail_on=None, records=None):
        self.fail_on = fail_on
        self.records = records or []
        self.sheet_name = "NEW"
        self.closed = False

    def load(self):
        if self.fail_on == "load":
            raise RuntimeError("load failed")

    def read_all(self):
        if self.fail_on == "read_all":
            raise RuntimeError("read_all failed")
        return self.records

    def close(self):
        self.closed = True


def _ctx_with_fake(tmp_path, fake):
    from src.ui.app_context import AppContext
    sm = SettingsManager(str(tmp_path / "settings.json"))
    ctx = AppContext(sm)
    ctx.excel_path = str(tmp_path / "dummy.xlsx")
    ctx.make_service = lambda: fake          # type: ignore[assignment]
    return ctx


@pytest.mark.parametrize("fail_on", ["load", "read_all"])
def test_reload_closes_service_on_exception(tmp_path, fail_on):
    fake = _FakeService(fail_on=fail_on)
    ctx = _ctx_with_fake(tmp_path, fake)
    before = ["sentinel"]
    ctx.current_records = before

    assert ctx.reload() is False             # 失敗語意不變
    assert fake.closed is True               # 例外路徑仍會 close
    assert ctx.last_error
    assert ctx.current_records is before     # 失敗時不覆蓋既有資料


def test_reload_closes_service_on_success(tmp_path):
    rec = OQCRecord(month=9, date=datetime(2026, 9, 8), customer="A",
                    company="力禾", document_number="SCO-000")
    fake = _FakeService(records=[rec])
    ctx = _ctx_with_fake(tmp_path, fake)

    assert ctx.reload() is True
    assert fake.closed is True
    assert ctx.current_records == [rec]


# --------------------------------------------------------------------- #
# Bug fix — 編輯既有紀錄(原無登錄時間)存檔時應補上「當下時間」
# --------------------------------------------------------------------- #
def test_edit_without_original_time_stamps_current_time(qapp, tmp_path, monkeypatch):
    from PySide6.QtWidgets import QMessageBox
    from src.services.excel_service import ExcelService
    from src.ui.app_context import AppContext
    from src.ui.record_edit_dialog import RecordEditDialog

    path = str(tmp_path / "old.xlsx")
    _make_book_without_optional(path)              # 舊格式：無「登錄時間」欄
    sm = SettingsManager(str(tmp_path / "settings.json"))
    sm.set("excel_file", path)
    sm.set("sheet_name", "NEW")
    sm.set("auto_add_columns", True)
    sm.save()
    ctx = AppContext(sm)
    assert ctx.reload() is True
    rec = ctx.current_records[0]
    assert rec.created_at is None                   # 舊列本來沒有登錄時間

    monkeypatch.setattr(QMessageBox, "information",
                        staticmethod(lambda *a, **k: QMessageBox.Ok))
    monkeypatch.setattr(QMessageBox, "warning",
                        staticmethod(lambda *a, **k: QMessageBox.Ok))
    monkeypatch.setattr(QMessageBox, "critical",
                        staticmethod(lambda *a, **k: QMessageBox.Ok))
    monkeypatch.setattr(QMessageBox, "question",
                        staticmethod(lambda *a, **k: QMessageBox.Yes))

    dlg = RecordEditDialog(rec, ctx)
    dlg._validate_and_accept()                       # 模擬按「儲存」

    check = ExcelService(path, "NEW")
    check.load()
    hit = check.find_by_document(rec.document_number)
    assert hit is not None
    assert hit.created_at is not None                # 修正前為 None(空白)
    delta = abs((datetime.now() - hit.created_at).total_seconds())
    assert delta < 120, f"登錄時間應為現在，實際差 {delta:.0f}s"
    check.close()


def _edit_has_time_row(qapp, tmp_path, monkeypatch, manual_text=None):
    """建立已有登錄時間(2020/01/02 03:04:05)的列並以編輯視窗存檔，回傳存檔後紀錄。"""
    from PySide6.QtWidgets import QMessageBox
    from src.services.excel_service import ExcelService
    from src.ui.app_context import AppContext
    from src.ui.record_edit_dialog import RecordEditDialog

    import openpyxl
    path = str(tmp_path / "has_time.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
               "報告類型(1紙本/2電子)", "數量", "箱數", "登錄時間", "刪除註記"])
    ws.append([9, datetime(2026, 9, 8), "晶睿", "力禾", "SCO-TIME-1", "出口", "1",
               100, 2, datetime(2020, 1, 2, 3, 4, 5), None])
    wb.save(path)
    wb.close()

    sm = SettingsManager(str(tmp_path / "settings.json"))
    sm.set("excel_file", path)
    sm.set("sheet_name", "NEW")
    sm.set("auto_add_columns", True)
    sm.save()
    ctx = AppContext(sm)
    assert ctx.reload() is True
    rec = ctx.current_records[0]
    assert rec.created_at == datetime(2020, 1, 2, 3, 4, 5)

    monkeypatch.setattr(QMessageBox, "information",
                        staticmethod(lambda *a, **k: QMessageBox.Ok))
    monkeypatch.setattr(QMessageBox, "warning",
                        staticmethod(lambda *a, **k: QMessageBox.Ok))
    monkeypatch.setattr(QMessageBox, "critical",
                        staticmethod(lambda *a, **k: QMessageBox.Ok))
    monkeypatch.setattr(QMessageBox, "question",
                        staticmethod(lambda *a, **k: QMessageBox.Yes))

    dlg = RecordEditDialog(rec, ctx)
    if manual_text is not None:
        dlg.created_at_edit.setText(manual_text)
    dlg._validate_and_accept()

    check = ExcelService(path, "NEW")
    check.load()
    hit = check.find_by_document("SCO-TIME-1")
    check.close()
    return hit


def test_edit_unchanged_time_updates_to_save_time(qapp, tmp_path, monkeypatch):
    """2026/11：未手動修改登錄時間 → 存檔時更新為儲存當下時間。"""
    hit = _edit_has_time_row(qapp, tmp_path, monkeypatch)
    assert isinstance(hit.created_at, datetime)
    delta = abs((datetime.now() - hit.created_at).total_seconds())
    assert delta < 120, f"登錄時間應為儲存時間，實際 {hit.created_at}"


def test_edit_manual_time_is_written(qapp, tmp_path, monkeypatch):
    """手動修改登錄時間 → 寫入手動時間(仍為 datetime 型別)。"""
    hit = _edit_has_time_row(qapp, tmp_path, monkeypatch,
                             manual_text="2026/10/06 09:41:23")
    assert hit.created_at == datetime(2026, 10, 6, 9, 41, 23)


def test_manual_created_at_rejects_bad_time():
    """手動登錄時間：時間部分打錯要擋下，不可默默變成 00:00:00。"""
    from src.ui.record_edit_dialog import RecordEditDialog
    parse = RecordEditDialog._parse_manual_created_at
    assert parse("2026/10/06 09:41:23") == datetime(2026, 10, 6, 9, 41, 23)
    assert parse("2026-10-06 09:41") == datetime(2026, 10, 6, 9, 41)
    assert parse("2026/10/06") == datetime(2026, 10, 6)
    for bad in ("2026/10/06 abc", "2026/10/06 25:99", "2026/10/06 9:41 x", "abc"):
        assert parse(bad) is None, bad
