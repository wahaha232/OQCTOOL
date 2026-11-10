"""匯入對話框(offscreen)測試 — DB 遷移第 3 天。"""
from __future__ import annotations

import os
import time

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from src.models.oqc_record import OQCRecord  # noqa: E402
from src.services import sqlite_repository as sq  # noqa: E402
from src.ui.import_dialog import ImportDialog  # noqa: E402
from tests._import_samples import N_ACTIVE, make_book  # noqa: E402


@pytest.fixture(scope="module")
def app():
    return QApplication.instance() or QApplication([])


def _wait(dlg, timeout=60):
    end = time.time() + timeout
    while dlg.is_running() and time.time() < end:
        QApplication.processEvents()
        time.sleep(0.01)
    QApplication.processEvents()
    assert not dlg.is_running()


def test_dialog_success(app, tmp_path):
    xlsx = str(tmp_path / "OQC.xlsx")
    make_book(xlsx)
    db = str(tmp_path / "data" / "oqc_records.db")
    dlg = ImportDialog(xlsx, "NEW", db)
    got = []
    dlg.import_succeeded.connect(got.append)
    assert dlg.start_import()
    _wait(dlg)
    assert dlg.outcome is not None and dlg.outcome.ok
    assert got == [os.path.abspath(db)]
    assert dlg.progress_bar.value() == 100
    assert "核對一致" in dlg.result_box.toPlainText()
    assert dlg.report_btn.isEnabled() and dlg.start_btn.isEnabled()
    assert len(sq.SqliteRecordRepository(db).list_records()) == N_ACTIVE
    dlg.deleteLater()


def test_dialog_refuses_target_with_data(app, tmp_path):
    xlsx = str(tmp_path / "OQC.xlsx")
    make_book(xlsx)
    db = str(tmp_path / "oqc_records.db")
    sq.SqliteRecordRepository.create(db).add_record(
        OQCRecord(customer="客戶Z", document_number="SCO-999", quantity=1))
    dlg = ImportDialog(xlsx, "NEW", db)
    got = []
    dlg.import_succeeded.connect(got.append)
    assert dlg.start_import()
    _wait(dlg)
    assert dlg.outcome is None and "已有 1 筆資料" in dlg.error_text
    assert got == []
    assert "未被修改" in dlg.result_box.toPlainText()
    dlg.deleteLater()
