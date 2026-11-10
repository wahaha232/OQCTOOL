"""main.py 進入點：全域例外視窗、打包版忽略不支援的 Qt 平台設定。"""
import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import main  # noqa: E402


@pytest.fixture
def restore_hook():
    old = sys.excepthook
    yield
    sys.excepthook = old


def test_excepthook_shows_message_box(restore_hook, monkeypatch):
    from PySide6.QtWidgets import QApplication, QMessageBox
    QApplication.instance() or QApplication([])
    shown = []
    monkeypatch.setattr(QMessageBox, "critical",
                        staticmethod(lambda *a, **k: shown.append(a[2])))
    main._install_excepthook()
    try:
        raise ValueError("測試例外")
    except ValueError:
        sys.excepthook(*sys.exc_info())
    assert shown and "ValueError" in shown[0]      # 修正前：NameError 被吞掉、沒有視窗


def test_frozen_drops_offscreen(monkeypatch):
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    main._drop_unbundled_qpa()
    assert "QT_QPA_PLATFORM" not in os.environ
    monkeypatch.setenv("QT_QPA_PLATFORM", "windows:darkmode=2")
    main._drop_unbundled_qpa()
    assert os.environ["QT_QPA_PLATFORM"] == "windows:darkmode=2"


def test_source_keeps_offscreen(monkeypatch):
    monkeypatch.delattr(sys, "frozen", raising=False)
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    main._drop_unbundled_qpa()
    assert os.environ["QT_QPA_PLATFORM"] == "offscreen"
