"""測試雲端更新服務（updater_service）與設定頁檢查更新按鈕。"""
from __future__ import annotations

import subprocess
import sys
import time
import zipfile
from pathlib import Path

import pytest
from PySide6.QtWidgets import QApplication

from src.services.updater_service import (
    TARGET_EXE_NAME,
    UpdateError,
    extract_exe_from_zip,
    is_newer_version,
    launch_replace_and_restart,
    parse_version_tuple,
    validate_download_url,
)
from src.ui.app_context import AppContext
from src.ui.settings_page import SettingsPage
from src.utils.settings_manager import SettingsManager


def test_version_comparison():
    assert parse_version_tuple("v1.15.0") == (1, 15, 0)
    assert parse_version_tuple("1.14.2") == (1, 14, 2)
    assert is_newer_version("v1.15.0", "1.14.0") is True
    assert is_newer_version("1.15.0", "1.15.0") is False
    assert is_newer_version("1.14.9", "1.15.0") is False
    assert is_newer_version("2.0", "1.99.99") is True


def test_validate_download_url():
    ok_url = "https://github.com/wahaha232/OQCTOOL/releases/download/v1.15.0/OQCTOOL_v1.15.0_portable.zip"
    assert validate_download_url(ok_url) == ok_url
    assert validate_download_url("https://objects.githubusercontent.com/abc/file.zip")

    with pytest.raises(UpdateError):
        validate_download_url("http://github.com/wahaha232/OQCTOOL/file.zip")
    with pytest.raises(UpdateError):
        validate_download_url("https://evil.example.com/file.zip")


def test_extract_exe_from_zip_only_extracts_exe(tmp_path: Path):
    zip_path = tmp_path / "portable.zip"
    with zipfile.ZipFile(zip_path, "w") as zf:
        zf.writestr(f"OQC攜帶版/{TARGET_EXE_NAME}", b"MZ-FAKE-EXE-CONTENT")
        zf.writestr("OQC攜帶版/config/settings.json", b'{"theme":"dark"}')
        zf.writestr("../../evil.txt", b"should-not-be-extracted")

    dest = tmp_path / f"{TARGET_EXE_NAME}.new"
    out = extract_exe_from_zip(zip_path, dest)
    assert out == dest
    assert dest.read_bytes() == b"MZ-FAKE-EXE-CONTENT"
    assert not (tmp_path / "config").exists()
    assert not (tmp_path / "evil.txt").exists()


def test_settings_page_has_update_button(tmp_path: Path):
    app = QApplication.instance() or QApplication([])
    assert app is not None

    settings = SettingsManager(str(tmp_path / "settings.json"))
    ctx = AppContext(settings)
    page = SettingsPage(ctx)
    try:
        assert hasattr(page, "check_update_btn")
        assert page.check_update_btn.text() == "檢查雲端更新"
    finally:
        page.close()
        page.deleteLater()


@pytest.mark.skipif(sys.platform != "win32", reason="更新腳本只在 Windows 執行")
def test_replace_retries_while_locked_and_restarts(tmp_path: Path, monkeypatch):
    """舊檔仍被占用時要重試到成功，且重啟時不沿用 PyInstaller 環境。"""
    monkeypatch.setenv("TEMP", str(tmp_path))
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path))
    old = tmp_path / "app.cmd"
    new = tmp_path / "app.cmd.new"
    out = tmp_path / "out.txt"
    old.write_text("@echo old\r\n")
    new.write_text(f'@>"{out}" echo reset=%PYINSTALLER_RESET_ENVIRONMENT%\r\n')
    ended = subprocess.Popen(["cmd", "/c", "exit"])
    ended.wait()

    with open(old, "rb"):                       # 開啟中 → Move-Item 會失敗
        launch_replace_and_restart(old, new, pid=ended.pid)
        time.sleep(3)
        assert new.exists() and not out.exists()
    deadline = time.monotonic() + 30
    while time.monotonic() < deadline and not (out.exists() and out.read_text().strip()):
        time.sleep(0.2)
    assert out.read_text().strip() == "reset=1"
    assert not new.exists()
