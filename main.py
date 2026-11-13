"""
OQC 紀錄表登打小幫手 主程式(PySide6)。
執行方式： python main.py
"""
from __future__ import annotations

import os
import sys

# 讓專案根目錄可 import(src.*)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))


def _install_excepthook() -> None:
    """安裝全域例外攔截（2026/10）：windowed 打包後例外不會顯示，
    traceback 也會遺失；這裡記入 log 並在 GUI 顯示簡短訊息。"""
    import traceback

    from src.utils.logger import get_logger
    _log = get_logger("main")

    def _hook(exc_type, exc, tb):
        _log.error("未捕捉例外: %s", exc, exc_info=(exc_type, exc, tb))
        try:
            from PySide6.QtWidgets import QApplication, QMessageBox
            if QApplication.instance() is not None:
                QMessageBox.critical(
                    None, "程式發生錯誤",
                    f"{exc_type.__name__}: {exc}\n\n詳細資訊已寫入 logs/。")
        except Exception:
            pass

    sys.excepthook = _hook


def run() -> int:
    from PySide6.QtWidgets import QApplication, QMessageBox

    from src.ui.app_context import AppContext
    from src.ui.theme import apply_theme
    from src.ui.main_window import MainWindow
    from src.utils.settings_manager import SettingsManager
    from src.utils import logger as _ignored  # 建立 logs/ 與模組
    from src.version import APP_NAME, __version__

    app = QApplication(sys.argv)
    _install_excepthook()
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(__version__)   # 版本號(單一來源：src/version.py)
    app.setApplicationDisplayName(APP_NAME)
    # 所有視窗與對話框共用的程式圖示(Fluent 清單勾選圖示，MIT)。
    from src.ui.icons import app_icon
    app.setWindowIcon(app_icon())

    settings = SettingsManager()
    context = AppContext(settings)

    # 同一個資料庫只允許開一個視窗(避免兩個視窗各拿舊資料)。
    from src.utils.single_instance import acquire
    lock = acquire(context.db_path)
    if lock is None:
        QMessageBox.information(
            None, APP_NAME,
            "程式已經在執行中。\n\n請到工作列或系統匣(右下角)找到已開啟的視窗。")
        return 0
    app._oqc_instance_lock = lock      # 保留參考到程式結束(結束時自動解鎖)

    theme = settings.get("theme", "light")
    apply_theme(app, theme == "dark")

    window = MainWindow(context)

    # 讀取資料庫(不存在時各頁顯示「尚無資料」，不會崩潰)
    context.reload()
    if not context.has_database():
        window.switch_page(4)     # 直接前往［設定］
    window.refresh_all_pages()
    window.show()

    # 首次啟動：資料庫不存在 → 說明並引導從 Excel 匯入(可選稍後再說)
    window.offer_first_run_setup()

    return app.exec()


def _self_test_folder() -> str | None:
    """`--self-test <資料夾>`：維護用冒煙測試(只在該資料夾內產生假資料)。"""
    if "--self-test" not in sys.argv:
        return None
    i = sys.argv.index("--self-test")
    return sys.argv[i + 1] if i + 1 < len(sys.argv) else ""


def _drop_unbundled_qpa() -> None:
    """打包版為瘦身只含 windows 平台外掛；若環境變數指定了 offscreen/minimal 等，
    Qt 會跳出「no Qt platform plugin could be initialized」錯誤視窗。
    打包版一律忽略這個環境變數，改用預設的 windows 外掛。"""
    if getattr(sys, "frozen", False):
        qpa = (os.environ.get("QT_QPA_PLATFORM") or "").strip().lower()
        if qpa and not qpa.startswith("windows"):
            os.environ.pop("QT_QPA_PLATFORM", None)


if __name__ == "__main__":
    _drop_unbundled_qpa()
    _folder = _self_test_folder()
    if _folder is not None:
        if not _folder:
            sys.exit(2)
        from src.self_test import run as _run_self_test
        sys.exit(_run_self_test(_folder))
    sys.exit(run())
