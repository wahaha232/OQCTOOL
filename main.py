"""
OQC 紀錄表登打小幫手 主程式(PySide6)。
執行方式： python main.py
"""
from __future__ import annotations

import os
import sys

# 讓專案根目錄可 import(src.*)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))


def run() -> int:
    from PySide6.QtWidgets import QApplication, QMessageBox

    from src.ui.app_context import AppContext
    from src.ui.theme import apply_theme
    from src.ui.main_window import MainWindow
    from src.utils.settings_manager import SettingsManager
    from src.utils import logger as _ignored  # 建立 logs/ 與模組
    from src.version import APP_NAME, __version__

    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(__version__)   # 版本號(單一來源：src/version.py)
    app.setApplicationDisplayName(APP_NAME)

    settings = SettingsManager()
    context = AppContext(settings)
    theme = settings.get("theme", "light")
    apply_theme(app, theme == "dark")

    window = MainWindow(context)

    # 若已設定 Excel 則自動載入並切至登打入本；否則提示選擇
    if context.excel_path and os.path.exists(context.excel_path):
        context.reload()
    else:
        window.switch_page(4)     # 直接前往［設定］
    window.refresh_all_pages()
    window.show()

    # 找不到 Excel 時的提示
    if not context.excel_path:
        QMessageBox.information(
            window, "歡迎",
            "請先於［設定］選擇 OQC 紀錄表 Excel 檔案，即可開始使用。")

    return app.exec()


if __name__ == "__main__":
    sys.exit(run())
