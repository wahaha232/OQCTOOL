"""確認首頁/設定頁在「正式 Excel」上的最終狀態(唯讀，不修改任何檔案)。"""
import json
import os
import sys

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication            # noqa: E402

from src.services.excel_service import ExcelService   # noqa: E402
from src.ui.app_context import AppContext             # noqa: E402
from src.ui.main_window import MainWindow             # noqa: E402
from src.utils.settings_manager import SettingsManager  # noqa: E402


def main() -> int:
    app = QApplication.instance() or QApplication([])     # noqa: F841
    ctx = AppContext(SettingsManager(os.path.join(PJ, "config", "settings.json")))
    win = MainWindow(ctx)
    win.home.refresh_latest()
    t = win.home.table
    sp = win.settings_page
    sp.refresh_data()
    svc = ExcelService(ctx.excel_path, ctx.sheet_name)
    svc.load()

    out = {
        "home_table_columns": [t.horizontalHeaderItem(i).text()
                               for i in range(t.columnCount())],
        "home_cards": {k: v.text() for k, v in win.home.data_labels.items()},
        "home_auto_label": win.home.auto_lbl.text(),
        "settings_auto_enabled": sp.auto_chk.isChecked(),
        "settings_auto_secs": sp.auto_secs.value(),
        "settings_auto_col": sp.auto_col_chk.isChecked(),
        "settings_col_status": sp.col_status_lbl.text(),
        "excel_column_map": svc.column_map,
        "excel_missing": svc.missing_columns(),
    }
    with open(os.path.join(PJ, "tests", "_state.json"), "w", encoding="utf-8") as fh:
        json.dump(out, fh, ensure_ascii=False, indent=2)
    svc.close()
    print("wrote tests/_state.json")
    return 0


if __name__ == "__main__":
    sys.exit(main())
