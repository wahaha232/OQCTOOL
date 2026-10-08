"""GUI 結構煙霧測試：離屏(offscreen)實例化主視窗，驗證各頁可被建構。
執行： QT_QPA_PLATFORM=offscreen python tests/gui_smoke_check.py
不會開啟任何視窗、不讀取/寫入正式 Excel。
"""
import os
import sys

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)

from PySide6.QtWidgets import QApplication            # noqa: E402

from src.services.excel_service import ExcelService   # noqa: E402
from src.ui.app_context import AppContext             # noqa: E402
from src.ui.main_window import MainWindow             # noqa: E402
from src.ui.theme import apply_theme                  # noqa: E402
from src.utils.settings_manager import SettingsManager  # noqa: E402


def main():
    from PySide6.QtCore import QTimer
    app = QApplication([])
    settings = SettingsManager(os.path.join(PJ, "config", "settings.json"))
    ctx = AppContext(settings)
    apply_theme(app, False)
    w = MainWindow(ctx)
    w.refresh_all_pages()
    apply_theme(app, True)          # 切深色不應出錯
    # 首頁與紀錄管理需有登錄時間欄(P1 新增)
    from src.ui import records_page
    assert records_page.COLUMNS[-1] == "登錄時間"
    assert hasattr(w.records, "table")
    # 首頁需有數量／箱數統計卡片與欄位
    assert set(["quantity", "boxes"]).issubset(w.home.data_labels), \
        w.home.data_labels.keys()
    assert w.home.table.columnCount() == 9
    assert w.home.table.horizontalHeaderItem(6).text() == "數量（K）"
    assert w.home.table.horizontalHeaderItem(7).text() == "箱數"
    assert w.home.table.horizontalHeaderItem(8).text() == "登錄時間"
    # 快速登打需有數量／箱數輸入與唯讀「登錄時間」
    assert hasattr(w.entry, "quantity_edit") and hasattr(w.entry, "box_edit")
    assert hasattr(w.entry, "created_at_edit")   # 自動記錄的登錄時間
    # 設定頁需有自動刷新(需求 6)與自動補欄(需求 5)控制項
    sp = w.settings_page
    assert hasattr(sp, "auto_chk") and hasattr(sp, "auto_secs")
    assert hasattr(sp, "auto_col_chk") and hasattr(sp, "add_col_btn")
    assert hasattr(sp, "col_status_lbl")
    assert hasattr(sp, "add_stamp_btn")          # 登錄時間欄建立按鈕
    assert hasattr(sp, "stamp_status_lbl")
    assert sp.auto_secs.minimum() == 5 and sp.auto_secs.suffix().strip() == "秒"
    sp.refresh_data()                   # 填入目前設定值不應出錯
    # 首頁自動刷新狀態列存在且預設為「關」
    assert hasattr(w.home, "auto_lbl")
    assert w.home.auto_lbl.text() == "自動刷新：關", w.home.auto_lbl.text()
    assert w.home._auto_timer.isActive() is False
    # 開與關往返
    for i in range(5):
        w.switch_page(i)
    QTimer.singleShot(100, app.quit)   # 保險：自動結束
    print("PAGES OK:", w.stack.count())
    return app.exec()



if __name__ == "__main__":
    sys.exit(main())
