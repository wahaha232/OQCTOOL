"""GUI 結構煙霧測試：離屏(offscreen)實例化主視窗，驗證各頁可被建構。
執行： QT_QPA_PLATFORM=offscreen python tests/gui_smoke_check.py
不會開啟任何視窗；使用暫存設定與暫存資料庫，不讀寫正式設定與資料。
"""
import os
import sys

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)

from PySide6.QtWidgets import QApplication            # noqa: E402

from src.ui.app_context import AppContext             # noqa: E402
from src.ui.main_window import MainWindow             # noqa: E402
from src.ui.theme import apply_theme                  # noqa: E402
from src.utils.settings_manager import SettingsManager  # noqa: E402


def main():
    from PySide6.QtCore import QTimer
    app = QApplication([])
    import tempfile
    from tests._db_helpers import make_db, make_settings, sample_record
    tmp = tempfile.mkdtemp(prefix="oqc_gui_smoke_")
    settings = make_settings(tmp, make_db(tmp, [sample_record(0)]))
    ctx = AppContext(settings)
    ctx.reload()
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
    # 設定頁(2026/11 資料庫版)：資料庫位置、匯入、備份；Excel 專屬控制項已移除
    sp = w.settings_page
    for name in ("db_edit", "change_db_btn", "import_btn", "create_db_btn",
                 "backup_now_btn", "open_backup_btn", "keep_edit"):
        assert hasattr(sp, name), name
    for name in ("auto_chk", "auto_secs", "auto_col_chk", "add_col_btn",
                 "sheet_combo", "file_lbl"):
        assert not hasattr(sp, name), name
    sp.refresh_data()                   # 填入目前設定值不應出錯
    assert sp.db_edit.text() == ctx.db_path
    # 首頁自動刷新已移除
    assert not hasattr(w.home, "auto_lbl")
    assert not hasattr(w.home, "_auto_timer")
    # 開與關往返
    for i in range(5):
        w.switch_page(i)
    QTimer.singleShot(100, app.quit)   # 保險：自動結束
    print("PAGES OK:", w.stack.count())
    return app.exec()



if __name__ == "__main__":
    sys.exit(main())
