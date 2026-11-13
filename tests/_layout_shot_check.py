"""離屏渲染檢查：確認首頁 6 張卡片、數量/箱數欄位、快速登打欄位都有實際尺寸。

執行： QT_QPA_PLATFORM=offscreen python tests/_layout_shot_check.py
"""
import os
import sys

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication   # noqa: E402

from src.ui.app_context import AppContext    # noqa: E402
from src.ui.entry_page import EntryPage      # noqa: E402
from src.ui.home_page import HomePage        # noqa: E402
from src.ui.statistics_page import StatisticsPage  # noqa: E402
from src.utils.settings_manager import SettingsManager  # noqa: E402


def main():
    app = QApplication.instance() or QApplication([])
    ctx = AppContext(SettingsManager())
    ctx.current_records = []

    home = HomePage(ctx)
    home.resize(1100, 700)
    home.show()
    app.processEvents()
    # v1.9.1 首頁精簡為今日作業：拿掉「區間公司數」，剩 5 張卡片
    assert len(home.data_labels) == 5, list(home.data_labels)
    for key, lbl in home.data_labels.items():
        assert lbl.width() > 0 and lbl.height() > 0, (key, lbl.size())
    print("首頁卡片數:", len(home.data_labels),
          "| 表格欄數:", home.table.columnCount(),
          "| 表頭:", [home.table.horizontalHeaderItem(i).text()
                      for i in range(home.table.columnCount())])

    # 版面重構驗收：列表須佔頁面高度約 70%(允許 ±5%)。
    share = 100.0 * home.table.height() / max(1, home.height())
    ok_share = 65.0 <= share <= 75.0
    print(f"區間紀錄列表高度占比: {share:.1f}% "
          f"(表格 {home.table.height()}px / 頁面 {home.height()}px) "
          f"-> {'OK' if ok_share else 'FAIL'}")
    assert ok_share, share

    # 統計卡片須維持緊湊(單列橫式)，不可撐高擠壓列表。
    card_ok = all(lbl.parent().height() <= 40 for lbl in home.data_labels.values())
    print("統計卡片高度:", [lbl.parent().height()
                            for lbl in home.data_labels.values()],
          "->", "OK" if card_ok else "FAIL")
    assert card_ok

    entry = EntryPage(ctx)
    entry.resize(800, 600)
    entry.show()
    app.processEvents()
    assert entry.quantity_edit.width() > 0 and entry.box_edit.width() > 0
    print("快速登打 數量欄寬:", entry.quantity_edit.width(),
          "箱數欄寬:", entry.box_edit.width())

    stats = StatisticsPage(ctx)
    stats.show()
    app.processEvents()
    # 2026/11 統計改善：全頁依「統計期間」計算，移除今日與「全部」件數卡。
    # 14 = 摘要 件數/出口件數/國內件數/數量/箱數(5)
    #      + 總覽分頁 出口箱數/國內箱數/AIR/BOAT/未填運送方式(5)
    #      + 報告類型 紙本/電子/紙本＋電子/未填(4)   (統計改善第 2 天)
    assert len(stats.cards) == 14, (len(stats.cards), list(stats.cards))
    for key in ("exp_box", "dom_box", "exp", "dom", "both"):
        assert key in stats.cards, key
    print("統計卡片數:", len(stats.cards), list(stats.cards))
    home.hide(); entry.hide(); stats.hide()
    print("LAYOUT CHECK OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
