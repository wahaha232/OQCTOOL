"""P0 介面最佳化驗證(真實平台實例化)。

驗證 P0 十項皆已落地且**未動到任何資料邏輯**：
  1. 日期/範圍區：有最小寬度、狀態獨立成行、最後更新標籤存在、範圍=全部時停用日期。
  2. 統計卡片視覺層級：總筆數(CardValueHi) 字級 > 一般卡片(CardValue)。
  3. 數值格式：沿用 helpers.format_qty(單一來源)，444 → 「0.444K」(不足 1000 以 0.xxxK 呈現)。
  4. 表格對齊：日期置中、數量/箱數右對齊。
  5. 出通單號：等寬字體(Consolas)。
  6-7. 固定表頭 + hover/selected：header 為 Fixed、mouseTracking 開啟、單列選取。
  8. 空白欄位一律「—」(整表一致)。
  9. 最後更新時間標籤存在且可更新。
 10. 筆數顯示存在且與統計卡片語意區隔。

執行： QT_QPA_PLATFORM=windows python tests/ui_p0_check.py
使用 temp 樣本 Excel，不碰正式檔。
"""
import os
import sys
import tempfile
from datetime import date, datetime

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "windows")

import openpyxl                                       # noqa: E402
from PySide6.QtCore import Qt                         # noqa: E402
from PySide6.QtWidgets import (QAbstractItemView, QApplication,  # noqa: E402
                               QHeaderView)

failures = []
checks = 0


def check(cond, label):
    global checks
    checks += 1
    if cond:
        print(f"  [OK ] {label}")
    else:
        failures.append(label)
        print(f"  [FAIL] {label}")


def make_sample(path, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(["月份", "日期", "客戶名稱", "公司", "出通單號",
               "出口/國內", "報告類型(1紙本/2電子)", "數量", "箱數"])
    for r in rows:
        ws.append(r)
    wb.save(path)


def main():
    global checks
    from src.ui.app_context import AppContext
    from src.ui.home_page import HomePage, RANGE_INDEX_ALL, RANGE_INDEX_TODAY
    from src.ui.records_page import EMPTY_DASH, RecordsPage
    from src.ui.statistics_page import StatisticsPage
    from src.utils.settings_manager import SettingsManager

    today = date.today()
    tmp = tempfile.mkdtemp(prefix="oqctool_p0_")
    xlsx = os.path.join(tmp, "sample.xlsx")
    # 444 = 427 + 17（對應驗收基準），報告類型刻意留空以驗證「—」
    make_sample(xlsx, [
        [today.month, datetime(today.year, today.month, today.day),
         "英業達IMX", "力禾", "SCO-120-26T900576", "國內", None, 427, 6],
        [today.month, datetime(today.year, today.month, today.day),
         "台達(TTA)", "力禾", "SCO-220-26T9A0754", "國內", None, 17, 1],
    ])

    app = QApplication.instance() or QApplication([])
    settings = SettingsManager(os.path.join(tmp, "settings.json"))
    ctx = AppContext(settings)
    from tests._db_helpers import use_excel_as_db
    use_excel_as_db(ctx, xlsx)      # 2026/11：樣本 Excel 匯入暫存資料庫
    assert ctx.reload(), ctx.last_error

    home = HomePage(ctx)
    home.resize(1100, 700)                  # 版面檢查需要實際尺寸
    home.show()
    app.processEvents()
    home.goto_today()                       # 以系統今日為結束日、範圍=當日
    app.processEvents()

    print("--- 1) 日期 / 範圍區(P0-1) ---")
    check(home.date_edit.minimumWidth() >= 120,
          f"日期欄有最小寬度避免截斷 = {home.date_edit.minimumWidth()}")
    check(home.range_combo.minimumWidth() >= 100,
          f"範圍選單有最小寬度 = {home.range_combo.minimumWidth()}")
    check(hasattr(home, "status_lbl") and not hasattr(home, "auto_lbl"),
          "狀態文字仍存在；自動刷新標籤已移除(2026/11)")
    check(hasattr(home, "update_lbl"), "有「最後更新」標籤(P0-9)")
    check(home.date_edit.isEnabled(), "範圍=當日時日期可編輯")
    home.range_combo.setCurrentIndex(RANGE_INDEX_ALL)
    app.processEvents()
    check(not home.date_edit.isEnabled(), "範圍=全部時日期停用(避免誤解)")
    home.range_combo.setCurrentIndex(RANGE_INDEX_TODAY)
    app.processEvents()
    check(home.date_edit.isEnabled(), "切回當日後日期恢復可編輯")

    print("--- 2) 統計卡片視覺層級(P0-2) ---")
    labels = home.data_labels
    check(labels["range"].objectName() == "CardValueHi",
          f"總筆數用突出字級 = {labels['range'].objectName()}")
    check(labels["quantity"].objectName() == "CardValue",
          f"數量用一般字級 = {labels['quantity'].objectName()}")
    check(labels["export"].objectName() == "CardValue", "出口用一般字級")
    check(labels["boxes"].objectName() == "CardValue", "箱數用一般字級")
    check(hasattr(home, "data_subs") and set(home.data_subs) == set(labels),
          "六張卡片都有附註列容器")

    print("--- 3) 數值格式沿用既有 formatter(P0-3) ---")
    from src.utils import helpers
    check(labels["range"].text() == "2", f"總筆數 = {labels['range'].text()}")
    check(labels["export"].text() == "0", f"出口 = {labels['export'].text()}")
    check(labels["domestic"].text() == "2", f"國內 = {labels['domestic'].text()}")
    check(labels["companies"].text() == "1", f"公司數 = {labels['companies'].text()}")
    # ★ 驗收基準(2026/10)：不足 1000 也以 0.xxxK 呈現 → 444 = 0.444K
    check(labels["quantity"].text() == "0.444K",
          f"區間數量合計 = {labels['quantity'].text()} "
          f"(表格列數={home.table.rowCount()}, 基準 444 = 0.444K)")
    check(labels["quantity"].text() == helpers.format_qty(444),
          "數量格式來自 helpers.format_qty(單一來源)")
    check(labels["boxes"].text() == "7", f"箱數合計 = {labels['boxes'].text()}")

    print("--- 4) 表格對齊(P0-4) ---")
    for c in (0, 4):
        a = home.table.item(0, c).textAlignment()
        check(bool(a & Qt.AlignHCenter), f"第 {c} 欄置中")
    for c in (6, 7):
        a = home.table.item(0, c).textAlignment()
        check(bool(a & Qt.AlignRight), f"第 {c} 欄右對齊")
    check(bool(home.table.item(0, 1).textAlignment() & Qt.AlignLeft), "客戶欄靠左")

    print("--- 5) 出通單號等寬字體(P0-5) ---")
    fam = home.table.item(0, 3).font().family()
    check(fam.lower().startswith("consolas"), f"出通單號字體 = {fam}")
    check("consolas" not in home.table.item(0, 1).font().family().lower(),
          "客戶欄未被改成等寬(不影響整體字體)")

    print("--- 6-7) 固定表頭 / hover / selected(P0-6, P0-7) ---")
    check(home.table.verticalHeader().sectionResizeMode(0) == QHeaderView.Fixed,
          "列高固定")
    check(home.table.hasMouseTracking(), "mouse tracking 開啟(hover 生效)")
    check(home.table.selectionBehavior() == QAbstractItemView.SelectRows, "整列選取")
    check(home.table.selectionMode() == QAbstractItemView.SingleSelection, "單列選取")
    check(home.table.editTriggers() == QAbstractItemView.NoEditTriggers,
          "表格不可直接編輯")
    check(not home.table.horizontalHeader().isHidden(), "表頭可見(固定表頭)")
    check(home.table.horizontalHeader().sectionsMovable() is False,
          "表頭不可拖動(避免使用者誤移欄位)")
    check(home.table.columnCount() == 9 and
          home.table.horizontalHeaderItem(6).text() == "數量（K）",
          f"欄位標題維持「數量（K）」(共 {home.table.columnCount()} 欄)")
    check(home.table.horizontalHeaderItem(8).text() == "登錄時間",
          f"第 9 欄為「登錄時間」= {home.table.horizontalHeaderItem(8).text()!r}")

    print("--- 8) 空白欄位一致化為「—」(P0-8) ---")
    recs = RecordsPage(ctx)
    recs.refresh_data()
    check(recs.table.rowCount() == 2, f"紀錄管理筆數 = {recs.table.rowCount()}")
    rpt = [recs.table.item(i, 6).text() for i in range(2)]
    check(all(v == EMPTY_DASH for v in rpt), f"空白報告類型顯示「—」= {rpt}")
    used = {recs.table.item(i, c).text() for i in range(2)
            for c in range(recs.table.columnCount())}
    check("N/A" not in used and "-" not in used,
          "未混用 N/A 或 '-' 等其他空值寫法")
    check(bool(recs.table.item(0, 7).textAlignment() & Qt.AlignRight),
          "紀錄管理數量欄右對齊")
    check(recs.table.item(0, 4).font().family().lower().startswith("consolas"),
          "紀錄管理出通單號為等寬字體")

    print("--- 9) 最後更新時間(P0-9) ---")
    check(home.update_lbl.objectName() == "Hint",
          "最後更新標籤為輔助樣式(Hint)")
    home._last_refresh = datetime(2026, 9, 23, 12, 10)
    home._sync_update_label()
    check(home.update_lbl.text() == "最後更新：2026/09/23 12:10",
          f"最後更新顯示 = {home.update_lbl.text()!r}")

    print("--- 10) 筆數顯示(P0-10) ---")
    check(home.count_lbl.text() == "共 2 筆",
          f"表格筆數顯示 = {home.count_lbl.text()!r}")
    check("統計卡片" in home.count_lbl.toolTip(),
          f"筆數有 tooltip 說明與卡片的差異 = {home.count_lbl.toolTip()!r}")

    print("--- 11) 版面配置：列表約占 70%(版面重構) ---")
    share = 100.0 * home.table.height() / max(1, home.height())
    check(65.0 <= share <= 80.0,
          f"區間紀錄列表高度占比 = {share:.1f}% "
          f"(表格 {home.table.height()}px / 頁面 {home.height()}px)")
    check(all(lbl.parent().height() <= 40 for lbl in home.data_labels.values()),
          "統計卡片為緊湊橫式(高度 <= 40px)")
    check(len(home.quick_buttons) == 4 and home.quick_buttons[0].objectName() == "Quick",
          "快捷鈕併入控制列(樣式 Quick)")
    check(home.card_rows == {}, "card_rows 介面保留(不破壞呼叫端)")

    print("--- 統計分析頁一致性 ---")
    stats = StatisticsPage(ctx)
    stats.refresh_data()
    check(stats.cards["qty"].text() == "0.444K",
          f"統計頁本月數量 = {stats.cards['qty'].text()}")
    check(stats.cards["month"].objectName() == "CardValueHi",
          "統計頁最主要指標為突出字級")
    check(stats.cards["qty"].objectName() == "CardValue", "統計頁數量為一般字級")
    check(bool(stats.company_table.item(0, 1).textAlignment() & Qt.AlignRight),
          "公司別統計筆數右對齊")

    print()
    if failures:
        print(f"P0 介面檢查: {len(failures)} 項未通過 / 共 {checks} 項")
        for f in failures:
            print("  -", f)
        return 1
    print(f"P0 介面檢查: 全部通過 ({checks} 項)")
    return 0


if __name__ == "__main__":
    sys.exit(main())

    check(home.data_subs["quantity"].text() == "",
          "444 < 1000 → 不顯示附註(避免重複顯示)")
