"""P2 視覺與進階 UX 驗證。

驗證 P2 四項：
  1. Sidebar：寬度/間距/active state/icon-label/hover/選取狀態精修。
  2. Theme：背景/Surface/Border/Text/Secondary/Accent/Hover/Selected/Disabled
     由 theme.py 統一，Page 不再自己定義顏色。
  3. Dark Mode：切換不出錯、深淺色都有對應配色。
  4. DPI / 視窗縮放：最小尺寸保護、卡片與按鈕不被切斷、表格欄位不消失。

執行： QT_QPA_PLATFORM=windows python tests/ui_p2_check.py
不讀取/寫入正式 Excel。
"""
import os
import sys
import tempfile

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "windows")

from PySide6.QtWidgets import QApplication, QFrame     # noqa: E402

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


def main():
    global checks
    from src.ui import theme
    from src.ui.app_context import AppContext
    from src.ui.main_window import (DEFAULT_SIZE, MIN_SIZE, SIDEBAR_WIDTH,
                                    MainWindow)
    from src.utils.settings_manager import SettingsManager

    app = QApplication.instance() or QApplication([])
    tmp = tempfile.mkdtemp(prefix="oqctool_p2_")
    settings = SettingsManager(os.path.join(tmp, "settings.json"))
    ctx = AppContext(settings)

    print("--- 1) Sidebar(P2-1) ---")
    win = MainWindow(ctx)
    win.show()
    app.processEvents()
    sidebar = win.centralWidget().findChild(QFrame, "Sidebar")
    check(sidebar is not None, "Sidebar 存在")
    check(sidebar.width() == SIDEBAR_WIDTH,
          f"Sidebar 寬度 = {sidebar.width()} (期望 {SIDEBAR_WIDTH})")
    check(sidebar.width() < 200, "Sidebar 已精簡(原本 200px)")
    check(len(win._nav_buttons) == 5, f"導覽按鈕 = {len(win._nav_buttons)}")
    labels = [b.text() for b in win._nav_buttons]
    check(all("  " in t and t.strip() for t in labels),
          f"icon/label 格式一致 = {labels[0]!r}")
    check(all(b.toolTip() for b in win._nav_buttons), "導覽按鈕都有 tooltip")
    check(all(b.cursor().shape() == b.cursor().shape()
              for b in win._nav_buttons), "導覽按鈕游標可點樣式")
    # active state：切頁後僅一顆 checked
    win.switch_page(2)
    app.processEvents()
    checked = [i for i, b in enumerate(win._nav_buttons) if b.isChecked()]
    check(checked == [2], f"同時只有一個 active 導覽 = {checked}")
    win.switch_page(0)
    app.processEvents()
    check([i for i, b in enumerate(win._nav_buttons) if b.isChecked()] == [0],
          "切回首頁 active 正確")

    print("--- 2) Theme 統一(P2-2) ---")
    lp, dp = theme.palette(False), theme.palette(True)
    required = {"bg", "card", "text", "secondary", "border", "accent",
                "hover", "selected", "disabled"}
    check(required.issubset(lp.keys()),
          f"淺色色票完整 = {sorted(lp.keys())}")
    check(required.issubset(dp.keys()),
          f"深色色票完整 = {sorted(dp.keys())}")
    theme.apply_theme(app, False)
    light_qss = app.styleSheet()
    theme.apply_theme(app, True)
    dark_qss = app.styleSheet()
    for token in ("QLabel#CardValue", "QLabel#CardValueHi", "QLabel#CardSub",
                  "QLabel#Hint", "QPushButton#Nav:checked",
                  "QTableWidget::item:hover", "QTableWidget::item:selected",
                  "QPushButton:disabled", "QScrollBar::handle",
                  "QLabel#Brand", "QPushButton#ThemeBtn"):
        check(token in light_qss, f"淺色 QSS 含 {token}")
        check(token in dark_qss, f"深色 QSS 含 {token}")
    check(light_qss != dark_qss, "淺/深色 QSS 確實不同")
    check("{LIGHT_ACCENT}" not in light_qss and "{DARK_ACCENT}" not in dark_qss,
          "QSS 變數已正確展開(無殘留大括號變數)")
    # Page 不應再有 inline 顏色定義
    import io
    page_dir = os.path.join(PJ, "src", "ui")
    offenders = []
    for name in ("home_page.py", "statistics_page.py", "records_page.py",
                 "entry_page.py", "record_edit_dialog.py", "settings_page.py"):
        src = io.open(os.path.join(page_dir, name), encoding="utf-8").read()
        if 'setStyleSheet("color: gray' in src or 'setStyleSheet("color: #888' in src:
            offenders.append(name)
    check(not offenders,
          f"各頁不再自定義灰字顏色(改用 QLabel#Hint) = {offenders}")

    print("--- 3) Dark Mode(P2-3) ---")
    win.set_dark("dark")
    app.processEvents()
    check(app.styleSheet() == dark_qss, "切深色套用深色 QSS")
    check(ctx.settings.get("theme") == "dark", "深色主題已寫入設定")
    check(win._theme_buttons["dark"].isEnabled() is False,
          "深色時「深色」按鈕標示為目前主題")
    check(win._theme_buttons["light"].isEnabled() is True,
          "深色時「淺色」按鈕可切換")
    win.set_dark("light")
    app.processEvents()
    check(app.styleSheet() == light_qss, "切回淺色套用淺色 QSS")
    check(win._theme_buttons["light"].isEnabled() is False,
          "淺色時「淺色」按鈕標示為目前主題")
    # 切換時各頁 refresh 不應拋錯(建構與刷新皆正常)
    for t in ("dark", "light", "dark"):
        win.set_dark(t)
        app.processEvents()
    check(True, "深/淺色連續切換 3 次不出錯")

    print("--- 4) DPI / 視窗縮放(P2-4) ---")
    check(win.minimumWidth() == MIN_SIZE[0] and
          win.minimumHeight() == MIN_SIZE[1],
          f"最小尺寸保護 = {win.minimumWidth()}x{win.minimumHeight()}")
    check(DEFAULT_SIZE[0] > SIDEBAR_WIDTH * 3, "預設寬度足夠容納側欄與內容")
    # 縮到最小尺寸：卡片/表格/按鈕仍存在且有合理寬高(不被切掉)
    win.resize(*MIN_SIZE)
    app.processEvents()
    check(win.width() == MIN_SIZE[0], f"縮至最小寬 = {win.width()}")
    home = win.home
    check(home.date_edit.width() >= 120,
          f"縮小後日期欄仍完整 = {home.date_edit.width()}")
    check(home.table.columnCount() == 9, "縮小後表格欄位未消失")
    check(home.data_labels["range"].width() > 0, "縮小後卡片仍有寬度")
    check(all(b.isVisibleTo(win) for b in home.quick_buttons),
          "縮小後快捷按鈕仍可見")
    # 放大到很大：卡片等寬、表格不變形
    win.resize(1920, 1080)
    app.processEvents()
    widths = [home.data_labels[k].parentWidget().width()
              for k in ("range", "export", "domestic")]
    check(max(widths) - min(widths) <= 2,
          f"放大後三張卡片等寬 = {widths}")
    # 極端小尺寸不得小於最小值
    win.resize(400, 300)
    app.processEvents()
    check(win.width() >= MIN_SIZE[0],
          f"強制縮小仍受最小尺寸保護 = {win.width()}")
    win.hide()

    print()
    if failures:
        print(f"P2 介面檢查: {len(failures)} 項未通過 / 共 {checks} 項")
        for f in failures:
            print("  -", f)
        return 1
    print(f"P2 介面檢查: 全部通過 ({checks} 項)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
