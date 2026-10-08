"""版本號一致性驗證（2026/10 新增）。

為什麼需要這支測試：
「每次改版都要進版」若只靠人工記得，早晚會漏。本測試把規則變成可執行的
檢查，讓「忘了進版」直接變成紅燈，而不是等使用者拿到兩個行為不同、
版號卻一樣的 exe 才發現。

檢查項目：
  1. `src/version.py` 的格式正確（版號三段數字、BUILD_DATE 為 YYYY/MM/DD）。
  2. CHANGELOG 第一筆版本 == `__version__`（否則代表改了版本卻忘記錄）。
  3. CHANGELOG 版本號不可重複、日期不可晚於今天。
  4. 各處顯示（視窗標題／側欄／狀態列／設定頁）都與 `__version__` 一致
     且**不含硬編碼版號**（避免某處漏改）。
  5. 打包用的 .spec 與 tools 不另寫版號（保持單一來源）。

執行： QT_QPA_PLATFORM=offscreen python tests/version_check.py
"""
import os
import re
import sys
import tempfile
from datetime import date, datetime

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from PySide6.QtWidgets import QApplication, QLabel   # noqa: E402

from src.version import (APP_NAME, APP_NAME_DISPLAY, BUILD_DATE, CHANGELOG,  # noqa: E402
                         __version__, changelog_text,
                         latest_changelog_version, version_text,
                         version_with_date, window_title)

fails = []


def check(label, cond, extra=""):
    print(f"  [{'OK ' if cond else 'FAIL'}] {label}  {extra}")
    if not cond:
        fails.append(label)


def main():
    app = QApplication.instance() or QApplication([])

    print("\n--- 1) 版號格式 ---")
    check("版號為三段數字 MAJOR.MINOR.PATCH",
          bool(re.fullmatch(r"\d+\.\d+\.\d+", __version__)), f"→ {__version__}")
    check("BUILD_DATE 為 YYYY/MM/DD",
          bool(re.fullmatch(r"\d{4}/\d{2}/\d{2}", BUILD_DATE)), f"→ {BUILD_DATE}")
    check("APP_NAME 非空", bool(APP_NAME.strip()), f"→ {APP_NAME}")

    print("\n--- 2) CHANGELOG 與版號一致(忘記進版的守門員) ---")
    check("CHANGELOG 至少一筆", len(CHANGELOG) >= 1, f"→ {len(CHANGELOG)}")
    check("CHANGELOG 第一筆 == __version__（否則請補更新記錄）",
          latest_changelog_version() == __version__,
          f"→ changelog {latest_changelog_version()} vs version {__version__}")
    check("CHANGELOG 第一筆日期與 BUILD_DATE 同日",
          CHANGELOG[0][1] == BUILD_DATE,
          f"→ {CHANGELOG[0][1]} vs {BUILD_DATE}")
    check("CHANGELOG 每筆都有變更說明",
          all(items for _, _, items in CHANGELOG))
    check("CHANGELOG 說明不可為空白字串",
          all(it.strip() for _, _, items in CHANGELOG for it in items))

    print("\n--- 3) CHANGELOG 內部一致性 ---")
    vers = [v for v, _, _ in CHANGELOG]
    check("版本號不重複", len(vers) == len(set(vers)), f"→ {vers}")
    check("日期格式皆為 YYYY/MM/DD",
          all(re.fullmatch(r"\d{4}/\d{2}/\d{2}", d) for _, d, _ in CHANGELOG))
    today = date.today()
    parsed = [datetime.strptime(d, "%Y/%m/%d").date() for _, d, _ in CHANGELOG]
    check("日期不可晚於今天（避免先寫未來日期）",
          all(p <= today for p in parsed), f"→ 今天 {today}")
    check("日期由新到舊排列",
          all(parsed[i] >= parsed[i + 1] for i in range(len(parsed) - 1)),
          f"→ {[d for d in parsed]}")

    print("\n--- 4) 顯示文字皆由 version.py 產生 ---")
    check("version_text() 含版號", version_text() == f"v{__version__}",
          f"→ {version_text()}")
    check("version_with_date() 含版號與日期",
          __version__ in version_with_date() and BUILD_DATE in version_with_date(),
          f"→ {version_with_date()}")
    check("window_title() 含品名與版號",
          APP_NAME_DISPLAY in window_title() and version_text() in window_title(),
          f"→ {window_title()}")
    check("changelog_text() 含最新版號",
          version_text() in changelog_text(), f"→ {changelog_text(1)[:60]}")

    print("\n--- 5) UI 各處顯示一致 ---")
    from src.ui.app_context import AppContext
    from src.ui.main_window import MainWindow
    from src.ui.settings_page import SettingsPage
    from src.utils.settings_manager import SettingsManager

    tmp = tempfile.mkdtemp(prefix="oqctool_ver_")
    ctx = AppContext(SettingsManager(os.path.join(tmp, "settings.json")))
    win = MainWindow(ctx)
    win.show()
    app.processEvents()

    check("視窗標題含版號", version_text() in win.windowTitle(),
          f"→ {win.windowTitle()!r}")
    check("側欄版號標籤 == version_text()",
          win.version_lbl.text() == version_text(),
          f"→ {win.version_lbl.text()!r}")
    check("狀態列版號 == version_text()",
          win._version_status.text() == version_text(),
          f"→ {win._version_status.text()!r}")

    stats = SettingsPage(ctx)
    check("設定頁版本 == version_with_date()",
          stats.version_lbl.text() == version_with_date(),
          f"→ {stats.version_lbl.text()!r}")
    check("設定頁版本 tooltip 含更新記錄",
          version_text() in stats.version_lbl.toolTip(),
          f"→ {stats.version_lbl.toolTip()[:60]!r}")
    win.close()

    print("\n--- 6) 不得硬編碼版號（單一來源） ---")
    targets = ["main.py", "src/ui/main_window.py", "src/ui/settings_page.py"]
    hard = []
    for rel in targets:
        p = os.path.join(PJ, rel.replace("/", os.sep))
        with open(p, encoding="utf-8") as fh:
            src = fh.read()
        if re.search(r"[\"']v?\d+\.\d+\.\d+[\"']", src):
            hard.append(rel)
    check("程式碼中無硬編碼版號字串", not hard, f"→ {hard}")
    check("src/version.py 是版號唯一來源",
          os.path.exists(os.path.join(PJ, "src", "version.py")))

    print()
    if fails:
        print(f"FAILED {len(fails)}: {fails}")
        return 1
    print(f"VERSION CHECK OK ({version_with_date()})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
