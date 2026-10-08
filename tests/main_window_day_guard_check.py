"""全域跨日守門員檢查：MainWindow 必須在所有頁面都能感知跨日。

為什麼需要這支：
    首頁與快速登打頁各自有換日邏輯，但「程式開著過夜，隔天直接切到統計分析」
    時，該頁讀的是開機時載入的舊資料。本測試模擬跨日，確認 MainWindow 會
    重新載入並刷新**所有**頁面。

執行： QT_QPA_PLATFORM=offscreen python tests/main_window_day_guard_check.py
"""
import os
import sys
from datetime import date, timedelta

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication   # noqa: E402

from src.ui.app_context import AppContext    # noqa: E402
from src.ui.main_window import (DEFAULT_SIZE, DAY_GUARD_MS,  # noqa: E402
                                MainWindow)
from src.utils.settings_manager import SettingsManager  # noqa: E402

fails = []


def check(label, cond, extra=""):
    print(f"  [{'OK ' if cond else 'FAIL'}] {label} {extra}")
    if not cond:
        fails.append(label)


def main():
    app = QApplication.instance() or QApplication([])
    win = MainWindow(AppContext(SettingsManager()))
    win.resize(*DEFAULT_SIZE)
    win.show()
    app.processEvents()

    print("\n--- 1) 初始狀態 ---")
    check("有 _day_marker", hasattr(win, "_day_marker"))
    check("_day_marker 為系統今日", win._day_marker == date.today())
    check("計時器已啟動", win._day_timer.isActive())
    check("計時器間隔為 DAY_GUARD_MS", win._day_timer.interval() == DAY_GUARD_MS)
    check("計時器已連到 check_day_rollover",
          win._day_timer.receivers("2timeout()") > 0)

    print("\n--- 2) 同一天不應觸發 ---")
    check("未跨日回傳 False", win.check_day_rollover() is False)

    print("\n--- 3) 模擬跨日：所有頁面都要被刷新 ---")
    calls = []
    originals = {}
    for i, page in enumerate(win.pages):
        originals[i] = page.refresh_data

        def make(idx):
            def _spy(*a, **k):
                calls.append(idx)
                return None
            return _spy
        page.refresh_data = make(i)

    reloaded = []
    win.context.reload = lambda *a, **k: reloaded.append(True) or True

    win._day_marker = date.today() - timedelta(days=1)   # 假裝昨天開著
    rolled = win.check_day_rollover()
    app.processEvents()

    for i, page in enumerate(win.pages):
        page.refresh_data = originals[i]

    check("偵測到跨日回傳 True", rolled is True)
    check("_day_marker 已更新為今日", win._day_marker == date.today())
    check("已重新載入 Excel(context.reload)", len(reloaded) == 1)
    check("五個頁面全部被刷新", sorted(calls) == [0, 1, 2, 3, 4],
          f"= {sorted(calls)}")

    print("\n--- 4) 連續呼叫不重複刷新 ---")
    calls.clear()
    reloaded.clear()
    check("第二次呼叫回傳 False", win.check_day_rollover() is False)
    check("沒有多餘的 refresh_data 呼叫", calls == [])
    check("沒有多餘的 context.reload", reloaded == [])

    print("\n--- 5) 已打包驗證所需的 token 存在 ---")
    import io
    src = io.open(os.path.join(PJ, "src", "ui", "main_window.py"),
                  encoding="utf-8").read()
    check("原始碼含 _setup_day_guard", "_setup_day_guard" in src)
    check("原始碼含 check_day_rollover", "def check_day_rollover" in src)
    check("原始碼含 _day_marker", "_day_marker" in src)

    win.hide()
    print()
    if fails:
        print(f"FAILED {len(fails)}: {fails}")
        return 1
    print("MAIN WINDOW DAY GUARD CHECK OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
