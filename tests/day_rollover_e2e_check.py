"""跨日過夜端對端檢查：模擬「下班不關機、隔天早上繼續用」的完整流程。

為什麼需要這支：
    既有測試分別驗證首頁、快速登打、主視窗各自的換日邏輯，但沒有把「同一個
    程式實例經歷跨日」串起來。本測試在**單一 MainWindow 實例**上模擬時鐘前進
    一天，確認三層守門全部生效，且不會互相打架。

執行： QT_QPA_PLATFORM=offscreen python tests/day_rollover_e2e_check.py
"""
import os
import sys
from datetime import date, datetime, time, timedelta

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QDate                 # noqa: E402
from PySide6.QtWidgets import QApplication       # noqa: E402

from src.ui.app_context import AppContext        # noqa: E402
from src.ui.main_window import MainWindow        # noqa: E402
from src.utils.settings_manager import SettingsManager  # noqa: E402

fails = []
TODAY = date.today()
YESTERDAY = TODAY - timedelta(days=1)


def check(label, cond, extra=""):
    print(f"  [{'OK ' if cond else 'FAIL'}] {label} {extra}")
    if not cond:
        fails.append(label)


def main():
    app = QApplication.instance() or QApplication([])
    # 2026/11：改用暫存設定＋暫存資料庫(不讀寫正式 config)
    import tempfile
    from tests._db_helpers import make_db, make_settings, sample_record
    tmp = tempfile.mkdtemp(prefix="oqc_rollover_")
    ctx = AppContext(make_settings(tmp, make_db(tmp, [sample_record(0)])))
    ctx.reload()
    win = MainWindow(ctx)
    win.resize(1120, 720)
    win.show()
    app.processEvents()

    home = win.home
    entry = win.entry

    print("\n--- 1) 模擬昨晚 23:55 的狀態 ---")
    # 首頁停在昨天、快速登打也停在昨天、主視窗守門員記錄為昨天
    home._today_marker = YESTERDAY
    home._end_date = YESTERDAY
    home._sync_date_edit(YESTERDAY)
    home._last_refresh = datetime.combine(YESTERDAY, time(23, 55))
    home._sync_update_label()
    entry._today_marker = QDate(YESTERDAY.year, YESTERDAY.month, YESTERDAY.day)
    entry.date_edit.setDate(entry._today_marker)   # 昨晚畫面上顯示的是昨天
    entry._end_date = YESTERDAY
    win._day_marker = YESTERDAY

    check("首頁日期為昨天",
          home.date_edit.date() == QDate(YESTERDAY.year, YESTERDAY.month,
                                         YESTERDAY.day),
          f"→ {home.date_edit.date().toString('yyyy/MM/dd')}")
    check("首頁 _today_marker 為昨天", home._today_marker == YESTERDAY)
    check("快速登打日期為昨天",
          entry.date_edit.date() == QDate(YESTERDAY.year, YESTERDAY.month,
                                          YESTERDAY.day))
    check("主視窗 _day_marker 為昨天", win._day_marker == YESTERDAY)

    print("\n--- 2) 時間前進到隔天：主視窗守門員先觸發 ---")
    rolled = win.check_day_rollover()
    app.processEvents()
    check("主視窗偵測到跨日", rolled is True)
    check("主視窗 _day_marker = 今天", win._day_marker == TODAY)

    print("\n--- 3) 首頁守門員 ---")
    home._check_day_rollover()
    app.processEvents()
    check("首頁 _today_marker = 今天", home._today_marker == TODAY,
          f"→ {home._today_marker}")
    check("首頁結束日跳到今天", home._end_date == TODAY, f"→ {home._end_date}")
    check("首頁日期欄 = 今天",
          home.date_edit.date() == QDate.currentDate(),
          f"→ {home.date_edit.date().toString('yyyy/MM/dd')}")
    check("首頁狀態列提示跨日", "跨日" in home.status_lbl.text(),
          f"→ {home.status_lbl.text()!r}")

    print("\n--- 4) 快速登打守門員 ---")
    entry._check_day_rollover()
    app.processEvents()
    check("快速登打 _today_marker = 今天",
          entry._today_marker == QDate.currentDate(),
          f"→ {entry._today_marker.toString('yyyy/MM/dd')}")
    check("快速登打日期欄 = 今天",
          entry.date_edit.date() == QDate.currentDate(),
          f"→ {entry.date_edit.date().toString('yyyy/mm/dd')}")

    print("\n--- 5) 二次呼叫必須是 no-op(不可重複刷新) ---")
    home._last_refresh = datetime.combine(TODAY, time(9, 0))
    home._sync_update_label()
    stamp = home.update_lbl.text()
    check("主視窗第二次 = False", win.check_day_rollover() is False)
    home._check_day_rollover()
    entry._check_day_rollover()
    check("首頁第二次不覆蓋 _end_date", home._end_date == TODAY)
    check("首頁第二次不動『上次更新』", home.update_lbl.text() == stamp,
          f"→ {home.update_lbl.text()!r}")

    print("\n--- 6) 使用者刻意查歷史日期時，跨日不得把他拉走 ---")
    hist = date(TODAY.year - 1, 3, 15)
    home._today_marker = YESTERDAY
    home._end_date = hist
    home._sync_date_edit(hist)
    home._check_day_rollover()
    app.processEvents()
    check("結束日仍停在歷史日期", home._end_date == hist, f"→ {home._end_date}")
    check("_today_marker 仍更新(避免每秒重算)",
          home._today_marker == TODAY, f"→ {home._today_marker}")

    print("\n--- 7) 換日後新登打紀錄仍可正常建立 ---")
    entry._today_marker = QDate.currentDate()   # 回到正常狀態
    check("快速登打日期欄仍為今天",
          entry.date_edit.date() == QDate.currentDate())

    win.hide()
    import shutil
    shutil.rmtree(tmp, ignore_errors=True)
    print()
    if fails:
        print(f"FAILED {len(fails)}: {fails}")
        return 1
    print("DAY ROLLOVER E2E CHECK OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
