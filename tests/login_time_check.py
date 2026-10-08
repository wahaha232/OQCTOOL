"""登錄時間 + 跨日換日 驗證(2026/10 新增)。

驗證三件事（皆使用 temp 樣本檔，不碰正式 Excel）：
  1. ExcelService 在 Excel 沒有「登錄時間」欄時不寫入；補欄後新增會自動記時間。
  2. HomePage / RecordsPage 會顯示「登錄時間」欄。
  3. 首頁跨日時結束日會自動從「舊的今天」跳到「新的今天」（僅在使用者原本
     就停在今天時才自動換，避免覆蓋手動選定的歷史日期）。

執行： QT_QPA_PLATFORM=offscreen python tests/login_time_check.py
"""
import os
import sys
import tempfile
from datetime import date, datetime, time, timedelta

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

import openpyxl                                     # noqa: E402

from src.utils import helpers                       # noqa: E402

HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號",
           "出口/國內", "報告類型(1紙本/2電子)", "", "", "", "", "",
           "數量", "箱數", "刪除註記"]

state = {"ok": 0, "bad": 0}


def check(label, cond, detail=""):
    if cond:
        state["ok"] += 1
    else:
        state["bad"] += 1
    print(f"  [{'OK ' if cond else 'BAD'}] {label}  {detail}")
    return cond


def make_sample(path: str):
    """舊檔樣本：完全沒有「登錄時間」欄(第 16 欄為刪除註記)。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    for i, h in enumerate(HEADERS, start=1):
        ws.cell(row=1, column=i).value = h
    d = datetime(2026, 9, 23)
    ws.cell(row=2, column=1).value = d.month
    ws.cell(row=2, column=2).value = d
    ws.cell(row=2, column=3).value = "英業達IMX"
    ws.cell(row=2, column=4).value = "力禾"
    ws.cell(row=2, column=5).value = "SCO-120-26T900576"
    ws.cell(row=2, column=6).value = "國內"
    ws.cell(row=2, column=14).value = 427
    ws.cell(row=2, column=15).value = 6
    wb.save(path)


def main() -> int:
    from PySide6.QtCore import QDate
    from PySide6.QtWidgets import QApplication

    from src.ui.app_context import AppContext
    from src.ui.home_page import COL_CREATED, MIN_WIDTHS
    from src.ui.home_page import HEADERS as HOME_HEADERS
    from src.ui.home_page import HomePage
    from src.ui.records_page import COLUMNS as REC_COLUMNS
    from src.ui.records_page import RecordsPage
    from src.utils.settings_manager import SettingsManager

    tmp = tempfile.mkdtemp(prefix="oqc_login_time_")
    xlsx = os.path.join(tmp, "sample.xlsx")
    make_sample(xlsx)

    app = QApplication.instance() or QApplication([])
    ctx = AppContext(SettingsManager(os.path.join(tmp, "settings.json")))
    ctx.configure(xlsx, "NEW")
    assert ctx.reload(), ctx.last_error

    print("--- 1) 舊檔(無此欄)：只用畫面顯示，不寫入檔案 ---")
    check("舊 Excel 沒有 created_at", ctx.current_records[0].created_at is None)
    check("舊列顯示為空字串",
          ctx.current_records[0].display_created_at == "",
          f"→ {ctx.current_records[0].display_created_at!r}")

    print("\n--- 2) helpers 時間格式 ---")
    dt = datetime(2026, 10, 7, 9, 5, 3)
    check("format_created_at 補零",
          helpers.format_created_at(dt) == "2026/10/07 09:05:03",
          f"→ {helpers.format_created_at(dt)}")
    check("parse_datetime_string 往返",
          helpers.parse_datetime_string("2026/10/07 09:05:03") == dt,
          f"→ {helpers.parse_datetime_string('2026/10/07 09:05:03')}")
    check("純日期不硬塞 00:00:00",
          helpers.format_created_at(date(2026, 10, 7)) == "2026/10/07",
          f"→ {helpers.format_created_at(date(2026, 10, 7))}")

    print("\n--- 3) 補上欄位後：新增自動記錄登錄時間 ---")
    def fresh_record():
        """由目前記憶體紀錄複製一份「等同快速登打新建」的紀錄。

        ※ add_record 會就地把同一個物件寫回記憶體清單；直接拿
          current_records[0] 再寫一次會變成「更新」語意，故複製一份。
        """
        import copy
        rec = copy.copy(ctx.current_records[0])
        rec.created_at = None
        rec.created_at_text = ""
        rec.excel_row = None
        return rec

    svc = ctx.make_service()
    added = svc.ensure_created_at_column_in_file()
    svc.close()
    check("已補上「登錄時間」欄", added == ["登錄時間"], f"→ {added}")
    assert ctx.reload()

    newrec = fresh_record()
    svc = ctx.make_service()
    svc.load()
    svc.add_record(newrec)
    svc.close()
    assert ctx.reload()
    stamped = [r for r in ctx.current_records if r.created_at]
    check("新增的該筆有登錄時間", len(stamped) == 1, f"→ {len(stamped)}")
    if stamped:
        delta = abs((datetime.now() - stamped[0].created_at).total_seconds())
        check("登錄時間為現在(誤差 < 120 秒)", delta < 120, f"→ {delta:.0f}s")
        check("登錄時間可顯示在畫面",
              bool(stamped[0].display_created_at),
              f"→ {stamped[0].display_created_at!r}")

    print("\n--- 4) 首頁 / 紀錄管理欄位 ---")
    check("首頁表頭最後一欄為登錄時間",
          HOME_HEADERS[-1] == "登錄時間", f"→ {HOME_HEADERS[-1]}")
    check("COL_CREATED 指向最後一欄",
          COL_CREATED == len(HOME_HEADERS) - 1, f"→ {COL_CREATED}")
    check("首頁登錄時間欄有最小寬度",
          MIN_WIDTHS.get(COL_CREATED, 0) >= 140,
          f"→ {MIN_WIDTHS.get(COL_CREATED)}")
    check("紀錄管理欄位含登錄時間",
          REC_COLUMNS[-1] == "登錄時間", f"→ {REC_COLUMNS[-1]}")

    home = HomePage(ctx)
    home._end_date = date(2026, 10, 7)
    home._sync_date_edit(date(2026, 10, 7))
    home.refresh_data()
    app.processEvents()
    check("首頁表格欄數 = 9", home.table.columnCount() == 9,
          f"→ {home.table.columnCount()}")

    rec_page = RecordsPage(ctx)
    rec_page.refresh_data()
    app.processEvents()
    check("紀錄管理表格欄數 = 10", rec_page.table.columnCount() == 10,
          f"→ {rec_page.table.columnCount()}")

    print("\n--- 5) 首頁跨日自動換日 ---")
    yesterday = date.today() - timedelta(days=1)
    home._today_marker = yesterday          # 模擬昨天開啟程式、停在昨天
    home._end_date = yesterday
    home._sync_date_edit(yesterday)
    home.refresh_data()
    home._check_day_rollover()
    check("跨日後結束日自動跳到今天",
          home._end_date == date.today(), f"→ {home._end_date}")
    check("日期欄同步為今天",
          home.date_edit.date() == QDate.currentDate(),
          f"→ {home.date_edit.date().toString('yyyy/MM/dd')}")

    hist = date(2026, 1, 15)                # 使用者手動查歷史日期
    home._today_marker = yesterday
    home._end_date = hist
    home._sync_date_edit(hist)
    home.refresh_data()
    home._check_day_rollover()
    check("手動查歷史日期不被自動換日覆蓋",
          home._end_date == hist, f"→ {home._end_date}")

    # 跨日時「上次更新」提示也必須同步(否則狀態列顯示的是昨天的時間)
    home._today_marker = yesterday
    home._end_date = yesterday
    home._last_refresh = datetime.combine(yesterday, time(23, 55))
    home._sync_auto_label()
    before = home.auto_lbl.text()
    home._check_day_rollover()
    check("跨日後 _today_marker 更新為今天",
          home._today_marker == date.today(), f"→ {home._today_marker}")
    check("跨日後狀態列有換日提示",
          "跨日" in home.status_lbl.text(), f"→ {home.status_lbl.text()!r}")
    check("跨日會重算自動刷新提示(未拋錯)",
          isinstance(home.auto_lbl.text(), str), f"before={before!r}")

    print(f"\n結果: {state['ok']} 通過 / {state['bad']} 失敗")
    return 1 if state["bad"] else 0


if __name__ == "__main__":
    sys.exit(main())
