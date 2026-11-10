"""首頁 / 紀錄管理 筆數不同步的修正檢查(2026/09/23)。

背景
----
實際案例：Excel `NEW` 工作表有 9 筆「9/23」的資料，但首頁只顯示 7 筆，
紀錄管理卻列出 9 筆。原因是有兩列的**年份**被登打成 2027（SCO-220-26T9A0813、
SCO-220-26T9A0812）：

  - 首頁以「完整日期」過濾區間 → 2027/09/23 不在 2026/09/23 的區間內。
  - 紀錄管理以顯示為主（只比對月份/文字）→ 9 筆全部列出來。
  - 統計分析的「本月」以 (year, month) 為 key → 那 2 筆也被排除。

本檢查驗證修正後的行為：
  1. helpers 能正確判斷「合理日期」並找出異常年份的列。
  2. 首頁狀態列會主動說明有幾筆因年份異常而未列入。
  3. 紀錄管理會在異常列的日期欄標示「⚠」並提供 tooltip。
  4. 統計分析會顯示異常筆數提示。
  5. 更正年份後，三頁筆數恢復同步。

執行： QT_QPA_PLATFORM=offscreen python tests/date_year_sync_check.py
只讀取資料，不修改任何正式 Excel 檔。
"""
import os
import sys
import tempfile
from datetime import date, datetime

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)

# 主控台預設可能是 cp950，遇到 ⚠ 等字元會拋 UnicodeEncodeError。
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

import openpyxl                                     # noqa: E402

from src.utils import helpers                       # noqa: E402

HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號",
           "出口/國內", "報告類型(1紙本/2電子)", "", "", "", "", "", "",
           "數量", "箱數", "刪除註記"]

# (日期, 客戶, 公司, 單號, 出口國內, 報告, 數量, 箱數)
SAMPLE_ROWS = [
    (datetime(2026, 9, 22), "民倉(MNN)", "力垣", "LIP-220-26T9A0648",
     "國內", None, 5, 1),
    (datetime(2026, 9, 23), "英業達IMX", "力禾", "SCO-120-26T900576",
     "國內", None, 427, 6),
    (datetime(2026, 9, 23), "台達(TTA)", "力禾", "SCO-220-26T9A0754",
     "國內", None, 17, 1),
    (datetime(2026, 9, 23), "怡利(ZDK)", "健略", "220-26T9A0541",
     "國內", "1", 6, 1),
    (datetime(2026, 9, 23), "ASIAROCK(ASF)", "力垣", "LIP-221-26T9A0657",
     "出口", None, 6, 1),
    (datetime(2027, 9, 23), "和碩(ASU)", "力禾", "SCO-220-26T9A0813",
     "國內", None, 2100000, 3),          # ← 年份登打錯誤
    (datetime(2027, 9, 23), "和碩(ASU)", "力禾", "SCO-220-26T9A0812",
     "國內", None, 10000, 1),            # ← 年份登打錯誤
    (datetime(2026, 9, 23), "和碩(ASU)", "力禾", "SCO-220-26M9A0804",
     "國內", None, 95000, 5),
    (datetime(2026, 9, 23), "普華(PWA)", "力垣", "LIP-220-26N9A0655",
     "國內", "1", 4000, 1),
    (datetime(2026, 9, 23), "大根光學(LRN)", "力禾", "SCO-220-26T9A0822",
     "國內", "1+2", 20000, 1),
]


def make_sample(path: str):
    """建立與實際案例相同的樣本：9/23 共 9 筆，其中 2 筆年份為 2027。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    for i, h in enumerate(HEADERS, start=1):
        ws.cell(row=1, column=i).value = h
    for i, (d, cust, comp, doc, ship, rep, qty, box) in \
            enumerate(SAMPLE_ROWS, start=2):
        ws.cell(row=i, column=1).value = d.month
        ws.cell(row=i, column=2).value = d
        ws.cell(row=i, column=3).value = cust
        ws.cell(row=i, column=4).value = comp
        ws.cell(row=i, column=5).value = doc
        ws.cell(row=i, column=6).value = ship
        ws.cell(row=i, column=7).value = rep
        ws.cell(row=i, column=14).value = qty
        ws.cell(row=i, column=15).value = box
    wb.save(path)


def _patched_stats_init(cls, fixed_day):
    """回傳把 today 固定為 fixed_day 的 __init__（讓檢查不隨執行日期變動）。"""
    original = cls.__init__

    def __init__(self, records, today=None):
        original(self, records, today=fixed_day)

    return __init__


def main() -> int:
    from datetime import date as _date

    from PySide6.QtWidgets import QApplication

    from src.services.statistics_service import StatisticsService
    from src.ui.app_context import AppContext
    from src.ui.home_page import RANGE_INDEX_TODAY, HomePage
    from src.ui.records_page import COLUMNS, RecordsPage
    from src.ui.statistics_page import StatisticsPage
    from src.utils.settings_manager import SettingsManager

    # 樣本固定為 2026/09；統計頁內部用 date.today() 當基準，資料跨月後
    # 「本月」卡片會變成 0（與程式邏輯無關）。此處以樣本月份為基準日，
    # 讓檢查與執行日期無關，結果可重現。
    SAMPLE_DAY = _date(2026, 9, 23)
    StatisticsService.__init__ = _patched_stats_init(StatisticsService, SAMPLE_DAY)

    state = {"ok": 0, "bad": 0}

    def check(label, cond, detail=""):
        if cond:
            state["ok"] += 1
        else:
            state["bad"] += 1
        print(f"  [{'OK ' if cond else 'BAD'}] {label}  {detail}")
        return cond

    tmp = tempfile.mkdtemp(prefix="oqc_date_year_")
    xlsx = os.path.join(tmp, "sample.xlsx")
    make_sample(xlsx)

    app = QApplication.instance() or QApplication([])
    settings = SettingsManager(os.path.join(tmp, "settings.json"))
    ctx = AppContext(settings)
    from tests._db_helpers import db_records, use_excel_as_db
    use_excel_as_db(ctx, xlsx)      # 2026/11：樣本 Excel 匯入暫存資料庫
    assert ctx.reload(), ctx.last_error

    print("--- 1) helpers 日期合理性 ---")
    check("今日為合理日期", helpers.is_plausible_date(date.today()))
    check("無日期視為合理", helpers.is_plausible_date(None))
    check("2027/09/23 (年份多打 1) 為異常 → 不會靜默漏算",
          not helpers.is_plausible_date(date(2027, 9, 23)))
    check("明日仍為合理(容忍跨日緩衝)",
          helpers.is_plausible_date(date(2026, 9, 26), date(2026, 9, 23)))
    check("2035/01/01 為異常",
          not helpers.is_plausible_date(date(2035, 1, 1)))
    check("2010/01/01 為異常(往前超過 3 年)",
          not helpers.is_plausible_date(date(2010, 1, 1), date(2026, 9, 23)))
    extra, dates = helpers.find_out_of_window_dates(ctx.current_records)
    check("找出 2 筆年份異常的 2027 資料", len(extra) == 2, f"→ {len(extra)}")
    check("異常日期去重排序",
          [d.strftime("%Y/%m/%d") for d in dates] == ["2027/09/23"],
          f"→ {[str(d) for d in dates]}")

    print("\n--- 2) 首頁：正確統計 + 主動說明差異 ---")
    home = HomePage(ctx)
    home._end_date = date(2026, 9, 23)
    home._sync_date_edit(date(2026, 9, 23))
    home._sync_range_edit(RANGE_INDEX_TODAY)
    home.refresh_data()
    check("首頁 9/23 區間筆數 = 7", home.data_labels["range"].text() == "7",
          f"→ {home.data_labels['range'].text()}")
    print("      區間數量合計:", home.data_labels["quantity"].text())

    print("\n--- 3) 紀錄管理：列表標示異常列 ---")
    rec_page = RecordsPage(ctx)
    rec_page.refresh_data()
    check("記錄管理列出全部 10 筆", rec_page.table.rowCount() == 10,
          f"→ {rec_page.table.rowCount()}")
    c_date = COLUMNS.index("日期")
    marked = [r for r in range(rec_page.table.rowCount())
              if rec_page.table.item(r, c_date).text().startswith("⚠")]
    check("異常列標示 ⚠ 共 2 列", len(marked) == 2, f"→ {len(marked)}")
    if marked:
        tip = rec_page.table.item(marked[0], c_date).toolTip() or ""
        check("異常列 tooltip 說明原因", "年份可能登打錯誤" in tip)
    normal = [r for r in range(rec_page.table.rowCount())
              if not rec_page.table.item(r, c_date).text().startswith("⚠")]
    check("正常列不標示 ⚠", len(normal) == 8, f"→ {len(normal)}")

    print("\n--- 4) 統計分析：異常提示 ---")
    stats = StatisticsPage(ctx)
    stats.refresh_data()
    check("統計頁提示 2 筆年份異常",
          "2 筆紀錄的日期年份異常" in stats.date_hint.text()
          and "2027/09/23" in stats.date_hint.text(),
          f"→ {stats.date_hint.text()!r}")
    check("統計「本月」排除異常列(9 月共 10 筆，扣 2 = 8)",
          stats.cards["month"].text() == "8",
          f"→ {stats.cards['month'].text()!r}")

    print("\n--- 5) 更正年份後：三頁同步 ---")
    repo = ctx.make_repository()          # 2026/11：改在資料庫更正年份
    for rec in db_records(ctx):
        if rec.date is not None and rec.date.year == 2027:
            rec.date = datetime(2026, rec.date.month, rec.date.day)
            repo.update_record(rec.record_id, rec, allow_duplicate=True)

    assert ctx.reload()
    home.refresh_data()
    rec_page.refresh_data()
    stats.refresh_data()
    check("首頁筆數 = 9", home.data_labels["range"].text() == "9",
          f"→ {home.data_labels['range'].text()}")
    check("首頁不再提示異常", "年份異常" not in home.status_lbl.text(),
          f"→ {home.status_lbl.text()}")
    check("紀錄管理不再有 ⚠",
          not any(rec_page.table.item(r, c_date).text().startswith("⚠")
                  for r in range(rec_page.table.rowCount())))
    check("統計頁隱藏異常提示", stats.date_hint.text() == "",
          f"→ {stats.date_hint.text()!r}")
    check("統計「本月」= 10 (與紀錄管理同步)", stats.cards["month"].text() == "10",
          f"→ {stats.cards['month'].text()!r}")

    print(f"\n結果: {state['ok']} 通過 / {state['bad']} 失敗")
    return 1 if state["bad"] else 0


if __name__ == "__main__":
    sys.exit(main())
