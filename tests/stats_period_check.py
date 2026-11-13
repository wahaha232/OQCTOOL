"""統計分析頁：統計期間切換、沿用上次期間、完整度附註、名稱歸併提示(GUI, offscreen)。

全部使用暫存設定檔與假資料，不碰正式設定與資料庫。
執行： QT_QPA_PLATFORM=offscreen python tests/stats_period_check.py
"""
import os
import sys
import tempfile
from datetime import date, datetime, timedelta

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QDate                     # noqa: E402
from PySide6.QtWidgets import QApplication           # noqa: E402

from src.models.oqc_record import OQCRecord          # noqa: E402
from src.ui.app_context import AppContext            # noqa: E402
from src.ui.statistics_page import StatisticsPage    # noqa: E402
from src.utils.settings_manager import SettingsManager  # noqa: E402

fails = []
T = date.today()


def check(label, cond, extra=""):
    print(f"  [{'OK ' if cond else 'FAIL'}] {label} {extra}")
    if not cond:
        fails.append(label)


def mk(d, cust, company, ship="出口", qty=100, box=1, transport="AIR"):
    return OQCRecord(month=d.month, date=datetime(d.year, d.month, d.day),
                     customer=cust, company=company,
                     document_number=f"SCO-{cust}-{d:%Y%m%d}-{qty}",
                     shipment_type=ship, report_type="電子",
                     quantity=qty, box_count=box, transport=transport)


def main():
    app = QApplication.instance() or QApplication([])
    prev_first = (T.replace(day=1) - timedelta(days=1)).replace(day=1)
    old = date(T.year - 2, 6, 15)
    recs = [
        mk(T, "客戶A", "公司A", qty=1000, box=2),
        mk(T, "客戶Ａ", "公司A", qty=0, box=0, transport=""),   # 全形寫法、未填
        mk(prev_first, "客戶B", "公司B", ship="國內", transport=""),
        mk(old, "客戶C", "公司C", qty=7, box=5),
    ]
    tmp = tempfile.mkdtemp(prefix="oqc_stats_period_")
    sp = os.path.join(tmp, "settings.json")
    ctx = AppContext(SettingsManager(sp))
    ctx.current_records = recs

    print("--- 1) 預設本月 ---")
    page = StatisticsPage(ctx)
    page.refresh_data()
    app.processEvents()
    check("預設期間 = 本月", page.period_key == "本月")
    check("本月按鈕已選", page.period_buttons["本月"].isChecked())
    check("本月件數 = 2", page.cards["month"].text() == "2",
          f"→ {page.cards['month'].text()}")
    ptext = f"{T.year}/{T.month:02d}/01～{T:%Y/%m/%d}"
    check("卡片標題含期間", ptext in page.card_frames["month"]._cap.text(),
          f"→ {page.card_frames['month']._cap.text()!r}")
    check("公司表標題含期間", ptext in page.company_title.text())
    check("客戶表標題含期間", ptext in page.customer_title.text())
    check("客戶名稱歸併：客戶表只有 1 列", page.customer_table.rowCount() == 1,
          f"→ {page.customer_table.rowCount()}")
    check("客戶表件數 = 2", page.customer_table.item(0, 1).text() == "2")
    check("合併提示顯示 1 組", page.merge_hint.isVisible() is not None
          and "有 1 組客戶名稱寫法不同" in page.merge_hint.text(),
          f"→ {page.merge_hint.text()!r}")
    check("合併提示 tooltip 列出寫法",
          "客戶Ａ" in page.merge_hint.toolTip()
          and "客戶A" in page.merge_hint.toolTip())
    check("箱數附註：另有 1 筆未填箱數",
          page.card_frames["box"]._sub.text() == "另有 1 筆未填箱數",
          f"→ {page.card_frames['box']._sub.text()!r}")
    check("數量附註含未填筆數",
          "另有 1 筆未填數量" in page.card_frames["qty"]._sub.text(),
          f"→ {page.card_frames['qty']._sub.text()!r}")
    # 第 2 天：出口未填運送方式改為總覽分頁的獨立卡片
    check("出口未填運送方式卡 = 1", page.cards["transport_none"].text() == "1",
          f"→ {page.cards['transport_none'].text()}")
    check("件數附註：出口/國內全有填 → 不顯示",
          page.card_frames["month"]._sub.text() == "")
    check("開頁不寫設定檔", not os.path.exists(sp))

    print("--- 2) 切換快捷期間 ---")
    page.set_period("上月")
    check("上月件數 = 1", page.cards["month"].text() == "1",
          f"→ {page.cards['month'].text()}")
    check("上月國內件數 = 1", page.cards["dom"].text() == "1")
    check("上月公司表 = 公司B", page.company_table.rowCount() == 1
          and page.company_table.item(0, 0).text() == "公司B")
    check("上月無合併提示", not page.merge_hint.text())
    page.set_period("全部")
    check("全部件數 = 4", page.cards["month"].text() == "4")
    check("全部期間標題", "全部期間" in page.card_frames["box"]._cap.text())
    check("全部箱數 = 2+0+1+5 = 8", page.cards["box"].text() == "8",
          f"→ {page.cards['box'].text()}")
    page.set_period("今年")
    want_year = sum(1 for r in recs if r.date.year == T.year)
    check(f"今年件數 = {want_year}", page.cards["month"].text() == str(want_year))
    page.set_period("本季")
    qs = date(T.year, (T.month - 1) // 3 * 3 + 1, 1)
    want_q = sum(1 for r in recs if qs <= r.date.date() <= T)
    check(f"本季件數 = {want_q}", page.cards["month"].text() == str(want_q))

    print("--- 3) 自訂日期 ---")
    page.start_edit.setDate(QDate(old.year, old.month, 1))
    page.end_edit.setDate(QDate(old.year, old.month, 28))
    page.apply_custom()
    check("自訂期間件數 = 1", page.cards["month"].text() == "1")
    check("自訂期間數量 = 7", page.cards["qty"].toolTip() == "7",
          f"→ {page.cards['qty'].text()}")
    check("自訂按鈕已選", page.btn_custom.isChecked())
    check("已寫入暫存設定檔", os.path.exists(sp))

    print("--- 4) 重開頁面沿用上次期間 ---")
    ctx2 = AppContext(SettingsManager(sp))
    ctx2.current_records = recs
    page2 = StatisticsPage(ctx2)
    page2.refresh_data()
    check("重開後期間 = 自訂", page2.period_key == "自訂")
    check("重開後件數 = 1", page2.cards["month"].text() == "1")
    check("重開後日期欄沿用",
          page2.start_edit.date().toPython() == date(old.year, old.month, 1))
    page2.set_period("上月")
    page3 = StatisticsPage(AppContext(SettingsManager(sp)))
    check("重開後期間 = 上月", page3.period_key == "上月")

    print("--- 5) 舊設定檔缺鍵／格式錯 → 本月 ---")
    sp2 = os.path.join(tmp, "old.json")
    with open(sp2, "w", encoding="utf-8") as f:
        f.write('{"theme": "light"}')
    check("缺鍵 → 本月", StatisticsPage(AppContext(SettingsManager(sp2))).period_key == "本月")
    with open(sp2, "w", encoding="utf-8") as f:
        f.write('{"stats_period": {"key": "自訂", "start": "壞", "end": ""}}')
    check("自訂但日期壞 → 本月",
          StatisticsPage(AppContext(SettingsManager(sp2))).period_key == "本月")

    print("--- 6) 空資料 ---")
    ctx.current_records = []
    page.refresh_data()
    check("空資料件數 = 0", page.cards["month"].text() == "0")
    check("空資料不顯示附註", page.card_frames["box"]._sub.text() == "")

    print()
    if fails:
        print(f"FAILED {len(fails)}: {fails}")
        return 1
    print("STATS PERIOD CHECK OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
