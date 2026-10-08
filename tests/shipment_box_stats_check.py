"""統計分析：出貨別「件數 vs 箱數」卡片驗證。

背景：
    使用者反映「客戶統計的『件數』是不是就是箱數？」——答案是**不是**。
    「件數」= 登打筆數(1 筆 = 1 件)；「箱數」= Excel 箱數欄位加總。
    本測試用「筆數與箱數刻意不相等」的資料證明兩者確實分開計算，
    並確認新增的「出口箱數／國內箱數」卡片有正確顯示。

執行： QT_QPA_PLATFORM=offscreen python tests/shipment_box_stats_check.py
"""
import os
import sys
import tempfile
from datetime import date, datetime

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication   # noqa: E402

from src.models.oqc_record import OQCRecord  # noqa: E402
from src.services.statistics_service import StatisticsService  # noqa: E402
from src.ui.app_context import AppContext    # noqa: E402
from src.ui.statistics_page import StatisticsPage  # noqa: E402
from src.utils.settings_manager import SettingsManager  # noqa: E402

fails = []
TODAY = date.today()


def check(label, cond, extra=""):
    print(f"  [{'OK ' if cond else 'FAIL'}] {label} {extra}")
    if not cond:
        fails.append(label)


def mk(ship, qty, box, cust):
    """建立一筆「本月」的測試紀錄(同月份確保會被本月統計涵蓋)。"""
    return OQCRecord(month=TODAY.month,
                     date=datetime(TODAY.year, TODAY.month, 15),
                     customer=cust, company="力禾",
                     document_number=f"SCO-{cust}-{box}",
                     shipment_type=ship, report_type="電子",
                     quantity=qty, box_count=box)


def main():
    app = QApplication.instance() or QApplication([])

    # 3 筆出口(箱數 5+3+2=10) + 2 筆國內(箱數 4+1=5)
    # 筆數：出口 3 / 國內 2  ；箱數：出口 10 / 國內 5  → 刻意不相等
    recs = [
        mk("出口", 1000, 5, "甲"),
        mk("出口", 2000, 3, "甲"),
        mk("出口", 3000, 2, "乙"),
        mk("國內", 400, 4, "丙"),
        mk("國內", 600, 1, "丙"),
    ]

    print("\n--- 1) Service：件數(筆數)與箱數必須是不同來源 ---")
    s = StatisticsService(recs, today=TODAY)
    sh = s.shipment_stats()
    bx = s.box_count_by_shipment()
    check("出口件數 = 3", sh["出口"] == 3, f"→ {sh['出口']}")
    check("國內件數 = 2", sh["國內"] == 2, f"→ {sh['國內']}")
    check("出口箱數 = 10", bx["出口"] == 10, f"→ {bx['出口']}")
    check("國內箱數 = 5", bx["國內"] == 5, f"→ {bx['國內']}")
    check("件數 != 箱數(語意確實不同)", sh["出口"] != bx["出口"],
          f"件數 {sh['出口']} vs 箱數 {bx['出口']}")
    check("箱數合計 = 件數以外欄位加總(10+5=15) = total_box_count()",
          bx["出口"] + bx["國內"] == s.total_box_count(),
          f"→ {bx['出口'] + bx['國內']} vs {s.total_box_count()}")

    print("\n--- 2) 客戶統計『件數』= 登打筆數(不是箱數) ---")
    cust = dict(s.customer_stats(top=12))
    check("客戶甲件數 = 2(筆)", cust.get("甲") == 2, f"→ {cust.get('甲')}")
    check("客戶丙件數 = 2(筆)", cust.get("丙") == 2, f"→ {cust.get('丙')}")
    check("客戶甲的件數 != 甲的箱數(5+3=8)",
          cust.get("甲") != 8, f"件數 {cust.get('甲')} vs 箱數 8")

    print("\n--- 3) 數量加總(對稱 API)：quantity_by_shipment ---")
    qx = s.quantity_by_shipment()
    check("出口數量 = 6000", qx["出口"] == 6000, f"→ {qx['出口']}")
    check("國內數量 = 1000", qx["國內"] == 1000, f"→ {qx['國內']}")

    print("\n--- 3b) 本月箱數(month_year 參數) vs 全部箱數 ---")
    check("本月出口箱數 = 10", s.this_month_box_export() == 10,
          f"→ {s.this_month_box_export()}")
    check("本月國內箱數 = 5", s.this_month_box_domestic() == 5,
          f"→ {s.this_month_box_domestic()}")
    check("本月出口件數 = 3", s.this_month_export() == 3,
          f"→ {s.this_month_export()}")
    check("本月國內件數 = 2", s.this_month_domestic() == 2,
          f"→ {s.this_month_domestic()}")
    # 混入一筆「上個月」的紀錄，證明本月與全部會分開
    prev = datetime(TODAY.year - 1, 12, 20)
    old = OQCRecord(month=12, date=prev, customer="戊", company="力禾",
                    document_number="SCO-戊-99", shipment_type="出口",
                    report_type="電子", quantity=999, box_count=99)
    s3 = StatisticsService(recs + [old], today=TODAY)
    check("加入去年 12 月紀錄後：本月出口箱數仍為 10",
          s3.this_month_box_export() == 10,
          f"→ {s3.this_month_box_export()}")
    check("加入去年 12 月紀錄後：全部出口箱數 = 109",
          s3.box_count_by_shipment()["出口"] == 109,
          f"→ {s3.box_count_by_shipment()['出口']}")
    check("本月箱數 <= 全部箱數(本月為全部的子集合)",
          s3.this_month_box_export() <= s3.box_count_by_shipment()["出口"],
          f"→ {s3.this_month_box_export()} <= {s3.box_count_by_shipment()['出口']}")

    print("\n--- 4) UI：卡片齊備且數字正確 ---")
    ctx = AppContext(SettingsManager(
        os.path.join(tempfile.mkdtemp(prefix="oqctool_ship_"), "settings.json")))
    ctx.current_records = recs
    stats = StatisticsPage(ctx)
    stats.refresh_data()
    app.processEvents()

    for key in ("exp_all", "dom_all", "exp_box", "dom_box", "both"):
        check(f"卡片 {key} 存在", key in stats.cards, f"→ {key}")
    check("共 11 張卡片", len(stats.cards) == 11, f"→ {len(stats.cards)}")
    check("出口件數卡 = 3", stats.cards["exp_all"].text() == "3",
          f"→ {stats.cards['exp_all'].text()}")
    check("國內件數卡 = 2", stats.cards["dom_all"].text() == "2",
          f"→ {stats.cards['dom_all'].text()}")
    check("出口箱數卡 = 10", stats.cards["exp_box"].text() == "10",
          f"→ {stats.cards['exp_box'].text()}")
    check("國內箱數卡 = 5", stats.cards["dom_box"].text() == "5",
          f"→ {stats.cards['dom_box'].text()}")
    check("出口箱數卡 = 10(本月)", stats.cards["exp_box"].text() == "10",
          f"→ {stats.cards['exp_box'].text()}")
    check("國內箱數卡 = 5(本月)", stats.cards["dom_box"].text() == "5",
          f"→ {stats.cards['dom_box'].text()}")
    check("出口箱數卡附註露出「全部」",
          "全部" in stats.card_frames["exp_box"]._sub.text(),
          f"→ {stats.card_frames['exp_box']._sub.text()!r}")
    check("國內箱數卡附註露出「全部」",
          "全部" in stats.card_frames["dom_box"]._sub.text(),
          f"→ {stats.card_frames['dom_box']._sub.text()!r}")
    check("出口箱數卡附註「全部 10」",
          stats.card_frames["exp_box"]._sub.text() == "全部 10",
          f"→ {stats.card_frames['exp_box']._sub.text()!r}")
    check("國內箱數卡附註「全部 5」",
          stats.card_frames["dom_box"]._sub.text() == "全部 5",
          f"→ {stats.card_frames['dom_box']._sub.text()!r}")
    check("出口箱數卡 tooltip 同時含本月與全部",
          "本月" in stats.cards["exp_box"].toolTip()
          and "全部" in stats.cards["exp_box"].toolTip(),
          f"→ {stats.cards['exp_box'].toolTip()!r}")
    check("國內箱數卡 tooltip 同時含本月與全部",
          "本月" in stats.cards["dom_box"].toolTip()
          and "全部" in stats.cards["dom_box"].toolTip(),
          f"→ {stats.cards['dom_box'].toolTip()!r}")
    check("紙本＋電子卡仍保留且可運作(此批皆為電子 → 0)",
          stats.cards["both"].text() == "0",
          f"→ {stats.cards['both'].text()}")

    print("\n--- 5) 空資料時不應拋錯且歸零 ---")
    ctx.current_records = []
    stats.refresh_data()
    app.processEvents()
    check("空資料：出口箱數 = 0", stats.cards["exp_box"].text() == "0")
    check("空資料：國內箱數 = 0", stats.cards["dom_box"].text() == "0")
    check("空資料：附註(GUI 子元素)已設定",
          stats.card_frames["exp_box"]._sub.text() == "",
          f"→ {stats.card_frames['exp_box']._sub.text()!r}")

    print("\n--- 6) 箱數為 0(未填)不影響加總 ---")
    s2 = StatisticsService([mk("出口", 100, 0, "丁"), mk("出口", 200, 7, "丁")],
                           today=TODAY)
    check("未填箱數視為 0", s2.box_count_by_shipment()["出口"] == 7,
          f"→ {s2.box_count_by_shipment()['出口']}")

    print()
    if fails:
        print(f"FAILED {len(fails)}: {fails}")
        return 1
    print("SHIPMENT BOX STATS CHECK OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
