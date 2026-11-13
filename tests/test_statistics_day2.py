"""統計改善第 2 天：上一期比較、月趨勢、客戶/公司彙總、報告類型、運送方式(假資料)。"""
import os
import sys
from datetime import date, datetime

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from src.models.oqc_record import OQCRecord  # noqa: E402
from src.services.statistics_service import (  # noqa: E402
    StatisticsService, compare_values, format_change, previous_period,
    resolve_period, shift_months)

TODAY = date(2026, 11, 13)


def rec(d, cust="客戶A", ship="出口", qty=100, box=1, merged="",
        transport="AIR", report="電子", company="公司A"):
    return OQCRecord(month=d.month, date=datetime(d.year, d.month, d.day),
                     customer=cust, company=company,
                     document_number=f"SCO-{id(object())}",
                     shipment_type=ship, report_type=report, quantity=qty,
                     box_count=box, merged_box=merged, transport=transport)


def svc(recs, key="本月", today=TODAY, cs=None, ce=None):
    s = StatisticsService(recs, today=today)
    s.set_period(*resolve_period(key, today, cs, ce))
    return s


# ---------------------------------------------------------------------- #
# 上一期
# ---------------------------------------------------------------------- #
def test_shift_months_clips_month_end():
    assert shift_months(date(2026, 3, 31), -1) == date(2026, 2, 28)
    assert shift_months(date(2026, 1, 15), -1) == date(2025, 12, 15)
    assert shift_months(date(2024, 2, 29), -12) == date(2023, 2, 28)


def test_previous_period_rules():
    # 本月 → 上月同期
    assert previous_period("本月", *resolve_period("本月", TODAY)) == \
        (date(2026, 10, 1), date(2026, 10, 13))
    # 本月(跨年) → 去年 12 月同期
    jan = date(2026, 1, 20)
    assert previous_period("本月", *resolve_period("本月", jan)) == \
        (date(2025, 12, 1), date(2025, 12, 20))
    # 本月 3/31 → 2/1～2/28
    assert previous_period("本月", *resolve_period("本月", date(2026, 3, 31))) == \
        (date(2026, 2, 1), date(2026, 2, 28))
    # 上月(整月，跨年) → 再上一個月整月
    assert previous_period("上月", *resolve_period("上月", jan)) == \
        (date(2025, 11, 1), date(2025, 11, 30))
    # 本季 → 上季同期
    assert previous_period("本季", *resolve_period("本季", TODAY)) == \
        (date(2026, 7, 1), date(2026, 8, 13))
    # 今年 → 去年同期(含閏日)
    assert previous_period("今年", *resolve_period("今年", TODAY)) == \
        (date(2025, 1, 1), date(2025, 11, 13))
    assert previous_period("今年", *resolve_period("今年", date(2024, 2, 29))) == \
        (date(2023, 1, 1), date(2023, 2, 28))
    # 自訂：等長、緊接在前(跨年)
    assert previous_period("自訂", date(2026, 1, 1), date(2026, 1, 10)) == \
        (date(2025, 12, 22), date(2025, 12, 31))
    # 全部：不比較
    assert previous_period("全部", None, None) == (None, None)


def test_compare_values_and_zero_previous():
    c = compare_values(5, 4)
    assert c == {"cur": 5, "prev": 4, "diff": 1, "pct": 25.0}
    assert format_change(c) == "+1（+25.0%）"
    z = compare_values(3, 0)
    assert z["pct"] is None and format_change(z) == "+3（—）"
    assert format_change(compare_values(0, 0)) == "+0（—）"
    assert format_change(compare_values(1, 4)) == "-3（-75.0%）"


def test_compare_previous_cross_year():
    recs = [rec(date(2026, 1, 5), qty=10, box=2),
            rec(date(2026, 1, 6), qty=10, box=2),
            rec(date(2025, 12, 3), qty=40, box=1),
            rec(date(2025, 12, 25), qty=99, box=9)]     # 上月同期之外
    today = date(2026, 1, 10)
    s = svc(recs, "本月", today)
    cmp = s.compare_previous(*previous_period("本月", s.period_start, s.period_end))
    assert cmp["count"] == {"cur": 2, "prev": 1, "diff": 1, "pct": 100.0}
    assert cmp["box"]["cur"] == 4 and cmp["box"]["prev"] == 1
    assert cmp["qty"]["diff"] == -20 and cmp["qty"]["pct"] == -50.0


def test_compare_previous_zero_and_all():
    s = svc([rec(date(2026, 11, 2))])
    cmp = s.compare_previous(*previous_period("本月", s.period_start, s.period_end))
    assert cmp["count"]["prev"] == 0 and cmp["count"]["pct"] is None
    s_all = svc([rec(date(2026, 11, 2))], "全部")
    assert s_all.compare_previous(None, None) is None


def test_compare_box_uses_merged_dedup():
    d, p = date(2026, 11, 2), date(2026, 10, 2)
    recs = [rec(d, merged="M1", box=0), rec(d, merged="M1", box=0),
            rec(p, merged="M1", box=0), rec(p, box=3)]
    s = svc(recs)
    cmp = s.compare_previous(*previous_period("本月", s.period_start, s.period_end))
    assert cmp["box"]["cur"] == 1 and cmp["box"]["prev"] == 4


# ---------------------------------------------------------------------- #
# 月趨勢
# ---------------------------------------------------------------------- #
def test_trend_short_period_shows_last_12_months():
    recs = [rec(date(2025, 12, 1)), rec(date(2025, 11, 30)),
            rec(date(2026, 11, 2), ship="國內", qty=5, box=2)]
    s = svc(recs, "本月")
    months, in_period = s.trend_months()
    assert not in_period and len(months) == 12
    assert months[0] == (2025, 12) and months[-1] == (2026, 11)
    rows = s.month_trend()
    assert rows[0] == ("2025/12", 1, 1, 0, 1, 100)
    assert rows[-1] == ("2026/11", 1, 0, 1, 2, 5)
    assert sum(r[1] for r in rows) == 2          # 2025/11 不在最近 12 個月


def test_trend_covers_each_month_of_period_clipped():
    recs = [rec(date(2026, 8, 31)), rec(date(2026, 9, 1)),
            rec(date(2026, 10, 15)), rec(date(2026, 11, 14))]
    s = svc(recs, "自訂", cs=date(2026, 9, 1), ce=date(2026, 11, 13))
    months, in_period = s.trend_months()
    assert in_period and months == [(2026, 9), (2026, 10), (2026, 11)]
    rows = s.month_trend()
    assert [r[1] for r in rows] == [1, 1, 0]     # 11/14 在期間外


def test_trend_cross_year_and_two_month_minimum():
    recs = [rec(date(2025, 12, 31)), rec(date(2026, 1, 1))]
    s = svc(recs, "自訂", cs=date(2025, 12, 15), ce=date(2026, 1, 15))
    months, in_period = s.trend_months()
    assert in_period and months == [(2025, 12), (2026, 1)]
    # 「上月」只有 1 個月 → 最近 12 個月
    assert svc(recs, "上月").trend_months()[1] is False


def test_trend_all_period_uses_data_range_and_ignores_bad_years():
    recs = [rec(date(2026, 2, 3)), rec(date(2026, 4, 1)),
            rec(date(2027, 9, 23))]                  # 年份異常：不延伸範圍
    s = svc(recs, "全部")
    months, in_period = s.trend_months()
    assert in_period and months == [(2026, 2), (2026, 3), (2026, 4)]
    assert [r[1] for r in s.month_trend()] == [1, 0, 1]


# ---------------------------------------------------------------------- #
# 客戶 / 公司彙總
# ---------------------------------------------------------------------- #
def test_customer_summary_columns_and_order():
    d = date(2026, 11, 2)
    recs = [rec(d, cust="客戶B", qty=10, box=2),
            rec(d, cust="客戶Ｂ", ship="國內", transport="", qty=20, box=0,
                merged="X"),
            rec(d, cust="客戶A", qty=5, box=4),
            rec(d, cust="", qty=1)]                          # 名稱空白不列
    s = svc(recs)
    rows = s.customer_summary()
    assert rows == [("客戶B", 2, 1, 1, 3, 30), ("客戶A", 1, 1, 0, 4, 5)]
    assert s.customer_summary(top=1) == rows[:1]


def test_customer_summary_top12_and_all():
    d = date(2026, 11, 2)
    recs = [rec(d, cust=f"客戶{i:02d}") for i in range(15) for _ in range(i + 1)]
    s = svc(recs)
    top = s.customer_summary(top=12)
    assert len(top) == 12 and len(s.customer_summary()) == 15
    assert top[0][0] == "客戶14" and top[0][1] == 15
    assert [r[1] for r in top] == sorted((r[1] for r in top), reverse=True)


def test_company_summary_box_dedup():
    d = date(2026, 11, 2)
    recs = [rec(d, company="公司A", merged="M", box=0),
            rec(d, company="公司A", merged="M", box=0),
            rec(d, company="公司B", box=3, qty=7)]
    rows = svc(recs).company_summary()
    assert rows == [("公司A", 2, 2, 0, 1, 200), ("公司B", 1, 1, 0, 3, 7)]


# ---------------------------------------------------------------------- #
# 報告類型、運送方式
# ---------------------------------------------------------------------- #
def test_report_type_four_items():
    d = date(2026, 11, 2)
    recs = [rec(d, report="紙本"), rec(d, report="電子"), rec(d, report="電子"),
            rec(d, report="紙本＋電子"), rec(d, report="紙本+電子"),
            rec(d, report=""), rec(d, report="其他文字"),
            rec(date(2026, 10, 1), report="紙本")]          # 期間外
    rp = svc(recs).report_type_counts()
    assert rp == {"紙本": 1, "電子": 2, "紙本＋電子": 2, "未填": 2}
    assert sum(rp.values()) == 7


def test_transport_air_boat_box_dedup_and_missing():
    d = date(2026, 11, 2)
    recs = [rec(d, transport="AIR", merged="A1", box=0),
            rec(d, transport="air", merged="a1", box=0),     # 同客戶同日同代號 → 1 箱
            rec(d, transport="AIR", box=4),
            rec(d, transport="BOAT", box=2),
            rec(d, transport="BOAT", box=3, cust="客戶B"),
            rec(d, transport=""),                             # 出口未填
            rec(d, ship="國內", transport=""),                # 國內不計
            rec(date(2026, 10, 2), transport="AIR", box=9)]   # 期間外
    tr = svc(recs).transport_summary()
    assert tr["AIR"] == {"count": 3, "box": 5}
    assert tr["BOAT"] == {"count": 2, "box": 5}
    assert tr["未填"] == 1
