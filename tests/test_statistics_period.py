"""統計改善第 1 天：統計期間、完整度、客戶名稱歸併(全部假資料)。"""
import os
import sys
from datetime import date, datetime

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from src.models.oqc_record import OQCRecord  # noqa: E402
from src.services.sqlite_repository import SqliteRecordRepository  # noqa: E402
from src.services.statistics_service import (  # noqa: E402
    StatisticsService, build_customer_aliases, customer_group_key,
    format_period, resolve_period)


def rec(d, cust="客戶A", ship="出口", qty=100, box=1, merged="",
        transport="AIR", report="電子", company="公司A", doc=None):
    return OQCRecord(month=d.month if d else 0,
                     date=datetime(d.year, d.month, d.day) if d else None,
                     customer=cust, company=company,
                     document_number=doc or f"SCO-{id(object())}",
                     shipment_type=ship, report_type=report, quantity=qty,
                     box_count=box, merged_box=merged, transport=transport)


# ---------------------------------------------------------------------- #
# 期間解析
# ---------------------------------------------------------------------- #
def test_resolve_this_month_starts_first_day_ends_today():
    assert resolve_period("本月", date(2026, 11, 13)) == (date(2026, 11, 1),
                                                         date(2026, 11, 13))
    # 月初當天：起訖同一天
    assert resolve_period("本月", date(2026, 11, 1)) == (date(2026, 11, 1),
                                                        date(2026, 11, 1))


def test_resolve_last_month_full_month_and_cross_year():
    assert resolve_period("上月", date(2026, 1, 10)) == (date(2025, 12, 1),
                                                        date(2025, 12, 31))
    assert resolve_period("上月", date(2026, 3, 31)) == (date(2026, 2, 1),
                                                        date(2026, 2, 28))
    assert resolve_period("上月", date(2024, 3, 5)) == (date(2024, 2, 1),
                                                       date(2024, 2, 29))


def test_resolve_quarter_and_year():
    assert resolve_period("本季", date(2026, 11, 13)) == (date(2026, 10, 1),
                                                         date(2026, 11, 13))
    assert resolve_period("本季", date(2026, 3, 31)) == (date(2026, 1, 1),
                                                        date(2026, 3, 31))
    assert resolve_period("本季", date(2026, 7, 1)) == (date(2026, 7, 1),
                                                       date(2026, 7, 1))
    assert resolve_period("今年", date(2026, 11, 13)) == (date(2026, 1, 1),
                                                         date(2026, 11, 13))
    assert resolve_period("全部", date(2026, 11, 13)) == (None, None)


def test_resolve_custom_swap_and_fallback():
    assert resolve_period("自訂", date(2026, 11, 13), date(2026, 5, 31),
                          date(2026, 5, 1)) == (date(2026, 5, 1),
                                                date(2026, 5, 31))
    # 缺日期 → 視為本月；未知選項 → 本月
    assert resolve_period("自訂", date(2026, 11, 13)) == (date(2026, 11, 1),
                                                         date(2026, 11, 13))
    assert resolve_period("亂填", date(2026, 11, 13))[0] == date(2026, 11, 1)


def test_format_period():
    assert format_period(date(2026, 11, 1), date(2026, 11, 16)) == \
        "2026/11/01～2026/11/16"
    assert format_period(None, None) == "全部期間"


# ---------------------------------------------------------------------- #
# 期間篩選
# ---------------------------------------------------------------------- #
def test_period_boundaries_inclusive_and_outside_excluded():
    recs = [rec(date(2026, 10, 31)), rec(date(2026, 11, 1)),
            rec(date(2026, 11, 30)), rec(date(2026, 12, 1)), rec(None)]
    s = StatisticsService(recs, today=date(2026, 11, 13))
    s.set_period(date(2026, 11, 1), date(2026, 11, 30))
    assert s.period_count() == 2
    assert s.shipment_stats()["出口"] == 2
    assert s.total_quantity() == 200
    # 全部期間：含無日期紀錄
    s.set_period(None, None)
    assert s.period_count() == 5


def test_cross_year_period():
    recs = [rec(date(2025, 12, 31)), rec(date(2026, 1, 1)),
            rec(date(2026, 1, 31)), rec(date(2026, 2, 1))]
    s = StatisticsService(recs, today=date(2026, 2, 5))
    s.set_period(*resolve_period("上月", date(2026, 2, 5)))
    assert s.period_count() == 2
    s.set_period(*resolve_period("上月", date(2026, 1, 5)))
    assert s.period_count() == 1


def test_quarter_period_excludes_previous_quarter():
    recs = [rec(date(2026, 9, 30)), rec(date(2026, 10, 1)),
            rec(date(2026, 11, 13)), rec(date(2026, 11, 14))]
    s = StatisticsService(recs, today=date(2026, 11, 13))
    s.set_period(*resolve_period("本季", s.today))
    assert s.period_count() == 2


def test_all_tables_follow_period():
    recs = [rec(date(2026, 11, 2), cust="客戶A", company="公司A"),
            rec(date(2026, 10, 2), cust="客戶B", company="公司B",
                ship="國內", transport="", report="紙本+電子")]
    s = StatisticsService(recs, today=date(2026, 11, 13))
    s.set_period(date(2026, 11, 1), date(2026, 11, 13))
    assert s.company_stats_by_shipment() == [("公司A", 1, 1, 0)]
    assert s.customer_stats_by_shipment(top=12) == [("客戶A", 1, 1, 0)]
    assert s.report_stats()["紙本＋電子"] == 0
    assert s.transport_counts() == {"AIR": 1, "BOAT": 0}
    assert s.box_count_by_shipment() == {"出口": 1, "國內": 0}
    s.set_period(None, None)
    assert s.report_stats()["紙本＋電子"] == 1


def test_this_month_compat_methods_unchanged_by_period():
    recs = [rec(date(2026, 11, 2)), rec(date(2026, 10, 2))]
    s = StatisticsService(recs, today=date(2026, 11, 13))
    s.set_period(date(2026, 10, 1), date(2026, 10, 31))
    assert s.this_month_records() == 1
    assert s.period_count() == 1
    assert s.this_month_box_export() == 1


def test_merged_box_dedup_within_period():
    d = date(2026, 11, 5)
    recs = [rec(d, merged="M1", box=0), rec(d, merged="m1", box=0),
            rec(d, box=3),
            # 期間外的同代號紀錄不列入
            rec(date(2026, 10, 30), merged="M1", box=0)]
    s = StatisticsService(recs, today=date(2026, 11, 13))
    s.set_period(date(2026, 11, 1), date(2026, 11, 13))
    assert s.total_box_count() == 1 + 3
    assert s.box_count_by_shipment()["出口"] == 4


def test_deleted_records_not_counted(tmp_path):
    path = str(tmp_path / "stats.db")
    repo = SqliteRecordRepository.create(path)
    d = date(2026, 11, 5)
    ids = [repo.add_record(rec(d, doc=f"SCO-D{i}"), allow_duplicate=True)
           for i in range(3)]
    repo.soft_delete_record(ids[0], "SCO-D0")
    s = StatisticsService(repo.list_records(), today=date(2026, 11, 13))
    s.set_period(*resolve_period("本月", s.today))
    assert s.period_count() == 2
    assert s.total_box_count() == 2


# ---------------------------------------------------------------------- #
# 資料完整度
# ---------------------------------------------------------------------- #
def test_completeness_counts():
    d = date(2026, 11, 5)
    recs = [rec(d, box=0, qty=0),                       # 箱數、數量未填
            rec(d, box=0, merged="M1"),                 # 併箱列：不算未填箱數
            rec(d, ship="", transport=""),              # 出口/國內未填
            rec(d, transport=""),                       # 出口未填運送方式
            rec(d, ship="國內", transport=""),          # 國內不需運送方式
            rec(date(2026, 10, 1), box=0, qty=0, ship="")]   # 期間外
    s = StatisticsService(recs, today=date(2026, 11, 13))
    s.set_period(date(2026, 11, 1), date(2026, 11, 13))
    assert s.completeness() == {"box": 1, "qty": 1, "ship": 1, "transport": 1}


def test_completeness_all_filled_is_zero():
    s = StatisticsService([rec(date(2026, 11, 5))], today=date(2026, 11, 13))
    s.set_period(date(2026, 11, 1), date(2026, 11, 13))
    assert not any(s.completeness().values())


# ---------------------------------------------------------------------- #
# 客戶名稱歸併
# ---------------------------------------------------------------------- #
def test_customer_group_key_normalization():
    k = customer_group_key("客戶A Co")
    assert customer_group_key("客戶Ａ　Ｃｏ") == k          # 全形
    assert customer_group_key("  客戶A   Co ") == k        # 頭尾、連續空白
    assert customer_group_key("客戶a CO") == k             # 大小寫
    assert customer_group_key("客戶B Co") != k
    assert customer_group_key("   ") == ""


def test_display_name_most_frequent_then_earliest():
    recs = [rec(date(2026, 11, 1), cust="客戶a"),
            rec(date(2026, 11, 2), cust="客戶A"),
            rec(date(2026, 11, 3), cust="客戶A"),
            rec(date(2026, 11, 4), cust="客戶Ａ")]
    al = build_customer_aliases(recs)
    info = al[customer_group_key("客戶A")]
    assert info["display"] == "客戶A"
    assert info["variants"] == ["客戶a", "客戶A", "客戶Ａ"]
    # 同次數 → 取最早出現
    tie = build_customer_aliases([rec(date(2026, 11, 1), cust="客戶b "),
                                  rec(date(2026, 11, 2), cust="客戶B")])
    assert tie[customer_group_key("客戶B")]["display"] == "客戶b"


def test_customer_stats_merged_and_hint_groups():
    recs = [rec(date(2026, 11, 1), cust="客戶A"),
            rec(date(2026, 11, 2), cust="客戶Ａ", ship="國內", transport=""),
            rec(date(2026, 11, 3), cust="客戶 A"),     # 中間空白不同 → 不同組
            rec(date(2026, 11, 3), cust="客戶C")]
    s = StatisticsService(recs, today=date(2026, 11, 13))
    s.set_period(date(2026, 11, 1), date(2026, 11, 13))
    rows = s.customer_stats_by_shipment(top=12)
    assert rows[0] == ("客戶A", 2, 1, 1)
    assert dict(s.customer_stats(top=12))["客戶A"] == 2
    groups = s.merged_customer_groups()
    assert groups == [("客戶A", ["客戶A", "客戶Ａ"])]
    # 資料本身不被修改
    assert recs[1].customer == "客戶Ａ"
