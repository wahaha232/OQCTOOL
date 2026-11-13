"""統計改善第 3 天：匯出統計 Excel(假資料、暫存資料夾，不碰正式檔)。"""
import os
import sys
from datetime import date, datetime

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from src.models.oqc_record import OQCRecord  # noqa: E402
from src.services import statistics_exporter as sx  # noqa: E402
from src.services.statistics_service import (  # noqa: E402
    StatisticsService, previous_period, resolve_period)
from src.utils import helpers  # noqa: E402

TODAY = date(2026, 11, 13)


def rec(d, cust="客戶A", ship="出口", qty=100, box=1, merged="",
        transport="AIR", report="電子", company="公司A"):
    return OQCRecord(month=d.month, date=datetime(d.year, d.month, d.day),
                     customer=cust, company=company,
                     document_number=f"SCO-{id(object())}",
                     shipment_type=ship, report_type=report, quantity=qty,
                     box_count=box, merged_box=merged, transport=transport)


def sample():
    d, p = date(2026, 11, 5), date(2026, 10, 3)
    return [
        rec(d, "客戶A", qty=1200, box=2),
        rec(d, "客戶Ａ ", qty=300, box=1, report="紙本"),          # 全形＋空白 → 併入客戶A
        rec(d, "客戶a", qty=0, box=0, transport=""),               # 小寫 → 併入；未填數量/箱數/運送
        rec(d, "客戶B", ship="國內", qty=500, box=0, merged="M1",
            transport="", report="紙本+電子", company="公司B"),
        rec(d, "客戶B", ship="國內", qty=500, box=0, merged="M1",
            transport="", report="", company="公司B"),            # 併箱：與上一筆只算 1 箱
        rec(d, "客戶C", ship="", qty=10, box=1, transport="BOAT"),  # 未填出口/國內
        rec(p, "客戶A", qty=100, box=3),                          # 上一期
        rec(date(2027, 11, 1), "客戶D"),                          # 年份異常
    ]


def snap_for(recs, key="本月", today=TODAY):
    s = StatisticsService(recs, today=today)
    start, end = resolve_period(key, today)
    s.set_period(start, end)
    ps, pe = previous_period(key, start, end)
    return s, sx.build_snapshot(s, key, ps, pe)


def test_snapshot_matches_service():
    s, snap = snap_for(sample())
    assert snap.count == s.period_count() == 6
    assert snap.box == helpers.effective_box_count(s.records) == 2 + 1 + 0 + 1 + 1
    assert snap.quantity == 1200 + 300 + 0 + 500 + 500 + 10
    assert snap.compare["count"]["prev"] == 1
    assert snap.date_anomalies == 1
    assert snap.customers == s.customer_summary(top=None)
    assert snap.customer_variants == {"客戶A": ["客戶A", "客戶Ａ", "客戶a"]}


def test_default_filename():
    _s, snap = snap_for(sample())
    assert sx.default_filename(snap) == "OQC統計_20261101_20261113.xlsx"
    _s, snap = snap_for(sample(), key="全部")
    assert sx.default_filename(snap, today=TODAY) == "OQC統計_全部期間_20261113.xlsx"


def _rows(ws, start=2):
    return [tuple(c.value for c in r) for r in ws.iter_rows(min_row=start)]


def test_workbook_sheets_values_and_types(tmp_path):
    _s, snap = snap_for(sample())
    path = tmp_path / sx.default_filename(snap)
    sx.write_workbook(str(path), snap)
    wb = openpyxl.load_workbook(path)
    assert tuple(wb.sheetnames) == sx.SHEET_NAMES

    ov = wb["總覽"]
    head = next(r for r in range(1, ov.max_row + 1)
                if ov.cell(r, 1).value == "項目")
    assert ov.freeze_panes == f"A{head + 1}"
    items = {ov.cell(r, 1).value: [ov.cell(r, c).value for c in range(2, 7)]
             for r in range(head + 1, ov.max_row + 1)}
    assert items["件數"][:3] == [6, 1, 5]
    assert isinstance(items["件數"][0], int)
    assert items["件數"][3] == pytest.approx(5.0)          # +500%
    assert ov.cell(head + 1, 5).number_format == sx.PERCENT_FORMAT
    assert items["箱數合計"][0] == snap.box
    assert items["數量合計"][0] == snap.quantity
    assert items["出口件數"][0] == 3 and items["國內件數"][0] == 2
    assert items["未填出口/國內(筆)"][0] == 1
    assert items["未填數量(筆)"][0] == 1
    assert items["未填箱數(筆)"][0] == 1
    assert items["出口未填運送方式(筆)"][0] == 1
    assert items["日期年份異常(筆)"][0] == 1
    assert "2026/11/01～2026/11/13" in ov["B1"].value

    cu = wb["客戶"]
    assert cu.freeze_panes == "A2"
    assert [c.value for c in cu[1]] == ["客戶名稱", "件數", "出口", "國內",
                                        "箱數", "數量", "合併的寫法"]
    rows = _rows(cu)
    assert [r[:6] for r in rows] == [tuple(x) for x in snap.customers]
    a = next(r for r in rows if r[0] == "客戶A")
    assert a[1:6] == (3, 3, 0, 3, 1500)
    assert a[6] == "客戶A、客戶Ａ、客戶a"
    assert next(r for r in rows if r[0] == "客戶B")[6] is None
    assert all(isinstance(v, int) for r in rows for v in r[1:6])

    assert [r for r in _rows(wb["公司別"])] == [tuple(x) for x in snap.companies]
    assert _rows(wb["月趨勢"]) == [tuple(x) for x in snap.trend]
    rp = dict(_rows(wb["報告類型"]))
    assert rp == {"紙本": 1, "電子": 3, "紙本＋電子": 1, "未填": 1, "合計": 6}
    tr = _rows(wb["運送方式"])
    assert tr[0] == ("AIR", 2, 3) and tr[1] == ("BOAT", 0, 0)   # 客戶C 未填出口/國內，不計
    assert tr[2] == ("未填運送方式", 1, None)
    for ws in wb.worksheets:                               # 欄寬有設定
        assert ws.column_dimensions["A"].width >= 8


def test_empty_period_exports(tmp_path):
    for recs in ([], sample()):
        s = StatisticsService(recs, today=TODAY)
        s.set_period(date(2020, 1, 1), date(2020, 1, 31))   # 沒有資料
        snap = sx.build_snapshot(s, "自訂", *previous_period(
            "自訂", date(2020, 1, 1), date(2020, 1, 31)))
        path = tmp_path / f"empty_{len(recs)}.xlsx"
        sx.write_workbook(str(path), snap)
        wb = openpyxl.load_workbook(path)
        assert tuple(wb.sheetnames) == sx.SHEET_NAMES
        assert wb["客戶"].max_row == 1 and wb["公司別"].max_row == 1
        assert dict(_rows(wb["報告類型"]))["合計"] == 0


def test_all_period_without_compare(tmp_path):
    _s, snap = snap_for(sample(), key="全部")
    assert snap.compare is None and snap.prev_text == ""
    path = tmp_path / "all.xlsx"
    sx.write_workbook(str(path), snap)
    ov = openpyxl.load_workbook(path)["總覽"]
    assert ov["B2"].value == "全部期間不做上一期比較"


def test_export_does_not_touch_records(tmp_path):
    recs = sample()
    before = [vars(r).copy() for r in recs]
    _s, snap = snap_for(recs)
    sx.write_workbook(str(tmp_path / "x.xlsx"), snap)
    assert [vars(r) for r in recs] == before
    assert not [p for p in os.listdir(tmp_path) if p.endswith(".exporting")]
