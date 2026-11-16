"""統計頁圖表(v1.11.0)的測試。樣本皆為假資料。"""
import os

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication  # noqa: E402

from src.ui import theme  # noqa: E402
from src.ui.widgets import charts  # noqa: E402


@pytest.fixture(scope="module")
def app():
    return QApplication.instance() or QApplication([])


def test_nice_max_and_formats():
    assert charts.nice_max(0) == (1.0, 1.0)
    assert charts.nice_max(296) == (300.0, 100.0)
    assert charts.nice_max(7) == (8.0, 2.0)
    assert charts.fmt_value(1234, "count") == "1,234"
    assert charts.fmt_value(83_233_240, "qty") == "83.2KK"
    assert charts.fmt_value(1500, "qty") == "1.5K"
    assert charts.fmt_value(2000, "qty") == "2K"
    assert charts.fmt_value(999, "qty") == "999"
    assert charts.fmt_full(83_233_240) == "83,233,240"


def _painted(widget) -> int:
    """畫出來的圖與純背景不同的像素數(確認真的有畫東西)。"""
    img = widget.grab().toImage()
    bg = img.pixelColor(img.width() // 2, 5)
    return sum(1 for x in range(0, img.width(), 4) for y in range(0, img.height(), 4)
               if img.pixelColor(x, y) != bg)


@pytest.mark.parametrize("dark", [False, True])
def test_charts_render_data_and_empty(app, dark):
    theme.apply_theme(app, dark)
    try:
        bar = charts.StackedBarChart("月趨勢")
        bar.resize(600, 280)
        bar.set_data(["2026/10", "2026/11"],
                     [("出口", "export", [3, 5]), ("國內", "domestic", [2, 0])])
        assert bar.totals() == [5, 5]
        assert _painted(bar) > 50
        assert len(bar._hit) == 2 and "出口：3" in bar._hit[0][1]

        hbar = charts.HBarChart("客戶")
        hbar.resize(600, 300)
        hbar.set_data(["客戶A", "很長很長很長很長很長很長的客戶名稱B"],
                      [("數量", "single", [1_500_000, 20])], "qty")
        assert _painted(hbar) > 50
        assert "1,500,000" in hbar._hit[0][1]               # 提示顯示完整數字

        donut = charts.DonutChart("出口／國內")
        donut.resize(360, 230)
        donut.set_data([("出口", 3, "export"), ("國內", 1, "domestic"), ("未填", 0, "none")])
        assert _painted(donut) > 50
        assert any("75.0%" in tip for _r, tip in donut._hit)

        empty = charts.StackedBarChart("空")
        empty.resize(400, 240)
        empty.set_data([], [])
        empty.grab()                                         # 沒資料也不出錯
        assert empty._hit == []
    finally:
        theme.apply_theme(app, False)


def test_chart_series_from_stat_rows():
    from src.ui.statistics_page import StatisticsPage
    rows = [("2026/10", 6, 3, 2, 4, 1200), ("2026/11", 2, 1, 1, 2, 30)]
    s = StatisticsPage._chart_series(rows, "count")
    assert [n for n, _k, _v in s] == ["出口", "國內", "未填出貨別"]   # 6-3-2=1 筆未填
    assert s[2][2] == [1, 0]
    assert StatisticsPage._chart_series(rows, "box") == [("箱數", "single", [4, 2])]
    assert StatisticsPage._chart_series(rows, "qty") == [("數量", "single", [1200, 30])]


def test_statistics_page_chart_tab_matches_snapshot(app, tmp_path):
    from datetime import datetime
    from src.models.oqc_record import OQCRecord
    from src.services import sqlite_repository as sq
    from src.ui.app_context import AppContext
    from src.ui.statistics_page import StatisticsPage
    from src.utils.settings_manager import SettingsManager
    db = str(tmp_path / "t.db")
    sq.create_database(db)
    repo = sq.SqliteRecordRepository(db)
    today = datetime.now()
    for i, (cust, ship) in enumerate([("客戶A", "出口"), ("客戶A", "國內"),
                                      ("客戶B", "出口"), ("客戶C", "")]):
        repo.add_record(OQCRecord(date=today, month=today.month, customer=cust,
                                  company="力禾", document_number=f"SCO-{i}",
                                  shipment_type=ship, report_type="電子",
                                  transport="AIR" if ship == "出口" else "",
                                  quantity=100 * (i + 1), box_count=1))
    s = SettingsManager(str(tmp_path / "s.json"))
    s.set("db_file", db)
    ctx = AppContext(s)
    ctx.reload()
    page = StatisticsPage(ctx)
    page.set_period("本月")
    page.refresh_data()
    assert page.tabs.tabText(1) == "圖表"
    snap = page.last_snapshot
    ship = {n: v for n, v, _k in page.chart_ship.items}
    assert (ship["出口"], ship["國內"], ship["未填"]) == (2, 1, 1)
    assert sum(page.chart_trend.totals()) == snap.count == 4
    assert page.chart_customers.labels[0] == "客戶A"
    page.chart_metric.setCurrentIndex(2)                       # 數量
    assert page.chart_customers.labels[0] == "客戶C"           # 400 最多
    assert sum(page.chart_trend.totals()) == snap.quantity
