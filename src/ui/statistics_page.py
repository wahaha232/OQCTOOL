"""
統計分析頁
==========
依「統計期間」顯示 OQC 紀錄的件數、箱數、數量與各項明細；只讀，不寫回任何紀錄。

版面：
  - 頂端「統計期間」：快捷「本月／上月／本季／今年／全部」＋自訂起訖日期＋
    「匯出統計」按鈕；選擇記在設定 stats_period(只在使用者切換時存檔)。
  - 摘要卡：件數、出口件數、國內件數、數量合計、箱數合計；件數／箱數／數量附
    「與上一期相比」增減數與百分比(上一期為 0 顯示「—」；全部期間不比較)。
  - 分頁：總覽(出口/國內箱數、出口 AIR/BOAT/未填運送方式、報告類型四項)／
    客戶(前 12 名／全部，可排序)／公司(可排序)／月趨勢。
  - 卡片附註顯示資料完整度(另有 N 筆未填…)；客戶表下方提示已合併的名稱寫法；
    頁底提示日期年份異常的紀錄。

數字定義與期間規則(與 StatisticsService 一致，詳見該檔檔頭)：
  - 件數＝紀錄筆數；箱數＝箱數欄加總且同一天同(客戶名稱, 併箱代號)只算 1 箱；
    數量＝數量欄加總；已刪除的紀錄不列入。
  - 全頁卡片與表格都依同一期間(含頭含尾，以紀錄日期為準)計算，標題都標示期間。
  - 首頁區間統計在相同起訖日下，件數／出口／國內／箱數／數量與本頁一致
    (兩邊都用 helpers.record_date 篩選、helpers.effective_box_count 計箱數)。

畫面所有數字取自 statistics_exporter.build_snapshot 產生的同一份 snapshot；
「匯出統計」直接把這份 snapshot 寫成新的 Excel(不覆蓋資料庫或舊的正式 Excel)，
所以匯出內容與畫面完全一致。
"""
from __future__ import annotations

import os
from datetime import date

from PySide6.QtCore import QDate, Qt
from PySide6.QtWidgets import (QButtonGroup, QComboBox, QFileDialog, QFrame,
                               QGridLayout, QHBoxLayout, QLabel, QMessageBox,
                               QPushButton, QScrollArea, QTableWidget,
                               QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget)

from src.ui import icons
from src.services import statistics_exporter
from src.services.statistics_exporter import build_snapshot
from src.services.statistics_service import (DEFAULT_PERIOD, PERIOD_CUSTOM,
                                             PERIOD_KEYS, StatisticsService,
                                             format_change, format_period,
                                             previous_period, resolve_period)
from src.ui.app_context import AppContext
from src.utils.logger import get_logger

log = get_logger("statistics")
from src.ui.widgets import SafeDateEdit, autosize, setup_table
from src.ui.widgets.charts import DonutChart, HBarChart, StackedBarChart
from src.utils import helpers
from src.utils.logger import get_logger

log = get_logger("statistics")

SETTINGS_KEY = "stats_period"
TOP_CUSTOMERS = 12
SUMMARY_HEADERS = ["件數", "出口", "國內", "箱數", "數量"]
# 圖表分頁(v1.11.0)：指標 → 統計列的欄位位置(名稱, 件數, 出口, 國內, 箱數, 數量)
CHART_METRICS = [("件數", "count"), ("箱數", "box"), ("數量", "qty")]
CHART_TOP_CUSTOMERS = 10


def _card(title: str, grid: QGridLayout, col: int, row: int = 0,
          highlight: bool = False) -> tuple[QFrame, QLabel]:
    """建立統計卡片(沿用既有 Card 樣式，字級統一由 theme.py 決定)。

    highlight=True 時使用較大字級(CardValueHi)，供最重要的指標使用。
    卡片標題會在 refresh 時加上期間，故標題允許換行。
    """
    card = QFrame()
    card.setObjectName("Card")
    v = QVBoxLayout(card)
    v.setContentsMargins(10, 6, 10, 6)
    v.setSpacing(2)
    cap = QLabel(title)
    cap.setObjectName("FieldLabel")
    cap.setWordWrap(True)
    val = QLabel("0")
    val.setAlignment(Qt.AlignCenter)
    val.setObjectName("CardValueHi" if highlight else "CardValue")
    v.addWidget(cap)
    v.addWidget(val)
    cmp_lbl = QLabel("")                  # 與上一期相比(第 2 天)
    cmp_lbl.setObjectName("CardSub")
    cmp_lbl.setAlignment(Qt.AlignCenter)
    cmp_lbl.setVisible(False)
    v.addWidget(cmp_lbl)
    sub = QLabel("")
    sub.setObjectName("CardSub")
    sub.setAlignment(Qt.AlignCenter)
    sub.setWordWrap(True)
    sub.setVisible(False)
    v.addWidget(sub)
    grid.addWidget(card, row, col)
    card._sub = sub                       # 附註列，供 refresh_data 使用
    card._cmp = cmp_lbl                   # 上一期比較
    card._cap = cap                       # 標題(含期間)
    card._title = title                   # 標題原文(不含期間)
    return card, val


class _SortItem(QTableWidgetItem):
    """可依 UserRole 排序鍵比較的表格項目(數字欄依數值、不是文字排序)。"""

    def __lt__(self, other):                       # noqa: D401
        a, b = self.data(Qt.UserRole), other.data(Qt.UserRole)
        if a is not None and b is not None:
            try:
                return a < b
            except TypeError:
                pass
        return super().__lt__(other)


def _make_cell(value, numeric: bool) -> QTableWidgetItem:
    if numeric:
        item = _SortItem(f"{int(value):,}")
        item.setData(Qt.UserRole, int(value))
        item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
    else:
        item = _SortItem("" if value is None else str(value))
        item.setData(Qt.UserRole, str(value or "").casefold())
        item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
    return item


def _make_table(headers, sortable: bool) -> QTableWidget:
    t = QTableWidget(0, len(headers))
    t.setHorizontalHeaderLabels(headers)
    setup_table(t, right_columns=tuple(range(1, len(headers))), row_height=24)
    if sortable:
        hh = t.horizontalHeader()
        hh.setSortIndicatorShown(True)
        hh.setSortIndicator(1, Qt.DescendingOrder)      # 預設依件數降冪
        hh.setToolTip("點表頭可排序；再點一次反向。")
    return t


class StatisticsPage(QWidget):
    def __init__(self, context: AppContext, parent=None):
        super().__init__(parent)
        self.context = context
        self.period_key, self.custom_start, self.custom_end = \
            self._load_period()
        self.period_start: date | None = None
        self.period_end: date | None = None
        self.prev_start: date | None = None
        self.prev_end: date | None = None
        self.last_snapshot = None          # 目前畫面的統計數字(匯出用)
        self._build()
        self._sync_period_widgets()

    # ------------------------------------------------------------------ #
    # 期間設定(讀／存)
    # ------------------------------------------------------------------ #
    def _settings(self):
        return getattr(self.context, "settings", None)

    def _load_period(self):
        """讀設定 stats_period；缺鍵或格式不對時用預設「本月」。"""
        st = self._settings()
        raw = st.get(SETTINGS_KEY) if st is not None else None
        key, cs, ce = DEFAULT_PERIOD, None, None
        if isinstance(raw, dict):
            k = str(raw.get("key") or "")
            if k in PERIOD_KEYS or k == PERIOD_CUSTOM:
                key = k
            try:
                cs = date.fromisoformat(str(raw.get("start") or ""))
                ce = date.fromisoformat(str(raw.get("end") or ""))
            except ValueError:
                cs = ce = None
            if key == PERIOD_CUSTOM and (cs is None or ce is None):
                key = DEFAULT_PERIOD
        elif isinstance(raw, str) and raw in PERIOD_KEYS:
            key = raw
        return key, cs, ce

    def _save_period(self):
        """只在使用者切換期間時存檔(開頁不寫設定檔)。"""
        st = self._settings()
        if st is None:
            return
        value = {"key": self.period_key,
                 "start": self.custom_start.isoformat() if self.custom_start else "",
                 "end": self.custom_end.isoformat() if self.custom_end else ""}
        try:
            if not st.set_and_save(SETTINGS_KEY, value):
                log.warning("儲存統計期間設定失敗")
        except Exception as exc:          # noqa: BLE001 - 存設定失敗不影響統計
            log.warning("儲存統計期間設定發生例外: %s", exc)

    def set_period(self, key: str, start: date | None = None,
                   end: date | None = None, save: bool = True):
        """切換統計期間並重算(快捷鈕／自訂套用都走這裡)。"""
        if key == PERIOD_CUSTOM:
            if start is None or end is None:
                return
            if start > end:
                start, end = end, start
            self.custom_start, self.custom_end = start, end
        elif key not in PERIOD_KEYS:
            key = DEFAULT_PERIOD
        self.period_key = key
        self._sync_period_widgets()
        if save:
            self._save_period()
        self.refresh_data()

    def apply_custom(self):
        self.set_period(PERIOD_CUSTOM, self.start_edit.date().toPython(),
                        self.end_edit.date().toPython())

    # ------------------------------------------------------------------ #
    # 版面
    # ------------------------------------------------------------------ #
    def _build(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 14, 18, 14)
        root.setSpacing(8)
        title = QLabel("統計分析")
        title.setObjectName("SectionTitle")
        root.addWidget(title)
        root.addWidget(self._make_period_bar())

        top = QGridLayout()
        (month_card, b) = _card("件數", top, 0, highlight=True)
        (exp_card, c) = _card("出口件數", top, 1)
        (dom_card, d) = _card("國內件數", top, 2)
        (qty_card, q) = _card("數量合計", top, 3)
        (box_card, bx) = _card("箱數合計", top, 4)
        self.cards = {"month": b, "exp": c, "dom": d, "qty": q, "box": bx}
        self.card_frames = {"month": month_card, "exp": exp_card,
                            "dom": dom_card, "qty": qty_card, "box": box_card}
        root.addLayout(top)

        self.tabs = QTabWidget()
        self.tabs.addTab(self._make_overview_tab(), "總覽")
        self.tabs.addTab(self._make_chart_tab(), "圖表")
        self.tabs.addTab(self._make_customer_tab(), "客戶")
        self.tabs.addTab(self._make_company_tab(), "公司")
        self.tabs.addTab(self._make_trend_tab(), "月趨勢")
        root.addWidget(self.tabs, 1)

        # 日期年份異常提示(2026/09 修正)：與首頁／紀錄管理同步說明筆數差異來源。
        self.date_hint = QLabel("")
        self.date_hint.setObjectName("Hint")
        self.date_hint.setWordWrap(True)
        self.date_hint.setVisible(False)
        root.addWidget(self.date_hint)

    def _make_period_bar(self) -> QFrame:
        bar = QFrame()
        bar.setObjectName("Card")
        outer = QVBoxLayout(bar)
        outer.setContentsMargins(12, 6, 12, 6)
        outer.setSpacing(2)
        row = QHBoxLayout()
        row.setSpacing(6)
        row.addWidget(QLabel("統計期間:"))
        self.period_buttons: dict[str, QPushButton] = {}
        self._period_group = QButtonGroup(self)
        self._period_group.setExclusive(True)
        for key in PERIOD_KEYS:
            btn = QPushButton(key)
            btn.setObjectName("Quick")
            btn.setCheckable(True)
            btn.clicked.connect(lambda _=False, k=key: self.set_period(k))
            self._period_group.addButton(btn)
            row.addWidget(btn)
            self.period_buttons[key] = btn
        row.addSpacing(12)
        row.addWidget(QLabel("自訂:"))
        today = date.today()
        self.start_edit = SafeDateEdit()
        self.start_edit.setMinimumWidth(118)
        self.start_edit.setDate(QDate(today.year, today.month, 1))
        row.addWidget(self.start_edit)
        row.addWidget(QLabel("～"))
        self.end_edit = SafeDateEdit()
        self.end_edit.setMinimumWidth(118)
        self.end_edit.setDate(QDate(today.year, today.month, today.day))
        row.addWidget(self.end_edit)
        self.btn_custom = QPushButton("套用")
        icons.set_icon(self.btn_custom, "apply")
        self.btn_custom.setObjectName("Quick")
        self.btn_custom.setCheckable(True)
        self._period_group.addButton(self.btn_custom)
        self.btn_custom.clicked.connect(self.apply_custom)
        row.addWidget(self.btn_custom)
        row.addStretch(1)
        self.btn_export = QPushButton("匯出統計")
        icons.set_icon(self.btn_export, "export")
        self.btn_export.setToolTip(
            "把目前所選期間的統計(總覽、客戶、公司別、月趨勢、報告類型、運送方式)"
            "匯出成新的 Excel 檔；不會修改任何紀錄或既有檔案。")
        self.btn_export.clicked.connect(self.export_statistics)
        row.addWidget(self.btn_export)
        outer.addLayout(row)
        self.period_label = QLabel("")
        self.period_label.setObjectName("Hint")
        self.period_label.setWordWrap(True)
        outer.addWidget(self.period_label)
        return bar

    def _make_overview_tab(self) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(8, 8, 8, 8)
        g1 = QGridLayout()
        cap1 = QLabel("出貨別箱數與出口運送方式")
        cap1.setObjectName("FieldLabel")
        v.addWidget(cap1)
        (exp_box_card, eb) = _card("出口箱數", g1, 0)
        (dom_box_card, db) = _card("國內箱數", g1, 1)
        (air_card, airv) = _card("出口 AIR(件)", g1, 2)
        (boat_card, boatv) = _card("出口 BOAT(件)", g1, 3)
        (tn_card, tnv) = _card("出口未填運送方式(件)", g1, 4)
        v.addLayout(g1)
        cap2 = QLabel("報告類型(件)")
        cap2.setObjectName("FieldLabel")
        v.addWidget(cap2)
        g2 = QGridLayout()
        (paper_card, pv) = _card("紙本", g2, 0)
        (elec_card, ev) = _card("電子", g2, 1)
        (both_card, i2) = _card("紙本＋電子", g2, 2)
        (rn_card, rnv) = _card("報告類型未填", g2, 3)
        v.addLayout(g2)
        v.addStretch(1)
        for k, val, fr in (("exp_box", eb, exp_box_card),
                           ("dom_box", db, dom_box_card),
                           ("air", airv, air_card),
                           ("boat", boatv, boat_card),
                           ("transport_none", tnv, tn_card),
                           ("paper", pv, paper_card),
                           ("elec", ev, elec_card),
                           ("both", i2, both_card),
                           ("report_none", rnv, rn_card)):
            self.cards[k] = val
            self.card_frames[k] = fr
        return w

    def _make_chart_tab(self) -> QWidget:
        """圖表分頁(v1.11.0)：月趨勢、比例圓環、客戶前 10 名、公司別。

        數字全部取自同一份 StatsSnapshot，與表格、匯出 Excel 一致。
        """
        outer = QWidget()
        ov = QVBoxLayout(outer)
        ov.setContentsMargins(8, 8, 8, 0)
        head = QHBoxLayout()
        self.chart_caption = QLabel("")
        self.chart_caption.setObjectName("Hint")
        head.addWidget(self.chart_caption)
        head.addStretch(1)
        head.addWidget(QLabel("長條圖顯示:"))
        self.chart_metric = QComboBox()
        for text, key in CHART_METRICS:
            self.chart_metric.addItem(text, key)
        self.chart_metric.setToolTip("切換月趨勢、客戶、公司長條圖的數字(圓環圖固定為件數)")
        self.chart_metric.currentIndexChanged.connect(lambda _i: self._fill_charts())
        head.addWidget(self.chart_metric)
        ov.addLayout(head)

        body = QWidget()
        v = QVBoxLayout(body)
        v.setContentsMargins(0, 0, 4, 8)
        v.setSpacing(10)
        self.chart_trend = StackedBarChart("月趨勢")
        self.chart_trend.setMinimumHeight(260)
        v.addWidget(self.chart_trend)
        donuts = QHBoxLayout()
        donuts.setSpacing(10)
        self.chart_ship = DonutChart("出口／國內(件)")
        self.chart_report = DonutChart("報告類型(件)")
        self.chart_transport = DonutChart("出口運送方式(件)")
        for ch in (self.chart_ship, self.chart_report, self.chart_transport):
            donuts.addWidget(ch, 1)
        v.addLayout(donuts)
        bottom = QHBoxLayout()
        bottom.setSpacing(10)
        self.chart_customers = HBarChart(f"客戶前 {CHART_TOP_CUSTOMERS} 名")
        self.chart_customers.setMinimumHeight(330)
        self.chart_companies = StackedBarChart("公司別")
        self.chart_companies.setMinimumHeight(330)
        bottom.addWidget(self.chart_customers, 3)
        bottom.addWidget(self.chart_companies, 2)
        v.addLayout(bottom)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setWidget(body)
        ov.addWidget(scroll, 1)
        return outer

    @staticmethod
    def _chart_series(rows, metric: str):
        """統計列 → 長條圖系列。件數依出口／國內堆疊(有未填出貨別時另列「未填」)。"""
        if metric == "count":
            exp = [r[2] for r in rows]
            dom = [r[3] for r in rows]
            none = [max(0, r[1] - r[2] - r[3]) for r in rows]
            series = [("出口", "export", exp), ("國內", "domestic", dom)]
            if any(none):
                series.append(("未填出貨別", "none", none))
            return series
        idx = 4 if metric == "box" else 5
        return [("箱數" if metric == "box" else "數量", "single", [r[idx] for r in rows])]

    def _fill_charts(self):
        snap = getattr(self, "last_snapshot", None)
        if snap is None or not hasattr(self, "chart_trend"):
            return
        metric = self.chart_metric.currentData() or "count"
        mname = self.chart_metric.currentText()
        idx = {"count": 1, "box": 4, "qty": 5}[metric]
        self.chart_caption.setText(f"期間：{snap.period_text}　滑鼠移到圖上可看明細")
        self.chart_trend.set_title(f"月趨勢－{mname}")
        self.chart_trend.set_data([r[0] for r in snap.trend],
                                  self._chart_series(snap.trend, metric), metric)
        self.chart_ship.set_data([("出口", snap.export_count, "export"),
                                  ("國內", snap.domestic_count, "domestic"),
                                  ("未填", snap.completeness.get("ship", 0), "none")])
        rp = snap.report_types
        self.chart_report.set_data([("紙本", rp.get("紙本", 0), "paper"),
                                    ("電子", rp.get("電子", 0), "electronic"),
                                    ("紙本＋電子", rp.get("紙本＋電子", 0), "both"),
                                    ("未填", rp.get("未填", 0), "none")])
        tr = snap.transport
        self.chart_transport.set_data([("AIR", tr["AIR"]["count"], "air"),
                                       ("BOAT", tr["BOAT"]["count"], "boat"),
                                       ("未填", tr.get("未填", 0), "none")])
        top = sorted(snap.customers, key=lambda r: (-r[idx], r[0]))[:CHART_TOP_CUSTOMERS]
        top = [r for r in top if r[idx] > 0]
        self.chart_customers.set_title(f"客戶前 {CHART_TOP_CUSTOMERS} 名－{mname}")
        self.chart_customers.set_data([r[0] for r in top],
                                      self._chart_series(top, metric), metric)
        comps = sorted(snap.companies, key=lambda r: (-r[idx], r[0]))
        self.chart_companies.set_title(f"公司別－{mname}")
        self.chart_companies.set_data([r[0] for r in comps],
                                      self._chart_series(comps, metric), metric)

    def _make_customer_tab(self) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(8, 8, 8, 8)
        head = QHBoxLayout()
        self.customer_title = QLabel("客戶統計")
        head.addWidget(self.customer_title)
        head.addStretch(1)
        head.addWidget(QLabel("顯示:"))
        self.customer_scope = QComboBox()
        self.customer_scope.addItem(f"前 {TOP_CUSTOMERS} 名", TOP_CUSTOMERS)
        self.customer_scope.addItem("全部", None)
        self.customer_scope.currentIndexChanged.connect(
            lambda _i: self._refresh_customer_table())
        head.addWidget(self.customer_scope)
        v.addLayout(head)
        self.customer_table = _make_table(["客戶名稱"] + SUMMARY_HEADERS, True)
        v.addWidget(self.customer_table, 1)
        self.merge_hint = QLabel("")
        self.merge_hint.setObjectName("Hint")
        self.merge_hint.setWordWrap(True)
        self.merge_hint.setVisible(False)
        v.addWidget(self.merge_hint)
        return w

    def _make_company_tab(self) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(8, 8, 8, 8)
        self.company_title = QLabel("公司別統計")
        v.addWidget(self.company_title)
        self.company_table = _make_table(["公司"] + SUMMARY_HEADERS, True)
        v.addWidget(self.company_table, 1)
        return w

    def _make_trend_tab(self) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(8, 8, 8, 8)
        self.trend_title = QLabel("月趨勢")
        v.addWidget(self.trend_title)
        self.trend_rule = QLabel("")
        self.trend_rule.setObjectName("Hint")
        self.trend_rule.setWordWrap(True)
        v.addWidget(self.trend_rule)
        self.trend_table = _make_table(
            ["月份", "件數", "出口件數", "國內件數", "箱數", "數量"], False)
        v.addWidget(self.trend_table, 1)
        return w

    def _sync_period_widgets(self):
        btn = (self.btn_custom if self.period_key == PERIOD_CUSTOM
               else self.period_buttons.get(self.period_key))
        if btn is not None:
            btn.setChecked(True)
        if self.custom_start and self.custom_end:
            self.start_edit.show_date_faithfully(self.custom_start)
            self.end_edit.show_date_faithfully(self.custom_end)

    # ------------------------------------------------------------------ #
    # 提示
    # ------------------------------------------------------------------ #
    def _set_date_hint(self, recs):
        """顯示「日期年份異常」提示；無異常時完全隱藏(不佔版面)。"""
        extra, dates = helpers.find_out_of_window_dates(recs)
        if not extra:
            self.date_hint.setVisible(False)
            self.date_hint.setText("")
            return
        shown = "、".join(d.strftime("%Y/%m/%d") for d in dates[:3])
        if len(dates) > 3:
            shown += "…"
        self.date_hint.setText(
            f"⚠ {len(extra)} 筆紀錄的日期年份異常（{shown}），"
            "可能未列入所選期間的統計；請至［紀錄管理］開啟該筆更正年份後儲存。")
        self.date_hint.setVisible(True)

    def _set_merge_hint(self, groups):
        if not groups:
            self.merge_hint.setVisible(False)
            self.merge_hint.setText("")
            self.merge_hint.setToolTip("")
            return
        self.merge_hint.setText(
            f"ⓘ 有 {len(groups)} 組客戶名稱寫法不同，已合併統計（滑鼠移到這裡看明細）")
        lines = [f"{disp} ← " + "、".join(f"「{v}」" for v in variants)
                 for disp, variants in groups]
        self.merge_hint.setToolTip("已合併的客戶名稱寫法：\n" + "\n".join(lines))
        self.merge_hint.setVisible(True)

    @staticmethod
    def _fill(table: QTableWidget, rows, sortable: bool = True):
        """填入統計表：第 0 欄文字、其餘數字(右對齊、千分位、依數值排序)。

        可排序表格會保留使用者目前的排序欄與方向(預設件數降冪)。
        """
        hh = table.horizontalHeader()
        sec, order = hh.sortIndicatorSection(), hh.sortIndicatorOrder()
        table.setSortingEnabled(False)
        table.setRowCount(len(rows))
        for i, row in enumerate(rows):
            for c, val in enumerate(row):
                table.setItem(i, c, _make_cell(val, numeric=(c > 0)))
        if sortable:
            table.setSortingEnabled(True)
            table.sortItems(sec if sec >= 0 else 1, order)
        autosize(table, min_widths={0: 120, **{c: 64
                                               for c in range(1, table.columnCount())}})

    def _set_card_sub(self, key: str, text: str):
        """設定卡片附註(空字串則隱藏)。"""
        card = self.card_frames.get(key)
        sub = getattr(card, "_sub", None) if card is not None else None
        if sub is None:
            return
        sub.setText(text or "")
        sub.setVisible(bool(text))

    def _set_card_cmp(self, key: str, cmp: dict | None, prev_text: str):
        card = self.card_frames[key]
        if cmp is None:
            card._cmp.setText("")
            card._cmp.setToolTip("")
            card._cmp.setVisible(False)
            return
        card._cmp.setText(f"與上一期相比 {format_change(cmp)}")
        card._cmp.setToolTip(f"上一期（{prev_text}）：{cmp['prev']:,}\n"
                             f"本期：{cmp['cur']:,}")
        card._cmp.setVisible(True)

    def _set_card_titles(self, period_text: str):
        for card in self.card_frames.values():
            card._cap.setText(f"{card._title}（{period_text}）")

    def customer_top(self) -> int | None:
        return self.customer_scope.currentData()

    # ------------------------------------------------------------------ #
    # 重算
    def _refresh_customer_table(self):
        """只重填客戶表（切換前 12 名／全部時使用，不必重算全頁與圖表）。"""
        snap = getattr(self, "last_snapshot", None)
        if snap is None:
            return
        top = self.customer_top()
        cust_rows = snap.customers if top is None else snap.customers[:top]
        scope = (f"前 {top} 名" if top else f"全部 {len(cust_rows)} 位")
        self.customer_title.setText(f"客戶統計（{scope}，{snap.period_text}）")
        self._fill(self.customer_table, cust_rows)

    # ------------------------------------------------------------------ #
    def refresh_data(self):
        """依目前期間重算並更新畫面。

        所有數字都取自同一份 StatsSnapshot(build_snapshot)；「匯出統計」也直接
        使用這份 snapshot，確保畫面與匯出檔數字完全一致。
        """
        recs = self.context.current_records or []
        s = StatisticsService(recs, today=date.today())
        start, end = resolve_period(self.period_key, s.today,
                                    self.custom_start, self.custom_end)
        s.set_period(start, end)
        self.period_start, self.period_end = start, end
        self.prev_start, self.prev_end = previous_period(self.period_key,
                                                         start, end)
        snap = build_snapshot(s, self.period_key, self.prev_start, self.prev_end)
        self.last_snapshot = snap
        ptext = snap.period_text
        prev_text = format_period(self.prev_start, self.prev_end)
        label = f"目前：{self.period_key}（{ptext}）"
        if self.prev_start is not None:
            label += f"｜上一期：{prev_text}"
        else:
            label += "｜全部期間不做上一期比較"
        self.period_label.setText(label)
        self._set_card_titles(ptext)
        self._set_date_hint(recs)
        comp = snap.completeness
        cmp = snap.compare

        # ---- 摘要卡 ----
        self.cards["month"].setText(str(snap.count))
        self._set_card_sub("month", f"另有 {comp['ship']} 筆未填出口/國內"
                           if comp["ship"] else "")
        self.cards["exp"].setText(str(snap.export_count))
        self.cards["dom"].setText(str(snap.domestic_count))

        # 數量以 K / KK 呈現；完整數字放在 tooltip 與附註。
        qty = snap.quantity
        self.cards["qty"].setText(helpers.format_qty(qty))
        self.cards["qty"].setToolTip(f"{qty:,}")
        notes = []
        if qty >= 1000:
            notes.append(f"{qty:,}")
        if comp["qty"]:
            notes.append(f"另有 {comp['qty']} 筆未填數量")
        self._set_card_sub("qty", "｜".join(notes))

        box = snap.box
        self.cards["box"].setText(f"{box:,}")
        self.cards["box"].setToolTip(f"{box:,}")
        self._set_card_sub("box", f"另有 {comp['box']} 筆未填箱數"
                           if comp["box"] else "")
        for key, metric in (("month", "count"), ("box", "box"), ("qty", "qty")):
            self._set_card_cmp(key, cmp[metric] if cmp else None, prev_text)

        # ---- 總覽 ----
        self.cards["exp_box"].setText(f"{snap.export_box:,}")
        self.cards["exp_box"].setToolTip(
            f"{ptext} 出口箱數合計：{snap.export_box:,}")
        self.cards["dom_box"].setText(f"{snap.domestic_box:,}")
        self.cards["dom_box"].setToolTip(
            f"{ptext} 國內箱數合計：{snap.domestic_box:,}")

        tr = snap.transport
        for key, name in (("air", "AIR"), ("boat", "BOAT")):
            self.cards[key].setText(str(tr[name]["count"]))
            self._set_card_sub(key, f"箱數 {tr[name]['box']:,}")
        self.cards["transport_none"].setText(str(tr["未填"]))

        rp = snap.report_types
        for key, name in (("paper", "紙本"), ("elec", "電子"),
                          ("both", "紙本＋電子"), ("report_none", "未填")):
            self.cards[key].setText(str(rp[name]))

        # ---- 客戶 / 公司 ----
        self._refresh_customer_table()
        self._set_merge_hint(s.merged_customer_groups())
        self.company_title.setText(f"公司別統計（{ptext}）")
        self._fill(self.company_table, snap.companies)

        # ---- 月趨勢 ----
        months, in_period = s.trend_months()
        if in_period:
            self.trend_title.setText(f"月趨勢（{ptext}）")
            self.trend_rule.setText("所選期間涵蓋的每個月一列（只計期間內的日子）。")
        else:
            span = (f"{months[0][0]}/{months[0][1]:02d}～"
                    f"{months[-1][0]}/{months[-1][1]:02d}") if months else ""
            self.trend_title.setText(f"月趨勢（最近 12 個月：{span}）")
            self.trend_rule.setText(
                "所選期間少於 2 個月，改顯示最近 12 個月（整月計算）。")
        self._fill(self.trend_table, snap.trend, sortable=False)
        self._fill_charts()

    # ------------------------------------------------------------------ #
    # 匯出統計 Excel(第 3 天)
    # ------------------------------------------------------------------ #
    def export_statistics(self):
        """「匯出統計」按鈕：選存檔位置後匯出目前期間的統計。"""
        if self.last_snapshot is None:
            self.refresh_data()
        default = statistics_exporter.default_filename(self.last_snapshot)
        path, _ = QFileDialog.getSaveFileName(
            self, "匯出統計", default, "Excel 檔案 (*.xlsx)")
        if not path:
            return None
        return self.export_to(path)

    def export_to(self, path: str, quiet: bool = False) -> str | None:
        """把畫面目前的統計(last_snapshot)寫成新 Excel；成功回路徑。

        不可覆蓋資料庫本身或舊的正式 Excel；只產生新檔、不寫回任何紀錄。
        quiet=True 時不跳訊息框(供測試使用)。
        """
        if self.last_snapshot is None:
            self.refresh_data()
        raw = path
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        ctx = self.context
        targets = {os.path.normcase(os.path.abspath(p)) for p in (raw, path)}
        for protected in (getattr(ctx, "excel_path", ""),
                          getattr(ctx, "db_path", "")):
            if protected and os.path.normcase(
                    os.path.abspath(protected)) in targets:
                if not quiet:
                    QMessageBox.warning(
                        self, "無法匯出",
                        "匯出檔不可與資料庫或舊的正式 Excel 同一個檔案，"
                        "請另存其他檔名或位置。")
                return None
        try:
            statistics_exporter.write_workbook(path, self.last_snapshot)
        except PermissionError:
            if not quiet:
                QMessageBox.warning(
                    self, "匯出失敗",
                    "無法寫入檔案，可能該檔案正被 Excel 開啟。\n"
                    "請關閉該檔案或改用其他檔名後再試一次。")
            return None
        except Exception as exc:              # noqa: BLE001
            log.error("匯出統計失敗: %s", exc)
            if not quiet:
                QMessageBox.critical(self, "匯出失敗", f"匯出統計失敗：{exc}")
            return None
        if not quiet:
            QMessageBox.information(
                self, "完成",
                f"✓ 已匯出統計（{self.last_snapshot.period_text}）至：\n{path}")
        return path
