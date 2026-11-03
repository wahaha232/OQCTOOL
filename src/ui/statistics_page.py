"""
統計分析(提示詞 §31-34)
Dashboard：公司別/客戶/出口國內/報告類型；由目前 Excel 讀取之紀錄計算。

卡片配置(2026/10 調整)：
  第一列(本月焦點)：今日紀錄 / 本月紀錄 / 本月出口 / 本月國內 / 本月數量合計 / 本月箱數合計
  第二列(明細表)  ：公司別統計 / 客戶統計(前 12，欄位為「件數」= 登打筆數)
  第三列(出貨別)  ：出口件數(全部) / 國內件數(全部) / 本月出口箱數 / 本月國內箱數 / 紙本＋電子

> 語意提醒：「件數」= 紀錄筆數(1 筆 = 1 件)；「箱數」= Excel 箱數欄位加總。
> 兩者不同，故出口/國內各有獨立卡片，避免使用者把筆數誤讀為箱數。
> 第三列的箱數卡主數字為「本月」(與第一列同一時間基準)，附註列同時露出
> 「全部」箱數，方便對照。
"""
from __future__ import annotations

from datetime import date

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QFrame, QGridLayout, QHBoxLayout, QLabel,
                               QTableWidget, QVBoxLayout, QWidget)

from src.services.statistics_service import StatisticsService
from src.ui.app_context import AppContext
from src.ui.widgets import autosize, fill_row, setup_table
from src.utils import helpers


def _card(title: str, grid: QGridLayout, col: int,
          highlight: bool = False) -> tuple[QFrame, QLabel]:
    """建立統計卡片(沿用既有 Card 樣式，字級統一由 theme.py 決定)。

    highlight=True 時使用較大字級(CardValueHi)，供最重要的指標使用。
    """
    card = QFrame()
    card.setObjectName("Card")
    v = QVBoxLayout(card)
    v.setContentsMargins(12, 8, 12, 8)
    v.setSpacing(2)
    cap = QLabel(title)
    cap.setObjectName("FieldLabel")
    val = QLabel("0")
    val.setAlignment(Qt.AlignCenter)
    val.setObjectName("CardValueHi" if highlight else "CardValue")
    v.addWidget(cap)
    v.addWidget(val)
    sub = QLabel("")
    sub.setObjectName("CardSub")
    sub.setAlignment(Qt.AlignCenter)
    sub.setVisible(False)
    v.addWidget(sub)
    grid.addWidget(card, 0, col)
    card._sub = sub                       # 附註列(完整數字)，供 refresh_data 使用
    return card, val


class StatisticsPage(QWidget):
    def __init__(self, context: AppContext, parent=None):
        super().__init__(parent)
        self.context = context
        self._build()

    def _build(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 18, 18, 18)
        title = QLabel("統計分析")
        title.setObjectName("SectionTitle")
        root.addWidget(title)

        top = QGridLayout()
        # 「本月紀錄」為此頁最主要的指標 → 視覺較突出(P0-2)
        (_, a) = _card("今日紀錄", top, 0)
        (_, b) = _card("本月紀錄", top, 1, highlight=True)
        (_, c) = _card("本月出口", top, 2)
        (_, d) = _card("本月國內", top, 3)
        (qty_card, q) = _card("本月數量合計", top, 4)
        (box_card, bx) = _card("本月箱數合計", top, 5)
        self.cards = {"today": a, "month": b, "exp": c, "dom": d,
                      "qty": q, "box": bx}
        self.card_frames = {"qty": qty_card, "box": box_card}
        root.addLayout(top)

        mid_row = QHBoxLayout()
        # 公司別
        comp_box = QFrame(); comp_box.setObjectName("Card")
        cv = QVBoxLayout(comp_box)
        cv.addWidget(QLabel("公司別統計"))
        self.company_table = QTableWidget(0, 4)
        self.company_table.setHorizontalHeaderLabels(["公司", "總數", "出口", "國內"])
        setup_table(self.company_table, right_columns=(1, 2, 3), row_height=24)
        cv.addWidget(self.company_table)
        mid_row.addWidget(comp_box, 1)

        # 客戶
        cust_box = QFrame(); cust_box.setObjectName("Card")
        uv = QVBoxLayout(cust_box)
        uv.addWidget(QLabel("客戶統計（前 12）"))
        self.customer_table = QTableWidget(0, 4)
        self.customer_table.setHorizontalHeaderLabels(["客戶名稱", "總數", "出口", "國內"])
        setup_table(self.customer_table, right_columns=(1, 2, 3), row_height=24)
        uv.addWidget(self.customer_table)
        mid_row.addWidget(cust_box, 1)
        root.addLayout(mid_row, 1)

        bottom = QGridLayout()
        (_, e) = _card("出口件數(全部)", bottom, 0)
        (_, f) = _card("國內件數(全部)", bottom, 1)
        (exp_box_card, eb) = _card("本月出口箱數", bottom, 2)
        (dom_box_card, db) = _card("本月國內箱數", bottom, 3)
        (_, i2) = _card("紙本＋電子", bottom, 4)
        for k, w in (("exp_all", e), ("dom_all", f), ("both", i2),
                     ("exp_box", eb), ("dom_box", db)):
            self.cards[k] = w
        # 箱數卡片帶附註列：主數字為「本月」，附註同時露出「全部」，
        # 讓使用者不必切換頁面就能對照（2026/10）。
        self.card_frames["exp_box"] = exp_box_card
        self.card_frames["dom_box"] = dom_box_card
        root.addLayout(bottom)

        # 第四列：出口運送方式(2026/10) — AIR / BOAT 件數(僅出口)
        air_row = QGridLayout()
        (_, airv) = _card("本月出口 Air(件)", air_row, 0)
        (_, boatv) = _card("本月出口 Boat(件)", air_row, 1)
        self.cards["air"] = airv
        self.cards["boat"] = boatv
        root.addLayout(air_row)

        # 日期年份異常提示(2026/09 修正)：與首頁／紀錄管理同步說明筆數差異來源。
        self.date_hint = QLabel("")
        self.date_hint.setObjectName("Hint")
        self.date_hint.setWordWrap(True)
        self.date_hint.setVisible(False)
        root.addWidget(self.date_hint)

    def _set_date_hint(self, recs):
        """顯示「日期年份異常」提示；無異常時完全隱藏(不佔版面)。

        這些列會被本月/今日統計排除，若不明確指出，使用者會以為統計漏算。
        """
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
            "不會列入今日／本月統計；請至［紀錄管理］開啟該筆更正年份後儲存。")
        self.date_hint.setVisible(True)

    @staticmethod
    def _fill(table, rows):
        """填入統計表(名稱 + 各項數字)：數字欄右對齊，方便比較(P0-4)。

        相容 2 欄 (名稱, 數量) 與 4 欄 (名稱, 總數, 出口, 國內) 兩種列格式，
        欄數由第一列的長度決定(空資料時沿用表格既有欄數)，不重構 helper。
        """
        ncol = len(rows[0]) if rows else table.columnCount()
        right = tuple(range(1, ncol))
        table.setRowCount(len(rows))
        for i, row in enumerate(rows):
            fill_row(table, i, list(row), right_columns=right)
        autosize(table, min_widths={0: 80, **{c: 60 for c in right}})

    def refresh_data(self):
        recs = self.context.current_records
        if not recs:
            for val in self.cards.values():
                val.setText("0")
            for key in ("qty", "box", "exp_box", "dom_box"):
                self._set_card_sub(key, "")
            self._fill(self.company_table, [])
            self._fill(self.customer_table, [])
            self._set_date_hint([])
            return
        s = StatisticsService(recs, today=date.today())
        self._set_date_hint(recs)
        self.cards["today"].setText(str(s.today_records()))
        self.cards["month"].setText(str(s.this_month_records()))
        self.cards["exp"].setText(str(s.this_month_export()))
        self.cards["dom"].setText(str(s.this_month_domestic()))
        # 數量以 K / KK 呈現；完整數字同時放在 tooltip 與卡片附註(P0-3)。
        month_qty = s.this_month_quantity()
        month_box = s.this_month_box_count()
        self.cards["qty"].setText(helpers.format_qty(month_qty))
        self.cards["qty"].setToolTip(f"{month_qty:,}")
        self._set_card_sub("qty", f"{month_qty:,}" if month_qty >= 1000 else "")
        self.cards["box"].setText(f"{month_box:,}")
        self.cards["box"].setToolTip(f"{month_box:,}")

        self._fill(self.company_table, s.company_stats_by_shipment())
        self._fill(self.customer_table, s.customer_stats_by_shipment(top=12))

        # 出貨別統計：件數(筆數) 與 箱數(出貨箱數) 是兩個不同語意，
        # 分別由 shipment_stats() 與 box_count_by_shipment() 取得。
        sh = s.shipment_stats()
        self.cards["exp_all"].setText(str(sh["出口"]))
        self.cards["dom_all"].setText(str(sh["國內"]))

        # 主數字＝本月箱數(與第一列的「本月出口／本月國內」同一時間基準)；
        # 附註列同時露出「全部」箱數，兩者對照不需另外找。
        exp_box = s.this_month_box_export()
        dom_box = s.this_month_box_domestic()
        box_all = s.box_count_by_shipment()
        self.cards["exp_box"].setText(f"{exp_box:,}")
        self.cards["exp_box"].setToolTip(
            f"本月出口箱數合計：{exp_box:,}（全部期間：{box_all['出口']:,}）")
        self._set_card_sub("exp_box", f"全部 {box_all['出口']:,}")
        self.cards["dom_box"].setText(f"{dom_box:,}")
        self.cards["dom_box"].setToolTip(
            f"本月國內箱數合計：{dom_box:,}（全部期間：{box_all['國內']:,}）")
        self._set_card_sub("dom_box", f"全部 {box_all['國內']:,}")

        rp = s.report_stats()
        self.cards["both"].setText(str(rp["紙本＋電子"]))

        # 出口運送方式(2026/10)：本月 AIR / BOAT 件數
        tr = s.this_month_transport()
        self.cards["air"].setText(str(tr["AIR"]))
        self.cards["boat"].setText(str(tr["BOAT"]))

    def _set_card_sub(self, key: str, text: str):
        """設定數量/箱數卡片的完整數字附註(空字串則隱藏)。"""
        card = self.card_frames.get(key)
        sub = getattr(card, "_sub", None) if card is not None else None
        if sub is None:
            return
        sub.setText(text or "")
        sub.setVisible(bool(text))
