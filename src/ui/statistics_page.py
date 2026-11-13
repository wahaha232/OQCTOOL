"""
統計分析(提示詞 §31-34)
Dashboard：公司別/客戶/出口國內/報告類型；由目前資料庫讀取之紀錄計算。

2026/11 統計改善第 1 天：
  - 頂端「統計期間」：快捷「本月／上月／本季／今年／全部」＋自訂起訖日期，
    預設「本月」；選擇記在設定 stats_period，下次開啟沿用。
  - 全頁卡片與表格都依同一期間計算(不再「本月」與「全部」混在同一頁)，
    每張卡片／表格標題都顯示期間。
  - 資料完整度：期間內未填箱數／數量／出口國內／運送方式的筆數顯示在卡片附註。
  - 客戶名稱歸併(全形/空白/大小寫不同的寫法合併統計)，並提示合併了哪些寫法。

> 語意提醒：「件數」= 紀錄筆數(1 筆 = 1 件)；「箱數」= 箱數欄位加總(併箱去重)。
"""
from __future__ import annotations

from datetime import date

from PySide6.QtCore import QDate, Qt
from PySide6.QtWidgets import (QButtonGroup, QFrame, QGridLayout, QHBoxLayout,
                               QLabel, QPushButton, QTableWidget, QVBoxLayout,
                               QWidget)

from src.services.statistics_service import (DEFAULT_PERIOD, PERIOD_CUSTOM,
                                             PERIOD_KEYS, StatisticsService,
                                             resolve_period)
from src.ui.app_context import AppContext
from src.ui.widgets import SafeDateEdit, autosize, fill_row, setup_table
from src.utils import helpers

SETTINGS_KEY = "stats_period"


def _card(title: str, grid: QGridLayout, col: int, row: int = 0,
          highlight: bool = False) -> tuple[QFrame, QLabel]:
    """建立統計卡片(沿用既有 Card 樣式，字級統一由 theme.py 決定)。

    highlight=True 時使用較大字級(CardValueHi)，供最重要的指標使用。
    卡片標題會在 refresh 時加上期間，故標題允許換行。
    """
    card = QFrame()
    card.setObjectName("Card")
    v = QVBoxLayout(card)
    v.setContentsMargins(12, 8, 12, 8)
    v.setSpacing(2)
    cap = QLabel(title)
    cap.setObjectName("FieldLabel")
    cap.setWordWrap(True)
    val = QLabel("0")
    val.setAlignment(Qt.AlignCenter)
    val.setObjectName("CardValueHi" if highlight else "CardValue")
    v.addWidget(cap)
    v.addWidget(val)
    sub = QLabel("")
    sub.setObjectName("CardSub")
    sub.setAlignment(Qt.AlignCenter)
    sub.setWordWrap(True)
    sub.setVisible(False)
    v.addWidget(sub)
    grid.addWidget(card, row, col)
    card._sub = sub                       # 附註列，供 refresh_data 使用
    card._cap = cap                       # 標題(含期間)
    card._title = title                   # 標題原文(不含期間)
    return card, val


class StatisticsPage(QWidget):
    def __init__(self, context: AppContext, parent=None):
        super().__init__(parent)
        self.context = context
        self.period_key, self.custom_start, self.custom_end = \
            self._load_period()
        self.period_start: date | None = None
        self.period_end: date | None = None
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
            st.set_and_save(SETTINGS_KEY, value)
        except Exception:               # noqa: BLE001 - 存設定失敗不影響統計
            pass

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
        root.setContentsMargins(18, 18, 18, 18)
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

        mid_row = QHBoxLayout()
        comp_box = QFrame(); comp_box.setObjectName("Card")
        cv = QVBoxLayout(comp_box)
        self.company_title = QLabel("公司別統計")
        cv.addWidget(self.company_title)
        self.company_table = QTableWidget(0, 4)
        self.company_table.setHorizontalHeaderLabels(["公司", "總數", "出口", "國內"])
        setup_table(self.company_table, right_columns=(1, 2, 3), row_height=24)
        cv.addWidget(self.company_table)
        mid_row.addWidget(comp_box, 1)

        cust_box = QFrame(); cust_box.setObjectName("Card")
        uv = QVBoxLayout(cust_box)
        self.customer_title = QLabel("客戶統計（前 12）")
        uv.addWidget(self.customer_title)
        self.customer_table = QTableWidget(0, 4)
        self.customer_table.setHorizontalHeaderLabels(["客戶名稱", "總數", "出口", "國內"])
        setup_table(self.customer_table, right_columns=(1, 2, 3), row_height=24)
        uv.addWidget(self.customer_table)
        self.merge_hint = QLabel("")
        self.merge_hint.setObjectName("Hint")
        self.merge_hint.setWordWrap(True)
        self.merge_hint.setVisible(False)
        uv.addWidget(self.merge_hint)
        mid_row.addWidget(cust_box, 1)
        root.addLayout(mid_row, 1)

        bottom = QGridLayout()
        (exp_box_card, eb) = _card("出口箱數", bottom, 0)
        (dom_box_card, db) = _card("國內箱數", bottom, 1)
        (both_card, i2) = _card("紙本＋電子", bottom, 2)
        (air_card, airv) = _card("出口 AIR(件)", bottom, 3)
        (boat_card, boatv) = _card("出口 BOAT(件)", bottom, 4)
        for k, w, fr in (("exp_box", eb, exp_box_card),
                         ("dom_box", db, dom_box_card),
                         ("both", i2, both_card),
                         ("air", airv, air_card),
                         ("boat", boatv, boat_card)):
            self.cards[k] = w
            self.card_frames[k] = fr
        root.addLayout(bottom)

        # 日期年份異常提示(2026/09 修正)：與首頁／紀錄管理同步說明筆數差異來源。
        self.date_hint = QLabel("")
        self.date_hint.setObjectName("Hint")
        self.date_hint.setWordWrap(True)
        self.date_hint.setVisible(False)
        root.addWidget(self.date_hint)

    def _make_period_bar(self) -> QFrame:
        bar = QFrame()
        bar.setObjectName("Card")
        row = QHBoxLayout(bar)
        row.setContentsMargins(12, 6, 12, 6)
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
        self.btn_custom.setObjectName("Quick")
        self.btn_custom.setCheckable(True)
        self._period_group.addButton(self.btn_custom)
        self.btn_custom.clicked.connect(self.apply_custom)
        row.addWidget(self.btn_custom)
        row.addSpacing(12)
        self.period_label = QLabel("")
        self.period_label.setObjectName("Hint")
        row.addWidget(self.period_label)
        row.addStretch(1)
        return bar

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
    def _fill(table, rows):
        """填入統計表(名稱 + 各項數字)：數字欄右對齊。"""
        ncol = len(rows[0]) if rows else table.columnCount()
        right = tuple(range(1, ncol))
        table.setRowCount(len(rows))
        for i, row in enumerate(rows):
            fill_row(table, i, list(row), right_columns=right)
        autosize(table, min_widths={0: 80, **{c: 60 for c in right}})

    def _set_card_sub(self, key: str, text: str):
        """設定卡片附註(空字串則隱藏)。"""
        card = self.card_frames.get(key)
        sub = getattr(card, "_sub", None) if card is not None else None
        if sub is None:
            return
        sub.setText(text or "")
        sub.setVisible(bool(text))

    def _set_card_titles(self, period_text: str):
        for card in self.card_frames.values():
            card._cap.setText(f"{card._title}（{period_text}）")

    # ------------------------------------------------------------------ #
    # 重算
    # ------------------------------------------------------------------ #
    def refresh_data(self):
        recs = self.context.current_records or []
        s = StatisticsService(recs, today=date.today())
        start, end = resolve_period(self.period_key, s.today,
                                    self.custom_start, self.custom_end)
        s.set_period(start, end)
        self.period_start, self.period_end = start, end
        ptext = s.period_text
        self.period_label.setText(f"目前：{self.period_key}（{ptext}）")
        self._set_card_titles(ptext)
        self.company_title.setText(f"公司別統計（{ptext}）")
        self.customer_title.setText(f"客戶統計（前 12，{ptext}）")
        self._set_date_hint(recs)
        comp = s.completeness()

        self.cards["month"].setText(str(s.period_count()))
        self._set_card_sub("month", f"另有 {comp['ship']} 筆未填出口/國內"
                           if comp["ship"] else "")
        sh = s.shipment_stats()
        self.cards["exp"].setText(str(sh["出口"]))
        self.cards["dom"].setText(str(sh["國內"]))

        # 數量以 K / KK 呈現；完整數字放在 tooltip 與附註。
        qty = s.total_quantity()
        self.cards["qty"].setText(helpers.format_qty(qty))
        self.cards["qty"].setToolTip(f"{qty:,}")
        notes = []
        if qty >= 1000:
            notes.append(f"{qty:,}")
        if comp["qty"]:
            notes.append(f"另有 {comp['qty']} 筆未填數量")
        self._set_card_sub("qty", "｜".join(notes))

        box = s.total_box_count()
        self.cards["box"].setText(f"{box:,}")
        self.cards["box"].setToolTip(f"{box:,}")
        self._set_card_sub("box", f"另有 {comp['box']} 筆未填箱數"
                           if comp["box"] else "")

        self._fill(self.company_table, s.company_stats_by_shipment())
        self._fill(self.customer_table, s.customer_stats_by_shipment(top=12))
        self._set_merge_hint(s.merged_customer_groups())

        bx = s.box_count_by_shipment()
        self.cards["exp_box"].setText(f"{bx['出口']:,}")
        self.cards["exp_box"].setToolTip(f"{ptext} 出口箱數合計：{bx['出口']:,}")
        self.cards["dom_box"].setText(f"{bx['國內']:,}")
        self.cards["dom_box"].setToolTip(f"{ptext} 國內箱數合計：{bx['國內']:,}")

        rp = s.report_stats()
        self.cards["both"].setText(str(rp["紙本＋電子"]))

        tr = s.transport_counts()
        self.cards["air"].setText(str(tr["AIR"]))
        self.cards["boat"].setText(str(tr["BOAT"]))
        self._set_card_sub("air", f"另有 {comp['transport']} 筆出口未填運送方式"
                           if comp["transport"] else "")
