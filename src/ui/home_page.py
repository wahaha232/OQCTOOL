"""
首頁(提示詞 §40)
顯示指定日期區間的統計卡片與該區間內的紀錄。

新增(2026/09)：
  1. 刷新功能：重新讀取資料，並自動以「系統當天」為區間結束日、
     範圍切到「當日」，也就是刷新即讀取「今天的紀錄」。
  2. (2026/11 移除)最近日期按鈕與「範圍」下拉選單：改由日期快捷
     (今天／近 7 天／近 30 天／本月／全部)＋結束日涵蓋。
  3. 指定讀取日期：可自選區間結束日(搭配快捷天數)，只統計/顯示該區間資料。
  4. 列表分頁顯示(每頁 30 筆；統計卡片仍以整個區間為準)。
  5. (2026/11 移除)自動刷新：原本定時重讀 Excel 以發現外部修改；改用內建
     資料庫後只有本程式會寫入，存檔/編輯/刪除後由 refresh_data_pages 即時更新，
     已不需要。跨日換日由 showEvent 與主視窗的跨日計時器負責。
統計與列表皆只取「所選日期區間」內的紀錄，不會寫入資料。

介面最佳化(2026/09/23 P0)：
  - 日期/範圍控制區重排：日期範圍 / 快捷範圍 / 動作為主，狀態為輔。
  - 統計卡片分「核心統計」(總筆數/出口/國內) 與「數量統計」兩組，
    「總筆數」視覺最突出；數量與箱數改右對齊並顯示完整數字附註。
  - 表格：日期置中、數字右對齊、出通單號等寬字體、固定表頭、hover、單列選取。
  - 增加「最後更新」與表格筆數顯示(輔助資訊，不搶統計數字)。
  ※ 以上皆為呈現層調整，統計公式、日期篩選與資料讀寫邏輯完全未變。
"""
from __future__ import annotations

from datetime import date, datetime

from PySide6.QtCore import QDate, Qt, QTimer
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (QDateEdit, QFrame, QGridLayout,
                               QHBoxLayout, QLabel, QLineEdit,
                               QMessageBox, QPushButton, QTableWidget,
                               QVBoxLayout, QWidget)

from src.ui import icons
from src.services.record_repository import StorageLockedError
from src.ui.app_context import AppContext
from src.ui.widgets import SafeDateEdit, autosize, fill_row, setup_table
from src.utils import helpers
from src.utils.logger import get_logger

log = get_logger("home")

# 日期快捷(2026/11 介面最佳化第 2 天：取代原本的「範圍」下拉選單與「最近日期」)
#   (按鈕文字, 往前天數(含結束日；0＝不限), 是否為「本月」特殊區間)
#   「本月」＝結束日所在月份的 1 日到結束日；「全部」＝不限日期(結束日停用)。
QUICK_FILTERS = [("今天", 1, False), ("近 7 天", 7, False),
                 ("近 30 天", 30, False), ("本月", 0, True), ("全部", 0, False)]
RANGE_TODAY = "今天"
RANGE_MONTH = "本月"
RANGE_ALL = "全部"
DEFAULT_RANGE = RANGE_TODAY    # 首頁定位為「今日作業」：預設顯示今天
_RANGE_DAYS = {k: d for k, d, _m in QUICK_FILTERS}

# 舊版「範圍」下拉選單的值(文字或往前天數)→ 對應的快捷
_LEGACY_RANGE = {"當日": RANGE_TODAY, "今天": RANGE_TODAY, "近 7 天": "近 7 天",
                 "近7天": "近 7 天", "近 30 天": "近 30 天", "近30天": "近 30 天",
                 "本月": RANGE_MONTH, "全部": RANGE_ALL,
                 1: RANGE_TODAY, 7: "近 7 天", 30: "近 30 天", 0: RANGE_ALL}


def range_key_from_legacy(value) -> str:
    """把舊版記錄的範圍值(「當日」「近 7 天」…或天數 1/7/30/0)轉成目前的
    快捷名稱；無法辨識一律回預設「今天」，不會丟例外。"""
    if isinstance(value, bool) or value is None:
        return DEFAULT_RANGE
    if isinstance(value, str):
        v = value.strip()
        if v in _LEGACY_RANGE:
            return _LEGACY_RANGE[v]
        try:
            value = int(v)
        except ValueError:
            return DEFAULT_RANGE
    if isinstance(value, (int, float)):
        return _LEGACY_RANGE.get(int(value), DEFAULT_RANGE)
    return DEFAULT_RANGE

# P1-5：分頁(僅首頁列表；統計卡片仍以整個區間為準，不受分頁影響)
PAGE_SIZE = 30
# 超過此筆數才啟用分頁控制，避免少量資料時強迫使用者操作分頁
PAGING_MIN_ROWS = 31

# 首頁表格欄位索引(供對齊/字體規則使用，避免各處硬寫魔術數字)
COL_DATE, COL_CUSTOMER, COL_COMPANY, COL_DOC = 0, 1, 2, 3
COL_SHIP, COL_REPORT, COL_QTY, COL_BOX, COL_CREATED = 4, 5, 6, 7, 8
CENTER_COLS = (COL_DATE, COL_SHIP)
RIGHT_COLS = (COL_QTY, COL_BOX)
MONO_COLS = (COL_DOC,)
HEADERS = ["日期", "客戶", "公司", "出通單號", "出口/國內", "報告類型",
           "數量（K）", "箱數", "登錄時間"]
# 欄位最小寬度(避免長短內容跳動；出通單號需容納 SCO-120-26T900576)
MIN_WIDTHS = {COL_DATE: 96, COL_CUSTOMER: 150, COL_COMPANY: 64,
              COL_DOC: 150, COL_SHIP: 76, COL_REPORT: 90,
              COL_QTY: 76, COL_BOX: 56, COL_CREATED: 148}


def _num_text(value) -> str:
    """箱數顯示文字：0 視為未填 → 空白(不干擾閱讀)。"""
    try:
        n = int(value or 0)
    except (TypeError, ValueError):
        return ""
    return f"{n:,}" if n else ""


def _qty_text(value) -> str:
    """數量顯示文字：以 K / KK 呈現(見 helpers.format_qty)；0 視為未填 → 空白。

    例：2000 → '2K'、4500 → '4.5K'、3000000 → '3KK'。
    """
    try:
        n = int(value or 0)
    except (TypeError, ValueError):
        return ""
    return helpers.format_qty(n, blank_zero=True)


class HomePage(QWidget):
    def __init__(self, context: AppContext, parent=None):
        super().__init__(parent)
        self.context = context
        self._end_date: date | None = None     # 目前區間結束日
        self._latest_date: date | None = None  # 資料內最新紀錄日期
        self._last_refresh: datetime | None = None   # 上次成功讀取時間
        self._page = 0                         # P1-5：目前分頁(0-based)
        self._sort_col = None                  # P1-3：目前排序欄
        self._sort_desc = False                # P1-3：是否遞減
        self._range_key = DEFAULT_RANGE        # 目前快捷(今天/近 7 天/近 30 天/本月/全部)
        self._range_raw = []                   # 目前區間未搜尋前的資料
        self._range_rows = []                  # 搜尋/排序後要顯示的資料
        self._pager_wanted = False             # P1-5：分頁列是否應顯示
        self._today_marker = date.today()      # 跨日偵測(回到首頁／主視窗跨日計時器)
        self._build()
        self._install_shortcuts()
        self._sync_range_edit(DEFAULT_RANGE)

    # ------------------------------------------------------------------ #
    # 版面
    # ------------------------------------------------------------------ #
    def _build(self):
        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 12, 18, 12)
        lay.setSpacing(8)

        title = QLabel("首頁")
        title.setObjectName("SectionTitle")
        lay.addWidget(title)

        # --- 日期控制列(刷新 / 指定日期 / 快捷) ---
        lay.addWidget(self._make_date_bar())

        # --- 統計卡片：核心統計 + 數量統計(P0-2 視覺層級) ---
        self.card_rows = {}
        lay.addLayout(self._make_cards())

        # --- 表格區標題列：左「區間紀錄」+ 右「筆數」(P0-10) ---
        tbar = QHBoxLayout()
        tbar.setContentsMargins(0, 0, 0, 0)
        sub = QLabel("區間紀錄")
        sub.setObjectName("FieldLabel")
        tbar.addWidget(sub)
        # P1-4：簡潔搜尋框(單行，不做成大型搜尋頁面)
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("搜尋公司 / 出通單號 / 客戶…")
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.setMaximumWidth(260)
        self.search_edit.textChanged.connect(self._on_search_changed)
        tbar.addWidget(self.search_edit)
        tbar.addStretch(1)
        self.count_lbl = QLabel("")
        self.count_lbl.setObjectName("CountBadge")
        tbar.addWidget(self.count_lbl)
        tbar_w = QWidget()
        tbar_w.setLayout(tbar)
        tbar_w.setFixedHeight(26)               # 標題列固定高度，不與表格爭空間
        lay.addWidget(tbar_w)

        self.table = QTableWidget(0, len(HEADERS))
        self.table.setHorizontalHeaderLabels(HEADERS)
        # 共用表格設定：固定表頭、單列選取、hover 回饋、一致行高
        setup_table(self.table, mono_columns=MONO_COLS,
                    center_columns=CENTER_COLS, right_columns=RIGHT_COLS,
                    row_height=26, stretch_last=False)
        # P1-3：點表頭排序(UI 層排序，重用既有資料順序，不動資料)
        hh = self.table.horizontalHeader()
        hh.setSectionsClickable(True)
        hh.setSortIndicatorShown(True)
        hh.sectionClicked.connect(self.on_sort_changed)
        # 2026/11：雙擊列 / 選取列按 Enter ＝ 開啟該筆的編輯對話框
        self.table.cellDoubleClicked.connect(
            lambda row, _c: self.edit_row(row))
        for key in ("Return", "Enter"):
            sc = QShortcut(QKeySequence(key), self.table)
            sc.setContext(Qt.WidgetShortcut)
            sc.activated.connect(lambda: self.edit_row(self.table.currentRow()))
        self.table.setMinimumHeight(180)
        # 版面重構：上半部(標題/控制/統計卡)固定高度，剩餘空間全部給列表，
        # 表格約佔整個頁面高度 70%。
        lay.addWidget(self.table, 7)

        # 空狀態提示(P0-8：資料為空時不只是一片空白，但不新增複雜功能)
        self.empty_lbl = QLabel("此區間沒有紀錄")
        self.empty_lbl.setObjectName("TableHint")
        self.empty_lbl.setAlignment(Qt.AlignCenter)
        self.empty_lbl.setVisible(False)
        lay.addWidget(self.empty_lbl)

        # --- 分頁控制(P1-5)：資料量少時整列隱藏，不強迫使用者操作 ---
        self.pager = QWidget()
        pg = QHBoxLayout(self.pager)
        pg.setContentsMargins(0, 0, 0, 0)
        pg.setSpacing(6)
        pg.addStretch(1)
        self.page_prev = QPushButton("上一頁")
        icons.set_icon(self.page_prev, "prev")
        self.page_prev.clicked.connect(lambda: self.goto_page(self._page - 1))
        self.page_next = QPushButton("下一頁")
        icons.set_icon(self.page_next, "next")
        self.page_next.setLayoutDirection(Qt.RightToLeft)   # 箭頭放在文字右邊
        self.page_next.clicked.connect(lambda: self.goto_page(self._page + 1))
        self.page_lbl = QLabel("")
        self.page_lbl.setObjectName("Hint")
        pg.addWidget(self.page_prev)
        pg.addWidget(self.page_lbl)
        pg.addWidget(self.page_next)
        self.pager.setVisible(False)
        lay.addWidget(self.pager)

    def _make_date_bar(self) -> QFrame:
        """日期 / 查詢範圍控制區(P0-1)。

        版面刻意保持「單列 + 狀態獨立成行」的緊湊結構，不做成大型 Toolbar：
          第一列：查詢範圍(結束日 + 往前天數) ｜ 快捷 ｜ 動作按鈕
          第二列：資料狀態 / 最後更新時間(輔助資訊，不搶統計數字)
        並以最小寬度確保日期不會被壓縮截斷。

        2026/10 版面調整：把「快捷」由獨立一列併入第一列，控制區由三列縮成
        兩列，把垂直空間讓給下方的「區間紀錄」列表(約 70%)。
        """
        bar = QFrame()
        bar.setObjectName("Card")
        outer = QVBoxLayout(bar)
        outer.setContentsMargins(12, 8, 12, 8)
        outer.setSpacing(4)

        # ---------- 第一列：查詢範圍 + 快捷 + 動作 ----------
        row = QHBoxLayout()
        row.setSpacing(8)

        row.addWidget(QLabel("讀取日期(結束日):"))
        self.date_edit = SafeDateEdit(plausible_range=False)
        self.date_edit.setDate(QDate.currentDate())
        self.date_edit.setMinimumWidth(126)     # 避免 yyyy/MM/dd 被截斷
        self.date_edit.dateChanged.connect(self._on_date_changed)
        row.addWidget(self.date_edit)

        self.btn_refresh = QPushButton("刷新(&F5)")
        icons.set_icon(self.btn_refresh, "refresh", role="on_accent")
        self.btn_refresh.setObjectName("Primary")
        self.btn_refresh.setToolTip(
            "重新讀取資料並切到今天（快捷鍵 F5 或 Ctrl+R）。")
        self.btn_refresh.clicked.connect(self.refresh_today)
        row.addWidget(self.btn_refresh)

        row.addStretch(1)

        # ---------- 日期快捷：今天／近 7 天／近 30 天／本月／全部 ----------
        row.addWidget(QLabel("快捷:"))
        self.quick_buttons = []
        self.quick_by_key = {}
        for text, days, is_month in QUICK_FILTERS:
            qb = QPushButton(text)
            qb.setObjectName("Quick")
            qb.setCheckable(True)
            if is_month:
                tip = "結束日所在月份的 1 日到結束日"
            elif text == RANGE_ALL:
                tip = "不限日期，顯示全部紀錄"
            elif days == 1:
                tip = "只看今天（結束日設為今天）"
            else:
                tip = f"以結束日往前 {days} 天"
            qb.setToolTip(tip)
            qb.clicked.connect(lambda _=False, k=text: self.apply_quick_key(k))
            row.addWidget(qb)
            self.quick_buttons.append(qb)
            self.quick_by_key[text] = qb
        outer.addLayout(row)

        # ---------- 第二列：資料狀態 / 最後更新 ----------
        info = QHBoxLayout()
        info.setSpacing(8)
        self.update_lbl = QLabel("")            # 最後更新時間(P0-9)
        self.update_lbl.setObjectName("Hint")
        info.addWidget(self.update_lbl)
        info.addStretch(1)
        self.status_lbl = QLabel("")
        self.status_lbl.setObjectName("Hint")
        info.addWidget(self.status_lbl)
        outer.addLayout(info)
        return bar

    def _make_cards(self):
        """統計卡片：分成「核心統計」與「數量統計」兩組並建立視覺層級(P0-2)。

        - 核心統計(總筆數/出口/國內)：第一列，其中「總筆數」字級最大最突出。
        - 數量統計(公司數/數量/箱數)：第二列，字級略小，重要性較低。
        - 每張卡仍保留既有 caption/值 結構與 self.data_labels 介面，不破壞呼叫端。

        2026/10 版面調整：兩列卡片改為「標題與數值同一列」的橫式緊湊卡，
        卡片總高度由約 140px 降到約 76px，把空間讓給「區間紀錄」列表。
        """
        grid = QGridLayout()
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(6)

        # (key, 標題, 是否核心突出)
        # 2026/11：首頁定位為「今日作業」，只留件數/出口/國內/箱數/數量；
        # 公司數等詳細統計請按「查看完整統計」到統計分析頁。
        core = [("range", "件數", True),
                ("export", "出口", False),
                ("domestic", "國內", False)]
        detail = [("boxes", "箱數", False),
                  ("quantity", "數量", False)]

        data = {}
        subs = {}
        for r, group in enumerate((core, detail)):
            for c, (key, caption, highlight) in enumerate(group):
                card = QFrame()
                card.setObjectName("Card")
                card.setMinimumHeight(32)
                v = QHBoxLayout(card)            # 橫式：標題在左、數值在右
                v.setContentsMargins(10, 2, 10, 2)
                v.setSpacing(6)
                cap_lbl = QLabel(caption)
                cap_lbl.setObjectName("FieldLabel")
                val_lbl = QLabel("0")
                val_lbl.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
                val_lbl.setObjectName("CardValueHi" if highlight else "CardValue")
                v.addWidget(cap_lbl)
                v.addStretch(1)
                v.addWidget(val_lbl)
                # 附註列(例如數量的完整數字)：緊湊版改為隱藏，不佔高度
                sub_lbl = QLabel("")
                sub_lbl.setObjectName("CardSub")
                sub_lbl.setAlignment(Qt.AlignCenter)
                sub_lbl.setVisible(False)
                v.addWidget(sub_lbl)
                data[key] = val_lbl
                subs[key] = sub_lbl
                grid.addWidget(card, r, c, 1, 1)
            grid.setColumnStretch(r, 0)
        self.btn_full_stats = QPushButton("查看完整統計")
        icons.set_icon(self.btn_full_stats, "stats")
        self.btn_full_stats.setToolTip("切到［統計分析］，帶入與首頁相同的期間。")
        self.btn_full_stats.clicked.connect(self.open_full_statistics)
        grid.addWidget(self.btn_full_stats, 1, 2, 1, 1)
        for c in range(3):
            grid.setColumnStretch(c, 1)          # 六張卡等寬，視覺對齊
        self.data_labels = data
        self.data_subs = subs
        return grid

    def _install_shortcuts(self):
        QShortcut(QKeySequence("F5"), self).activated.connect(self.refresh_today)
        # P1-6：少量實用快捷鍵(Ctrl+R 重新讀取、Ctrl+F 搜尋；改用 Ctrl+R 避免攔截搜尋框輸入 r/R)
        QShortcut(QKeySequence("Ctrl+R"), self).activated.connect(self.refresh_today)
        QShortcut(QKeySequence("Ctrl+F"), self).activated.connect(
            self._focus_search)
        QShortcut(QKeySequence("Esc"), self).activated.connect(self._clear_search)
        self._install_search_debounce()

    def _install_search_debounce(self):
        """搜尋輸入 debounce：連續打字時只在停頓後重繪一次(P1-4)。"""
        self._search_timer = QTimer(self)
        self._search_timer.setSingleShot(True)
        self._search_timer.setInterval(220)
        self._search_timer.timeout.connect(self._on_search_debounce)

    def _focus_search(self):
        """Ctrl+F：焦點移到搜尋框並全選。"""
        if hasattr(self, "search_edit"):
            self.search_edit.setFocus()
            self.search_edit.selectAll()

    def _clear_search(self):
        """Esc：清空搜尋(若無搜尋字串則不動作，避免與其他 Esc 行為衝突)。"""
        if hasattr(self, "search_edit") and self.search_edit.text():
            self.search_edit.clear()

    def _on_search_debounce(self):
        self._page = 0
        self._refresh_view()

    # ------------------------------------------------------------------ #
    # 跨日自動換日(修正：停留過夜後首頁仍停在昨天)
    # ------------------------------------------------------------------ #
    def _check_day_rollover(self):
        """系統日期已跨日 → 若目前停在「舊的今天」，自動跳到新的今天。

        只在結束日等於上次的今天(代表使用者沒有特別往前查)時才自動換日，
        避免覆蓋使用者主動選定的歷史日期區間。
        """
        today = date.today()
        if today == self._today_marker:
            return
        was_today = (self._end_date == self._today_marker)
        self._today_marker = today
        if not was_today:
            # 使用者主動選了歷史日期 → 只記錄，不把他拉回今天。
            log.info("已跨日，但結束日 %s 非舊的今天，維持使用者選擇不動",
                     self._end_date)
            return
        self._end_date = today
        self._sync_date_edit(today)
        self.refresh_data()
        self._set_status(
            f"已跨日，查詢日期自動更新為 {today.strftime('%Y/%m/%d')}")
        log.info("首頁已跨日，結束日自動更新為 %s", today.strftime("%Y/%m/%d"))

    def showEvent(self, event):                  # noqa: N802 - Qt 命名
        super().showEvent(event)
        self._check_day_rollover()

    def _sync_update_label(self):
        """顯示資料最後更新時間(P0-9)：屬輔助資訊，固定放在狀態列右側。"""
        if not hasattr(self, "update_lbl"):
            return
        if self._last_refresh is None:
            self.update_lbl.setText("")
            return
        self.update_lbl.setText(
            "最後更新：" + self._last_refresh.strftime("%Y/%m/%d %H:%M"))

    # ------------------------------------------------------------------ #
    # 日期來源
    # ------------------------------------------------------------------ #
    @staticmethod
    def _to_date(qdate: QDate) -> date:
        return date(qdate.year(), qdate.month(), qdate.day())

    def _current_end_date(self) -> date:
        return self._end_date or self._to_date(self.date_edit.date())

    def _current_days(self) -> int:
        return int(_RANGE_DAYS.get(self._range_key, 0))

    def _set_status(self, text: str):
        self.status_lbl.setText(text or "")

    def _sync_date_edit(self, value: date):
        self.date_edit.blockSignals(True)
        self.date_edit.setDate(QDate(value.year, value.month, value.day))
        self.date_edit.blockSignals(False)

    def _sync_range_edit(self, key):
        """以程式切換目前快捷(不重繪；由呼叫端自行重繪)。舊值會先轉換。"""
        key = key if key in _RANGE_DAYS else range_key_from_legacy(key)
        self._range_key = key
        for k, btn in getattr(self, "quick_by_key", {}).items():
            btn.setChecked(k == key)
        self._sync_date_enabled()

    def set_range(self, key, refresh: bool = True):
        """切換快捷範圍(不改結束日)；舊版範圍值(「當日」、天數…)會自動轉換。"""
        self._sync_range_edit(key)
        self._page = 0
        if refresh:
            self.refresh_data()

    def current_range(self) -> str:
        return self._range_key

    def _on_date_changed(self, _qdate: QDate):
        """使用者自選日期 → 以該日為結束日、沿用目前快捷的天數重新統計。"""
        self._end_date = self._to_date(self.date_edit.date())
        self._page = 0
        self.refresh_data()

    # ------------------------------------------------------------------ #
    # P1：日期快捷篩選 / 搜尋 / 排序 / 分頁 / 快捷鍵
    # ------------------------------------------------------------------ #
    def apply_quick_key(self, key: str):
        """日期快捷：結束日設為今天並套用對應範圍(「全部」不改日期)。"""
        key = key if key in _RANGE_DAYS else range_key_from_legacy(key)
        if key != RANGE_ALL:
            self._end_date = date.today()
            self._sync_date_edit(self._end_date)
        self.set_range(key)

    def apply_quick_filter(self, days: int, is_month: bool = False):
        """相容舊呼叫：依天數/本月套用快捷。"""
        self.apply_quick_key(RANGE_MONTH if is_month
                             else range_key_from_legacy(int(days)))

    def current_period(self):
        """目前首頁期間 (start, end)；「全部」回 (None, None)。"""
        end = self._current_end_date()
        if self._range_key == RANGE_ALL:
            return None, None
        if self._range_key == RANGE_MONTH:
            return date(end.year, end.month, 1), end
        return helpers.date_window(end, self._current_days())

    def open_full_statistics(self):
        """切到統計分析頁並帶入相同期間(不改使用者記在設定的統計期間)。"""
        win = self.window()
        stats = getattr(win, "stats", None)
        if stats is None or not hasattr(win, "switch_page"):
            return False
        start, end = self.current_period()
        try:
            if start is None:
                stats.set_period("全部", save=False)
            elif self._range_key == RANGE_MONTH and end == date.today():
                stats.set_period("本月", save=False)
            else:
                stats.set_period("自訂", start, end, save=False)
        except Exception as exc:          # noqa: BLE001 - 帶入失敗仍切頁
            log.warning("帶入統計期間失敗: %s", exc)
        pages = getattr(win, "pages", None)
        win.switch_page(pages.index(stats) if pages and stats in pages else 3)
        return True

    def _on_search_changed(self, _text: str):
        """搜尋變更 → 以 debounce 重繪列表(P1-4)，避免每打一個字就重繪。"""
        self._page = 0
        timer = getattr(self, "_search_timer", None)
        if timer is None:                    # 尚未建立 timer 時直接重繪
            self._refresh_view()
            return
        timer.start()

    def _search_text(self) -> str:
        if not hasattr(self, "search_edit"):
            return ""
        return self.search_edit.text().strip().lower()

    def _apply_search(self, rows):
        """依搜尋字串過濾列表；只影響「列表顯示」，統計卡片不受影響(P1-4)。"""
        q = self._search_text()
        if not q:
            return list(rows)
        out = []
        for r in rows:
            hay = "|".join([r.customer or "", r.company or "",
                            r.document_number or "", r.shipment_type or "",
                            r.report_type or "", r.display_date or "",
                            r.merged_box or "", r.transport or ""]).lower()
            if q in hay:
                out.append(r)
        return out

    def _sort_key(self, col: int):
        """回傳排序用 key 函式(P1-3)。

        日期/數量/箱數 用數值排序(避免字串排序造成 1000 < 99)；
        公司/出通單號 用文字排序。排序只在 UI 層，不動資料順序。
        v1.10.6：補上出口/國內、報告類型、登錄時間三欄(先前點了箭頭會變但順序不動)；
        每欄最後加紀錄編號，同值的紀錄在降冪時也會跟著反過來，順序固定。
        """
        rid = lambda r: r.record_id or 0                      # noqa: E731
        if col == COL_DATE:
            return lambda r: (helpers.record_date(r) or date.min, rid(r))
        if col == COL_QTY:
            return lambda r: (int(r.quantity or 0), rid(r))
        if col == COL_BOX:
            return lambda r: (int(r.box_count or 0), rid(r))
        if col == COL_COMPANY:
            return lambda r: (r.company or "", rid(r))
        if col == COL_DOC:
            return lambda r: (r.document_number or "", rid(r))
        if col == COL_CUSTOMER:
            return lambda r: (r.customer or "", rid(r))
        if col == COL_SHIP:
            return lambda r: (r.shipment_type or "", r.transport or "", rid(r))
        if col == COL_REPORT:
            return lambda r: (r.report_type or "", rid(r))
        if col == COL_CREATED:
            # 有時間的依時間；只有文字(舊資料)的排在後面依文字；都沒有的排最前。
            return lambda r: ((2, r.created_at, "") if r.created_at is not None
                              else (1, datetime.min, r.created_at_text)
                              if r.created_at_text else (0, datetime.min, ""),
                              rid(r))
        return lambda r: (rid(r),)

    def _apply_sort(self, rows):
        if self._sort_col is None:
            return list(rows)
        try:
            return sorted(rows, key=self._sort_key(self._sort_col),
                          reverse=self._sort_desc)
        except Exception as exc:             # pragma: no cover - 保險
            log.warning("首頁排序失敗(欄 %s): %s", self._sort_col, exc)
            return list(rows)

    def on_sort_changed(self, col: int):
        """點表頭排序(P1-3)：同欄再點一次切換升/降冪。"""
        if col < 0:
            return
        if self._sort_col == col:
            self._sort_desc = not self._sort_desc
        else:
            self._sort_col, self._sort_desc = col, False
        self._page = 0
        self._refresh_view()
        self.table.horizontalHeader().setSortIndicator(
            col, Qt.DescendingOrder if self._sort_desc else Qt.AscendingOrder)

    def goto_page(self, page: int):
        """切換分頁(P1-5)；超出範圍時自動夾在合法區間。"""
        total = self._total_pages()
        self._page = max(0, min(int(page), total - 1))
        self._fill_table()
        self._refresh_count_label()

    def _total_pages(self) -> int:
        """目前列表資料的總頁數(至少 1 頁)。"""
        return max(1, (len(getattr(self, "_range_rows", []))
                       + PAGE_SIZE - 1) // PAGE_SIZE)

    def _refresh_count_label(self):
        """更新筆數顯示(P0-10)與空狀態(P0-8)，與分頁狀態保持一致。"""
        if not hasattr(self, "count_lbl"):
            return
        listed = len(getattr(self, "_range_rows", []))
        if listed > PAGE_SIZE:
            start_i = self._page * PAGE_SIZE
            shown = min(listed - start_i, PAGE_SIZE)
            self.count_lbl.setText(
                f"顯示第 {start_i + 1}~{start_i + shown} / 共 {listed} 筆")
        else:
            self.count_lbl.setText(f"共 {listed} 筆")
        self.count_lbl.setToolTip("統計卡片為整個區間；列表依搜尋/排序後分頁顯示。")
        # 空狀態文字需依「有無搜尋條件」給不同說明
        self.empty_lbl.setText("找不到符合條件的紀錄"
                               if self._search_text()
                               else "此區間沒有紀錄")
        self.empty_lbl.setVisible(listed == 0)
        self._update_pager()

    def pager_shown(self) -> bool:
        """分頁列是否應顯示(供測試/邏輯判斷；不看祖先可見性)。"""
        return bool(getattr(self, "_pager_wanted", False))

    def _update_pager(self):
        """更新分頁控制顯示；資料量未達門檻時整列隱藏(P1-5)。"""
        if not hasattr(self, "pager"):
            return
        total_rows = len(getattr(self, "_range_rows", []))
        if total_rows < PAGING_MIN_ROWS:
            self._pager_wanted = False
            self.pager.setVisible(False)
            return
        total = self._total_pages()
        self._page = max(0, min(self._page, total - 1))
        self._pager_wanted = True
        self.pager.setVisible(True)
        self.page_lbl.setText(
            f"第 {self._page + 1} / {total} 頁（每頁 {PAGE_SIZE} 筆）")
        self.page_prev.setEnabled(self._page > 0)
        self.page_next.setEnabled(self._page < total - 1)

    def _sync_date_enabled(self):
        """範圍＝「全部」時，結束日不參與篩選，停用以避免誤解(P0-1)。"""
        if not hasattr(self, "date_edit"):
            return
        is_all = self._range_key == RANGE_ALL
        self.date_edit.setEnabled(not is_all)
        self.date_edit.setToolTip(
            "範圍為「全部」時不需指定日期。" if is_all
            else "以此日為查詢區間的結束日。")

    # ------------------------------------------------------------------ #
    # 讀取
    # ------------------------------------------------------------------ #
    def _read_all(self):
        """重新讀取資料庫全部紀錄；失敗回 None 並提示(唯讀，不寫入)。"""
        ctx = self.context
        if not ctx.has_database():
            ctx.current_records = []
            self._set_status("尚無資料：請至［設定］從 Excel 匯入或建立空白資料庫。")
            return None
        try:
            # list_records 成功或失敗都會自行關閉 workbook(檔案 handle/資源)。
            recs = ctx.make_repository().list_records()
        except FileNotFoundError as exc:
            self._set_status("找不到資料庫檔")
            QMessageBox.warning(self, "讀取失敗", str(exc))
            return None
        except StorageLockedError as exc:
            self._set_status("資料庫使用中")
            QMessageBox.warning(self, "讀取失敗", str(exc))
            return None
        except Exception as exc:
            log.error("首頁讀取失敗: %s", exc)
            self._set_status("讀取失敗")
            QMessageBox.warning(self, "讀取失敗", f"讀取資料庫失敗：{exc}")
            return None
        ctx.current_records = recs
        return recs

    @staticmethod
    def _latest_date_of(recs) -> date | None:
        return max((d for d in (helpers.record_date(r) for r in recs or [])
                    if d is not None), default=None)

    def _store_refresh_time(self):
        """記錄「成功讀取資料」的時間，供狀態列顯示。"""
        self._last_refresh = datetime.now()
        self._sync_update_label()

    def refresh_today(self):
        """刷新(F5/Ctrl+R)：重新讀取資料並切到今天(結束日＝系統今日、快捷＝今天)。

        也就是刷新後看到的就是「今天的紀錄」與今日統計，並通知其他資料頁同步更新。
        """
        recs = self._read_all()
        if recs is None:
            return
        self._store_refresh_time()
        self._latest_date = self._latest_date_of(recs)
        self._today_marker = date.today()
        self._end_date = self._today_marker
        self._page = 0
        self._sync_date_edit(self._end_date)
        self._sync_range_edit(RANGE_TODAY)
        self._render(recs)
        # 通知其他資料頁同步新讀取的 context.current_records（排除自己避免重複重繪）
        win = self.window()
        if win is not self and hasattr(win, "pages"):
            from src.ui.settings_page import SettingsPage
            for page in win.pages:
                if page is self or isinstance(page, SettingsPage):
                    continue
                try:
                    page.refresh_data()
                except Exception as exc:
                    log.warning("同步刷新其他頁面失敗 (%s): %s",
                                type(page).__name__, exc)
        today_rows = helpers.filter_by_date_window(recs, self._end_date, 1)
        self._set_status(
            f"已刷新｜今天 {self._end_date.strftime('%Y/%m/%d')}"
            f"｜{len(today_rows)} 筆")

    def goto_today(self):
        """把結束日設為系統今日、快捷切到「今天」並重新統計(不重新讀檔)。"""
        self.apply_quick_key(RANGE_TODAY)

    def refresh_data(self):
        """頁面刷新：不重新讀檔，依目前選擇的日期/範圍重新統計與顯示。"""
        if self._end_date is None:
            # 首頁＝今日作業：第一次顯示一律以今天為結束日
            self._latest_date = self._latest_date_of(self.context.current_records)
            self._end_date = date.today()
            self._sync_date_edit(self._end_date)
        self._render(self.context.current_records)

    # ------------------------------------------------------------------ #
    # 顯示
    # ------------------------------------------------------------------ #
    def _render(self, recs):
        end = self._current_end_date()
        days = self._current_days()
        if self._range_key == RANGE_MONTH:
            # 本月：結束日所在月份 1 日 ~ 結束日(沿用 filter_by_date_window)
            days = (end - date(end.year, end.month, 1)).days + 1
        if days <= 0:
            start, rows = None, list(recs or [])
        else:
            start, end = helpers.date_window(end, days)
            rows = helpers.filter_by_date_window(recs, end, days)

        self.data_labels["range"].setText(str(len(rows)))
        self.data_labels["export"].setText(
            str(sum(1 for r in rows if r.shipment_type == "出口")))
        self.data_labels["domestic"].setText(
            str(sum(1 for r in rows if r.shipment_type == "國內")))
        # 數量／箱數統計：整個區間加總(不限列表顯示筆數)
        # 數量以 K / KK 呈現；完整數字放在 tooltip 與卡片附註(P0-3)。
        total_qty = sum(int(r.quantity or 0) for r in rows)
        # 箱數合計：併箱去重(同客戶名稱+同併箱代號只計 1 箱)
        total_box = helpers.effective_box_count(rows)
        qty_lbl = self.data_labels["quantity"]
        qty_lbl.setText(helpers.format_qty(total_qty))
        full_qty = f"{total_qty:,}"
        qty_lbl.setToolTip(full_qty)
        # 附註只在「有縮寫」時出現(444 本身就無歧義，不需重複顯示)
        self._set_card_sub("quantity", full_qty if total_qty >= 1000 else "")
        self.data_labels["boxes"].setText(f"{total_box:,}")
        self.data_labels["boxes"].setToolTip(f"{total_box:,}")

        # 列表：搜尋(P1-4) → 排序(P1-3) 後再分頁顯示(P1-5)
        # ※ 統計卡片(P0)一律以「整個區間」為準，完全不受搜尋/排序/分頁影響。
        self._range_raw = list(rows)                     # 保留未篩選來源
        self._range_rows = self._apply_sort(self._apply_search(rows))
        self._fill_table()
        self._refresh_count_label()
        if len(self._range_rows) == 0:
            self.empty_lbl.setText("找不到符合條件的紀錄"
                                   if self._search_text()
                                   else "此區間沒有紀錄")

        span = ("全部資料" if start is None
                else f"{start.strftime('%Y/%m/%d')} ~ {end.strftime('%Y/%m/%d')}")
        self._set_status(f"{self._range_key}｜{span}｜共 {len(rows)} 筆"
                         + self._out_of_window_hint())
        self._sync_update_label()

    def _out_of_window_hint(self) -> str:
        """狀態列附註：說明「為何紀錄管理看得到、首頁卻沒列入」的日期年份異常筆數。

        2026/09 修正：首頁以「完整日期」過濾區間，紀錄管理以顯示為主，
        若資料有年份打錯的列(例 2026 → 2027)，兩頁筆數就會不同步。
        此處只提示、不修改任何資料；無異常時回空字串(狀態列維持原樣)。
        """
        extra, dates = helpers.find_out_of_window_dates(
            self.context.current_records)
        if not extra:
            return ""
        shown = "、".join(d.strftime("%Y/%m/%d") for d in dates[:3])
        if len(dates) > 3:
            shown += "…"
        return (f"｜⚠ {len(extra)} 筆日期年份異常({shown})，"
                "未列入本區間，請至［紀錄管理］核對")

    def _refresh_view(self):
        """只重繪「列表」(搜尋/排序/分頁切換用)，不重算統計卡片。

        來源是「未搜尋前」的區間資料(_range_raw)，避免對已搜尋結果
        再搜尋一次造成結果被逐步縮小。
        """
        raw = getattr(self, "_range_raw", None)
        if raw is None:
            return
        self._range_rows = self._apply_sort(self._apply_search(raw))
        self._fill_table()
        self._refresh_count_label()

    # ------------------------------------------------------------------ #
    # 雙擊 / Enter 開啟編輯(2026/11)
    # ------------------------------------------------------------------ #
    def record_at_row(self, row: int):
        """表格第 row 列對應的紀錄(考慮分頁)；超出範圍回 None。"""
        rows = getattr(self, "_range_rows", [])
        i = self._page * PAGE_SIZE + int(row)
        if row < 0 or row >= self.table.rowCount() or i >= len(rows):
            return None
        return rows[i]

    def edit_row(self, row: int) -> bool:
        """開啟該列紀錄的 RecordEditDialog(與紀錄管理「修改/查看」相同)；
        關閉後所有資料頁同步更新，並保留捲動位置與選取列。"""
        rec = self.record_at_row(row)
        if rec is None:
            return False
        from src.ui.record_edit_dialog import RecordEditDialog
        scroll = self.table.verticalScrollBar().value()
        dlg = RecordEditDialog(rec, self.context, parent=self)
        try:
            dlg.exec()
            changed = getattr(dlg, "data_changed", True)
        finally:
            dlg.deleteLater()
        if changed:
            win = self.window()
            fn = (getattr(win, "refresh_data_pages", None)
                  or getattr(win, "refresh_all_pages", None))
            if callable(fn) and win is not self:
                fn()
            else:
                self.refresh_data()
            self._restore_row(rec.record_id, row, scroll)
        return True

    def _restore_row(self, record_id, fallback_row: int, scroll: int):
        target = fallback_row
        start = self._page * PAGE_SIZE
        for i in range(self.table.rowCount()):
            r = self._range_rows[start + i] if start + i < len(self._range_rows) else None
            if r is not None and record_id is not None and r.record_id == record_id:
                target = i
                break
        if self.table.rowCount():
            self.table.setCurrentCell(min(target, self.table.rowCount() - 1), 0)
        self.table.verticalScrollBar().setValue(scroll)

    def _set_card_sub(self, key: str, text: str):
        """設定卡片附註文字(例如數量的完整數字)；空字串就隱藏，避免留白。"""
        lbl = self.data_subs.get(key)
        if lbl is None:
            return
        lbl.setText(text or "")
        lbl.setVisible(bool(text))

    def _fill_table(self):
        """依目前分頁填入列表(P1-5)。

        對齊與字體規則交由 widgets.table_style 統一處理(P0-4/P0-5)：
        日期置中、數量/箱數右對齊、出通單號等寬字體。
        """
        rows = getattr(self, "_range_rows", [])
        total = max(1, (len(rows) + PAGE_SIZE - 1) // PAGE_SIZE)
        self._page = max(0, min(self._page, total - 1))
        start = self._page * PAGE_SIZE
        show = rows[start:start + PAGE_SIZE]
        self.table.setRowCount(len(show))
        for i, r in enumerate(show):
            qty_text = _qty_text(r.quantity)
            ship_text = (f"{r.shipment_type} {r.transport}".strip()
                         if r.shipment_type else (r.transport or ""))
            vals = [r.display_date if r.date else "", r.customer, r.company,
                    r.document_number, ship_text, r.report_type,
                    qty_text, helpers.box_display(r.box_count, r.merged_box),
                    r.display_created_at]
            tips = {}
            if r.quantity:
                tips[COL_QTY] = f"{int(r.quantity):,}"   # 完整數量
            if r.box_count:
                tips[COL_BOX] = f"{int(r.box_count):,}"
            if r.merged_box:
                note = f"併箱代號：{r.merged_box}（同客戶＋同代號合計 1 箱）"
                tips[COL_BOX] = (tips.get(COL_BOX, "") + "\n" + note).strip()
            if r.document_number:
                tips[COL_DOC] = r.document_number        # 長單號被截斷時可看全貌
            fill_row(self.table, i, vals, mono_columns=MONO_COLS,
                     center_columns=CENTER_COLS, right_columns=RIGHT_COLS,
                     tooltips=tips)
        autosize(self.table, min_widths=MIN_WIDTHS)
