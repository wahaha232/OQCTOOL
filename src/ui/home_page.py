"""
首頁(提示詞 §40)
顯示指定日期區間的統計卡片與該區間內的紀錄。

新增(2026/09)：
  1. 刷新功能：重新讀取 Excel，並自動以「系統當天」為區間結束日、
     範圍切到「當日」，也就是刷新即讀取「今天的紀錄」。
  2. 最近日期：可一鍵跳到 Excel 內最新紀錄日期(維持原本行為的次要按鈕)。
  3. 指定讀取日期：可自選區間結束日(搭配往前天數)，只統計/顯示該區間資料。
  4. 列表最多顯示 30 筆(統計卡片仍以整個區間為準)。
  5. 自動刷新(2026/09 需求 6)：可於［設定］設定間隔秒數，時間到自動重新
     讀取 Excel；若 Excel 被鎖定/暫時讀不到，只提示狀態、不會中斷操作，
     且「不會」重設使用者目前選的日期區間與範圍。
統計與列表皆只取「所選日期區間」內的紀錄，不會寫入 Excel。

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
from PySide6.QtWidgets import (QComboBox, QDateEdit, QFrame, QGridLayout,
                               QHBoxLayout, QLabel, QLineEdit,
                               QMessageBox, QPushButton, QTableWidget,
                               QVBoxLayout, QWidget)

from src.services.excel_service import ExcelLockedError
from src.ui.app_context import AppContext
from src.ui.widgets import autosize, fill_row, setup_table
from src.utils import helpers
from src.utils.logger import get_logger

log = get_logger("home")

# P1-1：日期快捷篩選(常用選項一鍵切換；手動日期篩選仍完整保留)
#   (按鈕文字, 往前天數, 是否為「本月」特殊區間)
QUICK_FILTERS = [("今天", 1, False), ("近 7 天", 7, False),
                 ("近 30 天", 30, False), ("本月", 0, True)]

# 首頁可選的「往前天數」(含結束日)；0 = 全部資料
RANGE_OPTIONS = [("當日", 1), ("近 7 天", 7), ("近 30 天", 30), ("全部", 0)]
DEFAULT_RANGE_START = 1        # 預設顯示「近 7 天」
RANGE_INDEX_TODAY = 0          # 「當日」在 RANGE_OPTIONS 的索引
RANGE_INDEX_ALL = 3            # 「全部」在 RANGE_OPTIONS 的索引
MAX_TABLE_ROWS = 30            # 列表最多顯示筆數(僅影響顯示，統計仍為全部)
MIN_AUTO_REFRESH_SECS = 5      # 自動刷新最短間隔(避免過度讀檔)
DEFAULT_AUTO_REFRESH_SECS = 60 # 設定頁預設值(與 settings DEFAULTS 一致)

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
        self._latest_date: date | None = None  # Excel 內最新紀錄日期
        self._last_refresh: datetime | None = None   # 上次成功讀取時間
        self._auto_warned = False              # 自動刷新失敗只提示一次
        self._page = 0                         # P1-5：目前分頁(0-based)
        self._sort_col = None                  # P1-3：目前排序欄
        self._sort_desc = False                # P1-3：是否遞減
        self._month_span = 0                   # P1-1：「本月」快捷的區間天數
        self._range_raw = []                   # 目前區間未搜尋前的資料
        self._range_rows = []                  # 搜尋/排序後要顯示的資料
        self._pager_wanted = False             # P1-5：分頁列是否應顯示
        self._today_marker = date.today()      # 跨日偵測(自動刷新／回到首頁時)
        self._build()
        self._install_shortcuts()
        self._setup_auto_refresh()
        self._sync_date_enabled()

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
        # P1-3：點表頭排序(UI 層排序，重用既有資料順序，不動 Excel)
        hh = self.table.horizontalHeader()
        hh.setSectionsClickable(True)
        hh.setSortIndicatorShown(True)
        hh.sectionClicked.connect(self.on_sort_changed)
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
        self.page_prev = QPushButton("‹ 上一頁")
        self.page_prev.clicked.connect(lambda: self.goto_page(self._page - 1))
        self.page_next = QPushButton("下一頁 ›")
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
        self.date_edit = QDateEdit()
        self.date_edit.setCalendarPopup(True)
        self.date_edit.setDisplayFormat("yyyy/MM/dd")
        self.date_edit.setDate(QDate.currentDate())
        self.date_edit.setMinimumWidth(126)     # 避免 yyyy/MM/dd 被截斷
        self.date_edit.dateChanged.connect(self._on_date_changed)
        row.addWidget(self.date_edit)

        row.addWidget(QLabel("範圍:"))
        self.range_combo = QComboBox()
        for cap, days in RANGE_OPTIONS:
            self.range_combo.addItem(cap, days)
        self.range_combo.setCurrentIndex(DEFAULT_RANGE_START)
        self.range_combo.setMinimumWidth(104)
        self.range_combo.currentIndexChanged.connect(self._on_range_changed)
        row.addWidget(self.range_combo)

        self.btn_today = QPushButton("&今天")
        self.btn_today.setToolTip("把結束日設為系統今日並重新統計。")
        self.btn_today.clicked.connect(self.goto_today)
        row.addWidget(self.btn_today)

        self.btn_refresh = QPushButton("↻ 刷新(&F5)")
        self.btn_refresh.setObjectName("Primary")
        self.btn_refresh.setToolTip(
            "重新讀取 Excel，並以系統今日為結束日，只看「今天的紀錄」。")
        self.btn_refresh.clicked.connect(self.refresh_today)
        row.addWidget(self.btn_refresh)

        self.btn_latest = QPushButton("最近日期")
        self.btn_latest.setToolTip(
            "重新讀取 Excel，並跳到資料中「最近的日期」，方便查看最後登打的紀錄。")
        self.btn_latest.clicked.connect(self.refresh_latest)
        row.addWidget(self.btn_latest)

        row.addStretch(1)

        # ---------- 同一列：日期快捷篩選 (P1-1，原本獨立一列，現併入以省高度) ----------
        row.addWidget(QLabel("快捷:"))
        self.quick_buttons = []
        for text, days, is_month in QUICK_FILTERS:
            qb = QPushButton(text)
            qb.setObjectName("Quick")
            qb.setToolTip(("查詢本月（1 日至月底）" if is_month
                           else f"以結束日往前 {days} 天"))
            qb.clicked.connect(
                lambda _=False, d=days, m=is_month: self.apply_quick_filter(d, m))
            row.addWidget(qb)
            self.quick_buttons.append(qb)
        outer.addLayout(row)

        # ---------- 第二列：資料狀態 / 最後更新 ----------
        info = QHBoxLayout()
        info.setSpacing(8)
        self.update_lbl = QLabel("")            # 最後更新時間(P0-9)
        self.update_lbl.setObjectName("Hint")
        info.addWidget(self.update_lbl)
        info.addStretch(1)
        self.auto_lbl = QLabel("")
        self.auto_lbl.setObjectName("Hint")
        info.addWidget(self.auto_lbl)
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
        core = [("range", "區間總筆數", True),
                ("export", "區間出口", False),
                ("domestic", "區間國內", False)]
        detail = [("companies", "區間公司數", False),
                  ("quantity", "區間數量合計", False),
                  ("boxes", "區間箱數合計", False)]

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
        for c in range(3):
            grid.setColumnStretch(c, 1)          # 六張卡等寬，視覺對齊
        self.data_labels = data
        self.data_subs = subs
        return grid

    def _install_shortcuts(self):
        QShortcut(QKeySequence("F5"), self).activated.connect(self.refresh_today)
        # P1-6：少量實用快捷鍵(R 重新讀取、Ctrl+F 搜尋)
        QShortcut(QKeySequence("R"), self).activated.connect(self.refresh_today)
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
    # 自動刷新(需求 6：間隔由［設定］頁決定)
    # ------------------------------------------------------------------ #
    def _setup_auto_refresh(self):
        """建立計時器，並依目前設定啟動(預設關閉＝維持原手動刷新行為)。"""
        self._auto_timer = QTimer(self)
        self._auto_timer.setTimerType(Qt.CoarseTimer)
        self._auto_timer.timeout.connect(self._on_auto_tick)
        self.apply_auto_refresh_settings()

    def apply_auto_refresh_settings(self):
        """重新讀取設定並套用自動刷新(設定頁按「套用並存檔」後會呼叫)。

        回傳實際使用的間隔秒數(0 = 未啟用)。設定值 < 最短間隔時以最短間隔計。
        """
        settings = self.context.settings
        enabled = settings.get_bool("auto_refresh_enabled", False)
        secs = settings.get_int("auto_refresh_secs", DEFAULT_AUTO_REFRESH_SECS)
        if secs < MIN_AUTO_REFRESH_SECS:
            secs = DEFAULT_AUTO_REFRESH_SECS
        self._auto_secs = secs if enabled else 0
        if self._auto_secs:
            self._auto_timer.start(self._auto_secs * 1000)
            log.info("首頁自動刷新已啟用：每 %d 秒", self._auto_secs)
        else:
            self._auto_timer.stop()
        self._sync_auto_label()
        return self._auto_secs

    def _auto_refresh_secs(self) -> int:
        return getattr(self, "_auto_secs", 0)

    def _on_auto_tick(self):
        """時間到：重新讀取 Excel(不改變使用者選的日期範圍)。"""
        self._check_day_rollover()
        self._silent_reload()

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
        self._sync_auto_label()          # 「自動刷新」提示的上次更新時間也要更新
        self._set_status(
            f"已跨日，查詢日期自動更新為 {today.strftime('%Y/%m/%d')}")
        log.info("首頁已跨日，結束日自動更新為 %s", today.strftime("%Y/%m/%d"))

    def showEvent(self, event):                  # noqa: N802 - Qt 命名
        super().showEvent(event)
        self._check_day_rollover()

    def _silent_reload(self):
        """背景式重讀：沿用目前日期區間，失敗只在狀態列提示、不跳視窗。"""
        if not self.context.excel_path:
            return
        try:
            self.context.reload()
        except Exception as exc:               # pragma: no cover - 保險
            log.warning("自動刷新失敗: %s", exc)
            self._auto_failed("自動刷新失敗")
            return
        if self.context.last_error:
            self._auto_failed("自動刷新失敗（Excel 可能被鎖定）")
            return
        self._auto_warned = False
        self._last_refresh = datetime.now()    # 自動刷新也算一次成功讀取
        self.refresh_data()                    # 只重繪，不重設日期/範圍
        self._sync_auto_label()

    def _auto_failed(self, text: str):
        """自動刷新失敗：狀態列低調提示一次，避免中斷使用者操作。"""
        if self._auto_warned:
            return
        self._auto_warned = True
        self._set_status(text)

    def _sync_auto_label(self):
        """右側狀態列附註自動刷新狀態；近 60 秒內才標示「上次更新」。"""
        if not hasattr(self, "auto_lbl"):
            return
        if not self._auto_refresh_secs():
            self.auto_lbl.setText("自動刷新：關")
            return
        text = f"自動刷新：每 {self._auto_refresh_secs()} 秒"
        if self._last_refresh is not None and \
                (datetime.now() - self._last_refresh).total_seconds() < 60:
            text += f"｜上次更新 {self._last_refresh.strftime('%H:%M:%S')}"
        self.auto_lbl.setText(text)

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
        return int(self.range_combo.currentData() or 0)

    def _set_status(self, text: str):
        self.status_lbl.setText(text or "")

    def _sync_date_edit(self, value: date):
        self.date_edit.blockSignals(True)
        self.date_edit.setDate(QDate(value.year, value.month, value.day))
        self.date_edit.blockSignals(False)

    def _sync_range_edit(self, index: int):
        """以程式切換範圍選單，不觸發 currentIndexChanged(由呼叫端自行重繪)。"""
        self.range_combo.blockSignals(True)
        self.range_combo.setCurrentIndex(index)
        self.range_combo.blockSignals(False)

    def _on_date_changed(self, _qdate: QDate):
        """使用者自選日期 → 立即以該日為結束日重新統計。"""
        self._end_date = self._to_date(self.date_edit.date())
        self._month_span = 0            # 手動改日期 → 離開「本月」快捷模式
        self._page = 0
        self.refresh_data()

    def _on_range_changed(self, _index: int):
        """使用者切換範圍 → 重新統計；範圍為「全部」時日期無作用，予以停用(P0-1)。"""
        self._month_span = 0            # 手動改範圍 → 離開「本月」快捷模式
        self._sync_date_enabled()
        self._page = 0
        self.refresh_data()

    # ------------------------------------------------------------------ #
    # P1：日期快捷篩選 / 搜尋 / 排序 / 分頁 / 快捷鍵
    # ------------------------------------------------------------------ #
    def apply_quick_filter(self, days: int, is_month: bool = False):
        """日期快捷篩選(P1-1)：一鍵套用常用區間；手動日期篩選仍完整保留。

        - is_month=True：「本月」＝結束日設為今日、範圍＝全部筆數但只留本月
          (做法：設結束日為今日並用「近 30 天」以外的月界處理)。
        - 其他：以「今天」為結束日，套用對應的往前天數。
        不會改動任何統計公式，只是把既有的日期/範圍控制設成對應值。
        """
        self._end_date = date.today()
        self._sync_date_edit(self._end_date)
        if is_month:
            # 本月：以「本月 1 日」為起、今日為結束 → 以天數換算套用既有區間邏輯
            first = date(self._end_date.year, self._end_date.month, 1)
            span = (self._end_date - first).days + 1
            self._month_span = span
            self._sync_range_edit(RANGE_INDEX_ALL)
            self._active_quick = "本月"
        else:
            self._month_span = 0
            idx = next((i for i, (_c, d) in enumerate(RANGE_OPTIONS)
                        if d == days), DEFAULT_RANGE_START)
            self._sync_range_edit(idx)
            self._active_quick = next((c for c, d, m in QUICK_FILTERS
                                       if d == days and not m), "")
        self._sync_date_enabled()
        self._page = 0
        self.refresh_data()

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
        公司/出通單號 用文字排序。排序只在 UI 層，不動 Excel 資料順序。
        """
        if col == COL_DATE:
            return lambda r: (helpers.record_date(r) or date.min,)
        if col == COL_QTY:
            return lambda r: (int(r.quantity or 0),)
        if col == COL_BOX:
            return lambda r: (int(r.box_count or 0),)
        if col == COL_COMPANY:
            return lambda r: ((r.company or ""),)
        if col == COL_DOC:
            return lambda r: ((r.document_number or ""),)
        if col == COL_CUSTOMER:
            return lambda r: ((r.customer or ""),)
        return lambda r: ("",)

    def _apply_sort(self, rows):
        if self._sort_col is None:
            return list(rows)
        try:
            return sorted(rows, key=self._sort_key(self._sort_col),
                          reverse=self._sort_desc)
        except Exception:                    # pragma: no cover - 保險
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
        is_all = self.range_combo.currentIndex() == RANGE_INDEX_ALL
        self.date_edit.setEnabled(not is_all)
        self.date_edit.setToolTip(
            "範圍為「全部」時不需指定日期。" if is_all
            else "以此日為查詢區間的結束日。")

    # ------------------------------------------------------------------ #
    # 讀取
    # ------------------------------------------------------------------ #
    def _read_all(self):
        """重新讀 Excel 全部紀錄；失敗回 None 並提示(唯讀，不寫檔)。"""
        ctx = self.context
        if not ctx.excel_path:
            self._set_status("尚未選擇 Excel，請至［設定］選擇。")
            return None
        try:
            svc = ctx.make_service()
            try:
                svc.load()
                recs = svc.read_all()
            finally:
                # 讀取失敗時也要關閉 workbook(否則檔案 handle/資源未釋放)。
                svc.close()
        except FileNotFoundError as exc:
            self._set_status("找不到 Excel 檔")
            QMessageBox.warning(self, "讀取失敗", str(exc))
            return None
        except ExcelLockedError as exc:
            self._set_status("Excel 被鎖定")
            QMessageBox.warning(self, "讀取失敗", str(exc))
            return None
        except Exception as exc:
            log.error("首頁讀取失敗: %s", exc)
            self._set_status("讀取失敗")
            QMessageBox.warning(self, "讀取失敗", f"讀取 Excel 失敗：{exc}")
            return None
        ctx.current_records = recs
        return recs

    @staticmethod
    def _latest_date_of(recs) -> date | None:
        return max((d for d in (helpers.record_date(r) for r in recs or [])
                    if d is not None), default=None)

    def _store_refresh_time(self):
        """記錄「成功讀取 Excel」的時間，供狀態列顯示與自動刷新標示。"""
        self._last_refresh = datetime.now()
        self._sync_auto_label()

    def refresh_today(self):
        """刷新：重新讀取 Excel，結束日設為系統今日，範圍切到「當日」。

        也就是刷新後看到的就是「今天的紀錄」與今日統計。
        """
        recs = self._read_all()
        if recs is None:
            return
        self._store_refresh_time()
        self._latest_date = self._latest_date_of(recs)
        self._end_date = date.today()
        self._sync_date_edit(self._end_date)
        self._sync_range_edit(RANGE_INDEX_TODAY)
        self._render(recs)
        today_rows = helpers.filter_by_date_window(recs, self._end_date, 1)
        self._set_status(
            f"已刷新｜今天 {self._end_date.strftime('%Y/%m/%d')}"
            f"｜{len(today_rows)} 筆")

    def refresh_latest(self):
        """重新讀取 Excel，並自動跳到資料中「最近的日期」。"""
        recs = self._read_all()
        if recs is None:
            return
        self._store_refresh_time()
        latest = self._latest_date_of(recs)
        self._latest_date = latest
        self._end_date = latest or date.today()
        self._sync_date_edit(self._end_date)
        self._render(recs)
        if latest is None:
            self._set_status("Excel 尚無含日期的紀錄")
        else:
            self._set_status(f"最近日期：{latest.strftime('%Y/%m/%d')}")

    def goto_today(self):
        """把結束日設為系統今日、範圍切到「當日」並重新統計(不重新讀檔)。"""
        self._end_date = date.today()
        self._sync_date_edit(self._end_date)
        self._sync_range_edit(RANGE_INDEX_TODAY)
        self.refresh_data()

    def refresh_data(self):
        """頁面刷新：不重新讀檔，依目前選擇的日期/範圍重新統計與顯示。"""
        if self._end_date is None:
            recs = self.context.current_records
            latest = self._latest_date_of(recs)
            self._latest_date = latest
            self._end_date = latest or date.today()
            self._sync_date_edit(self._end_date)
        self._render(self.context.current_records)

    # ------------------------------------------------------------------ #
    # 顯示
    # ------------------------------------------------------------------ #
    def _render(self, recs):
        end = self._current_end_date()
        days = self._current_days()
        if days <= 0:
            start, rows = None, list(recs or [])
        else:
            start, end = helpers.date_window(end, days)
            rows = helpers.filter_by_date_window(recs, end, days)

        # P1-1：「本月」快捷篩選 → 以本月 1 日為起、結束日為止(不新增統計公式，
        # 只把既有的 helpers.filter_by_date_window 套用在算好的天數上)。
        month_span = getattr(self, "_month_span", 0)
        if month_span:
            start, end = helpers.date_window(end, month_span)
            rows = helpers.filter_by_date_window(recs, end, month_span)

        self.data_labels["range"].setText(str(len(rows)))
        self.data_labels["export"].setText(
            str(sum(1 for r in rows if r.shipment_type == "出口")))
        self.data_labels["domestic"].setText(
            str(sum(1 for r in rows if r.shipment_type == "國內")))
        self.data_labels["companies"].setText(
            str(len({r.company for r in rows if r.company})))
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
        self._set_status(f"{span}｜{len(rows)} 筆"
                         + (f"（列表最多顯示 {MAX_TABLE_ROWS} 筆）"
                            if len(rows) > MAX_TABLE_ROWS else "")
                         + self._out_of_window_hint())
        self._sync_update_label()

    def _out_of_window_hint(self) -> str:
        """狀態列附註：說明「為何紀錄管理看得到、首頁卻沒列入」的日期年份異常筆數。

        2026/09 修正：首頁以「完整日期」過濾區間，紀錄管理以顯示為主，
        若 Excel 有年份打錯的列(例 2026 → 2027)，兩頁筆數就會不同步。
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
