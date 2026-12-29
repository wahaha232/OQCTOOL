"""
快速登打(提示詞 §17-24、§41-42)。
核心：輸入出通單號 → 即時自動判別公司(CompanyDetector)，公司欄位 Read-Only。
儲存流程走 ValidationService + RecordRepository(含鎖定/備份)。
"""
from __future__ import annotations

from datetime import datetime

from PySide6.QtCore import QDate, QTimer, QStringListModel, Qt, Signal
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QButtonGroup,
                               QComboBox, QCompleter, QFrame,
                               QGridLayout, QHBoxLayout, QHeaderView, QLabel,
                               QLineEdit, QMessageBox, QTableWidgetItem,
                               QToolButton, QVBoxLayout, QWidget)
from qfluentwidgets import (CardWidget, CheckBox, FluentIcon, InfoBar,
                            InfoBarPosition, LineEdit, PrimaryPushButton,
                            PushButton, RadioButton, SwitchButton, TableWidget)

from src.ui import icons
from src.models.oqc_record import OQCRecord
from src.services import company_detector as cd
from src.services import keyword_service as kws
from src.services import validation_service as vs
from src.services.record_repository import (DuplicateDocumentError,
                                            RecordConflictError,
                                            StorageLockedError,
                                            StorageReadError,
                                            find_duplicate_in)
from src.ui.app_context import AppContext
from src.ui.keyword_manager_dialog import prompt_new_rule
from src.ui.keyword_warning import show_keyword_reminder
from src.ui.record_edit_dialog import RecordEditDialog
from src.ui.save_confirm import (confirm_before_save, duplicate_item,
                                 keyword_item, merged_box_item)
from src.ui.widgets import NumberBox, SafeDateEdit
from src.utils import helpers
from src.utils.logger import get_logger

log = get_logger("entry")

# 設定鍵：存檔後保留客戶與出貨別(連續登打同一客戶用)，預設不勾。
KEEP_FIELDS_KEY = "entry_keep_fields"


class EntryPage(QWidget):
    wms_scan_requested = Signal(str)
    SAVE_BANNER_MS = 5_000          # 存檔成功提示列顯示多久後自動隱藏
    WMS_PICK_TIMEOUT_MS = 12_000    # 背景 Chrome 未取件的提醒逾時
    WMS_RESULT_TIMEOUT_MS = 75_000  # 取件後未回傳的逾時(須大於擴充功能各步驟逾時總和 65 秒)
    DOC_DUP_DEBOUNCE_MS = 300       # 出通單號即時重複比對的防抖時間
    RECENT_MAX = 5                  # 最近登打清單保留筆數(本次開啟程式後)
    RECENT_HEADERS = ("日期", "客戶", "出通單號", "數量", "箱數", "登錄時間")

    def __init__(self, context: AppContext, parent=None):
        super().__init__(parent)
        self.context = context
        self._company_detected = None
        # 客戶名稱即時提醒：同一個名稱在同一筆登打只提醒一次。
        # 若使用者正用滑鼠按「儲存紀錄」，不跳即時提醒，改由存檔檢查負責。
        self._reminder_timer = QTimer(self)
        self._reminder_timer.setSingleShot(True)
        self._reminder_timer.timeout.connect(self._show_customer_reminder)
        self._pending_reminder_hits = []
        self._last_committed_customer = None
        self._reminded_customer = None
        # 跨日偵測：命名與 HomePage/MainWindow 一致(_today_marker)，
        # 避免同一個概念在不同頁面用不同名字造成誤解。
        # 型別維持 QDate，因為此頁日期欄位是 SafeDateEdit(QDateEdit)。
        self._today_marker = QDate.currentDate()
        # 最近登打：本次開啟程式後存檔的紀錄(新到舊)。
        self._recent: list[OQCRecord] = []
        self._banner_timer = QTimer(self)
        self._banner_timer.setSingleShot(True)
        self._banner_timer.timeout.connect(self._hide_save_banner)
        self._dup_timer = QTimer(self)
        self._dup_timer.setSingleShot(True)
        self._dup_timer.timeout.connect(self._check_doc_duplicate)
        self._wms_picked = ""           # 背景 Chrome 已取件、等待結果的條碼
        self._wms_wait_timer = QTimer(self)
        self._wms_wait_timer.setSingleShot(True)
        self._wms_wait_timer.timeout.connect(self._on_wms_scan_timeout)
        self._build()
        self._install_shortcuts()
        self._setup_day_rollover()

    # ------------------------------------------------------------------ #
    # 跨日自動換日(修正：停留過夜後日期欄位仍停在昨天)
    # ------------------------------------------------------------------ #
    def _setup_day_rollover(self):
        """每 30 秒比對一次系統日期；跨日就自動把日期欄換成新的今天。

        同時也在視窗重新取得焦點時檢查(見 showEvent/focusInEvent)，
        確保即使計時器被系統暫停，回到程式也會立刻換日。
        """
        self._day_timer = QTimer(self)
        self._day_timer.setTimerType(Qt.CoarseTimer)
        self._day_timer.setInterval(self.DAY_CHECK_MS)
        self._day_timer.timeout.connect(self._check_day_rollover)
        # 登錄時間顯示每隔 30 秒同步一次(讓使用者看到「現在儲存會寫入的時間」走動)
        self._day_timer.timeout.connect(self._sync_created_at_label)
        self._day_timer.start()
        self._sync_created_at_label()

    DAY_CHECK_MS = 30_000

    def _check_day_rollover(self):
        """系統日期已跨日 → 日期欄位自動更新為新的一天。

        只在使用者「尚未變更過日期」時才自動換日(避免覆蓋手動選定的日期)；
        只要欄位仍等於上次的今天，就認定為「跟隨系統日期」。
        """
        today = QDate.currentDate()
        if today == self._today_marker:
            return
        self.date_edit.apply_plausible_range()
        if self.date_edit.date() == self._today_marker:
            self.date_edit.setDate(today)
            log.info("已跨日，登打日期自動更新為 %s",
                     today.toString("yyyy/MM/dd"))
        self._today_marker = today
        self._sync_created_at_label()

    def showEvent(self, event):                 # noqa: N802 - Qt 命名
        super().showEvent(event)
        self._check_day_rollover()

    def focusInEvent(self, event):              # noqa: N802 - Qt 命名
        super().focusInEvent(event)
        self._check_day_rollover()

    def _sync_created_at_label(self):
        """顯示「現在儲存會寫入的登錄時間」；非輸入焦點時同步更新。"""
        if not hasattr(self, "created_at_edit"):
            return
        if self.created_at_edit.hasFocus():
            return                              # 正在看就先不改，避免閃動
        self.created_at_edit.setText(
            datetime.now().strftime("%Y/%m/%d %H:%M:%S") + "（按下儲存時自動記錄）")

    # ------------------------------------------------------------------ #
    def _build(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 18, 18, 18)
        title = QLabel("快速登打")
        title.setObjectName("SectionTitle")
        root.addWidget(title)
        subtitle = QLabel("掃描 WMS 條碼自動查詢匯出並帶入欄位，或手動登打 OQC 紀錄")
        subtitle.setObjectName("Hint")
        root.addWidget(subtitle)

        # 存檔成功提示列(由 theme.py #SaveBanner 統一支援深／淺色)：約 5 秒後自動隱藏。
        self.save_banner = QLabel("")
        self.save_banner.setObjectName("SaveBanner")
        self.save_banner.setWordWrap(True)
        self.save_banner.hide()
        root.addWidget(self.save_banner)

        # WMS 條碼快掃列（v2.0.0 PySide6-Fluent-Widgets 元件）
        scan_card = CardWidget()
        scan_card.setObjectName("ScanCard")
        scan_outer = QVBoxLayout(scan_card)
        scan_outer.setContentsMargins(16, 12, 16, 12)
        scan_outer.setSpacing(6)
        scan_lay = QHBoxLayout()
        scan_lay.setSpacing(10)
        scan_lbl = QLabel("條碼快掃 (WMS)")
        scan_lbl.setObjectName("FieldLabel")
        self.wms_scan_edit = LineEdit()
        self.wms_scan_edit.setClearButtonEnabled(True)
        self.wms_scan_edit.setPlaceholderText(
            "掃描條碼按 Enter（例：SCO-220-27T1A0111），自動查 WMS、匯出 Excel 並帶入下方欄位")
        self.wms_scan_edit.returnPressed.connect(self._on_wms_scan_submit)
        self.wms_scan_btn = PrimaryPushButton(FluentIcon.SEARCH, "WMS 查詢")
        self.wms_scan_btn.setCursor(Qt.PointingHandCursor)
        self.wms_scan_btn.clicked.connect(self._on_wms_scan_submit)
        scan_lay.addWidget(scan_lbl)
        scan_lay.addWidget(self.wms_scan_edit, 1)
        scan_lay.addWidget(self.wms_scan_btn)
        scan_outer.addLayout(scan_lay)
        self.wms_scan_status = QLabel("待掃描（需於背景開啟 Chrome WMS QC報表查詢分頁）")
        self.wms_scan_status.setObjectName("Hint")
        self.wms_scan_status.setWordWrap(True)
        scan_outer.addWidget(self.wms_scan_status)
        root.addWidget(scan_card)

        container = CardWidget()
        container.setObjectName("Card")
        root.addWidget(container)

        grid = QGridLayout(container)
        grid.setContentsMargins(16, 14, 16, 14)
        grid.setHorizontalSpacing(12)
        grid.setVerticalSpacing(10)
        grid.setColumnStretch(1, 1)

        # 列 0：日期 ＋ 登錄時間並排（省空間且避免日期框過寬）
        self._field_label(grid, 0, "日期")
        date_row = QHBoxLayout()
        date_row.setSpacing(12)
        # SafeDateEdit：忽略滾輪與 PageUp/PageDown，並限制合理年份範圍，
        # 避免「游標停在年份欄位時誤滾一格」造成 2026 → 2027（實際發生過的錯誤）。
        self.date_edit = SafeDateEdit()
        self.date_edit.setFixedWidth(150)
        self.date_edit.setDate(QDate.currentDate())
        self.date_edit.setToolTip(
            "登打日期。已停用滾輪與 PageUp/PageDown 改值，避免年份誤跳一級；"
            "年份超出合理範圍會被擋下。")
        date_row.addWidget(self.date_edit)
        date_row.addSpacing(8)
        stamp_lbl = QLabel("登錄時間")
        stamp_lbl.setObjectName("FieldLabel")
        date_row.addWidget(stamp_lbl)
        self.created_at_edit = LineEdit()
        self.created_at_edit.setReadOnly(True)
        self.created_at_edit.setObjectName("CreatedAtDisplay")
        date_row.addWidget(self.created_at_edit, 1)
        grid.addLayout(date_row, 0, 1)

        # 列 1：客戶名稱 Editable ComboBox + QCompleter(模糊建議)
        self._field_label(grid, 1, "客戶名稱")
        self.customer_combo = QComboBox()
        self.customer_combo.setEditable(True)
        self.customer_combo.setInsertPolicy(QComboBox.NoInsert)
        self._cust_model = QStringListModel(self)          # 供自動補全用之客戶清單
        self._cust_completer = QCompleter(self._cust_model, self)
        self._cust_completer.setCaseSensitivity(Qt.CaseInsensitive)
        self._cust_completer.setFilterMode(Qt.MatchContains)
        le = self.customer_combo.lineEdit()
        le.setPlaceholderText("輸入或搜尋客戶 (可直接貼上)")
        le.setCompleter(self._cust_completer)
        # 客戶名稱 + 手動「加入提醒」：只有使用者主動點擊才會開啟規則視窗。
        cust_row = QHBoxLayout()
        cust_row.setSpacing(8)
        cust_row.addWidget(self.customer_combo, 1)
        self.add_reminder_btn = PushButton(FluentIcon.RINGER, "加入提醒")
        self.add_reminder_btn.setToolTip(
            "把目前輸入的客戶名稱加入關鍵字警告清單"
            "（範圍＝客戶名稱、完全符合（不分大小寫））。")
        self.add_reminder_btn.clicked.connect(self._on_add_reminder_clicked)
        cust_row.addWidget(self.add_reminder_btn)
        grid.addLayout(cust_row, 1, 1)
        # 客戶名稱輸入完成(離開欄位/按 Enter) → 只用來比對並提醒，不跳新增規則視窗。
        le.editingFinished.connect(self._on_customer_committed)

        # 列 2：出通單號 ＋ 公司別並排（掃碼後水平一眼核對）
        self._field_label(grid, 2, "出通單號")
        doc_comp_row = QHBoxLayout()
        doc_comp_row.setSpacing(12)

        doc_box = QVBoxLayout()
        doc_box.setSpacing(3)
        self.doc_edit = LineEdit()
        self.doc_edit.setClearButtonEnabled(True)
        self.doc_edit.setPlaceholderText("例：SCO-221-26A0001")
        self.doc_edit.textChanged.connect(self._on_doc_changed)
        self.doc_edit.textEdited.connect(self._on_user_typing)
        doc_box.addWidget(self.doc_edit)
        # 即時重複單號提示(樣式比照公司別判別的紅字)；不重複時隱藏。
        self.doc_dup_label = QLabel("")
        self.doc_dup_label.setObjectName("DocDuplicateHint")
        self.doc_dup_label.setWordWrap(True)
        self.doc_dup_label.setStyleSheet("color:#C62828;")
        self.doc_dup_label.hide()
        doc_box.addWidget(self.doc_dup_label)
        doc_comp_row.addLayout(doc_box, 3)

        comp_box = QVBoxLayout()
        comp_box.setSpacing(3)
        comp_top = QHBoxLayout()
        comp_top.setSpacing(8)
        comp_lbl = QLabel("公司別")
        comp_lbl.setObjectName("FieldLabel")
        # 保留 QLineEdit 以確保 QCompleter.complete() 在 Windows/offscreen 穩定彈出
        self.company_display = QLineEdit()
        self.company_display.setReadOnly(True)
        self.company_display.setPlaceholderText("尚未判別")
        # v1.12.0：單號沒有英文前綴、需要自己指定公司時，點欄位就跳出公司清單可直接選
        # (仍可打字；清單與公司判別規則同一來源)。
        self._company_completer = QCompleter(list(cd.COMPANIES_DISPLAY), self)
        self._company_completer.setCompletionMode(QCompleter.UnfilteredPopupCompletion)
        self._company_completer.setCaseSensitivity(Qt.CaseInsensitive)
        self.company_display.setCompleter(self._company_completer)
        self.company_display.installEventFilter(self)
        comp_top.addWidget(comp_lbl)
        comp_top.addWidget(self.company_display, 1)
        comp_box.addLayout(comp_top)
        self.company_status = QLabel("請先輸入出通單號。")
        self.company_status.setObjectName("Hint")
        self.company_status.setWordWrap(True)
        self.company_status.setStyleSheet("color:#2E7D32;")
        comp_box.addWidget(self.company_status)
        doc_comp_row.addLayout(comp_box, 2)
        grid.addLayout(doc_comp_row, 2, 1)

        # 列 3：出口／國內(+ 出口運送方式 AIR/BOAT，2026/10)
        self._field_label(grid, 3, "出口／國內")
        ship = QHBoxLayout()
        ship.setSpacing(6)
        self.radio_export = RadioButton("出口")
        self.radio_domestic = RadioButton("國內")
        ship.addWidget(self.radio_export)
        ship.addWidget(self.radio_domestic)
        ship.addSpacing(20)
        ship_trans_lbl = QLabel("運送方式(出口)")
        ship_trans_lbl.setObjectName("FieldLabel")
        ship.addWidget(ship_trans_lbl)
        ship.addSpacing(6)
        self.radio_air = RadioButton("AIR")
        self.radio_boat = RadioButton("BOAT")
        ship.addWidget(self.radio_air)
        ship.addWidget(self.radio_boat)
        ship.addStretch(1)
        grid.addLayout(ship, 3, 1)
        # 兩組互斥：出口/國內 與 AIR/BOAT 各一組(避免四顆 radio 互相排除)。
        self._ship_group = QButtonGroup(self)
        self._ship_group.addButton(self.radio_export)
        self._ship_group.addButton(self.radio_domestic)
        self._transport_group = QButtonGroup(self)
        self._transport_group.addButton(self.radio_air)
        self._transport_group.addButton(self.radio_boat)
        self.radio_air.setEnabled(False)
        self.radio_boat.setEnabled(False)
        self.radio_export.toggled.connect(self._on_ship_changed)

        # 列 4：報告類型(非必填：並非每家客戶都隨貨附報告，可留空)
        self._field_label(grid, 4, "報告類型（非必填）")
        rep = QHBoxLayout()
        self.chk_paper = CheckBox("紙本")
        self.chk_electronic = CheckBox("電子")
        rep.addWidget(self.chk_paper)
        rep.addWidget(self.chk_electronic)
        rep.addStretch(1)
        grid.addLayout(rep, 4, 1)
        # 報告類型不自動建立關鍵字規則；勾選只影響本筆紀錄內容。

        # 列 5：數量 / 箱數 / 併箱(非必填；加大標籤間距並以膠囊顯示 K/KK 換算)
        self._field_label(grid, 5, "數量／箱數（非必填）")
        num_row = QHBoxLayout()
        num_row.setSpacing(6)
        self.quantity_edit = NumberBox(99_999_999)
        self.quantity_edit.setToolTip(
            "填入本筆數量（存檔為完整整數）；儲存後會加到首頁「區間數量合計」。")
        num_row.addWidget(QLabel("數量"))
        num_row.addSpacing(2)
        num_row.addWidget(self.quantity_edit)
        # 即時顯示 K / KK 對照膠囊，方便核對(例：1770000 → = 1.77KK)
        self.quantity_hint = QLabel("")
        self.quantity_hint.setObjectName("QtyBadge")
        self.quantity_hint.hide()
        self.quantity_edit.lineEdit().textChanged.connect(self._on_qty_changed)
        num_row.addWidget(self.quantity_hint)
        self.box_edit = NumberBox(999_999)
        self.box_edit.setToolTip(
            "填入本筆箱數（存檔為完整整數）；儲存後會加到首頁「區間箱數合計」。")
        num_row.addSpacing(16)
        num_row.addWidget(QLabel("箱數"))
        num_row.addSpacing(2)
        num_row.addWidget(self.box_edit)
        # 併箱代號(2026/10，非必填)：同代號+同客戶名稱 → 視為同一箱
        num_row.addSpacing(16)
        num_row.addWidget(QLabel("併箱"))
        num_row.addSpacing(2)
        self.merged_box_edit = LineEdit()
        self.merged_box_edit.setPlaceholderText("代號(留空=不併箱)")
        self.merged_box_edit.setMaxLength(12)
        self.merged_box_edit.setFixedWidth(136)
        self.merged_box_edit.setToolTip(
            "同一客戶名稱 + 同一代號 → 視為同一箱，箱數統計只計 1 箱。\n"
            "留空＝不併箱（各計其箱數）。")
        num_row.addWidget(self.merged_box_edit)
        num_row.addStretch(1)
        grid.addLayout(num_row, 5, 1)

        root.addStretch(1)
        btn_row = QHBoxLayout()
        btn_row.setSpacing(10)
        self.save_btn = PrimaryPushButton(FluentIcon.SAVE, "儲存紀錄 (Ctrl+S)")
        self.save_btn.setObjectName("Primary")
        self.save_btn.clicked.connect(self.save_record)
        self.clear_btn = PushButton(FluentIcon.DELETE, "清空")
        self.clear_btn.clicked.connect(self.clear_form)
        # 連續登打：Win11 滑動開關 SwitchButton（存檔後保留客戶與出貨別）
        self.keep_fields_chk = SwitchButton()
        self.keep_fields_chk.setOnText("存檔後保留客戶與出貨別")
        self.keep_fields_chk.setOffText("存檔後保留客戶與出貨別")
        self.keep_fields_chk.setToolTip(
            "開啟時，存檔後保留：客戶名稱、出口／國內、運送方式、報告類型、日期；\n"
            "清空：出通單號、數量、箱數、併箱，游標移到出通單號。\n"
            "按「清空」按鈕一律全部清空。")
        self.keep_fields_chk.setChecked(
            self.context.settings.get_bool(KEEP_FIELDS_KEY, False))
        self.keep_fields_chk.checkedChanged.connect(self._on_keep_fields_toggled)
        btn_row.addWidget(self.keep_fields_chk)
        btn_row.addStretch(1)
        btn_row.addWidget(self.clear_btn)
        btn_row.addWidget(self.save_btn)
        root.addLayout(btn_row)
        self._build_recent(root)

    def _build_recent(self, root):
        """頁面下方「最近登打」：本次開啟程式後存檔的最近 5 筆，可收合。"""
        head = QHBoxLayout()
        self.recent_toggle = QToolButton()
        self.recent_toggle.setCheckable(True)
        self.recent_toggle.setChecked(True)
        self.recent_toggle.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.recent_toggle.setArrowType(Qt.DownArrow)
        self.recent_toggle.setText("最近登打（本次開啟後，雙擊可編輯）")
        self.recent_toggle.setStyleSheet(
            "QToolButton{border:none;font-weight:bold;}")
        self.recent_toggle.toggled.connect(self._on_recent_toggled)
        head.addWidget(self.recent_toggle)
        head.addStretch(1)
        root.addLayout(head)

        self.recent_table = TableWidget(self)
        self.recent_table.setRowCount(0)
        self.recent_table.setColumnCount(len(self.RECENT_HEADERS))
        self.recent_table.setBorderVisible(True)
        self.recent_table.setBorderRadius(8)
        self.recent_table.setObjectName("RecentTable")
        self.recent_table.setHorizontalHeaderLabels(list(self.RECENT_HEADERS))
        self.recent_table.verticalHeader().setVisible(False)
        self.recent_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.recent_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.recent_table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.recent_table.setAlternatingRowColors(True)
        hdr = self.recent_table.horizontalHeader()
        hdr.setSectionResizeMode(QHeaderView.ResizeToContents)
        hdr.setSectionResizeMode(1, QHeaderView.Stretch)
        self.recent_table.cellDoubleClicked.connect(
            self._on_recent_double_clicked)
        # 2026/11：選取列按 Enter 也可開啟編輯(與雙擊相同)
        for key in ("Return", "Enter"):
            sc = QShortcut(QKeySequence(key), self.recent_table)
            sc.setContext(Qt.WidgetShortcut)
            sc.activated.connect(lambda: self._on_recent_double_clicked(
                self.recent_table.currentRow()))
        row_h = self.recent_table.verticalHeader().defaultSectionSize()
        head_h = hdr.sizeHint().height()
        self.recent_table.setFixedHeight(head_h + row_h * self.RECENT_MAX + 6)
        root.addWidget(self.recent_table)
    def _field_label(self, grid, row, text):
        lbl = QLabel(text)
        lbl.setObjectName("FieldLabel")
        grid.addWidget(lbl, row, 0)

    def _install_shortcuts(self):
        save_short = QShortcut(QKeySequence("Ctrl+S"), self)
        save_short.activated.connect(self.save_record)

    # ---------- 客戶下拉(模糊) ----------
    def _available_customers(self):
        # 依首次出現順序去重(dict 查找為常數時間；先前用 list 逐一比對)。
        return list(dict.fromkeys(r.customer for r in self.context.current_records
                                  if r.customer))

    def _update_customer_suggestions(self):
        """更新自動補全清單與(可含 arrow)下拉上半部，但『不』碰使用者已輸入/貼上的文字。"""
        customers = self._available_customers()
        self._cust_model.setStringList(customers)
        # 提供點箭頭時代用的內建清單(取前段常見客戶)
        combo_show = customers[:200]
        edit_text = self.customer_combo.currentText()
        self.customer_combo.blockSignals(True)
        self.customer_combo.clear()
        for c in combo_show:
            self.customer_combo.addItem(c)
        # 以 setEditText 精準維持框內文字，避免 addItem 自動選第 0 筆造成預設客戶；
        # 『不』會在重建時把使用者已輸入/貼上的文字清掉。
        self.customer_combo.setEditText(edit_text)
        self.customer_combo.blockSignals(False)

    # ---------- 出通單號即時判別 ----------
    def _on_doc_changed(self, text):
        raw = text.strip()
        upper = raw.upper()
        if text != upper:
            # 清除首尾空白並轉大寫（扣除被移除的前導空白以保持游標位置）
            cur = self.doc_edit.cursorPosition()
            lead = len(text) - len(text.lstrip())
            self.doc_edit.blockSignals(True)
            self.doc_edit.setText(upper)
            self.doc_edit.setCursorPosition(max(0, min(cur - lead, len(upper))))
            self.doc_edit.blockSignals(False)

        # 即時重複單號：防抖 300ms 後才比對(連續打字不重複計算)
        self._dup_timer.start(self.DOC_DUP_DEBOUNCE_MS)

        if not upper:
            self._company_detected = cd.CompanyDetectionResult(None, None, "empty")
            self._set_company_state("", "請先輸入出通單號。", warn=False)
            return

        result = cd.analyze(upper)
        self._company_detected = result
        if result.status == "known":
            # 英文字前綴：車間判別，公司欄唯讀
            self._set_company_state(
                result.company,
                f"✓ 自動判別：{result.prefix} → {result.company}（不可修改）",
                warn=False)
        elif result.status == "no_prefix":
            # 數字開頭／無英文字前綴：預設健略，但容許使用者改為正確公司
            # (例: 220-26T4Axxxx → 力禾)。仍僅限公司清單內。
            self._set_company_state(
                result.company,
                f"無英文字前綴 → 預設 {result.company}，如有其他公司請點本欄從清單選擇",
                warn=False, editable=True)
        elif result.status == "unknown":
            self._set_company_state(
                "", f"⚠ 未知公司代碼：{result.prefix}；無法判別公司。請退回修改。",
                warn=True)
        else:
            self._set_company_state("", "請先輸入出通單號。", warn=False)

    def eventFilter(self, obj, event):                # noqa: N802
        """公司欄可編輯時，點一下或按 ↓ 就顯示公司清單。"""
        from PySide6.QtCore import QEvent
        if obj is getattr(self, "company_display", None) and not obj.isReadOnly():
            t = event.type()
            if t == QEvent.MouseButtonRelease or (
                    t == QEvent.KeyPress and event.key() == Qt.Key_Down):
                self.show_company_choices()
        return super().eventFilter(obj, event)

    def show_company_choices(self) -> None:
        if self.company_display.isReadOnly():
            return
        self._company_completer.setCompletionPrefix("")
        self._company_completer.complete()

    def _set_company_state(self, company, status_text, warn: bool, editable: bool = False):
        self.company_display.setReadOnly(not editable)
        self.company_display.setText(company or "")
        self.company_display.setPlaceholderText("尚未判別" if not company else "")
        color = "#C62828" if warn else "#2E7D32"
        self.company_status.setStyleSheet(f"color:{color};")
        self.company_status.setText(status_text)

    def has_unsaved_input(self) -> bool:
        """是否有還沒存檔的登打內容(v1.12.0：關閉視窗前提醒用)。

        出通單號、數量、箱數、併箱任一有填就算；客戶名稱在「存檔後保留客戶」
        勾選時是刻意保留的，不算。
        """
        if self.doc_edit.text().strip() or self.merged_box_edit.text().strip():
            return True
        if self.quantity_edit.value() or self.box_edit.value():
            return True
        return bool(self.customer_combo.currentText().strip()
                    and not self.keep_fields_chk.isChecked())

    def _on_wms_scan_submit(self) -> None:
        code = self.wms_scan_edit.text().strip().upper()
        if not code:
            return
        if self._wms_wait_timer.isActive():
            self.wms_scan_edit.selectAll()
            self.set_wms_scan_status(f"上一筆還在查詢中，{code} 尚未送出，請稍後再掃", "#C62828")
            return
        self.wms_scan_edit.clear()
        self._wms_picked = ""
        self.set_wms_scan_status(f"已送出 {code}，等待背景 Chrome 查詢...", "#0369A1")
        self._wms_wait_timer.start(self.WMS_PICK_TIMEOUT_MS)
        self.wms_scan_requested.emit(code)

    def _on_wms_scan_timeout(self) -> None:
        if self._wms_picked:
            self.set_wms_scan_status(
                f"Chrome 未回傳結果（{self._wms_picked}），請重新掃描", "#C62828")
            return
        self.set_wms_scan_status(
            "背景 Chrome 未回應（請確認已開啟 WMS QC報表查詢分頁並重新載入擴充功能）",
            "#C62828",
        )

    def set_wms_scan_status(self, text: str, color: str = "#475569") -> None:
        self.wms_scan_status.setText(text)
        self.wms_scan_status.setStyleSheet(f"color:{color};")

    def mark_wms_scan_picked(self, barcode: str) -> None:
        self._wms_picked = barcode
        self._wms_wait_timer.start(self.WMS_RESULT_TIMEOUT_MS)
        self.set_wms_scan_status(f"Chrome 查詢並匯出中：{barcode}...", "#0369A1")

    def hold_wms_prefill(self, text: str) -> None:
        """已收到 WMS 結果但暫不帶入(等待確認或使用者選擇保留)。"""
        self._wms_wait_timer.stop()
        self.set_wms_scan_status(text, "#C62828")

    def apply_prefill(
        self,
        *,
        doc_number: str = "",
        customer: str = "",
        quantity: int = 0,
        boxes: int = 0,
        error: str = "",
    ) -> None:
        """由外部（如 WMS 條碼擴充功能）自動帶入快速登打欄位。"""
        self._wms_wait_timer.stop()
        if error:
            self.set_wms_scan_status(error, "#C62828")
            return
        self._check_day_rollover()
        # 整筆換新：缺的欄位也要清空，避免新單號配到上一筆的客戶
        self.customer_combo.setEditText(customer)
        self.doc_edit.setText(doc_number)
        self.quantity_edit.setValue(quantity if quantity > 0 else 0)
        self.box_edit.setValue(boxes if boxes > 0 else 0)
        self.merged_box_edit.clear()
        summary = " / ".join(p for p in (
            doc_number,
            customer,
            f"{quantity:,}" if quantity else "",
            f"{boxes}箱" if boxes else "",
        ) if p)
        missing = "、".join(name for name, value in (
            ("客戶", customer), ("單號", doc_number),
            ("數量", quantity > 0), ("箱數", boxes > 0),
        ) if not value)
        if missing:
            self.set_wms_scan_status(f"已帶入：{summary}（WMS 查無{missing}，請手動填寫）", "#C62828")
        else:
            self.set_wms_scan_status(f"✓ 已帶入：{summary}", "#15803D")

    def clear_form(self):
        # 清空表單＝結束這一筆登打：取消待顯示提醒並重置提醒狀態。
        self._reminder_timer.stop()
        self._pending_reminder_hits = []
        self._last_committed_customer = None
        self._reminded_customer = None
        today = QDate.currentDate()
        self._today_marker = today
        self.date_edit.setDate(today)
        self.customer_combo.setCurrentText("")
        self.doc_edit.clear()
        # 互斥群組內無法用 setChecked(False) 取消已勾選的按鈕(會被忽略)，
        # 須先暫時關閉互斥；否則「出口」仍勾著但 AIR/BOAT 被停用，
        # 再點出口也不會觸發 toggled，只能先切國內再切回來(2026/11 修正)。
        self._ship_group.setExclusive(False)
        self.radio_export.setChecked(False)
        self.radio_domestic.setChecked(False)
        self._ship_group.setExclusive(True)
        self._on_ship_changed()          # 依出口/國內同步 AIR/BOAT(清空並停用)
        self.chk_paper.setChecked(False)
        self.chk_electronic.setChecked(False)
        self.quantity_edit.setValue(0)
        self.box_edit.setValue(0)
        self.merged_box_edit.clear()
        self._company_detected = cd.CompanyDetectionResult(None, None, "empty")
        self._set_company_state("", "請先輸入出通單號。", warn=False)
        self._hide_doc_duplicate()
        self._sync_created_at_label()
        # 清空後游標回到客戶名稱，可直接用鍵盤登打下一筆(v1.10.4)。
        self.customer_combo.setFocus(Qt.OtherFocusReason)

    def _clear_for_next(self):
        """存檔後保留客戶與出貨別：只清空出通單號、數量、箱數、併箱。

        保留：客戶名稱、出口／國內、運送方式、報告類型、日期。
        客戶名稱雖然保留，但「已提醒」狀態要重置——下一筆存檔時仍會檢查
        客戶名稱規則(放在彙整確認視窗)，避免一次提醒後整串都不再警告。
        """
        self._reminder_timer.stop()
        self._pending_reminder_hits = []
        self._last_committed_customer = None
        self._reminded_customer = None
        self.doc_edit.clear()
        self.quantity_edit.setValue(0)
        self.box_edit.setValue(0)
        self.merged_box_edit.clear()
        self._company_detected = cd.CompanyDetectionResult(None, None, "empty")
        self._set_company_state("", "請先輸入出通單號。", warn=False)
        self._hide_doc_duplicate()
        self._sync_created_at_label()
        self.doc_edit.setFocus(Qt.OtherFocusReason)

    def _on_keep_fields_toggled(self, checked: bool):
        """勾選狀態立即記到設定；存檔失敗就把勾選還原成實際生效的值。"""
        if not self.context.settings.set_and_save(KEEP_FIELDS_KEY, bool(checked)):
            self.keep_fields_chk.blockSignals(True)
            self.keep_fields_chk.setChecked(not checked)
            self.keep_fields_chk.blockSignals(False)
            log.warning("無法儲存「存檔後保留客戶與出貨別」設定")

    # ---------- 即時重複單號提示 ----------
    def _check_doc_duplicate(self):
        """比對已載入的紀錄；重複就在單號欄下方顯示紅字(只是提示)。

        比對規則沿用 record_repository.find_duplicate_in(doc_key)，
        與存檔時資料庫的重複單號檢查相同(去頭尾空白、不分大小寫)。
        """
        dup = find_duplicate_in(self.context.current_records,
                                self.doc_edit.text())
        if dup is None:
            self._hide_doc_duplicate()
            return
        self.doc_dup_label.setText(
            f"⚠ 此單號已登打過（日期 {dup.display_date or '未填'}）")
        self.doc_dup_label.show()

    def _hide_doc_duplicate(self):
        self._dup_timer.stop()
        self.doc_dup_label.clear()
        self.doc_dup_label.hide()

    # ---------- 存檔成功提示列 ----------
    def _show_save_banner(self, rec: OQCRecord):
        text = (f"✓ 已儲存　出通單號：{rec.document_number}　公司：{rec.company}"
                f"　登錄時間：{rec.display_created_at}"
                f"{self._num_summary(rec)}")
        self.save_banner.setText(text)
        self.save_banner.show()
        self._banner_timer.start(self.SAVE_BANNER_MS)

    def _hide_save_banner(self):
        self._banner_timer.stop()
        self.save_banner.hide()

    def _on_user_typing(self, _text: str = ""):
        """開始輸入下一筆 → 上一筆的成功提示列立即收起。"""
        if self.save_banner.isVisible():
            self._hide_save_banner()

    # ---------- 最近登打 ----------
    def _on_recent_toggled(self, expanded: bool):
        self.recent_toggle.setArrowType(Qt.DownArrow if expanded
                                        else Qt.RightArrow)
        self.recent_table.setVisible(expanded)

    def _add_recent(self, rec: OQCRecord):
        if rec.record_id is not None:
            self._recent = [r for r in self._recent
                            if r.record_id != rec.record_id]
        self._recent.insert(0, rec)
        del self._recent[self.RECENT_MAX:]
        self._sync_recent()

    def _sync_recent(self):
        """以 context.current_records 的最新內容更新清單；已刪除者移除。

        讀取資料失敗(last_error)時保留原內容，不誤刪。
        """
        if self.context.last_error is None and self._recent:
            by_id = {r.record_id: r for r in self.context.current_records
                     if r.record_id is not None}
            fresh = []
            for r in self._recent:
                if r.record_id is None:
                    fresh.append(r)
                elif r.record_id in by_id:
                    fresh.append(by_id[r.record_id])
                # 不在目前紀錄中 → 已被刪除，從清單移除
            self._recent = fresh
        self._render_recent()

    def _render_recent(self):
        t = self.recent_table
        t.setRowCount(len(self._recent))
        for i, r in enumerate(self._recent):
            values = (r.display_date, r.customer or "", r.document_number or "",
                      helpers.format_qty(r.quantity) if r.quantity else "",
                      f"{r.box_count:,}" if r.box_count else "",
                      r.display_created_at or "—")
            for c, v in enumerate(values):
                item = QTableWidgetItem(str(v))
                if c == 0:
                    item.setData(Qt.UserRole, r.record_id)
                if c in (3, 4):
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                t.setItem(i, c, item)

    def _on_recent_double_clicked(self, row: int, _col: int = 0):
        if not (0 <= row < len(self._recent)):
            return
        rid = self._recent[row].record_id
        rec = next((r for r in self.context.current_records
                    if r.record_id == rid), None) if rid is not None else None
        if rec is None:
            QMessageBox.information(self, "找不到紀錄",
                                    "這筆紀錄已不存在（可能已被刪除）。")
            self._sync_recent()
            return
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
            for i, r in enumerate(self._recent):
                if r.record_id == rid:
                    self.recent_table.setCurrentCell(i, 0)
                    break

    def _prompt_rule(self, scope: str, keyword: str, match: str,
                     reason: str = "") -> bool:
        """開啟預填的規則編輯對話框；由使用者確認後才加入關鍵字警告清單。

        - 只由使用者主動點擊「加入提醒」呼叫，不會自動跳出。
        - 已存在同範圍＋同關鍵字 → prompt_new_rule 直接略過(不跳窗打擾)。
        - 寫入失敗由 prompt_new_rule 顯示訊息；此處只記 log。
        回傳是否「成功加入」。
        """
        try:
            added = prompt_new_rule(self, self.context.settings, scope, keyword,
                                    match=match, reason=reason)
        except Exception as exc:                    # pragma: no cover - 防禦性
            log.warning("加入關鍵字規則失敗(%s/%s): %s", scope, keyword, exc)
            return False
        if added:
            log.info("已加入關鍵字警告規則：%s=%s", scope, keyword)
        return bool(added)

    def _on_ship_changed(self):
        """出口／國內切換：只有「出口」時可選運送方式(AIR/BOAT)；切到國內清空。"""
        is_export = self.radio_export.isChecked()
        self.radio_air.setEnabled(is_export)
        self.radio_boat.setEnabled(is_export)
        if not is_export:
            self._transport_group.setExclusive(False)
            self.radio_air.setChecked(False)
            self.radio_boat.setChecked(False)
            self._transport_group.setExclusive(True)

    def _refresh_other_pages(self):
        """寫入成功後，請主視窗重繪其他頁面(首頁/紀錄管理/統計)。

        修正(2026/10)：先前存檔只更新 context.current_records，其他頁面要等
        手動刷新才反映，使用者會以為「新資料沒進去」。
        """
        win = self.window()
        fn = (getattr(win, "refresh_data_pages", None)
              or getattr(win, "refresh_all_pages", None))
        if callable(fn):
            try:
                fn()
            except Exception as exc:                # pragma: no cover - 防禦性
                log.warning("刷新其他頁面失敗: %s", exc)

    def _on_add_reminder_clicked(self):
        """使用者主動點「加入提醒」→ 以目前客戶名稱預填新增規則視窗。"""
        name = self.customer_combo.currentText().strip()
        if not name:
            QMessageBox.information(self, "尚未輸入", "請先輸入客戶名稱。")
            return
        if kws.rule_exists(self.context.settings, kws.DEFAULT_SCOPE, name):
            # 已在清單：把命中的警告原因一併列出，避免使用者因為沒看到
            # 即時提醒而漏掉規則內容。總開關關閉時 check_value 會回空清單。
            hits = kws.check_value(kws.DEFAULT_SCOPE, name,
                                   self.context.settings)
            reasons = [h.reason for h in hits if h.reason]
            text = "此客戶已在提醒清單中。"
            if reasons:
                text += "\n警告原因：" + "；".join(reasons)
            QMessageBox.information(self, "已在清單中", text)
            # 顯示過就視為這筆已提醒，存檔時不再重複擋客戶規則。
            key = name.casefold()
            self._reminder_timer.stop()
            self._pending_reminder_hits = []
            self._last_committed_customer = key
            self._reminded_customer = key
            return
        added = self._prompt_rule(kws.DEFAULT_SCOPE, name,
                                  kws.DEFAULT_CUSTOMER_MATCH, "")
        if added:
            # 剛加入的規則視為已提醒過，同一筆存檔不再跳「繼續／取消」。
            key = name.casefold()
            self._reminder_timer.stop()
            self._pending_reminder_hits = []
            self._last_committed_customer = key
            self._reminded_customer = key

    def _button_click_in_progress(self) -> bool:
        """使用者是否正在用滑鼠按可能被即時提醒打斷的按鈕。

        為什麼需要：點擊按鈕時，客戶欄會先失去焦點並觸發 editingFinished；
        若此時馬上跳出即時提醒，會吃掉這次點擊(按鈕的 clicked 不會執行)。
        因此下列按鈕已被按下(isDown)或滑鼠左鍵正壓在按鈕上時，不跳即時提醒：
          - 「儲存紀錄」：改由 save_record() 的存檔檢查接手客戶規則。
          - 「加入提醒」：讓 _on_add_reminder_clicked() 正常顯示提示或開規則視窗。
        """
        buttons = (self.save_btn, self.add_reminder_btn)
        if any(btn.isDown() for btn in buttons):
            return True
        if not (QApplication.mouseButtons() & Qt.LeftButton):
            return False
        return any(btn.underMouse() for btn in buttons)

    def _on_customer_committed(self):
        """客戶名稱輸入完成 → 只比對「客戶名稱」規則，命中才提醒。

        - 不跳「新增規則」視窗，也不阻擋登打。
        - 同一客戶名稱連續觸發(Enter＋離開焦點、完成選擇補全)只提醒一次；
          換成另一個名稱或 clear_form() 後重置。
        - 若失去焦點的原因是按「儲存紀錄」或「加入提醒」，不跳即時提醒
          (也不標記已提醒)，讓該次點擊正常執行。
        """
        name = self.customer_combo.currentText().strip()
        key = name.casefold()
        if key != self._last_committed_customer:
            # 名稱已改變 → 取消前一個待顯示提醒，並重置「已提醒」狀態。
            self._reminder_timer.stop()
            self._pending_reminder_hits = []
            self._reminded_customer = None
            self._last_committed_customer = key
        if not key or key == self._reminded_customer:
            return
        if self._button_click_in_progress():
            # 滑鼠正在按儲存／加入提醒：取消待顯示提醒，
            # _reminded_customer 保持未設定。
            self._reminder_timer.stop()
            self._pending_reminder_hits = []
            return
        hits = kws.check_value(kws.DEFAULT_SCOPE, name, self.context.settings)
        if not hits:
            return
        self._pending_reminder_hits = hits
        self._reminder_timer.start(0)

    def _show_customer_reminder(self):
        """顯示延後的客戶名稱提醒；顯示後標記為已提醒，存檔時不再重複擋。"""
        hits = self._pending_reminder_hits
        self._pending_reminder_hits = []
        if not hits or not self.isVisible():
            return
        if self._button_click_in_progress():
            # 計時器在按下滑鼠後才觸發：不跳提醒，讓該次點擊正常完成。
            return
        name = self.customer_combo.currentText().strip()
        if not name:
            return
        self._reminded_customer = name.casefold()
        show_keyword_reminder(self, hits)

    def refresh_data(self):
        self._update_customer_suggestions()
        self._sync_recent()
        if self.doc_edit.text().strip():
            self._check_doc_duplicate()
    # ---------- 取值與儲存 ----------
    def _collect_record(self) -> OQCRecord:
        d = self.date_edit.date().toPython()
        customer = self.customer_combo.currentText().strip()
        doc = helpers.clean_text(self.doc_edit.text()).upper()
        ship = ("出口" if self.radio_export.isChecked()
                else "國內" if self.radio_domestic.isChecked() else "")
        # 運送方式：僅出口可選(AIR/BOAT 擇一)；國內或未選 = 空
        transport = ""
        if ship == "出口":
            if self.radio_air.isChecked():
                transport = "AIR"
            elif self.radio_boat.isChecked():
                transport = "BOAT"
        papers = []
        if self.chk_paper.isChecked():
            papers.append("紙本")
        if self.chk_electronic.isChecked():
            papers.append("電子")
        report_text = papers[0] if len(papers) == 1 else \
            ("紙本＋電子" if len(papers) == 2 else "")
        rec = OQCRecord(month=d.month,
                        date=datetime(d.year, d.month, d.day),
                        customer=customer, company="", document_number=doc,
                        shipment_type=ship, report_type=report_text,
                        quantity=self.quantity_edit.value(),
                        box_count=self.box_edit.value(),
                        merged_box=self.merged_box_edit.text().strip(),
                        transport=transport)
        # 登錄時間：按下儲存(或 Ctrl+S)的當下，精確到秒
        rec.created_at = datetime.now().replace(microsecond=0)
        return rec

    def save_record(self):
        ctx = self.context
        if not ctx.has_database():
            QMessageBox.warning(self, "尚未建立資料庫",
                                "請先到［設定］按「從 Excel 匯入…」"
                                "或「建立空白資料庫」，再開始登打。")
            return

        rec = self._collect_record()
        det = cd.analyze(rec.document_number)

        # 日期合理性(2026/09 修正)：年份打錯會讓首頁統計不到此筆，
        # 因此存檔前先擋下並說明原因。
        if not helpers.is_plausible_date(rec.date):
            earliest, latest = helpers.plausible_date_window()
            QMessageBox.warning(
                self, "日期可能填錯",
                f"日期 {rec.display_date} 的年份不在合理範圍內。\n\n"
                f"合理範圍約 {earliest.strftime('%Y/%m/%d')} ~ "
                f"{latest.strftime('%Y/%m/%d')}。\n"
                "此類日期不會被首頁的日期區間統計列入，\n"
                "請確認年份是否輸入正確後再儲存。")
            return
        # 數字開頭／無前綴：帶入使用者於公司欄選定的值，統一交由 ValidationService 驗證
        if det.status == "no_prefix":
            rec.company = helpers.clean_text(self.company_display.text())
        elif det.status == "known":
            rec.company = det.company or ""

        # 驗證必填欄位／公司別(不需讀資料)：有錯誤直接擋下，不必先問確認。
        result = vs.validate_for_save(rec, is_new=True)
        if result.has_error:
            QMessageBox.warning(self, "無法儲存", result.error_text())
            return

        # ---- 存檔前確認：先收集全部項目，彙整成一個視窗 ----
        # 1) 關鍵字警告(在任何寫入之前比對)。
        hits = kws.check_record(rec, ctx.settings)
        # 客戶名稱在輸入當下已提醒過 → 存檔時不再重複擋同一批規則；
        # 其他範圍(出通單號／公司／報告類型)與尚未提醒的規則照常檢查。
        if (self._reminded_customer is not None
                and self._reminded_customer == rec.customer.strip().casefold()):
            hits = [h for h in hits if h.scope != kws.DEFAULT_SCOPE]
        # 存檔流程接手：取消尚未顯示的即時提醒，避免存檔完成後才彈出。
        self._reminder_timer.stop()
        self._pending_reminder_hits = []
        # 2) 併箱驗證：同一代號若已用於不同客戶名稱 → 提醒(可繼續)
        conflict = helpers.merged_box_conflict(ctx.current_records, rec)
        # 3) 重複單號：唯讀查詢資料庫(不寫入、不備份)，規則與寫入時相同。
        try:
            repo = ctx.make_repository()
            existing = repo.find_duplicate(rec.document_number)
        except Exception as exc:
            self._show_storage_error(exc)
            return
        items = [keyword_item(hits), merged_box_item(conflict)]
        if existing is not None:
            items.append(duplicate_item(rec.document_number, existing))
        # 取消 → 中止本次操作：尚未寫入、也尚未觸發備份。
        if not confirm_before_save(self, items, "新增紀錄"):
            return

        try:
            # 寫入前自動備份由儲存層處理(make_repository 帶入備份服務)。
            # 已確認過重複單號 → allow_duplicate；否則儲存層仍會在同一個
            # 交易內再檢查一次(防止確認後到寫入前被別人搶先登打同單號)。
            try:
                repo.add_record(rec, allow_duplicate=existing is not None)
            except DuplicateDocumentError:
                if not confirm_before_save(
                        self, [duplicate_item(rec.document_number)], "新增紀錄"):
                    return
                repo.add_record(rec, allow_duplicate=True)
        except Exception as exc:
            self._show_storage_error(exc)
            return

        ctx.reload()
        self._add_recent(rec)
        self._refresh_other_pages()
        # 成功不再跳「完成」視窗，改在頁面上方顯示提示列(約 5 秒後隱藏)。
        self._show_save_banner(rec)
        if self.keep_fields_chk.isChecked():
            self._clear_for_next()
        else:
            self.clear_form()

    def _show_storage_error(self, exc: Exception) -> None:
        """讀寫資料庫失敗 → 一律用視窗告知(錯誤不可只用提示列)。"""
        if isinstance(exc, StorageReadError):
            QMessageBox.warning(self, "無法讀取資料庫",
                                f"無法讀取資料庫：{exc}\n"
                                "請到［設定］確認資料庫位置是否正確。")
        elif isinstance(exc, StorageLockedError):
            log.error("資料庫使用中: %s", exc)
            QMessageBox.warning(self, "暫時無法存檔", str(exc))
        elif isinstance(exc, RecordConflictError):
            # 紀錄已不存在或已變動 → 不寫入，重新載入最新資料。
            log.warning("資料已變動: %s", exc)
            QMessageBox.warning(self, exc.title, str(exc))
            self.context.reload()
        else:
            log.error("儲存失敗: %s", exc)
            QMessageBox.critical(
                self, "儲存錯誤",
                "儲存失敗（你的輸入不會被清除）。\n"
                f"錯誤內容：{exc}")

    @staticmethod
    def _num_summary(rec: OQCRecord) -> str:
        """儲存完成訊息中的數量／箱數／併箱摘要(未填則不顯示)。

        數量以 K / KK 呈現(例：2000 → 2K)，箱數維持完整數字。
        """
        parts = []
        if rec.quantity:
            parts.append(f"數量：{helpers.format_qty(rec.quantity)}")
        if rec.box_count:
            parts.append(f"箱數：{rec.box_count:,}")
        if rec.merged_box:
            parts.append(f"併箱：{rec.merged_box}")
        return ("\n" + "　".join(parts)) if parts else ""

    def _on_qty_changed(self, text: str):
        """數量輸入即時換算 K / KK 提示(僅顯示，存檔仍為完整整數)。"""
        if not hasattr(self, "quantity_hint"):
            return
        n = helpers.to_int_number(text, 0)
        if n <= 0:
            self.quantity_hint.setText("")
            self.quantity_hint.hide()
        else:
            self.quantity_hint.setText(f"= {helpers.format_qty(n)}")
            self.quantity_hint.show()


