"""
紀錄管理(提示詞 §29-30)
顯示欄位並支援搜尋/排序/篩選/修改/刪除/匯出 Excel。
※編輯/刪除前由儲存層(RecordRepository)自動備份資料庫；歷史公司列保持原值(不重算 §48)。
※匯出 Excel(2026/11)：從資料庫讀取，欄位與原本 OQC 紀錄表一致，一律產生新檔。

介面最佳化(2026/09/23 P0)：
  - 月份/日期/出口國內置中、數量/箱數右對齊、出通單號等寬字體。
  - 固定表頭、hover、單列選取、一致行高；長文字以 tooltip 補足。
  - 空白欄位一律以「—」呈現(整表一致，不混用空白/N/A/-)。
  ※ 僅呈現層調整：篩選、排序邏輯未變。

介面最佳化第 2 天(2026/11)：
  - 新增篩選：日期區間(可留空)、出口／國內、報告類型；多條件為 AND；
    「清除篩選」；標題列顯示「符合 N 筆」。篩選條件不記在設定。
  - 雙擊列或按 Enter 開啟編輯；重繪時保留選取列與捲動位置。
"""
from __future__ import annotations

import os
from datetime import date, datetime

from PySide6.QtCore import QDate, Qt, QTimer
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDateEdit, QDialog,
                               QDialogButtonBox, QFileDialog, QHBoxLayout,
                               QLabel, QLineEdit, QMessageBox, QPushButton,
                               QRadioButton, QTableWidget, QTableWidgetItem,
                               QVBoxLayout, QWidget)

from src.ui import icons
from src.services import company_detector as cd
from src.services import excel_exporter
from src.services.record_repository import (DuplicateDocumentError,
                                            RecordConflictError,
                                            StorageLockedError)
from src.ui.app_context import AppContext
from src.ui.widgets import SafeDateEdit, autosize, fill_row, setup_table
from src.utils import helpers
from src.utils.logger import get_logger

SEARCH_DEBOUNCE_MS = 220      # 搜尋框停頓多久後才重繪(毫秒)

log = get_logger("records")

COLUMNS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
           "報告類型", "數量（K）", "箱數", "登錄時間"]
# 公司清單與公司判別規則同一來源(v1.10.4)：新增公司只改 company_detector。
FILTER_KEYS = ["全部"] + cd.COMPANIES_DISPLAY
# 2026/11 介面最佳化第 2 天：新增篩選(多個條件為 AND；不記在設定)
SHIP_FILTERS = ["全部", "出口", "國內", "未填"]
REPORT_FILTERS = ["全部", "紙本", "電子", "紙本＋電子", "未填"]
# 日期欄「留空」以最小日期表示(顯示「不限」)
_BLANK_QDATE = QDate(2000, 1, 1)


def _report_key(text) -> str:
    """報告類型歸類：紙本／電子／紙本＋電子(半形 + 併入)／未填。"""
    t = str(text or "").strip().replace("+", "＋")
    return t if t in ("紙本", "電子", "紙本＋電子") else "未填"


def _ship_key(text) -> str:
    t = str(text or "").strip()
    return t if t in ("出口", "國內") else "未填"

# 欄位語意(供對齊/字體規則使用)
C_MONTH, C_DATE, C_CUSTOMER, C_COMPANY = 0, 1, 2, 3
C_DOC, C_SHIP, C_REPORT, C_QTY, C_BOX, C_CREATED = 4, 5, 6, 7, 8, 9
CENTER_COLS = (C_MONTH, C_DATE, C_SHIP)
RIGHT_COLS = (C_QTY, C_BOX)
MONO_COLS = (C_DOC,)
# 數量/箱數欄：顯示維持格式化文字(K/KK、千分位)，排序改用真實數值。
NUMERIC_SORT_COLS = (C_QTY, C_BOX)
# 月份/日期欄依實際日期排序(v1.10.3)：月份欄以文字排序時「10」「11」會排在「4」「9」前面。
DATE_SORT_COLS = (C_MONTH, C_DATE)
MIN_WIDTHS = {C_MONTH: 56, C_DATE: 96, C_CUSTOMER: 150, C_COMPANY: 64,
              C_DOC: 150, C_SHIP: 76, C_REPORT: 90, C_QTY: 76, C_BOX: 56,
              C_CREATED: 148}

# 空白內容一律顯示為破折號(整表一致；P0-8)
EMPTY_DASH = "—"


def _month_cell(record) -> str:
    """月份欄顯示(v1.12.0)：有日期就顯示日期的月份。

    舊 Excel 的月份欄多半只在每月第一列填寫，匯入時沿用上一列，造成例如
    5～8 月的紀錄顯示 4。只改顯示，資料庫內的月份欄位保持原值。
    """
    m = helpers.display_month(record)
    return str(m) if m else _dash("")


def _dash(value) -> str:
    """空字串/None → '—'，其餘照原值(P0-8 一致化空欄位呈現)。"""
    text = "" if value is None else str(value).strip()
    return text if text else EMPTY_DASH


class _NumericSortItem(QTableWidgetItem):
    """數字排序格子(數量/箱數/月份/日期)：顯示文字不變，排序比較值改為真實整數。

    為什麼需要：數量欄顯示為 K/KK 縮寫(例「1.2K」)、箱數含千分位(例「1,000」)，
    QTableWidgetItem 預設以顯示字串排序，會把「1.2K」排在「999」之前、
    「1,000」排在「999」之前。改為覆寫比較運算子後，Qt 排序即依數值進行，
    表格顯示格式完全不變。
    """

    def __init__(self, text: str, sort_value):
        super().__init__(text)
        try:
            self._sort_value = int(sort_value or 0)
        except (TypeError, ValueError):
            self._sort_value = 0

    def __lt__(self, other):
        if isinstance(other, _NumericSortItem):
            return self._sort_value < other._sort_value
        return super().__lt__(other)


def _date_sort_value(record) -> int:
    """月份/日期欄的排序值：有日期用 YYYYMMDD；沒有日期只用月份(排在有日期的前面)。"""
    d = helpers.record_date(record)
    if d is not None:
        return d.year * 10000 + d.month * 100 + d.day
    try:
        return int(record.month or 0)
    except (TypeError, ValueError):
        return 0


def _date_cell(record) -> str:
    """日期欄文字(2026/09 修正)。

    正常：顯示完整日期，讓「首頁區間筆數」與本頁列數可以被直接比對。
    年份異常：補上「⚠」前綴，滑鼠移上去另有完整說明，避免使用者以為程式算錯。
    """
    text = record.display_date or EMPTY_DASH
    if record.display_date and not helpers.is_plausible_date(
            helpers.record_date(record)):
        return f"⚠ {text}"
    return text


def _date_tip(record) -> str | None:
    """日期欄 tooltip：僅在年份異常時提供(正常時不加，維持畫面乾淨)。"""
    d = helpers.record_date(record)
    if d is None or helpers.is_plausible_date(d):
        return None
    earliest, latest = helpers.plausible_date_window()
    return (f"⚠ 日期年份可能登打錯誤：{record.display_date}\n"
            f"合理範圍約 {earliest.strftime('%Y/%m/%d')} ~ "
            f"{latest.strftime('%Y/%m/%d')}。\n"
            "此列因日期不在合理範圍內，不會被首頁的日期區間統計列入\n"
            "（首頁以完整日期篩選，本頁以顯示為主），請用［修改］更正年份。")


class RecordsPage(QWidget):
    def __init__(self, context: AppContext, parent=None):
        super().__init__(parent)
        self.context = context
        self._rows = []          # 目前篩選後的紀錄清單
        self._build()
        self._update_count_label()

    def _build(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 18, 18, 18)
        title = QLabel("紀錄管理")
        title.setObjectName("SectionTitle")
        root.addWidget(title)

        # 搜尋列
        top = QHBoxLayout()
        top.addWidget(QLabel("搜尋:"))
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("客戶 / 公司 / 出通單號 / 日期…")
        # 搜尋防抖：連續打字時只在停頓 220ms 後重繪一次(與首頁一致)；
        # 每打一個字就重建上千列表格會卡頓。按 Enter 立即套用。
        self._search_timer = QTimer(self)
        self._search_timer.setSingleShot(True)
        self._search_timer.setInterval(SEARCH_DEBOUNCE_MS)
        self._search_timer.timeout.connect(self.apply_filter)
        self.search_edit.textChanged.connect(self._search_timer.start)
        self.search_edit.returnPressed.connect(self.flush_search)
        top.addWidget(self.search_edit, 1)
        top.addWidget(QLabel("公司:"))
        self.company_filter = QComboBox()
        self.company_filter.addItems(list(FILTER_KEYS))
        self.company_filter.currentIndexChanged.connect(self.apply_filter)
        top.addWidget(self.company_filter)
        root.addLayout(top)

        # 第二列篩選：日期區間 / 出口國內 / 報告類型 / 清除 / 符合筆數
        f2 = QHBoxLayout()
        f2.addWidget(QLabel("日期:"))
        self.date_from = self._make_blank_date("起日(留空＝不限)")
        f2.addWidget(self.date_from)
        f2.addWidget(QLabel("～"))
        self.date_to = self._make_blank_date("迄日(留空＝不限)")
        f2.addWidget(self.date_to)
        f2.addWidget(QLabel("出口/國內:"))
        self.ship_filter = QComboBox()
        self.ship_filter.addItems(SHIP_FILTERS)
        self.ship_filter.currentIndexChanged.connect(self.apply_filter)
        f2.addWidget(self.ship_filter)
        f2.addWidget(QLabel("報告類型:"))
        self.report_filter = QComboBox()
        self.report_filter.addItems(REPORT_FILTERS)
        self.report_filter.currentIndexChanged.connect(self.apply_filter)
        f2.addWidget(self.report_filter)
        self.clear_btn = QPushButton("清除篩選")
        icons.set_icon(self.clear_btn, "filter_clear")
        self.clear_btn.setToolTip("清除搜尋文字與所有篩選條件，回到全部紀錄。")
        self.clear_btn.clicked.connect(self.clear_filters)
        f2.addWidget(self.clear_btn)
        f2.addStretch(1)
        # v1.12.0：查看已刪除的紀錄並可還原(誤刪時救回)
        self.show_deleted_chk = QCheckBox("只看已刪除")
        self.show_deleted_chk.setToolTip(
            "勾選後列出已刪除的紀錄(最近刪除的在前)，可選一筆按「還原紀錄」救回。")
        self.show_deleted_chk.toggled.connect(self._on_show_deleted_toggled)
        f2.addWidget(self.show_deleted_chk)
        self.count_lbl = QLabel("")
        self.count_lbl.setObjectName("CountBadge")
        f2.addWidget(self.count_lbl)
        root.addLayout(f2)

        self.table = QTableWidget(0, len(COLUMNS))
        self.table.setHorizontalHeaderLabels(COLUMNS)
        # 共用表格設定：固定表頭、單列選取、hover、一致行高(P0-4/P0-5/P0-6/P0-7)
        setup_table(self.table, mono_columns=MONO_COLS,
                    center_columns=CENTER_COLS, right_columns=RIGHT_COLS,
                    row_height=26)
        self.table.setSortingEnabled(True)
        # 雙擊列 / 選取列按 Enter ＝ 開啟編輯(與「修改/查看」相同)
        self.table.cellDoubleClicked.connect(lambda _r, _c: self.edit_selected())
        for key in ("Return", "Enter"):
            sc = QShortcut(QKeySequence(key), self.table)
            sc.setContext(Qt.WidgetShortcut)
            sc.activated.connect(self.edit_selected)
        root.addWidget(self.table, 1)

        btn = QHBoxLayout()
        btn.addStretch(1)
        refresh = QPushButton("重新讀取(F5)")
        icons.set_icon(refresh, "refresh")
        refresh.clicked.connect(self.reload_data)
        btn.addWidget(refresh)
        # 修正(2026/10)：按鈕標示 F5，先前卻沒有實際綁定；補上快捷鍵。
        QShortcut(QKeySequence("F5"), self).activated.connect(self.reload_data)
        self.edit_btn = QPushButton("修改/查看")
        icons.set_icon(self.edit_btn, "edit")
        self.edit_btn.clicked.connect(self.edit_selected)
        btn.addWidget(self.edit_btn)
        self.delete_btn = QPushButton("刪除")
        self.delete_btn.setObjectName("Danger")
        icons.set_icon(self.delete_btn, "delete", role="danger")
        self.delete_btn.clicked.connect(self.delete_selected)
        btn.addWidget(self.delete_btn)
        self.restore_btn = QPushButton("還原紀錄")
        icons.set_icon(self.restore_btn, "refresh")
        self.restore_btn.setToolTip("把選取的已刪除紀錄還原，重新出現在列表與統計中。")
        self.restore_btn.clicked.connect(self.restore_selected)
        self.restore_btn.setVisible(False)
        btn.addWidget(self.restore_btn)
        export_btn = QPushButton("匯出 Excel")
        icons.set_icon(export_btn, "export")
        export_btn.setToolTip(
            "匯出目前畫面的篩選結果(搜尋、公司、日期、出口/國內、報告類型)；\n"
            "有設定篩選時預設就是篩選結果，也可在下一步改選「全部紀錄」。\n"
            "一律產生新的 Excel 檔，不會修改任何資料。")
        export_btn.clicked.connect(self.export_excel)
        self.export_btn = export_btn
        btn.addWidget(export_btn)
        root.addLayout(btn)
    # ------------------------------------------------------------------ #
    # 篩選
    # ------------------------------------------------------------------ #
    def _make_blank_date(self, tip: str) -> SafeDateEdit:
        de = SafeDateEdit(plausible_range=False)
        de.setMinimumDate(_BLANK_QDATE)
        de.setSpecialValueText("不限")
        de.setDate(_BLANK_QDATE)
        de.setMinimumWidth(110)
        de.setToolTip(tip + "；選「不限」或按「清除篩選」即取消。")
        de.dateChanged.connect(lambda _d: self.apply_filter())
        return de

    @staticmethod
    def _date_value(edit: QDateEdit) -> date | None:
        q = edit.date()
        if q == _BLANK_QDATE:
            return None
        return date(q.year(), q.month(), q.day())

    def set_date_range(self, start: date | None, end: date | None):
        """程式/測試設定日期區間；None ＝ 不限。"""
        for edit, v in ((self.date_from, start), (self.date_to, end)):
            edit.blockSignals(True)
            edit.setDate(_BLANK_QDATE if v is None
                         else QDate(v.year, v.month, v.day))
            edit.blockSignals(False)
        self.apply_filter()

    def has_filters(self) -> bool:
        return bool(self.search_edit.text().strip()
                    or self.company_filter.currentIndex() > 0
                    or self.ship_filter.currentIndex() > 0
                    or self.report_filter.currentIndex() > 0
                    or self._date_value(self.date_from)
                    or self._date_value(self.date_to))

    def clear_filters(self):
        """清除搜尋與所有篩選條件(只重繪一次)。"""
        widgets = (self.search_edit, self.company_filter, self.ship_filter,
                   self.report_filter, self.date_from, self.date_to)
        for w in widgets:
            w.blockSignals(True)
        self.search_edit.clear()
        for cb in (self.company_filter, self.ship_filter, self.report_filter):
            cb.setCurrentIndex(0)
        self.date_from.setDate(_BLANK_QDATE)
        self.date_to.setDate(_BLANK_QDATE)
        for w in widgets:
            w.blockSignals(False)
        self.apply_filter()

    def _update_count_label(self):
        if not hasattr(self, "count_lbl"):
            return
        n = len(self._rows)
        total = len(self._source_records())
        prefix = "已刪除：" if self.showing_deleted() else ""
        self.count_lbl.setText(f"{prefix}符合 {n} 筆" + (f"（共 {total} 筆）"
                                                         if n != total else ""))

    def refresh_data(self):
        """以 `context.current_records` 重繪(不重讀資料庫)。

        與首頁／統計頁一致：`refresh_data` 只反映目前快取。呼叫端(如
        `MainWindow.refresh_all_pages`)通常已先 `context.reload()`，此時快取
        即為最新資料。需要主動重新讀取請用 `reload_data()`(F5／「重新讀取」按鈕)。
        資料庫尚未建立時 current_records 為空，表格顯示 0 筆。
        """
        if self.showing_deleted() and self.isVisible():
            self._load_deleted()
        self.apply_filter()

    # ---- 已刪除紀錄(v1.12.0) ----
    def showing_deleted(self) -> bool:
        return hasattr(self, "show_deleted_chk") and self.show_deleted_chk.isChecked()

    def _source_records(self) -> list:
        if self.showing_deleted():
            return getattr(self, "_deleted_records", [])
        return self.context.current_records or []

    def _load_deleted(self) -> None:
        self._deleted_records = []
        if not self.context.has_database():
            return
        try:
            self._deleted_records = self.context.make_repository().list_deleted_records()
        except Exception as exc:
            log.error("讀取已刪除紀錄失敗: %s", exc)
            QMessageBox.warning(self, "讀取失敗", f"讀取已刪除紀錄失敗：{exc}")

    def _on_show_deleted_toggled(self, checked: bool) -> None:
        if checked:
            self._load_deleted()
        self.delete_btn.setVisible(not checked)
        self.edit_btn.setEnabled(not checked)
        self.export_btn.setEnabled(not checked)
        self.restore_btn.setVisible(checked)
        self.apply_filter()

    def restore_selected(self):
        rec = self._selected_record()
        if rec is None or not self.showing_deleted():
            return
        note = getattr(rec, "deleted_note", "")
        answer = QMessageBox.question(
            self, "確認還原",
            f"確定要還原以下紀錄？\n出通單號：{rec.document_number}\n"
            f"客戶：{rec.customer}　日期：{rec.display_date}"
            + (f"\n刪除註記：{note}" if note else "")
            + "\n\n還原後會重新出現在列表與統計中。",
            QMessageBox.Yes | QMessageBox.No)
        if answer != QMessageBox.Yes:
            return
        repo = self.context.make_repository()
        try:
            try:
                repo.restore_record(rec.record_id, rec.document_number)
            except DuplicateDocumentError:
                again = QMessageBox.question(
                    self, "出通單號重複",
                    f"出通單號「{rec.document_number}」已有其他未刪除的紀錄。\n"
                    "仍要還原嗎？(會有兩筆相同單號)",
                    QMessageBox.Yes | QMessageBox.No)
                if again != QMessageBox.Yes:
                    return
                repo.restore_record(rec.record_id, rec.document_number,
                                    allow_duplicate=True)
        except StorageLockedError as exc:
            QMessageBox.warning(self, "無法還原", str(exc))
            return
        except RecordConflictError as exc:
            QMessageBox.warning(self, exc.title, str(exc))
        except Exception as exc:
            log.error("還原失敗: %s", exc)
            QMessageBox.critical(self, "還原錯誤", str(exc))
            return
        self.context.reload()
        self._load_deleted()
        self._refresh_all_data_pages()

    def reload_data(self):
        """強制重新讀取資料庫後重繪，並更新 `context.current_records`。

        公司欄位顯示原值(不改寫)；讀取結果供其他頁面共用。
        """
        ctx = self.context
        if not ctx.has_database():
            ctx.current_records = []
            self.apply_filter()
            return
        try:
            all_recs = ctx.make_repository().list_records()
            ctx.current_records = all_recs
        except Exception as exc:
            log.error("紀錄讀取失敗: %s", exc)
            QMessageBox.warning(self, "讀取失敗", f"讀取資料庫失敗：{exc}")
            return
        if self.showing_deleted():
            self._load_deleted()
        self._refresh_all_data_pages()

    def _filtered_records(self):
        ctx = self.context
        q = self.search_edit.text().strip().lower()
        comp = self.company_filter.currentText()
        ship = self.ship_filter.currentText()
        report = self.report_filter.currentText()
        d_from = self._date_value(self.date_from)
        d_to = self._date_value(self.date_to)
        if d_from and d_to and d_from > d_to:
            d_from, d_to = d_to, d_from
        out = []
        for r in self._source_records():
            if comp != "全部" and r.company != comp:
                continue
            if ship != "全部" and _ship_key(r.shipment_type) != ship:
                continue
            if report != "全部" and _report_key(r.report_type) != report:
                continue
            if d_from or d_to:
                d = helpers.record_date(r)
                if d is None or (d_from and d < d_from) or (d_to and d > d_to):
                    continue
            if q:
                hay = ("|".join([r.customer, r.company, r.document_number,
                                 r.shipment_type, r.report_type, r.display_date,
                                 r.display_created_at, r.merged_box or "",
                                 r.transport or ""])
                       .lower())
                if q not in hay:
                    continue
            out.append(r)
        return out

    def _selected_record_id(self):
        row = self.table.currentRow()
        item = self.table.item(row, C_MONTH) if row >= 0 else None
        idx = item.data(Qt.UserRole) if item else None
        if isinstance(idx, int) and 0 <= idx < len(self._rows):
            return self._rows[idx].record_id
        return None

    def flush_search(self):
        """有尚未套用的搜尋字串就立即套用(匯出等動作前呼叫，避免用到舊結果)。"""
        if self._search_timer.isActive():
            self.apply_filter()

    def apply_filter(self):
        self._search_timer.stop()
        # 重繪前記住選取列與捲動位置，重繪後盡量還原(編輯/刪除後同步用)
        keep_id = self._selected_record_id()
        vbar = self.table.verticalScrollBar()
        keep_scroll = vbar.value()
        self._rows = self._filtered_records()
        rows = self._rows
        self.table.setSortingEnabled(False)
        self.table.setRowCount(len(rows))
        for i, r in enumerate(rows):
            # 空白欄位統一以「—」呈現(P0-8)；數量/箱數 0 視為未填。
            # 日期欄另標示「年份異常」列，讓首頁與本頁筆數差異可被解釋(2026/09 修正)。
            ship_text = (f"{r.shipment_type} {r.transport}".strip()
                         if r.shipment_type else (r.transport or ""))
            vals = [_month_cell(r), _date_cell(r),
                    _dash(r.customer), _dash(r.company), _dash(r.document_number),
                    _dash(ship_text), _dash(r.report_type),
                    _dash(helpers.format_qty(r.quantity, blank_zero=True)),
                    _dash(helpers.box_display(r.box_count, r.merged_box)),
                    _dash(r.display_created_at)]
            tips = {}
            date_tip = _date_tip(r)
            if date_tip:
                tips[C_DATE] = date_tip
            if r.quantity:
                tips[C_QTY] = f"{int(r.quantity):,}"     # 完整數量
            if r.box_count:
                tips[C_BOX] = f"{int(r.box_count):,}"
            if r.merged_box:
                note = f"併箱代號：{r.merged_box}（同客戶＋同代號合併計 1 箱）"
                tips[C_BOX] = (tips.get(C_BOX, "") + "\n" + note).strip()
            if r.customer:
                tips[C_CUSTOMER] = r.customer        # 長客戶名被截斷時可看全貌
            if r.document_number:
                tips[C_DOC] = r.document_number
            if getattr(r, "deleted_note", ""):
                tips[C_DOC] = (tips.get(C_DOC, "") + f"\n刪除註記：{r.deleted_note}").strip()
            fill_row(self.table, i, vals, mono_columns=MONO_COLS,
                     center_columns=CENTER_COLS, right_columns=RIGHT_COLS,
                     tooltips=tips)
            # 數量/箱數改用數值排序(顯示文字、對齊、tooltip 全部沿用原格子)。
            for c in NUMERIC_SORT_COLS + DATE_SORT_COLS:
                if c in DATE_SORT_COLS:
                    raw = _date_sort_value(r)
                else:
                    raw = r.quantity if c == C_QTY else r.box_count
                old = self.table.item(i, c)
                if old is None:
                    continue
                num_item = _NumericSortItem(old.text(), raw)
                num_item.setTextAlignment(Qt.AlignmentFlag(old.textAlignment()))
                if old.toolTip():
                    num_item.setToolTip(old.toolTip())
                self.table.setItem(i, c, num_item)
            # 選取回復用：UserRole 需存在於第 0 欄(setItem 後再指定)
            self.table.item(i, C_MONTH).setData(Qt.UserRole, i)
        self.table.setSortingEnabled(True)
        autosize(self.table, min_widths=MIN_WIDTHS)
        self._update_count_label()
        self._restore_selection(keep_id, keep_scroll)

    def _restore_selection(self, record_id, scroll: int):
        if record_id is not None:
            for i in range(self.table.rowCount()):
                item = self.table.item(i, C_MONTH)
                idx = item.data(Qt.UserRole) if item else None
                if (isinstance(idx, int) and 0 <= idx < len(self._rows)
                        and self._rows[idx].record_id == record_id):
                    self.table.setCurrentCell(i, C_MONTH)
                    break
        self.table.verticalScrollBar().setValue(scroll)

    def select_record_id(self, record_id) -> bool:
        """選取指定紀錄所在列(測試/其他頁面用)。"""
        self._restore_selection(record_id, self.table.verticalScrollBar().value())
        return self._selected_record_id() == record_id

    def _selected_record(self):
        row = self.table.currentRow()
        if row < 0 or row >= self.table.rowCount():
            QMessageBox.information(self, "未選取", "請先選取一列紀錄。")
            return None
        header_item = self.table.item(row, C_MONTH)
        idx = header_item.data(Qt.UserRole) if header_item else None
        if isinstance(idx, int) and 0 <= idx < len(self._rows):
            return self._rows[idx]
        QMessageBox.information(self, "未選取", "請先在表格中選取一列。")
        return None

    def edit_selected(self):
        if self.showing_deleted():          # 已刪除的紀錄不能編輯，要先還原
            return
        rec = self._selected_record()
        if rec is None:
            return
        from src.ui.record_edit_dialog import RecordEditDialog
        dlg = RecordEditDialog(rec, self.context, parent=self)
        try:
            dlg.exec()
            changed = getattr(dlg, "data_changed", True)
        finally:
            dlg.deleteLater()
        if changed:
            self._refresh_all_data_pages()

    def delete_selected(self):
        rec = self._selected_record()
        if rec is None:
            return
        if rec.record_id is None:
            QMessageBox.warning(self, "無法刪除", "此列缺少紀錄編號，無法定位刪除。")
            return
        # 刪除只保留原有的確認流程；關鍵字警告是針對登打內容，刪除時不再檢查。
        answer = QMessageBox.question(
            self, "確認刪除",
            f"確定要「刪除」以下紀錄？\n出通單號：{rec.document_number}\n"
            f"客戶：{rec.customer}　日期：{rec.display_date}\n\n"
            "※ 只標記為已刪除，原資料仍完整保留在資料庫、可回溯"
            "（匯出時勾選「包含已刪除」可看到）；標記後此列將不再顯示於列表。",
            QMessageBox.Yes | QMessageBox.No)
        if answer != QMessageBox.Yes:
            return
        try:
            self.context.make_repository().soft_delete_record(
                rec.record_id, rec.document_number)
        except StorageLockedError as exc:
            QMessageBox.warning(self, "無法刪除", str(exc))
            return
        except RecordConflictError as exc:
            QMessageBox.warning(self, exc.title, str(exc))
            self.context.reload()
            self._refresh_all_data_pages()
            return
        except Exception as exc:
            log.error("刪除失敗: %s", exc)
            QMessageBox.critical(self, "刪除錯誤", str(exc))
            return
        self.context.reload()          # 快取改由 reload 更新
        self._refresh_all_data_pages()
        QMessageBox.information(self, "完成", "✓ 已刪除（標記為已刪除，原資料已保留）")

    def _refresh_all_data_pages(self):
        """寫入/刪除/重讀後統一刷新全部資料頁（無主視窗時僅刷新自己，避免重複重繪兩次）。"""
        win = self.window()
        fn = (getattr(win, "refresh_data_pages", None)
              or getattr(win, "refresh_all_pages", None))
        if callable(fn) and win is not self:
            try:
                fn()
            except Exception as exc:                # pragma: no cover
                log.warning("刷新其他頁面失敗: %s", exc)
        else:
            self.refresh_data()

    _refresh_other_pages = _refresh_all_data_pages

    def export_excel(self):
        """匯出 Excel：從資料庫讀取，產生新檔(不寫回任何既有 Excel)。"""
        self.flush_search()
        ctx = self.context
        if not ctx.has_database():
            QMessageBox.information(self, "無資料", "尚未建立資料庫，沒有可匯出的資料。")
            return
        dlg = ExportOptionsDialog(len(self._rows), len(ctx.current_records), self,
                                  prefer_filtered=self.has_filters())
        try:
            if not dlg.exec():
                return
            only_filtered, include_deleted = dlg.choice()
        finally:
            dlg.deleteLater()
        path, _ = QFileDialog.getSaveFileName(
            self, "匯出紀錄", f"OQC匯出_{datetime.now():%Y%m%d}.xlsx",
            "Excel 檔案 (*.xlsx)")
        if not path:
            return
        self.export_to(path, only_filtered=only_filtered,
                       include_deleted=include_deleted)

    def export_to(self, path: str, only_filtered: bool = False,
                  include_deleted: bool = False) -> int | None:
        """匯出到 path；回傳筆數，失敗或取消回 None。"""
        self.flush_search()
        ctx = self.context
        target = os.path.normcase(os.path.abspath(path))
        # 修正(2026/10)：不可覆蓋舊的正式 Excel；也不可覆蓋資料庫本身。
        for protected in (getattr(ctx, "excel_path", ""), ctx.db_path):
            if protected and target == os.path.normcase(os.path.abspath(protected)):
                QMessageBox.warning(
                    self, "無法匯出",
                    "匯出檔不可與舊的正式 Excel 或資料庫同一個檔案，"
                    "請另存其他檔名或位置。")
                return None
        try:
            rows = ctx.make_repository().list_export_rows(
                include_deleted=include_deleted and not only_filtered)
            if only_filtered:
                wanted = {r.record_id for r in self._rows}
                rows = [x for x in rows if x.record.record_id in wanted]
            if not rows:
                QMessageBox.information(self, "無資料", "目前沒有可匯出的資料。")
                return None
            count = excel_exporter.export_records(
                path, rows,
                include_deleted=include_deleted and not only_filtered)
        except Exception as exc:
            log.error("匯出失敗: %s", exc)
            QMessageBox.critical(self, "匯出失敗", str(exc))
            return None
        QMessageBox.information(self, "完成", f"✓ 已匯出 {count} 筆至：\n{path}")
        return count


class ExportOptionsDialog(QDialog):
    """匯出範圍選擇：目前篩選結果／全部(可含已刪除)。預設只匯出未刪除。"""

    def __init__(self, filtered: int, total: int, parent=None,
                 prefer_filtered: bool = False):
        super().__init__(parent)
        self.setWindowTitle("匯出 Excel")
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("要匯出哪些紀錄？（會產生新的 Excel 檔）"))
        self.all_radio = QRadioButton(f"全部紀錄（{total} 筆）")
        self.filtered_radio = QRadioButton(f"目前畫面的篩選結果（{filtered} 筆）")
        lay.addWidget(self.all_radio)
        lay.addWidget(self.filtered_radio)
        self.deleted_chk = QCheckBox("包含已刪除的紀錄（多一欄「刪除註記」）")
        lay.addWidget(self.deleted_chk)
        # 有設定篩選時預設匯出篩選結果；沒有篩選時預設全部(兩者筆數相同)
        (self.filtered_radio if prefer_filtered else self.all_radio).setChecked(True)
        self.deleted_chk.setEnabled(not prefer_filtered)
        self.filtered_radio.toggled.connect(
            lambda on: self.deleted_chk.setEnabled(not on))
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("匯出…")
        buttons.button(QDialogButtonBox.Cancel).setText("取消")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        lay.addWidget(buttons)

    def choice(self) -> tuple[bool, bool]:
        """回傳(只匯出篩選結果, 包含已刪除)。"""
        only_filtered = self.filtered_radio.isChecked()
        return only_filtered, (self.deleted_chk.isChecked() and not only_filtered)
