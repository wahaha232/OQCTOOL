"""
紀錄管理(提示詞 §29-30)
顯示欄位並支援搜尋/排序/篩選/修改/刪除/匯出 Excel。
※編輯/刪除前皆會先在 ExcelService 內做備份；歷史公司列保持原值(讀 Excel, 不重算 §48)。

介面最佳化(2026/09/23 P0)：
  - 月份/日期/出口國內置中、數量/箱數右對齊、出通單號等寬字體。
  - 固定表頭、hover、單列選取、一致行高；長文字以 tooltip 補足。
  - 空白欄位一律以「—」呈現(整表一致，不混用空白/N/A/-)。
  ※ 僅呈現層調整：篩選、排序、匯出與 Excel 讀寫邏輯完全未變。
"""
from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QApplication, QComboBox, QFileDialog, QHBoxLayout,
                               QLabel, QLineEdit, QMessageBox, QPushButton,
                               QTableWidget, QVBoxLayout,
                               QWidget)

from src.services import company_detector as cd
from src.services.excel_service import (ExcelLockedError,
                                        RecordRowMismatchError)
from src.models.oqc_record import OQCRecord
from src.ui.app_context import AppContext
from src.ui.widgets import autosize, fill_row, setup_table
from src.utils import helpers
from src.utils.logger import get_logger

log = get_logger("records")

COLUMNS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
           "報告類型", "數量（K）", "箱數", "登錄時間"]
FILTER_KEYS = ["全部", "力禾", "力垣", "健略", "交邦", "日電貿", "通盛"]

# 欄位語意(供對齊/字體規則使用)
C_MONTH, C_DATE, C_CUSTOMER, C_COMPANY = 0, 1, 2, 3
C_DOC, C_SHIP, C_REPORT, C_QTY, C_BOX, C_CREATED = 4, 5, 6, 7, 8, 9
CENTER_COLS = (C_MONTH, C_DATE, C_SHIP)
RIGHT_COLS = (C_QTY, C_BOX)
MONO_COLS = (C_DOC,)
MIN_WIDTHS = {C_MONTH: 56, C_DATE: 96, C_CUSTOMER: 150, C_COMPANY: 64,
              C_DOC: 150, C_SHIP: 76, C_REPORT: 90, C_QTY: 76, C_BOX: 56,
              C_CREATED: 148}

# 空白內容一律顯示為破折號(整表一致；P0-8)
EMPTY_DASH = "—"


def _dash(value) -> str:
    """空字串/None → '—'，其餘照原值(P0-8 一致化空欄位呈現)。"""
    text = "" if value is None else str(value).strip()
    return text if text else EMPTY_DASH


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
            "（首頁以完整日期篩選，本頁以顯示為主），請於 Excel 或［修改］更正年份。")


class RecordsPage(QWidget):
    def __init__(self, context: AppContext, parent=None):
        super().__init__(parent)
        self.context = context
        self._rows = []          # list[OQCRecord] 目前篩選後
        self._build()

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
        self.search_edit.textChanged.connect(self.apply_filter)
        top.addWidget(self.search_edit, 1)
        top.addWidget(QLabel("公司:"))
        self.company_filter = QComboBox()
        self.company_filter.addItems(list(FILTER_KEYS))
        self.company_filter.currentIndexChanged.connect(self.apply_filter)
        top.addWidget(self.company_filter)
        root.addLayout(top)

        self.table = QTableWidget(0, len(COLUMNS))
        self.table.setHorizontalHeaderLabels(COLUMNS)
        # 共用表格設定：固定表頭、單列選取、hover、一致行高(P0-4/P0-5/P0-6/P0-7)
        setup_table(self.table, mono_columns=MONO_COLS,
                    center_columns=CENTER_COLS, right_columns=RIGHT_COLS,
                    row_height=26)
        self.table.setSortingEnabled(True)
        root.addWidget(self.table, 1)

        btn = QHBoxLayout()
        btn.addStretch(1)
        refresh = QPushButton("重新讀取(F5)")
        refresh.clicked.connect(self.refresh_data)
        btn.addWidget(refresh)
        self.edit_btn = QPushButton("修改/查看")
        self.edit_btn.clicked.connect(self.edit_selected)
        btn.addWidget(self.edit_btn)
        self.delete_btn = QPushButton("刪除")
        self.delete_btn.clicked.connect(self.delete_selected)
        btn.addWidget(self.delete_btn)
        export_btn = QPushButton("匯出 Excel")
        export_btn.clicked.connect(self.export_excel)
        btn.addWidget(export_btn)
        root.addLayout(btn)
    def refresh_data(self):
        # 記錄管理直接顯示 Excel 原值(公司欄位不改寫)
        ctx = self.context
        if not ctx.excel_path:
            self.table.setRowCount(0)
            return
        try:
            svc = ctx.make_service()
            svc.load()
            all_recs = svc.read_all()
            svc.close()
            ctx.current_records = all_recs
        except Exception as exc:
            log.error("紀錄讀取失敗: %s", exc)
            QMessageBox.warning(self, "讀取失敗", f"讀取 Excel 失敗：{exc}")
            return
        self.apply_filter()

    def _filtered_records(self):
        ctx = self.context
        q = self.search_edit.text().strip().lower()
        comp = self.company_filter.currentText()
        out = []
        for r in ctx.current_records:
            if comp != "全部" and r.company != comp:
                continue
            if q:
                hay = ("|".join([r.customer, r.company, r.document_number,
                                 r.shipment_type, r.report_type, r.display_date,
                                 r.display_created_at])
                       .lower())
                if q not in hay:
                    continue
            out.append(r)
        return out

    def apply_filter(self):
        self._rows = self._filtered_records()
        rows = self._rows
        self.table.setSortingEnabled(False)
        self.table.setRowCount(len(rows))
        for i, r in enumerate(rows):
            # 空白欄位統一以「—」呈現(P0-8)；數量/箱數 0 視為未填。
            # 日期欄另標示「年份異常」列，讓首頁與本頁筆數差異可被解釋(2026/09 修正)。
            vals = [_dash(r.month), _date_cell(r),
                    _dash(r.customer), _dash(r.company), _dash(r.document_number),
                    _dash(r.shipment_type), _dash(r.report_type),
                    _dash(helpers.format_qty(r.quantity, blank_zero=True)),
                    _dash(f"{r.box_count:,}" if r.box_count else ""),
                    _dash(r.display_created_at)]
            tips = {}
            date_tip = _date_tip(r)
            if date_tip:
                tips[C_DATE] = date_tip
            if r.quantity:
                tips[C_QTY] = f"{int(r.quantity):,}"     # 完整數量
            if r.box_count:
                tips[C_BOX] = f"{int(r.box_count):,}"
            if r.customer:
                tips[C_CUSTOMER] = r.customer        # 長客戶名被截斷時可看全貌
            if r.document_number:
                tips[C_DOC] = r.document_number
            fill_row(self.table, i, vals, mono_columns=MONO_COLS,
                     center_columns=CENTER_COLS, right_columns=RIGHT_COLS,
                     tooltips=tips)
            # 選取回復用：UserRole 需存在於第 0 欄(setItem 後再指定)
            self.table.item(i, C_MONTH).setData(Qt.UserRole, i)
        self.table.setSortingEnabled(True)
        autosize(self.table, min_widths=MIN_WIDTHS)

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
        rec = self._selected_record()
        if rec is None:
            return
        from src.ui.record_edit_dialog import RecordEditDialog
        dlg = RecordEditDialog(rec, self.context, parent=self)
        if dlg.exec_():
            self.refresh_data()

    def delete_selected(self):
        rec = self._selected_record()
        if rec is None:
            return
        if rec.excel_row is None:
            QMessageBox.warning(self, "無法刪除", "此列缺少 Excel 列資訊，無法定位刪除。")
            return
        answer = QMessageBox.question(
            self, "確認刪除",
            f"確定要「刪除」以下紀錄？\n出通單號：{rec.document_number}\n"
            f"客戶：{rec.customer}　日期：{rec.display_date}\n\n"
            "※ 僅在「刪除註記」欄標記刪除，原資料仍完整保留、可回溯；"
            "標記後此列將不再顯示於列表。",
            QMessageBox.Yes | QMessageBox.No)
        if answer != QMessageBox.Yes:
            return
        try:
            svc = self.context.make_service()
            svc.load()
            svc.soft_delete_record(rec.excel_row, rec.document_number)
            svc.close()
        except ExcelLockedError as exc:
            QMessageBox.warning(self, "無法刪除", str(exc))
            return
        except RecordRowMismatchError as exc:
            QMessageBox.warning(self, "資料已變動", str(exc))
            self.context.reload()
            self.refresh_data()
            return
        except Exception as exc:
            log.error("刪除失敗: %s", exc)
            QMessageBox.critical(self, "刪除錯誤", str(exc))
            return
        self.context.reload()
        self.refresh_data()
        QMessageBox.information(self, "完成", "✓ 已刪除並記入備份註記（原資料已保留）")

    def export_excel(self):
        rows = self._rows
        if not rows:
            QMessageBox.information(self, "無資料", "目前沒有可匯出的資料。")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "匯出紀錄", "OQC匯出_篩選.xlsx",
            "Excel 檔案 (*.xlsx)")
        if not path:
            return
        try:
            import openpyxl
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "匯出"
            ws.append(COLUMNS)
            for r in rows:
                ws.append([r.month if r.month else "", r.display_date,
                           r.customer, r.company, r.document_number,
                           r.shipment_type, r.report_type,
                           r.quantity if r.quantity else "",
                           r.box_count if r.box_count else "",
                           r.display_created_at])
            wb.save(path)
        except Exception as exc:
            QMessageBox.critical(self, "匯出失敗", str(exc))
            return
        QMessageBox.information(self, "完成", f"✓ 已匯出 {len(rows)} 筆至：\n{path}")

