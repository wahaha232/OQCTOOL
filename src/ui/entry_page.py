"""
快速登打(提示詞 §17-24、§41-42)。
核心：輸入出通單號 → 即時自動判別公司(CompanyDetector)，公司欄位 Read-Only。
儲存流程走 ValidationService + ExcelService(含鎖定/備份)。
"""
from __future__ import annotations

from datetime import datetime

from PySide6.QtCore import QDate, QTimer, QStringListModel, Qt
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (QCheckBox, QComboBox, QCompleter,
                               QFrame, QGridLayout, QHBoxLayout, QLabel,
                               QLineEdit, QMessageBox, QPushButton, QRadioButton,
                               QVBoxLayout, QWidget)

from src.models.oqc_record import OQCRecord
from src.services import company_detector as cd
from src.services import validation_service as vs
from src.services.excel_service import ExcelLockedError
from src.ui.app_context import AppContext
from src.ui.widgets import NumberBox, SafeDateEdit
from src.utils import helpers
from src.utils.logger import get_logger

log = get_logger("entry")


class EntryPage(QWidget):
    def __init__(self, context: AppContext, parent=None):
        super().__init__(parent)
        self.context = context
        self._company_detected = None
        # 跨日偵測：命名與 HomePage/MainWindow 一致(_today_marker)，
        # 避免同一個概念在不同頁面用不同名字造成誤解。
        # 型別維持 QDate，因為此頁日期欄位是 SafeDateEdit(QDateEdit)。
        self._today_marker = QDate.currentDate()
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

        container = QFrame()
        container.setObjectName("Card")
        root.addWidget(container)

        grid = QGridLayout(container)
        grid.setVerticalSpacing(10)
        grid.setColumnStretch(1, 1)

        # 日期
        self._field_label(grid, 0, "日期")
        # SafeDateEdit：忽略滾輪與 PageUp/PageDown，並限制合理年份範圍，
        # 避免「游標停在年份欄位時誤滾一格」造成 2026 → 2027（實際發生過的錯誤）。
        self.date_edit = SafeDateEdit()
        self.date_edit.setDate(QDate.currentDate())
        self.date_edit.setToolTip(
            "登打日期。已停用滾輪與 PageUp/PageDown 改值，避免年份誤跳一級；"
            "年份超出合理範圍會被擋下。")
        grid.addWidget(self.date_edit, 0, 1)

        # 客戶名稱 Editable ComboBox + QCompleter(模糊建議)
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
        grid.addWidget(self.customer_combo, 1, 1)

        # 出通單號
        self._field_label(grid, 2, "出通單號")
        self.doc_edit = QLineEdit()
        self.doc_edit.setPlaceholderText("例：SCO-221-26A0001")
        self.doc_edit.textChanged.connect(self._on_doc_changed)
        grid.addWidget(self.doc_edit, 2, 1)

        # 公司別 ReadOnly
        self._field_label(grid, 3, "公司別")
        self.company_display = QLineEdit()
        self.company_display.setReadOnly(True)
        self.company_display.setPlaceholderText("尚未判別")
        grid.addWidget(self.company_display, 3, 1)
        self.company_status = QLabel("請先輸入出通單號。")
        self.company_status.setWordWrap(True)
        self.company_status.setStyleSheet("color:#2E7D32;")
        grid.addWidget(self.company_status, 4, 1)

        # 出口／國內
        self._field_label(grid, 5, "出口／國內")
        ship = QHBoxLayout()
        self.radio_export = QRadioButton("出口")
        self.radio_domestic = QRadioButton("國內")
        ship.addWidget(self.radio_export)
        ship.addWidget(self.radio_domestic)
        ship.addStretch(1)
        grid.addLayout(ship, 5, 1)

        # 報告類型(非必填：並非每家客戶都隨貨附報告，可留空)
        self._field_label(grid, 6, "報告類型（非必填）")
        rep = QHBoxLayout()
        self.chk_paper = QCheckBox("紙本")
        self.chk_electronic = QCheckBox("電子")
        rep.addWidget(self.chk_paper)
        rep.addWidget(self.chk_electronic)
        rep.addStretch(1)
        grid.addLayout(rep, 6, 1)

        # 數量 / 箱數(非必填；儲存後會同步到首頁的區間統計)
        # 使用 NumberBox：可打字輸入、上下按鈕可長按連發，
        # 且不會像 QSpinBox + specialValueText 那樣把鍵盤輸入吃掉。
        self._field_label(grid, 7, "數量／箱數（非必填）")
        num_row = QHBoxLayout()
        self.quantity_edit = NumberBox(99_999_999)
        self.quantity_edit.setToolTip(
            "填入本筆數量（存檔為完整整數）；儲存後會加到首頁「區間數量合計」。")
        num_row.addWidget(QLabel("數量"))
        num_row.addWidget(self.quantity_edit)
        # 即時顯示 K / KK 對照，方便核對(例：2000 → 2K)
        self.quantity_hint = QLabel("")
        self.quantity_hint.setObjectName("Hint")
        self.quantity_edit.lineEdit().textChanged.connect(self._on_qty_changed)
        num_row.addWidget(self.quantity_hint)
        self.box_edit = NumberBox(999_999)
        self.box_edit.setToolTip(
            "填入本筆箱數（存檔為完整整數）；儲存後會加到首頁「區間箱數合計」。")
        num_row.addSpacing(12)
        num_row.addWidget(QLabel("箱數"))
        num_row.addWidget(self.box_edit)
        num_row.addStretch(1)
        grid.addLayout(num_row, 7, 1)

        # 登錄時間(唯讀)：新增時自動記錄「按下儲存」的當下時間，
        # 不必手動輸入即可在 Excel／首頁／紀錄管理看到登錄時間。
        self._field_label(grid, 8, "登錄時間")
        stamp_row = QHBoxLayout()
        self.created_at_edit = QLineEdit()
        self.created_at_edit.setReadOnly(True)
        self.created_at_edit.setObjectName("CreatedAtDisplay")
        stamp_row.addWidget(self.created_at_edit, 1)
        grid.addLayout(stamp_row, 8, 1)

        root.addStretch(1)
        btn_row = QHBoxLayout()
        save_btn = QPushButton("儲存紀錄")
        save_btn.setObjectName("Primary")
        save_btn.clicked.connect(self.save_record)
        clear_btn = QPushButton("清空")
        clear_btn.clicked.connect(self.clear_form)
        btn_row.addStretch(1)
        btn_row.addWidget(clear_btn)
        btn_row.addWidget(save_btn)
        root.addLayout(btn_row)
    def _field_label(self, grid, row, text):
        lbl = QLabel(text)
        lbl.setObjectName("FieldLabel")
        grid.addWidget(lbl, row, 0)

    def _install_shortcuts(self):
        save_short = QShortcut(QKeySequence("Ctrl+S"), self)
        save_short.activated.connect(self.save_record)

    # ---------- 客戶下拉(模糊) ----------
    def _available_customers(self):
        seen = []
        for r in self.context.current_records:
            if r.customer and r.customer not in seen:
                seen.append(r.customer)
        return seen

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
        if raw != upper:
            # 移除非首尾空白後轉大寫(保持游標)
            cur = self.doc_edit.cursorPosition()
            self.doc_edit.blockSignals(True)
            self.doc_edit.setText(upper)
            self.doc_edit.setCursorPosition(min(cur, len(upper)))
            self.doc_edit.blockSignals(False)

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
                f"無英文字前綴 → 預設 {result.company}，如有其他公司請直接修改本欄後儲存",
                warn=False, editable=True)
        elif result.status == "unknown":
            self._set_company_state(
                "", f"⚠ 未知公司代碼：{result.prefix}；無法判別公司。請退回修改。",
                warn=True)
        else:
            self._set_company_state("", "請先輸入出通單號。", warn=False)

    def _set_company_state(self, company, status_text, warn: bool, editable: bool = False):
        self.company_display.setReadOnly(not editable)
        self.company_display.setText(company or "")
        self.company_display.setPlaceholderText("尚未判別" if not company else "")
        color = "#C62828" if warn else "#2E7D32"
        self.company_status.setStyleSheet(f"color:{color};")
        self.company_status.setText(status_text)

    def clear_form(self):
        today = QDate.currentDate()
        self._today_marker = today
        self.date_edit.setDate(today)
        self.customer_combo.setCurrentText("")
        self.doc_edit.clear()
        self.radio_export.setChecked(False)
        self.radio_domestic.setChecked(False)
        self.chk_paper.setChecked(False)
        self.chk_electronic.setChecked(False)
        self.quantity_edit.setValue(0)
        self.box_edit.setValue(0)
        self._company_detected = cd.CompanyDetectionResult(None, None, "empty")
        self._set_company_state("", "請先輸入出通單號。", warn=False)
        self._sync_created_at_label()

    def refresh_data(self):
        self._update_customer_suggestions()
    # ---------- 取值與儲存 ----------
    def _collect_record(self) -> OQCRecord:
        d = self.date_edit.date().toPython()
        customer = self.customer_combo.currentText().strip()
        doc = helpers.clean_text(self.doc_edit.text()).upper()
        ship = ("出口" if self.radio_export.isChecked()
                else "國內" if self.radio_domestic.isChecked() else "")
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
                        box_count=self.box_edit.value())
        # 登錄時間：按下儲存(或 Ctrl+S)的當下，精確到秒
        rec.created_at = datetime.now()
        return rec

    def save_record(self):
        ctx = self.context
        if not ctx.excel_path:
            QMessageBox.warning(self, "尚未選擇 Excel",
                                "請先到［設定］選擇 OQC 紀錄表 Excel 檔案。")
            return

        rec = self._collect_record()
        det = cd.analyze(rec.document_number)

        # 正常儲存要求「已知公司」(Test7：未知前綴拒絕儲存)
        if not rec.document_number:
            QMessageBox.warning(self, "無法儲存", "請輸入出通單號。")
            return
        # 日期合理性(2026/09 修正)：年份打錯會讓首頁統計不到此筆，
        # 因此存檔前先擋下並說明原因(不改動任何驗證規則，僅新增此檢查)。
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
        if det.status == "unknown":
            QMessageBox.warning(self, "無法儲存",
                                f"出通單號 {rec.document_number} 為未知公司代碼，"
                                "無法判別公司，禁止儲存。\n請退回修改。")
            return
        if det.status == "empty":
            QMessageBox.warning(self, "無法儲存", "請輸入出通單號。")
            return
        # 數字開頭／無前綴：使用者需自行(或沿用預設健略)選擇公司並寫入 rec
        if det.status == "no_prefix":
            chosen = helpers.clean_text(self.company_display.text())
            if chosen not in cd.ALL_COMPANIES:
                QMessageBox.warning(
                    self, "無法儲存",
                    f"出通單號無英文字前綴，請為它設定正確的公司別。\n"
                    f"可選：{'、'.join(cd.ALL_COMPANIES)}\n您目前輸入：{chosen or '(空白)'}")
                return
            rec.company = chosen

        # 讀取既有單號以供重複檢查
        # 注意：這裡刻意「不要」在此先 svc.close()；接著的寫入必須沿用同一份
        # 已載入的 workbook，否則會為了檢查重複再多開一次整個 Excel
        # （3000 列實測約 1.3 秒，等於每次儲存都白等一次）。
        try:
            svc = ctx.make_service()
            svc.load()
            existing = svc.all_document_numbers()
        except Exception as exc:
            QMessageBox.warning(self, "無法讀取 Excel",
                                f"無法讀取 Excel：{exc}\n請確認已在［設定］選擇正確的檔案。")
            return

        # 驗證
        result = vs.validate_for_save(rec, is_new=True,
                                      existing_document_numbers=existing)
        if result.has_error:
            QMessageBox.warning(self, "無法儲存", result.error_text())
            svc.close()
            return
        if result.warnings:
            reply = QMessageBox.question(
                self, "重複單號",
                f"{result.warnings[0]}\n\n仍要新增嗎？",
                QMessageBox.Yes | QMessageBox.No)
            if reply != QMessageBox.Yes:
                svc.close()
                return

        # known 前綴：統一以判別結果寫入(上述 no_prefix 已用使用者選定之 rec.company)
        if det.status == "known":
            rec.company = det.company or rec.company
        try:
            # 沿用上面已載入的 svc（不再重新 load 整個 Excel）
            self._ensure_quantity_columns(svc, ctx)
            svc.add_record(rec)
            svc.close()
        except ExcelLockedError as exc:
            log.error("Excel 鎖定: %s", exc)
            svc.close()
            QMessageBox.warning(self, "無法寫入 Excel", str(exc))
            return
        except Exception as exc:
            log.error("儲存失敗: %s", exc)
            svc.close()
            QMessageBox.critical(
                self, "儲存錯誤",
                "儲存失敗（你的輸入不會被清除）。\n可能原因：\n"
                f"- Excel 檔案被開啟\n- 寫入異常：{exc}")
            return

        ctx.reload()
        QMessageBox.information(self, "完成",
                                f"✓ OQC 紀錄已成功儲存\n"
                                f"出通單號：{rec.document_number}\n公司：{rec.company}"
                                f"\n登錄時間：{rec.display_created_at}"
                                f"{self._num_summary(rec)}")
        self.clear_form()

    @staticmethod
    def _ensure_quantity_columns(svc, ctx) -> list[str]:
        """需求 5：寫入前若 Excel 缺「數量」「箱數」欄，自動補上(先備份)。

        由［設定］的「寫入時自動補上」開關控制(預設開啟)；
        補欄失敗(例如被鎖定)不阻擋儲存流程，只是該筆數量/箱數不寫入。
        """
        if not ctx.settings.get_bool("auto_add_columns", True):
            return []
        try:
            return svc.ensure_optional_columns()
        except Exception as exc:                # pragma: no cover - 保險
            log.warning("自動補欄略過: %s", exc)
            return []

    @staticmethod
    def _num_summary(rec: OQCRecord) -> str:
        """儲存完成訊息中的數量／箱數摘要(未填則不顯示)。

        數量以 K / KK 呈現(例：2000 → 2K)，箱數維持完整數字。
        """
        parts = []
        if rec.quantity:
            parts.append(f"數量：{helpers.format_qty(rec.quantity)}")
        if rec.box_count:
            parts.append(f"箱數：{rec.box_count:,}")
        return ("\n" + "　".join(parts)) if parts else ""

    def _on_qty_changed(self, text: str):
        """數量輸入即時換算 K / KK 提示(僅顯示，存檔仍為完整整數)。"""
        if not hasattr(self, "quantity_hint"):
            return
        n = helpers.to_int_number(text, 0)
        if n <= 0:
            self.quantity_hint.setText("")
        else:
            self.quantity_hint.setText(f"= {helpers.format_qty(n)}")


