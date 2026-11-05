"""
快速登打(提示詞 §17-24、§41-42)。
核心：輸入出通單號 → 即時自動判別公司(CompanyDetector)，公司欄位 Read-Only。
儲存流程走 ValidationService + ExcelService(含鎖定/備份)。
"""
from __future__ import annotations

from datetime import datetime

from PySide6.QtCore import QDate, QTimer, QStringListModel, Qt
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (QApplication, QButtonGroup, QCheckBox, QComboBox,
                               QCompleter, QFrame, QGridLayout, QHBoxLayout,
                               QLabel, QLineEdit, QMessageBox, QPushButton,
                               QRadioButton, QVBoxLayout, QWidget)

from src.models.oqc_record import OQCRecord
from src.services import company_detector as cd
from src.services import keyword_service as kws
from src.services import validation_service as vs
from src.services.excel_service import (ExcelLockedError,
                                        ExcelSourceChangedError)
from src.ui.app_context import AppContext
from src.ui.keyword_manager_dialog import prompt_new_rule
from src.ui.keyword_warning import (confirm_keyword_warnings,
                                    show_keyword_reminder)
from src.ui.widgets import NumberBox, SafeDateEdit
from src.utils import helpers
from src.utils.logger import get_logger

log = get_logger("entry")


class EntryPage(QWidget):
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
        # 客戶名稱 + 手動「加入提醒」：只有使用者主動點擊才會開啟規則視窗。
        cust_row = QHBoxLayout()
        cust_row.addWidget(self.customer_combo, 1)
        self.add_reminder_btn = QPushButton("加入提醒")
        self.add_reminder_btn.setToolTip(
            "把目前輸入的客戶名稱加入關鍵字警告清單"
            "（範圍＝客戶名稱、完全符合（不分大小寫））。")
        self.add_reminder_btn.clicked.connect(self._on_add_reminder_clicked)
        cust_row.addWidget(self.add_reminder_btn)
        grid.addLayout(cust_row, 1, 1)
        # 客戶名稱輸入完成(離開欄位/按 Enter) → 只用來比對並提醒，不跳新增規則視窗。
        le.editingFinished.connect(self._on_customer_committed)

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

        # 出口／國內(+ 出口運送方式 AIR/BOAT，2026/10)
        self._field_label(grid, 5, "出口／國內")
        ship = QHBoxLayout()
        self.radio_export = QRadioButton("出口")
        self.radio_domestic = QRadioButton("國內")
        ship.addWidget(self.radio_export)
        ship.addWidget(self.radio_domestic)
        ship.addSpacing(24)
        ship.addWidget(QLabel("運送方式(出口)"))
        self.radio_air = QRadioButton("AIR")
        self.radio_boat = QRadioButton("BOAT")
        ship.addWidget(self.radio_air)
        ship.addWidget(self.radio_boat)
        ship.addStretch(1)
        grid.addLayout(ship, 5, 1)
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

        # 報告類型(非必填：並非每家客戶都隨貨附報告，可留空)
        self._field_label(grid, 6, "報告類型（非必填）")
        rep = QHBoxLayout()
        self.chk_paper = QCheckBox("紙本")
        self.chk_electronic = QCheckBox("電子")
        rep.addWidget(self.chk_paper)
        rep.addWidget(self.chk_electronic)
        rep.addStretch(1)
        grid.addLayout(rep, 6, 1)
        # 報告類型不自動建立關鍵字規則；勾選只影響本筆紀錄內容。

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
        # 併箱代號(2026/10，非必填)：同代號+同客戶名稱 → 視為同一箱
        num_row.addSpacing(12)
        num_row.addWidget(QLabel("併箱"))
        self.merged_box_edit = QLineEdit()
        self.merged_box_edit.setPlaceholderText("代號(留空=不併箱)")
        self.merged_box_edit.setMaxLength(12)
        self.merged_box_edit.setFixedWidth(130)
        self.merged_box_edit.setToolTip(
            "同一客戶名稱 + 同一代號 → 視為同一箱，箱數統計只計 1 箱。\n"
            "留空＝不併箱（各計其箱數）。")
        num_row.addWidget(self.merged_box_edit)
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
        self.save_btn = QPushButton("儲存紀錄")
        self.save_btn.setObjectName("Primary")
        self.save_btn.clicked.connect(self.save_record)
        clear_btn = QPushButton("清空")
        clear_btn.clicked.connect(self.clear_form)
        btn_row.addStretch(1)
        btn_row.addWidget(clear_btn)
        btn_row.addWidget(self.save_btn)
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
        self._sync_created_at_label()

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
        if not hits:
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

        # 關鍵字警告：在**任何 Excel 讀寫之前**比對；取消即中止本次操作
        # (不載入、不備份、不寫入)。多個命中已於 confirm_keyword_warnings 彙整。
        # 公司欄在此先以判別結果補齊(known 前綴先前尚未指派)，供比對使用。
        rec.company = rec.company or (det.company or "")
        hits = kws.check_record(rec, ctx.settings)
        # 客戶名稱在輸入當下已提醒過 → 存檔時不再重複擋同一批規則；
        # 其他範圍(出通單號／公司／報告類型)與尚未提醒的規則照常檢查。
        if (self._reminded_customer is not None
                and self._reminded_customer == rec.customer.strip().casefold()):
            hits = [h for h in hits if h.scope != kws.DEFAULT_SCOPE]
        # 存檔流程接手：取消尚未顯示的即時提醒，避免存檔完成後才彈出。
        self._reminder_timer.stop()
        self._pending_reminder_hits = []
        if hits and not confirm_keyword_warnings(self, hits, "新增紀錄"):
            return

        # 併箱驗證：同一代號若已用於不同客戶名稱 → 警告(可繼續)
        conflict = helpers.merged_box_conflict(ctx.current_records, rec)
        if conflict and QMessageBox.question(
                self, "併箱代號提醒", conflict + "\n\n仍要儲存嗎？",
                QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return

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
            # #20：補欄改由 add_record 在「檢查+備份」之後處理，避免在檢查/備份前
            # 就修改記憶體表頭。
            ensure_cols = ctx.settings.get_bool("auto_add_columns", True)
            svc.add_record(rec, ensure_columns=ensure_cols)
            svc.close()
        except ExcelLockedError as exc:
            log.error("Excel 鎖定: %s", exc)
            svc.close()
            QMessageBox.warning(self, "無法寫入 Excel", str(exc))
            return
        except ExcelSourceChangedError as exc:
            # R3：載入後檔案被其他程式修改 → 不覆蓋，重新載入最新資料。
            log.warning("Excel 已被修改: %s", exc)
            svc.close()
            QMessageBox.warning(self, "Excel 已被修改", str(exc))
            ctx.reload()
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
        self._refresh_other_pages()
        QMessageBox.information(self, "完成",
                                f"✓ OQC 紀錄已成功儲存\n"
                                f"出通單號：{rec.document_number}\n公司：{rec.company}"
                                f"\n登錄時間：{rec.display_created_at}"
                                f"{self._num_summary(rec)}")
        self.clear_form()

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
        else:
            self.quantity_hint.setText(f"= {helpers.format_qty(n)}")


