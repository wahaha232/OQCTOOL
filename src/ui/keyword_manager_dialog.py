"""
KeywordManagerDialog
====================
「關鍵字警告」規則管理對話框：
    - 新增／編輯／刪除規則
    - 個別啟用／停用（表格第一欄核取方塊）
    - 設定範圍（客戶名稱／報告類型／出通單號／公司）、關鍵字、比對方式、警告原因

規則存放於 settings.json（透過 keyword_service），按「儲存」才寫回；
寫入失敗會明確提示且**不關閉視窗**（不假裝成功）。
"""
from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog, QDialogButtonBox,
                               QFormLayout, QHBoxLayout, QHeaderView, QLabel,
                               QLineEdit, QMessageBox, QPushButton, QTableWidget,
                               QTableWidgetItem, QVBoxLayout)

from src.ui import icons
from src.services import keyword_service as kws


class _RuleEditDialog(QDialog):
    """單一規則的新增／編輯對話框。"""

    def __init__(self, rule: dict, parent=None):
        super().__init__(parent)
        self._rule_id = rule.get("id")
        self.setWindowTitle("編輯關鍵字規則" if rule.get("id") else "新增關鍵字規則")
        self.setMinimumWidth(420)
        self._build(rule)

    def _build(self, rule: dict):
        form = QFormLayout(self)

        self.enabled_chk = QCheckBox("啟用此規則")
        self.enabled_chk.setChecked(bool(rule.get("enabled", True)))
        form.addRow("", self.enabled_chk)

        self.scope_combo = QComboBox()
        self.scope_combo.addItems(kws.SCOPES)
        scope = rule.get("scope", kws.DEFAULT_SCOPE)
        if scope in kws.SCOPES:
            self.scope_combo.setCurrentText(scope)
        self.scope_combo.currentTextChanged.connect(self._on_scope_changed)
        form.addRow("比對範圍", self.scope_combo)

        # 關鍵字：可下拉（報告類型提供固定值）也可直接輸入
        self.keyword_combo = QComboBox()
        self.keyword_combo.setEditable(True)
        self.keyword_combo.setInsertPolicy(QComboBox.NoInsert)
        self.keyword_combo.setCurrentText(str(rule.get("keyword", "") or ""))
        form.addRow("關鍵字", self.keyword_combo)
        self._on_scope_changed(self.scope_combo.currentText())

        self.match_combo = QComboBox()
        for mode in kws.MATCH_MODES:
            self.match_combo.addItem(kws.MATCH_LABELS[mode], mode)
        match = rule.get("match", kws.DEFAULT_MATCH)
        idx = self.match_combo.findData(match)
        self.match_combo.setCurrentIndex(idx if idx >= 0 else 0)
        form.addRow("比對方式", self.match_combo)

        self.reason_edit = QLineEdit(str(rule.get("reason", "") or ""))
        self.reason_edit.setPlaceholderText("必填，例：請先提供檢驗報告")
        form.addRow("警告原因", self.reason_edit)

        hint = QLabel(
            "提示：客戶名稱預設「完全符合（不分大小寫）」；"
            "報告類型建議用「完全符合」，避免「紙本」誤命中「紙本＋電子」。\n"
            "警告原因為必填欄位。")
        hint.setObjectName("Hint")
        hint.setWordWrap(True)
        form.addRow("", hint)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("確定")
        buttons.button(QDialogButtonBox.Cancel).setText("取消")
        buttons.accepted.connect(self._on_accept)
        buttons.rejected.connect(self.reject)
        form.addRow(buttons)

    def _on_scope_changed(self, scope: str):
        """報告類型範圍時，關鍵字提供固定值下拉；其餘範圍僅自由輸入。"""
        current = self.keyword_combo.currentText()
        self.keyword_combo.blockSignals(True)
        self.keyword_combo.clear()
        if scope == "報告類型":
            self.keyword_combo.addItems(kws.REPORT_TYPE_VALUES)
        self.keyword_combo.setCurrentText(current)
        self.keyword_combo.blockSignals(False)

    def _on_accept(self):
        if not self.keyword_combo.currentText().strip():
            QMessageBox.warning(self, "無法儲存", "關鍵字不可空白。")
            return
        if not self.reason_edit.text().strip():
            QMessageBox.warning(self, "無法儲存", "警告原因不可空白。")
            self.reason_edit.setFocus()
            return
        self.accept()

    def rule(self) -> dict:
        """回傳清理後的規則（沿用原 id，維持身分）。"""
        return kws.normalize_rule({
            "id": self._rule_id,
            "enabled": self.enabled_chk.isChecked(),
            "scope": self.scope_combo.currentText(),
            "keyword": self.keyword_combo.currentText().strip(),
            "match": self.match_combo.currentData(),
            "reason": self.reason_edit.text().strip(),
        })


def _ask_remove_legacy_rules(parent, count: int) -> bool:
    """詢問是否刪除舊版自動建立的報告類型規則（刪除／保留）。"""
    box = QMessageBox(parent)
    box.setIcon(QMessageBox.Question)
    box.setWindowTitle("舊版報告類型提醒")
    box.setText(f"發現舊版自動建立的報告類型提醒 {count} 條，是否刪除？")
    box.setInformativeText(
        "這些是 v1.7.2 勾選紙本／電子時自動加入的規則。\n"
        "刪除不影響你手動建立的規則；選「保留」則維持現狀。")
    delete_btn = box.addButton("刪除", QMessageBox.AcceptRole)
    keep_btn = box.addButton("保留", QMessageBox.RejectRole)
    box.setDefaultButton(keep_btn)
    box.exec()
    return box.clickedButton() is delete_btn


def check_legacy_report_rules(parent, settings) -> bool:
    """啟動時一次性檢查 v1.7.2 自動建立的報告類型規則。

    只詢問一次並在 settings.json 記錄旗標；回傳是否有實際刪除規則。
    寫入失敗會顯示訊息並保留旗標未設定，下次啟動可再試，不讓程式崩潰。
    """
    if kws.legacy_report_check_done(settings):
        return False
    legacy = kws.find_legacy_report_rules(settings)
    if not legacy:
        return False

    removed = False
    if _ask_remove_legacy_rules(parent, len(legacy)):
        if not kws.remove_legacy_report_rules(settings):
            QMessageBox.warning(
                parent, "儲存失敗",
                "無法寫入設定檔（settings.json）；本次未刪除舊規則。\n"
                "請確認檔案未被鎖定或磁碟可寫入後再試。")
            return False
        removed = True
    if not kws.mark_legacy_report_checked(settings):
        QMessageBox.warning(
            parent, "儲存失敗",
            "無法寫入設定檔（settings.json）；下次啟動會再次詢問舊版規則。")
    return removed


class KeywordManagerDialog(QDialog):
    """規則清單管理主對話框。"""

    def __init__(self, settings, parent=None):
        super().__init__(parent)
        self.settings = settings
        self._rules = kws.load_rules(settings)
        self.setWindowTitle("關鍵字警告規則")
        self.resize(640, 420)
        self._build()
        self._refresh()

    def _build(self):
        root = QVBoxLayout(self)

        note = QLabel(
            "新增／編輯規則後按「儲存」才會寫回設定。儲存後，於快速登打"
            "（客戶名稱輸入完成即時提醒）、新增與編輯紀錄存檔時會依規則比對。"
            "刪除紀錄不再檢查關鍵字。")
        note.setObjectName("Hint")
        note.setWordWrap(True)
        root.addWidget(note)

        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(
            ["啟用", "範圍", "關鍵字", "比對方式", "警告原因"])
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setSelectionMode(QTableWidget.SingleSelection)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.verticalHeader().setVisible(False)
        hh = self.table.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(2, QHeaderView.Stretch)
        hh.setSectionResizeMode(3, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(4, QHeaderView.Stretch)
        root.addWidget(self.table, 1)

        btns = QHBoxLayout()
        self.add_btn = QPushButton("新增")
        icons.set_icon(self.add_btn, "add")
        self.add_btn.clicked.connect(self._add)
        btns.addWidget(self.add_btn)
        self.edit_btn = QPushButton("編輯")
        icons.set_icon(self.edit_btn, "edit")
        self.edit_btn.clicked.connect(self._edit)
        btns.addWidget(self.edit_btn)
        self.del_btn = QPushButton("刪除")
        self.del_btn.setObjectName("Danger")
        icons.set_icon(self.del_btn, "delete", role="danger")
        self.del_btn.clicked.connect(self._delete)
        btns.addWidget(self.del_btn)
        btns.addStretch(1)
        root.addLayout(btns)

        box = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        box.button(QDialogButtonBox.Save).setText("儲存")
        box.button(QDialogButtonBox.Save).setObjectName("Primary")
        box.button(QDialogButtonBox.Cancel).setText("取消")
        box.accepted.connect(self._save)
        box.rejected.connect(self.reject)
        root.addWidget(box)

    def _refresh(self):
        self.table.setRowCount(len(self._rules))
        for i, rule in enumerate(self._rules):
            chk = QTableWidgetItem()
            chk.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled
                         | Qt.ItemIsSelectable)
            chk.setCheckState(Qt.Checked if rule.get("enabled") else Qt.Unchecked)
            self.table.setItem(i, 0, chk)
            self.table.setItem(i, 1, QTableWidgetItem(str(rule.get("scope", ""))))
            self.table.setItem(i, 2, QTableWidgetItem(str(rule.get("keyword", ""))))
            self.table.setItem(i, 3, QTableWidgetItem(
                kws.MATCH_LABELS.get(rule.get("match", ""), rule.get("match", ""))))
            self.table.setItem(i, 4, QTableWidgetItem(str(rule.get("reason", ""))))
            for col in (1, 2, 3, 4):
                self.table.item(i, col).setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)

    def _sync_enabled_from_table(self):
        """把表格第一欄的核取狀態寫回 _rules。"""
        for i in range(min(len(self._rules), self.table.rowCount())):
            item = self.table.item(i, 0)
            if item is not None:
                self._rules[i]["enabled"] = (item.checkState() == Qt.Checked)

    def _selected_index(self) -> int | None:
        row = self.table.currentRow()
        if 0 <= row < len(self._rules):
            return row
        return None

    @staticmethod
    def _rule_dup_key(rule: dict) -> tuple:
        kw = str(rule.get("keyword", "") or "").strip()
        match = rule.get("match", kws.DEFAULT_MATCH)
        kw_key = kw.casefold() if match in ("exact_ci", "contains_ci") else kw
        return (rule.get("scope"), kw_key, match)

    def _has_duplicate(self, rule: dict, exclude_idx: int | None = None) -> bool:
        target = self._rule_dup_key(rule)
        for i, r in enumerate(self._rules):
            if exclude_idx is not None and i == exclude_idx:
                continue
            if self._rule_dup_key(r) == target:
                return True
        return False

    def _add(self):
        self._sync_enabled_from_table()
        dlg = _RuleEditDialog(kws.new_rule(), self)
        try:
            if dlg.exec() == QDialog.Accepted:
                rule = dlg.rule()
                if rule:
                    if self._has_duplicate(rule):
                        QMessageBox.information(
                            self, "規則重複",
                            f"清單中已存在相同的規則（{rule.get('scope')}：{rule.get('keyword')}）。")
                        return
                    self._rules.append(rule)
                    self._refresh()
        finally:
            dlg.deleteLater()

    def _edit(self):
        idx = self._selected_index()
        if idx is None:
            QMessageBox.information(self, "未選取", "請先選取一筆規則。")
            return
        self._sync_enabled_from_table()
        dlg = _RuleEditDialog(self._rules[idx], self)
        try:
            if dlg.exec() == QDialog.Accepted:
                rule = dlg.rule()
                if rule:
                    if self._has_duplicate(rule, exclude_idx=idx):
                        QMessageBox.information(
                            self, "規則重複",
                            f"清單中已存在相同的規則（{rule.get('scope')}：{rule.get('keyword')}）。")
                        return
                    self._rules[idx] = rule
                    self._refresh()
        finally:
            dlg.deleteLater()

    def _delete(self):
        idx = self._selected_index()
        if idx is None:
            QMessageBox.information(self, "未選取", "請先選取一筆規則。")
            return
        self._sync_enabled_from_table()
        if QMessageBox.question(
                self, "刪除規則",
                f"確定要刪除規則「{self._rules[idx].get('keyword', '')}」？",
                QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return
        del self._rules[idx]
        self._refresh()

    def _save(self):
        self._sync_enabled_from_table()
        if not kws.save_rules(self.settings, self._rules):
            QMessageBox.warning(
                self, "儲存失敗",
                "無法寫入設定檔（settings.json）。\n"
                "請確認檔案未被鎖定或磁碟可寫入後再試；本次變更未儲存。")
            return                                # 不關閉，讓使用者可重試
        self.accept()


def prompt_new_rule(parent, settings, scope: str, keyword: str,
                    match: str | None = None, reason: str = "") -> bool:
    """開啟**預填**的「編輯關鍵字規則」對話框；按「確定」才加入清單。

    用途：快速登打按「加入提醒」時，讓使用者確認內容與警告原因後再寫入清單
    （只有使用者主動點擊才會開啟，不會自動跳出）。
    回傳 True=已加入並寫入成功；False=取消、無效、已存在或寫入失敗。
    - 清單已有「同範圍＋同關鍵字」→ 直接回 False（避免重複跳窗打擾）。
    - keyword 空白 → 不動作。
    """
    kw = str(keyword or "").strip()
    if not kw:
        return False
    if kws.rule_exists(settings, scope, kw):
        return False
    rule = kws.new_rule(scope=scope, keyword=kw,
                        match=match or kws.default_match_for(scope),
                        reason=reason)
    dlg = _RuleEditDialog(rule, parent)
    try:
        if dlg.exec() != QDialog.Accepted:
            return False
        newrule = dlg.rule()
    finally:
        dlg.deleteLater()
    if not newrule:
        return False
    rules = kws.load_rules(settings)
    dup_key = KeywordManagerDialog._rule_dup_key(newrule)
    if any(KeywordManagerDialog._rule_dup_key(r) == dup_key for r in rules):
        QMessageBox.information(
            parent, "規則重複",
            f"清單中已存在相同的規則（{newrule.get('scope')}：{newrule.get('keyword')}）。")
        return False
    rules.append(newrule)
    if not kws.save_rules(settings, rules):
        QMessageBox.warning(parent, "儲存失敗",
                            "無法寫入設定檔（settings.json）；本次規則未儲存。")
        return False
    return True
