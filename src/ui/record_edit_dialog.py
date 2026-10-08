"""
編輯既有紀錄 Dialog
===================
驗證 §16：若修改出通單號導致公司判別改變，須提醒「公司別將由 X 變為 Y」，
提供 [套用]/[取消]。既有列 company 讀 Excel 原值，不重算歷史(§48)。
"""
from __future__ import annotations

from datetime import datetime

from PySide6.QtWidgets import (QDialog, QDialogButtonBox,
                               QFormLayout, QGroupBox, QHBoxLayout, QLineEdit,
                               QMessageBox, QRadioButton, QLabel)
from PySide6.QtWidgets import QWidget

from src.models.oqc_record import OQCRecord
from src.services import company_detector as cd
from src.services import validation_service as vs
from src.services.excel_service import (ExcelLockedError,
                                        ExcelSourceChangedError,
                                        RecordRowMismatchError)
from src.ui.app_context import AppContext
from src.ui.widgets import NumberBox, SafeDateEdit
from src.utils import helpers


class RecordEditDialog(QDialog):
    def __init__(self, record: OQCRecord, context: AppContext, parent: QWidget = None):
        super().__init__(parent)
        self.record = record
        self.context = context
        self.original_company = (record.company or record.legacy_company or "").strip()
        self.original_doc = (record.document_number or "").strip().upper()
        self.pending_company = None
        self.setWindowTitle(f"編輯紀錄 - {record.document_number}")
        self.resize(440, 400)
        self._build()
        self._load(record)

    def _build(self):
        form = QFormLayout(self)

        # SafeDateEdit：停用滾輪/PageUp 改值並限制合理年份範圍，
        # 避免從編輯視窗再把 2026 → 2027 這種錯誤年份寫回 Excel。
        self.date_edit = SafeDateEdit()
        self.date_edit.dateChanged.connect(self._on_date_changed)
        form.addRow("日期", self.date_edit)
        self.date_hint = QLabel("")
        self.date_hint.setWordWrap(True)
        self.date_hint.setObjectName("Hint")
        form.addRow("", self.date_hint)

        self.customer_edit = QLineEdit()
        form.addRow("客戶名稱", self.customer_edit)

        self.quantity_edit = NumberBox(99_999_999)
        self.quantity_edit.setToolTip(
            "可直接輸入數字（存檔為完整整數）；留空表示未填。")
        qty_row = QHBoxLayout()
        qty_row.addWidget(self.quantity_edit, 1)
        self.quantity_hint = QLabel("")
        self.quantity_hint.setObjectName("Hint")
        self.quantity_edit.lineEdit().textChanged.connect(self._on_qty_changed)
        qty_row.addWidget(self.quantity_hint)
        form.addRow("數量", qty_row)

        self.box_edit = NumberBox(999_999)
        self.box_edit.setToolTip("可直接輸入數字；留空表示未填。")
        form.addRow("箱數", self.box_edit)

        # 登錄時間(2026/10 新增)：新增時由程式自動記錄；
        # 這裡開放修改(例：補登舊件)，留空代表維持/寫回原值。
        self.created_at_edit = QLineEdit()
        self.created_at_edit.setPlaceholderText("例：2026/10/06 09:41:23（留空＝不變更）")
        self.created_at_edit.setToolTip(
            "新增紀錄時由程式自動填入「按下儲存」的時間。\n"
            "需要補登舊資料時可在此修改；留空表示不變更這一欄。")
        form.addRow("登錄時間", self.created_at_edit)

        self.doc_edit = QLineEdit()
        self.doc_edit.textChanged.connect(self._on_doc)
        form.addRow("出通單號", self.doc_edit)

        self.company_lbl = QLineEdit()
        self.company_lbl.setReadOnly(True)
        form.addRow("公司別(自動)", self.company_lbl)
        self.hint = QLabel("")
        self.hint.setWordWrap(True)
        form.addRow("", self.hint)

        ship_box = QGroupBox("出口／國內")
        ship_row = QHBoxLayout(ship_box)
        self.radio_export = QRadioButton("出口")
        self.radio_domestic = QRadioButton("國內")
        ship_row.addWidget(self.radio_export)
        ship_row.addWidget(self.radio_domestic)
        form.addRow(ship_box)

        rep_box = QGroupBox("報告類型（非必填）")
        rep_row = QHBoxLayout(rep_box)
        self.chk_paper = QRadioButton("紙本")
        self.chk_elec = QRadioButton("電子")
        self.chk_both = QRadioButton("紙本＋電子")
        for rb in (self.chk_paper, self.chk_elec, self.chk_both):
            rep_row.addWidget(rb)
        form.addRow(rep_box)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Save).setText("儲存")
        buttons.accepted.connect(self._validate_and_accept)
        buttons.rejected.connect(self.reject)
        form.addRow(buttons)

    def _load(self, rec: OQCRecord):
        if rec.date:
            # 忠實顯示原值：異常年份(例 2027)不會被夾到範圍上限，
            # 使用者才看得出資料有問題；儲存時另有合理性檢查把關。
            self.date_edit.show_date_faithfully(rec)
        self._sync_date_hint(rec)
        self.customer_edit.setText(rec.customer)
        self.doc_edit.setText(rec.document_number)
        self.company_lbl.setText(rec.company or rec.legacy_company or "（原表無值）")
        if rec.shipment_type == "出口":
            self.radio_export.setChecked(True)
        elif rec.shipment_type == "國內":
            self.radio_domestic.setChecked(True)
        if rec.report_type == "紙本":
            self.chk_paper.setChecked(True)
        elif rec.report_type == "電子":
            self.chk_elec.setChecked(True)
        elif rec.report_type in ("紙本＋電子", "紙本+電子"):
            self.chk_both.setChecked(True)
        self.quantity_edit.setValue(int(rec.quantity or 0))
        self.box_edit.setValue(int(rec.box_count or 0))
        self._on_qty_changed(self.quantity_edit.text())
        self.created_at_edit.setText(rec.display_created_at)

    def _on_qty_changed(self, text: str):
        """數量輸入即時換算 K / KK 提示(僅顯示，存檔仍為完整整數)。"""
        n = helpers.to_int_number(text, 0)
        self.quantity_hint.setText(f"= {helpers.format_qty(n)}" if n > 0 else "")

    def _on_date_changed(self, qdate):
        """日期變更時即時更新提示：更正年份後紅色警告要立刻消失。"""
        self._sync_date_hint(qdate.toPython())

    def _sync_date_hint(self, value):
        """日期提示(2026/09 修正)。

        原本年份打錯的列(例 2026 → 2027)在畫面上看起來一模一樣，
        使用者不會察覺，也解釋不了「紀錄管理有、首頁沒有」的筆數差異；
        因此載入時就把異常年份明確指出，並提示統計不到。
        ``value`` 可為 OQCRecord / date / datetime。
        """
        d = helpers.record_date(value)
        if d is None or helpers.is_plausible_date(d):
            self.date_hint.setText("")
            return
        earliest, latest = helpers.plausible_date_window()
        self.date_hint.setStyleSheet("color:#C62828;")
        self.date_hint.setText(
            f"⚠ 此列日期 {d.strftime('%Y/%m/%d')} 的年份可能登打錯誤"
            f"（合理範圍約 {earliest.strftime('%Y/%m/%d')} ~ "
            f"{latest.strftime('%Y/%m/%d')}）。\n"
            "首頁以完整日期統計，故不會列入該日區間；請在此更正為正確年份後儲存。")

    def _on_doc(self, text):
        det = cd.analyze(text)
        doc_changed = (text.strip().upper() != self.original_doc)
        self.pending_company = det.company if (det.is_known and doc_changed) else None
        if not doc_changed:
            self.hint.setText("")
            return
        if det.is_known and self.original_company and det.company != self.original_company:
            self.hint.setStyleSheet("color:#B06A00;")
            self.hint.setText(
                f"⚠ 公司別將由「{self.original_company}」變更為「{det.company}」\n"
                f"（原因：出通單號前綴 {det.prefix or '無英文'} → {det.company}）")
        elif det.is_known:
            self.hint.setText("")
        elif det.status == "unknown":
            self.hint.setStyleSheet("color:#C62828;")
            self.hint.setText(f"⚠ 未知公司代碼：{det.prefix}，無法判別。")
        else:
            self.hint.setText("")


    def _collect(self):
        d = self.date_edit.date().toPython()
        ship = ("出口" if self.radio_export.isChecked()
                else "國內" if self.radio_domestic.isChecked() else "")
        if self.chk_paper.isChecked():
            rep = "紙本"
        elif self.chk_elec.isChecked():
            rep = "電子"
        elif self.chk_both.isChecked():
            rep = "紙本＋電子"
        else:
            rep = ""
        company = self.pending_company or self.original_company
        newrec = OQCRecord(month=d.month,
                         date=datetime(d.year, d.month, d.day),
                         customer=self.customer_edit.text().strip(),
                         company=company,
                         document_number=self.doc_edit.text().strip().upper(),
                         shipment_type=ship, report_type=rep,
                         quantity=self.quantity_edit.value(),
                         box_count=self.box_edit.value(),
                         excel_row=self.record.excel_row,
                         legacy_company=self.original_company)
        # 登錄時間：留空＝沿用原值(原樣寫回，不會被覆蓋成現在時間)
        text = self.created_at_edit.text().strip()
        if text:
            newrec.created_at_text = text
            newrec.created_at = (helpers.parse_datetime_string(text)
                                 or self.record.created_at)
        else:
            newrec.created_at = self.record.created_at
            newrec.created_at_text = self.record.created_at_text
        return newrec

    def _validate_and_accept(self):
        newrec = self._collect()
        # 日期合理性(2026/09 修正)：年份異常的列不會被首頁統計到，
        # 因此儲存前要求使用者確認，避免錯誤年份在 Excel 裡繼續累積。
        if not helpers.is_plausible_date(newrec.date):
            earliest, latest = helpers.plausible_date_window()
            reply = QMessageBox.question(
                self, "日期可能填錯",
                f"日期 {newrec.display_date} 的年份不在合理範圍內\n"
                f"（合理範圍約 {earliest.strftime('%Y/%m/%d')} ~ "
                f"{latest.strftime('%Y/%m/%d')}）。\n\n"
                "這種日期不會被首頁的日期區間統計列入。\n"
                "確定要用這個日期儲存嗎？",
                QMessageBox.Yes | QMessageBox.No)
            if reply != QMessageBox.Yes:
                return
        try:
            svc = self.context.make_service()
            svc.load()
            others = [r.document_number for r in svc.read_all()
                      if r.excel_row != self.record.excel_row]
            svc.close()
        except Exception as exc:
            QMessageBox.warning(self, "讀取失敗", f"讀取失敗：{exc}")
            return

        result = vs.validate_for_save(newrec, is_new=False,
                                      existing_document_numbers=others)
        if result.has_error:
            QMessageBox.warning(self, "無法儲存", result.error_text())
            return
        if result.warnings:
            if QMessageBox.question(
                    self, "重複單號", f"{result.warnings[0]}\n仍要儲存嗎？",
                    QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
                return

        # §16：公司別變更須使用者確認套用
        if self.original_company and newrec.company and \
                newrec.company != self.original_company:
            if QMessageBox.question(
                    self, "公司別變更",
                    f"公司別將由「{self.original_company}」變更為「{newrec.company}」。\n"
                    "是否套用新的公司判別結果？",
                    QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
                return

        try:
            svc = self.context.make_service()
            svc.load()
            if self.context.settings.get_bool("auto_add_columns", True):
                svc.ensure_optional_columns()   # 需求 5：缺欄自動補上
            svc.update_record(newrec.excel_row, newrec,
                              expected_doc=self.original_doc)
            svc.close()
        except ExcelLockedError as exc:
            QMessageBox.warning(self, "無法寫入", str(exc))
            return
        except RecordRowMismatchError as exc:
            QMessageBox.warning(self, "資料已變動", str(exc))
            self.context.reload()
            return
        except ExcelSourceChangedError as exc:
            # R3：檔案在編輯期間被其他程式修改 → 不覆蓋，重新載入最新資料
            QMessageBox.warning(self, "Excel 已被修改", str(exc))
            self.context.reload()
            return
        except Exception as exc:
            QMessageBox.critical(self, "儲存錯誤",
                                 f"更新失敗（輸入不會被清除）：\n{exc}")
            return
        self.context.reload()
        QMessageBox.information(self, "完成", "✓ 紀錄已更新")
        self.accept()

