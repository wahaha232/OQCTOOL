"""
編輯既有紀錄 Dialog
===================
驗證 §16：若修改出通單號導致公司判別改變，須提醒「公司別將由 X 變為 Y」，
提供 [套用]/[取消]。既有列 company 沿用原值，不重算歷史(§48)。
"""
from __future__ import annotations

from datetime import datetime

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QButtonGroup, QCheckBox, QComboBox, QCompleter,
                               QDialog, QDialogButtonBox, QFormLayout,
                               QGroupBox, QHBoxLayout, QLineEdit, QMessageBox,
                               QRadioButton, QLabel)
from PySide6.QtWidgets import QPushButton, QWidget

from src.models.oqc_record import OQCRecord
from src.services import company_detector as cd
from src.services import keyword_service as kws
from src.services import validation_service as vs
from src.services.record_repository import (DuplicateDocumentError,
                                            RecordConflictError,
                                            StorageLockedError,
                                            StorageReadError)
from src.ui.app_context import AppContext
from src.ui.save_confirm import (confirm_before_save, duplicate_item,
                                 keyword_item, merged_box_item)
from src.ui.widgets import NumberBox, SafeDateEdit
from src.utils import helpers
from src.utils.logger import get_logger

log = get_logger("record_edit")


class RecordEditDialog(QDialog):
    def __init__(self, record: OQCRecord, context: AppContext, parent: QWidget = None):
        super().__init__(parent)
        self.record = record
        self.context = context
        self.data_changed = False
        self.original_company = (record.company or record.legacy_company or "").strip()
        self.original_doc = helpers.clean_text(record.document_number, upper=True)
        self.pending_company = None
        # 載入時顯示的登錄時間文字(用來判斷使用者是否手動改過這一欄)。
        self._orig_created_text = ""
        # 前綴狀態(known/no_prefix/unknown/empty + prefix)，只在改變時才重設公司，
        # 避免每個按鍵都把公司下拉覆寫(報告 md#4)。
        self._last_doc_key = None
        self.setWindowTitle(f"編輯紀錄 - {record.document_number}")
        self.resize(440, 400)
        self._build()
        self._load(record)

    def _build(self):
        form = QFormLayout(self)

        # SafeDateEdit：停用滾輪/PageUp 改值並限制合理年份範圍，
        # 避免從編輯視窗再把 2026 → 2027 這種錯誤年份存回資料。
        self.date_edit = SafeDateEdit()
        self.date_edit.dateChanged.connect(self._on_date_changed)
        form.addRow("日期", self.date_edit)
        self.date_hint = QLabel("")
        self.date_hint.setWordWrap(True)
        self.date_hint.setObjectName("Hint")
        form.addRow("", self.date_hint)

        self.customer_edit = QLineEdit()
        customers = list(dict.fromkeys(
            r.customer for r in (self.context.current_records or []) if r.customer))
        if customers:
            comp = QCompleter(customers, self)
            comp.setCaseSensitivity(Qt.CaseInsensitive)
            comp.setFilterMode(Qt.MatchContains)
            self.customer_edit.setCompleter(comp)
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

        # 併箱代號(2026/10，非必填)：同代號+同客戶名稱 → 視為同一箱
        self.merged_box_edit = QLineEdit()
        self.merged_box_edit.setPlaceholderText("留空=不併箱；同代號+同客戶=同一箱")
        self.merged_box_edit.setMaxLength(12)
        self.merged_box_edit.setToolTip(
            "同一客戶名稱 + 同一代號 → 箱數統計只計 1 箱。留空＝不併箱。")
        form.addRow("併箱代號", self.merged_box_edit)

        # 登錄時間(v1.12.0 改)：編輯存檔時保留原本的登錄時間(第一次登打的時間)；
        # 手動改了這一欄、或按「設為現在」，才寫入新的時間。原本沒有登錄時間才補儲存時間。
        self.created_at_edit = QLineEdit()
        self.created_at_edit.setPlaceholderText("例：2026/10/06 09:41:23（空白＝儲存時間）")
        self.created_at_edit.setToolTip(
            "不修改此欄：保留原本的登錄時間。\n"
            "需要指定時間時可在此手動輸入（格式：2026/10/06 09:41:23），\n"
            "或按「設為現在」改成目前時間。")
        ca_row = QHBoxLayout()
        ca_row.setContentsMargins(0, 0, 0, 0)
        ca_row.addWidget(self.created_at_edit, 1)
        self.created_now_btn = QPushButton("設為現在")
        self.created_now_btn.setToolTip("把登錄時間改成目前的時間")
        self.created_now_btn.clicked.connect(self._set_created_now)
        ca_row.addWidget(self.created_now_btn)
        form.addRow("登錄時間", ca_row)
        self.created_at_hint = QLabel("儲存時保留原本的登錄時間")
        self.created_at_hint.setObjectName("Hint")
        self.created_at_edit.textChanged.connect(self._on_created_at_changed)
        form.addRow("", self.created_at_hint)

        self.doc_edit = QLineEdit()
        self.doc_edit.textChanged.connect(self._on_doc)
        form.addRow("出通單號", self.doc_edit)

        self.company_box = QComboBox()
        self.company_box.addItem("")
        self.company_box.addItems(cd.ALL_COMPANIES)
        form.addRow("公司別", self.company_box)
        self.hint = QLabel("")
        self.hint.setWordWrap(True)
        form.addRow("", self.hint)

        ship_box = QGroupBox("出口／國內")
        ship_row = QHBoxLayout(ship_box)
        self.radio_export = QRadioButton("出口")
        self.radio_domestic = QRadioButton("國內")
        ship_row.addWidget(self.radio_export)
        ship_row.addWidget(self.radio_domestic)
        ship_row.addSpacing(20)
        ship_row.addWidget(QLabel("運送方式(出口)"))
        self.radio_air = QRadioButton("AIR")
        self.radio_boat = QRadioButton("BOAT")
        ship_row.addWidget(self.radio_air)
        ship_row.addWidget(self.radio_boat)
        ship_row.addStretch(1)
        form.addRow(ship_box)
        # 兩組互斥：出口/國內 與 AIR/BOAT(2026/10)
        self._ship_group = QButtonGroup(self)
        self._ship_group.addButton(self.radio_export)
        self._ship_group.addButton(self.radio_domestic)
        self._transport_group = QButtonGroup(self)
        self._transport_group.addButton(self.radio_air)
        self._transport_group.addButton(self.radio_boat)
        self.radio_air.setEnabled(False)
        self.radio_boat.setEnabled(False)
        self.radio_export.toggled.connect(self._on_ship_changed)

        # 報告類型：改為兩個可勾選方塊(可全部取消=空白)，符合「非必填」。
        rep_box = QGroupBox("報告類型（非必填）")
        rep_row = QHBoxLayout(rep_box)
        self.chk_paper = QCheckBox("紙本")
        self.chk_elec = QCheckBox("電子")
        rep_row.addWidget(self.chk_paper)
        rep_row.addWidget(self.chk_elec)
        rep_row.addStretch(1)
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
        comp = (rec.company or rec.legacy_company or "").strip()
        if comp and self.company_box.findText(comp) < 0:
            self.company_box.addItem(comp)      # 保留原值(即使不在公司清單內)
        self.company_box.setCurrentText(comp)
        if rec.shipment_type == "出口":
            self.radio_export.setChecked(True)
        elif rec.shipment_type == "國內":
            self.radio_domestic.setChecked(True)
        if rec.transport == "AIR":
            self.radio_air.setChecked(True)
        elif rec.transport == "BOAT":
            self.radio_boat.setChecked(True)
        self._on_ship_changed()          # 依出口/國內同步 AIR/BOAT 可用狀態
        both = rec.report_type in ("紙本＋電子", "紙本+電子")
        if rec.report_type == "紙本" or both:
            self.chk_paper.setChecked(True)
        if rec.report_type == "電子" or both:
            self.chk_elec.setChecked(True)
        self.quantity_edit.setValue(int(rec.quantity or 0))
        self.box_edit.setValue(int(rec.box_count or 0))
        self.merged_box_edit.setText(rec.merged_box or "")
        self._on_qty_changed(self.quantity_edit.text())
        self._orig_created_text = rec.display_created_at or ""
        self.created_at_edit.setText(self._orig_created_text)

    def _on_qty_changed(self, text: str):
        """數量輸入即時換算 K / KK 提示(僅顯示，存檔仍為完整整數)。"""
        n = helpers.to_int_number(text, 0)
        self.quantity_hint.setText(f"= {helpers.format_qty(n)}" if n > 0 else "")

    def _created_at_is_manual(self) -> bool:
        """使用者是否手動改過登錄時間(與載入時不同且非空白)。"""
        text = self.created_at_edit.text().strip()
        return bool(text) and text != (self._orig_created_text or "").strip()

    @staticmethod
    def _parse_manual_created_at(text: str) -> datetime | None:
        """手動輸入的登錄時間：比 parse_datetime_string 嚴格。

        parse_datetime_string 為了讀 Excel 舊資料，時間部分認不得時會
        退回當天 00:00:00；手動輸入時這會讓打錯的時間默默變成午夜，
        因此這裡只接受「日期」或「日期 + HH:MM[:SS]」，其餘回 None。
        """
        parts = text.replace("T", " ").split()
        if not parts or len(parts) > 2:
            return None
        if len(parts) == 2:
            for fmt in ("%H:%M:%S", "%H:%M"):
                try:
                    datetime.strptime(parts[1], fmt)
                    break
                except ValueError:
                    continue
            else:
                return None
        return helpers.parse_datetime_string(text)

    def _set_created_now(self):
        self.created_at_edit.setText(datetime.now().strftime("%Y/%m/%d %H:%M:%S"))

    def _keeps_original_created(self) -> bool:
        rec = self.record
        return bool(rec.created_at is not None or (rec.created_at_text or "").strip())

    def _on_created_at_changed(self, _text: str = ""):
        """即時提示存檔時登錄時間會怎麼寫入。"""
        if self._created_at_is_manual():
            self.created_at_hint.setText("儲存時將使用這裡輸入的時間")
        elif self._keeps_original_created():
            if self.created_at_edit.text().strip():
                self.created_at_hint.setText("儲存時保留原本的登錄時間")
            else:
                self.created_at_hint.setText("已清空，儲存時將填入儲存當下時間")
        else:
            self.created_at_hint.setText("原本沒有登錄時間，儲存時會填入儲存當下時間")

    def _on_ship_changed(self):
        """出口／國內切換：只有「出口」時可選 AIR/BOAT；切到國內清空。"""
        is_export = self.radio_export.isChecked()
        self.radio_air.setEnabled(is_export)
        self.radio_boat.setEnabled(is_export)
        if not is_export:
            self._transport_group.setExclusive(False)
            self.radio_air.setChecked(False)
            self.radio_boat.setChecked(False)
            self._transport_group.setExclusive(True)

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
        # N-6：已知前綴 → 公司由前綴決定並「鎖定」下拉(與 ValidationService 一致)；
        #       無前綴 → 可下拉(預設帶健略)；未知/空 → 可下拉。
        # 只在「前綴狀態改變」時才重設，避免每按一鍵都把公司覆寫(md#4)。
        key = (det.status, det.prefix)
        if key != self._last_doc_key:
            self._last_doc_key = key
            if det.status == "known":
                self.pending_company = det.company
                if det.company and self.company_box.findText(det.company) >= 0:
                    self.company_box.setCurrentText(det.company)
                self.company_box.setEnabled(False)
            elif det.status == "unknown":
                self.pending_company = None
                self.company_box.setEnabled(False)
            else:
                self.pending_company = None
                self.company_box.setEnabled(True)
                if det.status == "no_prefix" and det.company:
                    self.company_box.setCurrentText(det.company)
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
        transport = ""
        if ship == "出口":
            if self.radio_air.isChecked():
                transport = "AIR"
            elif self.radio_boat.isChecked():
                transport = "BOAT"
        if self.chk_paper.isChecked() and self.chk_elec.isChecked():
            rep = "紙本＋電子"
        elif self.chk_paper.isChecked():
            rep = "紙本"
        elif self.chk_elec.isChecked():
            rep = "電子"
        else:
            rep = ""
        raw_comp = self.company_box.currentText().strip()
        company = raw_comp if self.company_box.isEnabled() else (raw_comp or self.original_company)
        newrec = OQCRecord(month=d.month,
                         date=datetime(d.year, d.month, d.day),
                         customer=self.customer_edit.text().strip(),
                         company=company,
                         document_number=helpers.clean_text(self.doc_edit.text(), upper=True),
                         shipment_type=ship, report_type=rep,
                         quantity=self.quantity_edit.value(),
                         box_count=self.box_edit.value(),
                         merged_box=self.merged_box_edit.text().strip(),
                         transport=transport,
                         excel_row=self.record.excel_row,
                         record_id=self.record.record_id,
                         legacy_company=self.original_company)
        # 登錄時間(v1.12.0)：
        #   - 手動改過(或按「設為現在」) → 寫入該時間；無法解析由 _validate_and_accept 擋下。
        #   - 沒改 → 保留原本的登錄時間與原文(舊資料只有文字時也照原樣保留)。
        #   - 清空、或原本就沒有 → 填入儲存當下時間。
        text = self.created_at_edit.text().strip()
        if self._created_at_is_manual():
            newrec.created_at_text = ""
            newrec.created_at = self._parse_manual_created_at(text)
        elif text and self._keeps_original_created():
            newrec.created_at = self.record.created_at
            newrec.created_at_text = self.record.created_at_text or ""
        else:
            newrec.created_at_text = ""
            newrec.created_at = datetime.now().replace(microsecond=0)
        return newrec

    def _validate_and_accept(self):
        newrec = self._collect()
        if newrec.created_at is None and not newrec.created_at_text:
            QMessageBox.warning(
                self, "登錄時間格式錯誤",
                f"無法辨識登錄時間「{self.created_at_edit.text().strip()}」。\n"
                "請輸入例如 2026/10/06 09:41:23 的格式，\n"
                f"或還原為「{self._orig_created_text or '空白'}」以使用儲存當下時間。")
            self.created_at_edit.setFocus()
            return
        # 日期合理性(2026/09 修正)：年份異常的列不會被首頁統計到，
        # 因此儲存前要求使用者確認，避免錯誤年份在資料裡繼續累積。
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
        # 驗證必填欄位／公司別(不需讀檔)：有錯誤直接擋下，不必先問確認。
        result = vs.validate_for_save(
            newrec, is_new=False,
            existing_company_override=(
                self.original_company if not self.company_box.isEnabled() else None))
        if result.has_error:
            QMessageBox.warning(self, "無法儲存", result.error_text())
            return

        # ---- 存檔前確認：關鍵字警告／併箱代號／重複單號彙整成一個視窗 ----
        hits = kws.check_record(newrec, self.context.settings)
        conflict = helpers.merged_box_conflict(self.context.current_records, newrec)
        # 重複單號(與其他筆)：唯讀查詢，不寫入、不備份；規則與寫入時相同。
        try:
            repo = self.context.make_repository()
            existing = repo.find_duplicate(newrec.document_number,
                                           exclude_id=newrec.record_id)
        except StorageReadError as exc:
            QMessageBox.warning(self, "無法讀取資料庫", f"無法讀取資料庫：{exc}")
            return
        except StorageLockedError as exc:
            QMessageBox.warning(self, "暫時無法存檔", str(exc))
            return
        except Exception as exc:
            log.error("編輯紀錄前置讀取失敗: %s", exc, exc_info=True)
            QMessageBox.warning(self, "讀取失敗", f"讀取失敗：{exc}")
            return
        items = [keyword_item(hits), merged_box_item(conflict)]
        if existing is not None:
            items.append(duplicate_item(newrec.document_number, existing))
        if not confirm_before_save(self, items, "編輯紀錄"):
            return

        # §16：公司別變更須使用者確認套用(屬於「套用判別結果」的選擇，
        # 不是警告，維持獨立視窗)。
        if self.original_company and newrec.company and \
                newrec.company != self.original_company:
            if QMessageBox.question(
                    self, "公司別變更",
                    f"公司別將由「{self.original_company}」變更為「{newrec.company}」。\n"
                    "是否套用新的公司判別結果？",
                    QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
                return

        # 寫入前自動備份由儲存層處理；若這筆紀錄已被刪除或單號已不同，
        # 儲存層會丟 RecordConflictError 予以擋下。
        try:
            try:
                repo.update_record(newrec.record_id, newrec,
                                   expected_doc=self.original_doc,
                                   allow_duplicate=existing is not None)
            except DuplicateDocumentError:
                # 確認後到寫入前被別人登打了同單號：再問一次(只有這一項)
                if not confirm_before_save(
                        self, [duplicate_item(newrec.document_number)],
                        "編輯紀錄"):
                    return
                repo.update_record(newrec.record_id, newrec,
                                   expected_doc=self.original_doc,
                                   allow_duplicate=True)
        except StorageReadError as exc:
            QMessageBox.warning(self, "無法讀取資料庫", f"無法讀取資料庫：{exc}")
            return
        except StorageLockedError as exc:
            QMessageBox.warning(self, "暫時無法存檔", str(exc))
            return
        except RecordConflictError as exc:
            # 紀錄已刪除或單號已不同 → 不覆蓋，重新載入
            QMessageBox.warning(self, exc.title, str(exc))
            self.context.reload()
            self.data_changed = True
            return
        except Exception as exc:
            log.error("更新紀錄失敗: %s", exc, exc_info=True)
            QMessageBox.critical(self, "儲存錯誤",
                                 f"更新失敗（輸入不會被清除）：\n{exc}")
            return
        self.context.reload()
        self.data_changed = True
        QMessageBox.information(self, "完成", "✓ 紀錄已更新")
        self.accept()

