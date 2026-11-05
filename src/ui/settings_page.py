"""
設定(提示詞 §35-36、§46 note; sheet 依 Excel 實際讀取而非硬編碼 NEW)
"""
from __future__ import annotations

import os
import subprocess
import sys

from PySide6.QtWidgets import (QCheckBox, QComboBox, QFileDialog, QFormLayout,
                               QHBoxLayout, QLabel, QLineEdit, QMessageBox,
                               QPushButton, QSpinBox, QVBoxLayout, QWidget)

from src.services import keyword_service as kw
from src.services.backup_service import DEFAULT_KEEP_BACKUPS
from src.services.excel_service import ExcelLockedError
from src.ui.home_page import (DEFAULT_AUTO_REFRESH_SECS,
                              MIN_AUTO_REFRESH_SECS)
from src.ui.keyword_manager_dialog import KeywordManagerDialog
from src.utils.logger import get_logger
from src.version import changelog_text, version_with_date

log = get_logger("settings")


class SettingsPage(QWidget):
    def __init__(self, context, on_theme_changed=None, parent=None):
        super().__init__(parent)
        self.context = context
        self.on_theme_changed = on_theme_changed
        self._build()

    def _build(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 18, 18, 18)
        title = QLabel("設定")
        title.setObjectName("SectionTitle")
        root.addWidget(title)

        form = QFormLayout()
        # Excel 檔
        file_row = QHBoxLayout()
        self.file_lbl = QLineEdit()
        self.file_lbl.setReadOnly(True)
        file_row.addWidget(self.file_lbl, 1)
        choose_btn = QPushButton("選擇 Excel")
        choose_btn.clicked.connect(self.choose_excel)
        file_row.addWidget(choose_btn)
        open_btn = QPushButton("開啟 Excel")
        open_btn.clicked.connect(self.open_excel)
        file_row.addWidget(open_btn)
        folder_btn = QPushButton("開啟資料夾")
        folder_btn.clicked.connect(self.open_folder)
        file_row.addWidget(folder_btn)
        form.addRow("Excel 檔案", file_row)

        # 工作表
        sheet_row = QHBoxLayout()
        self.sheet_combo = QComboBox()
        sheet_row.addWidget(self.sheet_combo, 1)
        reload_btn = QPushButton("重新讀取 Sheet")
        reload_btn.clicked.connect(self.load_sheets)
        sheet_row.addWidget(reload_btn)
        form.addRow("工作表", sheet_row)

        # 備份：文案需真實反映 BackupService 的保留策略(預設 keep_backups=30，
        # 超過保留數量的舊備份會被自動清除；keep=0 才是永久保留)。
        keep = self.context.settings.get_int("keep_backups",
                                             DEFAULT_KEEP_BACKUPS)
        if keep > 0:
            backup_text = (
                "每次新增/修改/刪除前，皆會把整個 Excel 備份一份到"
                " backup\\ 資料夾，\n"
                f"為避免佔用空間，只保留最近 {keep} 份，超過的舊備份會自動刪除。")
        else:
            backup_text = (
                "每次新增/修改/刪除前，皆會把整個 Excel 備份一份到"
                " backup\\ 資料夾，\n目前設定為永久保留，不會自動刪除。")
        backup_note = QLabel(backup_text)
        backup_note.setWordWrap(True)
        backup_note.setObjectName("Hint")
        self.backup_note = backup_note
        form.addRow("備份", backup_note)

        # 主題
        self.theme_combo = QComboBox()
        self.theme_combo.addItem("淺色 (Light)", "light")
        self.theme_combo.addItem("深色 (Dark)", "dark")
        self.theme_combo.currentIndexChanged.connect(self._theme_changed)
        form.addRow("主題", self.theme_combo)

        # 首頁自動刷新(需求 6)
        auto_row = QHBoxLayout()
        self.auto_chk = QCheckBox("啟用首頁自動刷新")
        self.auto_chk.setToolTip(
            "勾選後，首頁會依下方間隔自動重新讀取 Excel；\n"
            "期間不會改變你目前選的日期區間與範圍。")
        auto_row.addWidget(self.auto_chk)
        auto_row.addSpacing(12)
        auto_row.addWidget(QLabel("間隔"))
        self.auto_secs = QSpinBox()
        self.auto_secs.setRange(5, 3600)
        self.auto_secs.setSuffix(" 秒")
        self.auto_secs.setSingleStep(5)
        self.auto_secs.setToolTip(
            "自動刷新的間隔秒數(最短 5 秒，預設 60 秒)。\n"
            "建議 30～300 秒，避免頻繁讀取大型 Excel。")
        auto_row.addWidget(self.auto_secs)
        self.auto_chk.toggled.connect(self.auto_secs.setEnabled)
        auto_row.addStretch(1)
        form.addRow("自動刷新", auto_row)

        # 關鍵字警告(2026/10 新增)：可設定多條規則(範圍/關鍵字/比對/原因)，
        # 於快速登打、編輯紀錄、刪除紀錄時比對並跳出警告。規則存於 settings.json。
        kw_row = QHBoxLayout()
        self.keyword_chk = QCheckBox("啟用關鍵字警告")
        self.keyword_chk.setToolTip(
            "啟用後，快速登打輸入客戶名稱完成會即時提醒；\n"
            "新增／編輯紀錄存檔前會依規則比對欄位內容並詢問「繼續／取消」。\n"
            "刪除紀錄不檢查關鍵字；規則清單為空時不影響任何操作。")
        kw_row.addWidget(self.keyword_chk)
        self.keyword_manage_btn = QPushButton("管理關鍵字…")
        self.keyword_manage_btn.setToolTip("新增／編輯／刪除／啟停關鍵字規則。")
        self.keyword_manage_btn.clicked.connect(self.open_keyword_manager)
        kw_row.addWidget(self.keyword_manage_btn)
        kw_row.addStretch(1)
        form.addRow("關鍵字警告", kw_row)

        self.keyword_status_lbl = QLabel("")
        self.keyword_status_lbl.setObjectName("Hint")
        self.keyword_status_lbl.setWordWrap(True)
        form.addRow("", self.keyword_status_lbl)

        # 數量／箱數／登錄時間／併箱／運送方式 欄位
        col_row = QHBoxLayout()
        self.auto_col_chk = QCheckBox(
            "寫入時自動補上新欄位（數量／箱數／併箱／運送方式／登錄時間）")
        self.auto_col_chk.setToolTip(
            "開啟時：儲存紀錄前若 Excel 缺少「數量／箱數／併箱／運送方式／登錄時間」欄，\n"
            "程式會自動在「刪除註記」左側補上這些欄位(先備份再寫入)。\n"
            "既有欄位與資料位置完全不變。")
        col_row.addWidget(self.auto_col_chk)
        col_row.addStretch(1)
        form.addRow("自動補欄", col_row)

        self.add_col_btn = QPushButton(
            "立即為目前 Excel 補上缺少的欄位（數量／箱數／併箱／運送方式／登錄時間）")
        self.add_col_btn.setToolTip(
            "讀取目前設定的 Excel，缺少哪一欄就補哪一欄(補在「刪除註記」左側)，\n"
            "寫入前會自動備份一份到 backup\\。")
        self.add_col_btn.clicked.connect(self.add_optional_columns)
        form.addRow("", self.add_col_btn)

        # 登錄時間欄(2026/10 新增)
        stamp_row = QHBoxLayout()
        self.stamp_status_lbl = QLabel("")
        self.stamp_status_lbl.setWordWrap(True)
        self.stamp_status_lbl.setObjectName("Hint")
        stamp_row.addWidget(self.stamp_status_lbl, 1)
        form.addRow("登錄時間", stamp_row)
        note = QLabel(
            "快速登打按「儲存紀錄」時，程式會自動記下當時的時間並顯示在\n"
            "首頁／紀錄管理；Excel 若有「登錄時間」欄才會寫入檔案。")
        note.setWordWrap(True)
        note.setObjectName("Hint")
        form.addRow("", note)
        self.add_stamp_btn = QPushButton("立即為目前 Excel 補上「登錄時間」欄")
        self.add_stamp_btn.setToolTip(
            "在「刪除註記」左側插入「登錄時間」欄(先自動備份到 backup\\)；\n"
            "既有欄位與資料位置完全不變，已存在的舊資料不受影響。")
        self.add_stamp_btn.clicked.connect(self.add_created_at_column)
        form.addRow("", self.add_stamp_btn)

        self.col_status_lbl = QLabel("")
        self.col_status_lbl.setWordWrap(True)
        self.col_status_lbl.setObjectName("Hint")
        form.addRow("", self.col_status_lbl)

        # 版本資訊(2026/10 新增)：讓使用者不必找檔案就能回報版本。
        self.version_lbl = QLabel(version_with_date())
        self.version_lbl.setObjectName("Hint")
        self.version_lbl.setToolTip(changelog_text(limit=3))
        form.addRow("軟體版本", self.version_lbl)
        ver_note = QLabel(changelog_text(limit=1))
        ver_note.setWordWrap(True)
        ver_note.setObjectName("Hint")
        form.addRow("", ver_note)

        save_btn = QPushButton("套用並存檔")
        save_btn.setObjectName("Primary")
        save_btn.clicked.connect(self.apply_settings)
        form.addRow(save_btn)
        root.addLayout(form)
        root.addStretch(1)

    def refresh_data(self):
        self.file_lbl.setText(self.context.excel_path or "（尚未選擇 Excel）")
        theme = self.context.settings.get("theme", "light")
        idx = self.theme_combo.findData(theme)
        self.theme_combo.setCurrentIndex(max(0, idx))
        self._load_auto_refresh_fields()
        self.auto_col_chk.setChecked(
            self.context.settings.get_bool("auto_add_columns", True))
        self.keyword_chk.setChecked(kw.is_enabled(self.context.settings))
        self._refresh_keyword_status()
        # 工作表 / 數量欄 / 登錄時間三項狀態共用「同一次」載入，
        # 避免同一個 workbook 在一次刷新中被開三次(P1)。
        self._apply_inspection()

    def _inspect_excel(self) -> dict | None:
        """一次載入目前 Excel，取得工作表名稱與欄位狀態(唯讀)。

        回傳 dict；未選擇 Excel 或讀取失敗回 None(失敗原因放 `_inspect_error`)。
        只讀取中繼資料，不修改任何資料。
        """
        from src.services.excel_service import ExcelService
        self._inspect_error = None
        if not self.context.excel_path:
            return None
        svc = None
        try:
            svc = ExcelService(self.context.excel_path,
                               sheet_name=self.context.sheet_name)
            sheets = svc.sheet_names()
            missing = svc.missing_columns()
            return {
                "sheets": sheets,
                "missing": missing,
                "has_q": svc.column_map.get("quantity"),
                "has_b": svc.column_map.get("box_count"),
                "created": svc.column_map.get("created_at"),
            }
        except Exception as exc:
            self._inspect_error = exc
            return None
        finally:
            if svc is not None:
                try:
                    svc.close()
                except Exception:
                    pass

    def _apply_inspection(self):
        """依單次 inspection 結果更新工作表下拉與欄位狀態文字。"""
        info = self._inspect_excel()
        if not self.context.excel_path:
            self.sheet_combo.clear()
            self.col_status_lbl.setText("尚未選擇 Excel。")
            self.add_col_btn.setEnabled(False)
            self.stamp_status_lbl.setText("尚未選擇 Excel。")
            self.add_stamp_btn.setEnabled(False)
            return
        if info is None:
            err = self._inspect_error
            self.sheet_combo.clear()
            self.col_status_lbl.setText(f"無法讀取欄位狀態：{err}")
            self.stamp_status_lbl.setText(f"無法讀取欄位狀態：{err}")
            self.add_col_btn.setEnabled(True)
            self.add_stamp_btn.setEnabled(True)
            return
        current = self.context.sheet_name
        sheets = info["sheets"]
        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        self.sheet_combo.addItems(sheets)
        if current in sheets:
            self.sheet_combo.setCurrentText(current)
        self.sheet_combo.blockSignals(False)

        self.add_col_btn.setEnabled(True)
        if not info["missing"]:
            self.col_status_lbl.setText(
                f"✓ 已有「數量」(第 {info['has_q']} 欄)、"
                f"「箱數」(第 {info['has_b']} 欄)。")
        else:
            self.col_status_lbl.setText(
                "尚未有：" + "、".join(info["missing"])
                + "（按上方按鈕可立即補上；或儲存紀錄時，若已開啟「寫入時自動補上」也會補）")

        self.add_stamp_btn.setEnabled(True)
        if info["created"]:
            self.stamp_status_lbl.setText(
                f"✓ 已有「登錄時間」欄(第 {info['created']} 欄)，"
                "新增時會自動寫入時間。")
        else:
            self.stamp_status_lbl.setText(
                "目前 Excel 沒有「登錄時間」欄：新增時仍會在畫面顯示登錄時間，\n"
                "但不會寫入檔案（按下方按鈕即可補上）。")

    def _refresh_keyword_status(self):
        """更新關鍵字規則狀態文字(唯讀)。"""
        rules = kw.load_rules(self.context.settings)
        enabled = kw.count_enabled(rules)
        if not rules:
            self.keyword_status_lbl.setText(
                "目前沒有規則；可按「管理關鍵字…」新增。")
        else:
            self.keyword_status_lbl.setText(
                f"共 {len(rules)} 條規則（啟用 {enabled} 條）。")

    def open_keyword_manager(self):
        """開啟關鍵字規則管理；儲存成功後更新狀態文字。"""
        dlg = KeywordManagerDialog(self.context.settings, self)
        if dlg.exec():
            self._refresh_keyword_status()

    def _load_auto_refresh_fields(self):
        """把設定檔的自動刷新值填回 UI(不觸發寫檔)。"""
        settings = self.context.settings
        enabled = settings.get_bool("auto_refresh_enabled", False)
        secs = settings.get_int("auto_refresh_secs", DEFAULT_AUTO_REFRESH_SECS)
        if secs < MIN_AUTO_REFRESH_SECS:
            secs = DEFAULT_AUTO_REFRESH_SECS
        for w in (self.auto_chk, self.auto_secs):
            w.blockSignals(True)
        self.auto_chk.setChecked(enabled)
        self.auto_secs.setValue(secs)
        self.auto_secs.setEnabled(enabled)
        for w in (self.auto_chk, self.auto_secs):
            w.blockSignals(False)

    def choose_excel(self):
        suggested = self.context.settings.suggest_excel_path()
        start_dir = (os.path.dirname(self.context.excel_path)
                     if self.context.excel_path else (suggested[0] if suggested else ""))
        path, _ = QFileDialog.getOpenFileName(
            self, "選擇 OQC Excel", start_dir or "",
            "Excel 活頁簿 (*.xlsx);;所有檔案 (*.*)")
        if not path:
            return
        # 明確拒絕 .xlsm：openpyxl 未以 keep_vba 載入，存回會清除所有巨集，
        # 因此不支援含 VBA 的活頁簿，避免使用者無聲遺失巨集。
        if os.path.splitext(path)[1].lower() == ".xlsm":
            QMessageBox.warning(
                self, "不支援 .xlsm",
                "本工具不支援含巨集(.xlsm)的活頁簿。\n\n"
                "若繼續使用，儲存時會清除該檔案中的所有 VBA 巨集。\n"
                "請先在 Excel 中「另存新檔」為 .xlsx 後再選擇。")
            return
        self.file_lbl.setText(path)
        ctx = self.context
        ctx.configure(path)
        self.load_sheets()
        self.reload_all()

    def load_sheets(self):
        from src.services.excel_service import ExcelService
        if not self.context.excel_path:
            self.sheet_combo.clear()
            return
        svc = None
        try:
            svc = ExcelService(self.context.excel_path)
            sheets = svc.sheet_names()
            current = self.context.sheet_name
            self.sheet_combo.blockSignals(True)
            self.sheet_combo.clear()
            self.sheet_combo.addItems(sheets)
            if current in sheets:
                self.sheet_combo.setCurrentText(current)
            self.sheet_combo.blockSignals(False)
        except Exception as exc:
            self.sheet_combo.clear()
            QMessageBox.warning(self, "無法讀取", str(exc))
        finally:
            # 只讀取工作表名稱，讀完即關閉，避免 workbook 一直開著(P3)。
            if svc is not None:
                try:
                    svc.close()
                except Exception:
                    pass


    def apply_settings(self):
        self.context.sheet_name = self.sheet_combo.currentText()
        self.context.settings.set("sheet_name", self.sheet_combo.currentText())
        self.context.settings.set("backup_dir", "")   # 保留欄位但固定空=同層 backup
        # 首頁自動刷新 + 數量/箱數自動補欄(需求 5、6)
        self.context.settings.set("auto_refresh_enabled",
                                  self.auto_chk.isChecked())
        self.context.settings.set("auto_refresh_secs", self.auto_secs.value())
        self.context.settings.set("auto_add_columns",
                                  self.auto_col_chk.isChecked())
        self.context.settings.set("keyword_warning_enabled",
                                  self.keyword_chk.isChecked())
        self.context.settings.save()
        self.reload_all()
        secs = self._notify_auto_refresh()
        QMessageBox.information(
            self, "完成",
            "✓ 設定已儲存並重新讀取 Excel"
            + (f"\n自動刷新：每 {secs} 秒" if secs else "\n自動刷新：關閉"))

    def _notify_auto_refresh(self) -> int:
        """請首頁依新設定重啟自動刷新計時器；回傳實際秒數(0=關閉)。"""
        w = self.window()
        home = getattr(w, "home", None) or getattr(self, "home", None)
        if home is not None and hasattr(home, "apply_auto_refresh_settings"):
            return home.apply_auto_refresh_settings()
        return 0

    # ---- 需求 5：立即為 Excel 補上「數量」「箱數」欄 ----
    def refresh_column_status(self):
        """顯示目前 Excel 是否已有「數量／箱數／登錄時間／併箱／運送方式」欄(唯讀)。"""
        if not self.context.excel_path:
            self.col_status_lbl.setText("尚未選擇 Excel。")
            self.add_col_btn.setEnabled(False)
            return
        self.add_col_btn.setEnabled(True)
        try:
            svc = self.context.make_service()
            svc.load()
            missing = svc.missing_all_columns()
            svc.close()
        except Exception as exc:
            self.col_status_lbl.setText(f"無法讀取欄位狀態：{exc}")
            return
        if not missing:
            self.col_status_lbl.setText(
                "✓ 已有「數量」「箱數」「登錄時間」「併箱」「運送方式」欄。")
        else:
            self.col_status_lbl.setText(
                "尚未有：" + "、".join(missing)
                + "（按上方按鈕可立即補上；或儲存紀錄時，若已開啟「寫入時自動補上」也會補）")

    def refresh_stamp_status(self):
        """顯示「登錄時間」欄狀態(唯讀，不修改檔案)。"""
        if not hasattr(self, "stamp_status_lbl"):
            return
        if not self.context.excel_path:
            self.stamp_status_lbl.setText("尚未選擇 Excel。")
            self.add_stamp_btn.setEnabled(False)
            return
        self.add_stamp_btn.setEnabled(True)
        try:
            svc = self.context.make_service()
            svc.load()
            col = svc.column_map.get("created_at")
            svc.close()
        except Exception as exc:
            self.stamp_status_lbl.setText(f"無法讀取欄位狀態：{exc}")
            return
        if col:
            self.stamp_status_lbl.setText(
                f"✓ 已有「登錄時間」欄(第 {col} 欄)，新增時會自動寫入時間。")
        else:
            self.stamp_status_lbl.setText(
                "目前 Excel 沒有「登錄時間」欄：新增時仍會在畫面顯示登錄時間，\n"
                "但不會寫入檔案（按下方按鈕即可補上）。")

    def add_created_at_column(self):
        """按鈕：為目前 Excel 補上「登錄時間」欄(先備份)。"""
        if not self.context.excel_path:
            QMessageBox.information(self, "尚未選擇", "請先選擇 Excel 檔。")
            return
        try:
            svc = self.context.make_service()
            added = svc.ensure_created_at_column_in_file()
        except ExcelLockedError as exc:
            QMessageBox.warning(self, "Excel 被鎖定", str(exc))
            added = []
        except FileNotFoundError as exc:
            QMessageBox.warning(self, "找不到檔案", str(exc))
            added = []
        except Exception as exc:
            log.error("補「登錄時間」欄失敗: %s", exc)
            QMessageBox.warning(self, "補欄失敗", str(exc))
            added = []
        self.reload_all()
        self.refresh_stamp_status()
        if added:
            QMessageBox.information(
                self, "完成",
                "✓ 已補上「登錄時間」欄（在「刪除註記」左側）\n"
                "原有欄位與資料位置完全未變動；寫入前已自動備份。")
        else:
            QMessageBox.information(
                self, "無需補欄",
                "目前 Excel 已有「登錄時間」欄，或無法寫入（請看上方狀態）。")

    def ensure_optional_columns(self) -> list[str]:
        """目前 Excel 缺「數量／箱數／登錄時間／併箱／運送方式」欄就補上(先備份)。

        回傳新增的表頭清單；沒有需要補的欄位或失敗回 []。
        """
        if not self.context.excel_path:
            return []
        try:
            svc = self.context.make_service()
            return svc.ensure_save_columns_in_file()
        except ExcelLockedError as exc:
            QMessageBox.warning(self, "Excel 被鎖定", str(exc))
        except FileNotFoundError as exc:
            QMessageBox.warning(self, "找不到檔案", str(exc))
        except Exception as exc:
            log.error("自動補欄失敗: %s", exc)
            QMessageBox.warning(self, "補欄失敗", str(exc))
        return []

    def add_optional_columns(self):
        """按鈕：立即補欄 → 重新讀取 → 更新狀態文字。"""
        if not self.context.excel_path:
            QMessageBox.information(self, "尚未選擇", "請先選擇 Excel 檔。")
            return
        if not self.auto_col_chk.isChecked():
            self.auto_col_chk.setChecked(True)     # 手動按了視為同意
        added = self.ensure_optional_columns()
        self.reload_all()
        self.refresh_column_status()
        if added:
            QMessageBox.information(
                self, "完成",
                "✓ 已補上欄位：" + "、".join(added)
                + "\n（原有欄位與資料位置完全未變動；寫入前已自動備份）")
        else:
            QMessageBox.information(
                self, "無需補欄",
                "目前 Excel 已有「數量／箱數／併箱／運送方式／登錄時間」欄，"
                "或無法寫入（請看下方狀態）。")

    def _theme_changed(self):
        if self.on_theme_changed:
            data = self.theme_combo.currentData()
            if data:
                self.on_theme_changed(data)

    def reload_all(self):
        ok = self.context.reload()
        if ok:
            self._notify_refresh()

    def _notify_refresh(self):
        w = self.window()
        if hasattr(w, "refresh_all_pages"):
            w.refresh_all_pages()

    # ---- 開啟外部 ----
    def open_excel(self):
        if not self.context.excel_path:
            QMessageBox.information(self, "尚未選擇", "請先選擇 Excel 檔。")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(self.context.excel_path)      # noqa
            else:
                subprocess.Popen(["open", self.context.excel_path])
        except OSError as exc:
            QMessageBox.warning(self, "無法開啟", str(exc))

    def open_folder(self):
        folder = self.context.excel_path and os.path.dirname(
            os.path.abspath(self.context.excel_path)) or os.getcwd()
        try:
            os.startfile(folder)                           # noqa
        except OSError as exc:
            QMessageBox.warning(self, "無法開啟資料夾", str(exc))
