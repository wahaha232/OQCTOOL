"""
設定頁(2026/11 DB 遷移後改版)

- 資料庫位置：顯示目前路徑、可變更(提醒不要放網路磁碟或雲端同步資料夾)。
- 從 Excel 匯入(接 ImportDialog)、建立空白資料庫。
- 立即備份資料庫、開啟備份資料夾、備份保留份數。
- 主題、關鍵字警告。

套用方式：所有設定「變更即生效並存檔」(沒有「套用並存檔」按鈕)。
存檔失敗時顯示訊息，並把控制項還原成實際生效的值；數字欄位在離開欄位或
按 Enter 時才存，輸入不合理的值會提示並還原。
"""
from __future__ import annotations

import os

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QCheckBox, QComboBox, QFileDialog, QFormLayout,
                               QHBoxLayout, QLabel, QLineEdit, QMessageBox,
                               QPushButton, QVBoxLayout, QWidget)
from qfluentwidgets import FluentIcon, PrimaryPushButton

from src.ui import icons
from src.services import keyword_service as kw
from src.services.backup_service import DEFAULT_KEEP_BACKUPS
from src.services.sqlite_repository import (SqliteRecordRepository,
                                            create_database)
from src.ui.keyword_manager_dialog import KeywordManagerDialog
from src.utils.logger import get_logger
from src.utils.settings_manager import is_unsafe_db_location
from src.version import changelog_text, version_with_date

log = get_logger("settings")

MAX_KEEP_BACKUPS = 999
SAVE_FAILED_TEXT = ("設定無法存檔（設定檔所在資料夾可能沒有寫入權限）。\n"
                    "已還原為原本的設定值。")
UNSAFE_LOCATION_TEXT = (
    "這個位置看起來是網路磁碟或雲端同步資料夾（OneDrive、Dropbox 等）。\n"
    "資料庫放在這些位置可能因同步或網路中斷而損毀，建議改放本機磁碟。")


class SettingsPage(QWidget):
    def __init__(self, context, on_theme_changed=None, parent=None):
        super().__init__(parent)
        self.context = context
        self.on_theme_changed = on_theme_changed
        self._keep_editing = False          # 避免提示視窗造成 editingFinished 重入
        self._build()

    # ------------------------------------------------------------------ #
    # 版面
    # ------------------------------------------------------------------ #
    def _build(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 18, 18, 18)
        title = QLabel("設定")
        title.setObjectName("SectionTitle")
        root.addWidget(title)

        form = QFormLayout()

        # 資料庫位置
        db_row = QHBoxLayout()
        self.db_edit = QLineEdit()
        self.db_edit.setReadOnly(True)
        db_row.addWidget(self.db_edit, 1)
        self.change_db_btn = QPushButton("變更位置…")
        icons.set_icon(self.change_db_btn, "folder")
        self.change_db_btn.setToolTip(
            "改用其他位置的資料庫檔（不會搬移目前的資料）。\n"
            "請放在本機磁碟，不要放網路磁碟或雲端同步資料夾。")
        self.change_db_btn.clicked.connect(lambda: self.change_db_location())
        db_row.addWidget(self.change_db_btn)
        self.open_db_folder_btn = QPushButton("開啟資料夾")
        icons.set_icon(self.open_db_folder_btn, "folder")
        self.open_db_folder_btn.clicked.connect(self.open_db_folder)
        db_row.addWidget(self.open_db_folder_btn)
        form.addRow("資料庫位置", db_row)

        self.db_status_lbl = QLabel("")
        self.db_status_lbl.setObjectName("Hint")
        self.db_status_lbl.setWordWrap(True)
        form.addRow("", self.db_status_lbl)

        # 匯入 / 建立
        imp_row = QHBoxLayout()
        self.import_btn = QPushButton("從 Excel 匯入…")
        icons.set_icon(self.import_btn, "import")
        self.import_btn.setToolTip(
            "把舊的 OQC 紀錄表 Excel 匯入到資料庫：先自動備份 Excel，\n"
            "匯入後逐筆核對，一致才啟用。來源 Excel 不會被修改。")
        self.import_btn.clicked.connect(self.open_import_dialog)
        imp_row.addWidget(self.import_btn)
        self.create_db_btn = QPushButton("建立空白資料庫")
        icons.set_icon(self.create_db_btn, "database")
        self.create_db_btn.setToolTip("不匯入舊資料，直接從空白開始登打。")
        self.create_db_btn.clicked.connect(lambda: self.create_empty_database())
        imp_row.addWidget(self.create_db_btn)
        imp_row.addStretch(1)
        form.addRow("匯入", imp_row)

        # 備份
        bk_row = QHBoxLayout()
        self.backup_now_btn = QPushButton("立即備份資料庫")
        icons.set_icon(self.backup_now_btn, "backup")
        self.backup_now_btn.clicked.connect(lambda: self.backup_now())
        bk_row.addWidget(self.backup_now_btn)
        self.open_backup_btn = QPushButton("開啟備份資料夾")
        icons.set_icon(self.open_backup_btn, "folder")
        self.open_backup_btn.clicked.connect(self.open_backup_folder)
        bk_row.addWidget(self.open_backup_btn)
        self.restore_btn = QPushButton("從備份還原…")
        icons.set_icon(self.restore_btn, "refresh")
        self.restore_btn.setToolTip(
            "列出資料庫的備份，選一份還原；還原前會先另存目前的資料庫。")
        self.restore_btn.clicked.connect(lambda: self.open_restore_dialog())
        bk_row.addWidget(self.restore_btn)
        bk_row.addStretch(1)
        form.addRow("備份", bk_row)

        keep_row = QHBoxLayout()
        self.keep_edit = QLineEdit()
        self.keep_edit.setFixedWidth(80)
        self.keep_edit.setToolTip(
            f"0～{MAX_KEEP_BACKUPS}；0 = 永久保留、不自動刪除舊備份。\n"
            "離開欄位或按 Enter 後才會存檔。")
        self.keep_edit.editingFinished.connect(self._keep_edited)
        keep_row.addWidget(self.keep_edit)
        keep_row.addWidget(QLabel("份（0 = 永久保留）"))
        keep_row.addStretch(1)
        form.addRow("備份保留份數", keep_row)

        self.backup_note = QLabel("")
        self.backup_note.setWordWrap(True)
        self.backup_note.setObjectName("Hint")
        form.addRow("", self.backup_note)

        # 主題(變更即生效)
        self.theme_combo = QComboBox()
        self.theme_combo.addItem("淺色 (Light)", "light")
        self.theme_combo.addItem("深色 (Dark)", "dark")
        self.theme_combo.currentIndexChanged.connect(self._theme_changed)
        form.addRow("主題", self.theme_combo)

        # 關鍵字警告(2026/10)：規則存於 settings.json。
        kw_row = QHBoxLayout()
        self.keyword_chk = QCheckBox("啟用關鍵字警告")
        self.keyword_chk.setToolTip(
            "啟用後，快速登打輸入客戶名稱完成會即時提醒；\n"
            "新增／編輯紀錄存檔前會依規則比對欄位內容並詢問「繼續／取消」。\n"
            "刪除紀錄不檢查關鍵字；規則清單為空時不影響任何操作。")
        self.keyword_chk.toggled.connect(self._keyword_toggled)
        kw_row.addWidget(self.keyword_chk)
        self.keyword_manage_btn = QPushButton("管理關鍵字…")
        icons.set_icon(self.keyword_manage_btn, "keyword")
        self.keyword_manage_btn.setToolTip("新增／編輯／刪除／啟停關鍵字規則。")
        self.keyword_manage_btn.clicked.connect(self.open_keyword_manager)
        kw_row.addWidget(self.keyword_manage_btn)
        kw_row.addStretch(1)
        form.addRow("關鍵字警告", kw_row)

        self.keyword_status_lbl = QLabel("")
        self.keyword_status_lbl.setObjectName("Hint")
        self.keyword_status_lbl.setWordWrap(True)
        form.addRow("", self.keyword_status_lbl)

        apply_note = QLabel("所有設定變更後立即生效並自動存檔。")
        apply_note.setObjectName("Hint")
        form.addRow("", apply_note)

        # 版本資訊 ＋ 雲端更新（v1.15.0）
        ver_row = QHBoxLayout()
        self.version_lbl = QLabel(version_with_date())
        self.version_lbl.setObjectName("Hint")
        self.version_lbl.setToolTip(changelog_text(limit=3))
        self.check_update_btn = PrimaryPushButton(FluentIcon.UPDATE, "檢查雲端更新")
        self.check_update_btn.setCursor(Qt.PointingHandCursor)
        self.check_update_btn.setToolTip("連線至 GitHub Releases 檢查並下載最新版本。")
        self.check_update_btn.clicked.connect(self.check_for_updates)
        ver_row.addWidget(self.version_lbl)
        ver_row.addSpacing(8)
        ver_row.addWidget(self.check_update_btn)
        ver_row.addStretch(1)
        form.addRow("軟體版本", ver_row)
        ver_note = QLabel(changelog_text(limit=1))
        ver_note.setWordWrap(True)
        ver_note.setObjectName("Hint")
        form.addRow("", ver_note)

        root.addLayout(form)
        root.addStretch(1)
        self._load_keep()                  # 備份說明一建立就反映保留份數

    # ------------------------------------------------------------------ #
    # 顯示(只讀設定，不寫檔)
    # ------------------------------------------------------------------ #
    def refresh_data(self):
        ctx = self.context
        self.db_edit.setText(ctx.db_path)
        self._refresh_db_status()
        self._load_keep()
        theme = ctx.settings.get("theme", "light")
        self.theme_combo.blockSignals(True)
        self.theme_combo.setCurrentIndex(max(0, self.theme_combo.findData(theme)))
        self.theme_combo.blockSignals(False)
        self.keyword_chk.blockSignals(True)
        self.keyword_chk.setChecked(kw.is_enabled(ctx.settings))
        self.keyword_chk.blockSignals(False)
        self._refresh_keyword_status()

    def _refresh_db_status(self):
        ctx = self.context
        count = ctx.record_count()
        exists = ctx.has_database()
        if not exists:
            text = "尚未建立資料庫：請按「從 Excel 匯入…」或「建立空白資料庫」。"
        elif count is None:
            text = "無法讀取這個資料庫檔（可能不是本程式的資料庫或已損毀）。"
        else:
            active = len(ctx.current_records)
            text = (f"✓ 資料庫已就緒：共 {count} 筆"
                    f"（顯示中 {active} 筆，其餘為已刪除）。")
        if is_unsafe_db_location(ctx.db_path):
            text += "\n⚠ " + UNSAFE_LOCATION_TEXT.replace("\n", "")
        self.db_status_lbl.setText(text)
        self.create_db_btn.setEnabled(not exists)
        self.backup_now_btn.setEnabled(exists)

    def _current_keep(self) -> int:
        return self.context.settings.get_int("keep_backups", DEFAULT_KEEP_BACKUPS)

    def _load_keep(self):
        keep = self._current_keep()
        self.keep_edit.blockSignals(True)
        self.keep_edit.setText(str(keep))
        self.keep_edit.blockSignals(False)
        self._sync_backup_note(keep)

    def _sync_backup_note(self, keep: int):
        head = ("新增／修改／刪除前會自動備份資料庫到資料庫旁的 backup\\ 資料夾"
                "（距上次備份滿 30 分鐘才會再備份一次）。")
        if keep > 0:
            tail = f"只保留最近 {keep} 份，超過的舊備份會自動刪除。"
        else:
            tail = "目前設定為永久保留，不會自動刪除。"
        self.backup_note.setText(head + "\n" + tail)

    def _refresh_keyword_status(self):
        rules = kw.load_rules(self.context.settings)
        enabled = kw.count_enabled(rules)
        if not rules:
            self.keyword_status_lbl.setText(
                "目前沒有規則；可按「管理關鍵字…」新增。")
        else:
            self.keyword_status_lbl.setText(
                f"共 {len(rules)} 條規則（啟用 {enabled} 條）。")

    # ------------------------------------------------------------------ #
    # 變更即生效
    # ------------------------------------------------------------------ #
    def _save_failed(self):
        QMessageBox.warning(self, "設定未儲存", SAVE_FAILED_TEXT)

    def _keyword_toggled(self, checked: bool):
        if not self.context.settings.set_and_save("keyword_warning_enabled",
                                                  bool(checked)):
            self._save_failed()
            self.keyword_chk.blockSignals(True)
            self.keyword_chk.setChecked(kw.is_enabled(self.context.settings))
            self.keyword_chk.blockSignals(False)

    def _keep_edited(self):
        """備份保留份數：離開欄位或按 Enter 才存；不合理的值提示並還原。"""
        if self._keep_editing:
            return
        self._keep_editing = True
        try:
            current = self._current_keep()
            text = self.keep_edit.text().strip()
            try:
                value = int(text)
            except ValueError:
                value = None
            if value is None or not 0 <= value <= MAX_KEEP_BACKUPS:
                self._load_keep()
                QMessageBox.warning(
                    self, "數值不合理",
                    f"備份保留份數請輸入 0～{MAX_KEEP_BACKUPS} 的整數"
                    f"（0 = 永久保留）。\n已還原為目前的設定：{current}。")
                return
            if value != current and not self.context.settings.set_and_save(
                    "keep_backups", value):
                self._load_keep()
                self._save_failed()
                return
            self._load_keep()
        finally:
            self._keep_editing = False

    def _theme_changed(self):
        data = self.theme_combo.currentData()
        if not data or not self.on_theme_changed:
            return
        self.on_theme_changed(data)
        # 存檔失敗時主視窗不會套用；下拉選單還原成實際生效的主題
        actual = self.context.settings.get("theme", "light")
        if actual != data:
            self.theme_combo.blockSignals(True)
            self.theme_combo.setCurrentIndex(
                max(0, self.theme_combo.findData(actual)))
            self.theme_combo.blockSignals(False)

    def open_keyword_manager(self):
        dlg = KeywordManagerDialog(self.context.settings, self)
        try:
            if dlg.exec():
                self._refresh_keyword_status()
        finally:
            dlg.deleteLater()

    # ------------------------------------------------------------------ #
    # 資料庫位置 / 建立 / 匯入
    # ------------------------------------------------------------------ #
    def change_db_location(self, path: str | None = None) -> bool:
        """改用其他位置的資料庫；回傳是否已切換。"""
        ctx = self.context
        if path is None:
            path, _ = QFileDialog.getSaveFileName(
                self, "選擇資料庫檔（可選既有檔或輸入新檔名）", ctx.db_path or "",
                "OQC 資料庫 (*.db);;所有檔案 (*.*)",
                options=QFileDialog.DontConfirmOverwrite)
            if not path:
                return False
        path = os.path.abspath(path)
        if os.path.normcase(path) == os.path.normcase(os.path.abspath(ctx.db_path)):
            return False
        if is_unsafe_db_location(path) and QMessageBox.question(
                self, "位置不建議", UNSAFE_LOCATION_TEXT + "\n\n仍要使用這個位置嗎？",
                QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return False
        create = False
        if os.path.exists(path):
            try:
                SqliteRecordRepository(path).list_records()
            except Exception as exc:
                QMessageBox.warning(
                    self, "無法使用",
                    f"這個檔案不是可用的 OQC 資料庫：\n{path}\n\n{exc}")
                return False
        else:
            box = QMessageBox(self)
            box.setWindowTitle("此位置沒有資料庫")
            box.setText(f"這個位置還沒有資料庫檔：\n{path}\n\n"
                        "要現在建立空白資料庫，還是之後用「從 Excel 匯入」建立到這裡？")
            btn_create = box.addButton("建立空白資料庫", QMessageBox.AcceptRole)
            btn_later = box.addButton("只設定位置", QMessageBox.ActionRole)
            box.addButton("取消", QMessageBox.RejectRole)
            box.exec()
            clicked = box.clickedButton()
            if clicked is btn_create:
                create = True
            elif clicked is not btn_later:
                return False
        if create:
            try:
                create_database(path)
            except Exception as exc:
                QMessageBox.warning(self, "建立失敗", f"無法建立資料庫：\n{exc}")
                return False
        if not ctx.set_db_path(path):
            self._save_failed()
            return False
        log.info("資料庫位置變更為 %s", path)
        self.reload_all()
        return True

    def create_empty_database(self, confirm: bool = True) -> bool:
        ctx = self.context
        if ctx.has_database():
            return False
        if confirm and QMessageBox.question(
                self, "建立空白資料庫",
                f"將在以下位置建立空白資料庫：\n{ctx.db_path}\n\n"
                "若有舊的 Excel 紀錄，建議改用「從 Excel 匯入…」。"
                "仍要建立空白資料庫嗎？",
                QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return False
        try:
            ctx.create_empty_database()
        except Exception as exc:
            QMessageBox.warning(self, "建立失敗", f"無法建立資料庫：\n{exc}")
            return False
        # 第一次使用預設位置時，把路徑寫進設定，之後不受預設位置變動影響
        if not ctx.settings.get("db_file"):
            if not ctx.set_db_path(ctx.db_path):
                self._save_failed()
        self.reload_all()
        return True

    def open_import_dialog(self):
        from src.ui.import_dialog import ImportDialog
        ctx = self.context
        dlg = ImportDialog(ctx.excel_path, ctx.sheet_name, ctx.db_path, self)
        dlg.import_succeeded.connect(self._on_import_succeeded)
        dlg.exec()
        return dlg

    def _on_import_succeeded(self, db_path: str):
        if not self.context.set_db_path(db_path):
            QMessageBox.warning(
                self, "設定未儲存",
                "匯入已完成，但無法把資料庫位置寫入設定檔。\n"
                f"資料庫位置：{db_path}\n請確認設定檔資料夾可寫入後，"
                "用「變更位置…」選擇這個檔案。")
            return
        self.reload_all()

    # ------------------------------------------------------------------ #
    # 備份
    # ------------------------------------------------------------------ #
    def backup_now(self, notify: bool = True) -> str | None:
        ctx = self.context
        if not ctx.has_database():
            QMessageBox.information(self, "尚無資料庫", "尚未建立資料庫，無法備份。")
            return None
        path = None
        try:
            path = ctx.make_backup_service().create_backup()
        except Exception as exc:                  # pragma: no cover - 防禦性
            log.error("手動備份失敗: %s", exc)
        if not path:
            QMessageBox.warning(self, "備份失敗",
                                "無法建立資料庫備份（備份資料夾可能不可寫或空間不足）。")
            return None
        if notify:
            QMessageBox.information(self, "完成", f"✓ 已備份資料庫：\n{path}")
        return path

    def open_restore_dialog(self):
        """從備份還原(v1.12.0)；還原成功後重新讀取並更新所有頁面。"""
        from src.ui.restore_dialog import RestoreDialog
        dlg = RestoreDialog(self.context.db_path, self)
        dlg.exec()
        if dlg.restored:
            self.reload_all()
            if self.context.last_error:          # v1.12.2：還原後讀不到資料要明確提示
                QMessageBox.warning(
                    self, "還原後無法讀取資料庫",
                    f"{self.context.last_error}\n\n請再按「從備份還原…」，選擇類型為"
                    "「還原前」的那一份，即可回到還原之前的狀態。")
        return dlg

    def backup_folder(self) -> str:
        base = os.path.dirname(os.path.abspath(self.context.db_path))
        return os.path.join(base, "backup")

    def open_backup_folder(self):
        folder = self.backup_folder()
        if not os.path.isdir(folder):
            QMessageBox.information(self, "尚無備份",
                                    f"目前還沒有備份資料夾：\n{folder}")
            return
        self._open_path(folder)

    def open_db_folder(self):
        folder = os.path.dirname(os.path.abspath(self.context.db_path))
        if not os.path.isdir(folder):
            QMessageBox.information(self, "資料夾不存在",
                                    f"資料庫資料夾尚未建立：\n{folder}")
            return
        self._open_path(folder)

    def _open_path(self, folder: str):
        try:
            os.startfile(folder)                           # noqa
        except (OSError, AttributeError) as exc:
            QMessageBox.warning(self, "無法開啟資料夾", str(exc))

    # ------------------------------------------------------------------ #
    # 雲端更新（v1.15.0）
    # ------------------------------------------------------------------ #
    def check_for_updates(self):
        """檢查 GitHub Releases 最新版本；有新版時提供一鍵下載並重啟更新。"""
        import sys
        from pathlib import Path
        from PySide6.QtCore import QUrl
        from PySide6.QtGui import QDesktopServices
        from PySide6.QtWidgets import QApplication, QProgressDialog
        from src.services.updater_service import (
            UpdateCancelled,
            UpdateError,
            check_latest_release,
            download_update_to_staging,
            launch_replace_and_restart,
        )

        self.check_update_btn.setEnabled(False)
        self.check_update_btn.setText("檢查中...")
        QApplication.processEvents()
        try:
            info = check_latest_release()
        except UpdateError as exc:
            QMessageBox.warning(self, "檢查更新失敗", str(exc))
            return
        finally:
            self.check_update_btn.setEnabled(True)
            self.check_update_btn.setText("檢查雲端更新")

        if info.message:
            QMessageBox.information(self, "檢查雲端更新", info.message)
            return

        if not info.has_update:
            QMessageBox.information(
                self,
                "已是最新版本",
                f"目前版本 v{info.current_version} 已經是最新版本（雲端最新：v{info.latest_version}）。",
            )
            return

        notes_preview = (info.notes[:400] + "…") if len(info.notes) > 400 else info.notes
        detail = [
            f"發現新版本：v{info.latest_version}（目前：v{info.current_version}）",
            "",
        ]
        if notes_preview:
            detail += ["更新內容：", notes_preview, ""]
        is_frozen = bool(getattr(sys, "frozen", False))
        if is_frozen and info.download_url:
            detail.append("按下「立即下載並更新」將自動下載新版執行檔並重新啟動（不會動到您的資料庫與設定）。")
        else:
            detail.append("目前非打包版執行檔（或 Release 未附可攜壓縮檔），可開啟網頁手動下載。")

        box = QMessageBox(self)
        box.setWindowTitle("發現新版本")
        box.setIcon(QMessageBox.Information)
        box.setText("\n".join(detail))
        btn_update = (
            box.addButton("立即下載並更新", QMessageBox.AcceptRole)
            if (is_frozen and info.download_url) else None
        )
        btn_web = box.addButton("開啟下載頁面", QMessageBox.ActionRole)
        box.addButton("稍後", QMessageBox.RejectRole)
        box.exec()

        clicked = box.clickedButton()
        if clicked is btn_web:
            QDesktopServices.openUrl(QUrl(info.release_url))
            return
        if btn_update is None or clicked is not btn_update:
            return

        win = self.window()
        if hasattr(win, "confirm_discard_unsaved") and not win.confirm_discard_unsaved():
            return

        progress = QProgressDialog(
            f"正在下載 v{info.latest_version}...", "取消", 0, 100, self)
        progress.setWindowTitle("下載更新中")
        progress.setWindowModality(Qt.WindowModal)
        progress.setMinimumDuration(0)
        progress.setValue(0)

        def _on_progress(downloaded: int, total: int) -> bool:
            if total > 0:
                progress.setValue(min(99, int(downloaded * 100 / total)))
            else:
                progress.setRange(0, 0)
            QApplication.processEvents()
            return not progress.wasCanceled()

        current_exe = Path(sys.executable).resolve()
        try:
            staging = download_update_to_staging(
                info.download_url,
                current_exe,
                asset_name=info.asset_name,
                on_progress=_on_progress,
            )
            progress.setValue(100)
        except UpdateCancelled:
            QMessageBox.information(self, "已取消", "已取消下載更新。")
            return
        except UpdateError as exc:
            QMessageBox.warning(self, "下載更新失敗", str(exc))
            return
        finally:
            progress.close()

        try:
            launch_replace_and_restart(current_exe, staging)
        except OSError as exc:
            QMessageBox.warning(self, "啟動更新失敗", f"無法啟動自動更新腳本：{exc}")
            return

        if hasattr(win, "_quit_confirmed"):
            win._quit_confirmed = True
        QApplication.instance().quit()

    # ------------------------------------------------------------------ #
    def reload_all(self):
        self.context.reload()
        w = self.window()
        if hasattr(w, "refresh_all_pages"):
            w.refresh_all_pages()
        else:
            self.refresh_data()
