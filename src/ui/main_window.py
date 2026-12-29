"""
主視窗
======
左側導航欄 + QStackedWidget 5 個頁面(提示詞 §47 menu 對應)：
首頁 / 快速登打 / 紀錄管理 / 統計分析 / 設定
統一 reload 資料庫後呼叫各頁 refresh_data。
"""
from __future__ import annotations

from datetime import date

from PySide6.QtCore import QEvent, Qt, QTimer
from PySide6.QtGui import QAction, QIcon
from PySide6.QtWidgets import (QApplication, QFrame, QLabel, QHBoxLayout,
                               QMainWindow, QMenu, QPushButton,
                               QStackedWidget, QSystemTrayIcon, QVBoxLayout,
                               QWidget)

from src.ui import icons
from src.ui.app_context import AppContext
from src.ui.theme import apply_theme
from src.ui.app_state import PAGES
from src.utils.logger import get_logger
from src.version import version_text, version_with_date, window_title

log = get_logger("main")

# P2-1：側欄寬度(縮短為 184px，讓內容區更寬；仍足夠容納「快速登打」等文字)
SIDEBAR_WIDTH = 184
# P2-4：預設視窗尺寸與最小尺寸，避免小視窗把卡片/表格壓壞
DEFAULT_SIZE = (1120, 720)
MIN_SIZE = (900, 600)

# 2026/10：全域跨日守門員。首頁與快速登打頁各自有換日邏輯，但「程式開著
# 過夜、隔天早上直接點『統計分析』或『紀錄管理』」時，這些頁面並不會自己
# 察覺換日。由主視窗統一每 60 秒檢查一次系統日期，一發現跨日就廣播給各頁
# （呼叫其 refresh_data），確保任一頁都看到新的一天。
DAY_GUARD_MS = 60 * 1000


class MainWindow(QMainWindow):
    def __init__(self, context: AppContext, parent=None):
        super().__init__(parent)
        self.context = context
        # 標題列帶版號：使用者截圖回報問題時可直接判斷版本(2026/10)。
        self.setWindowTitle(window_title())
        self.resize(*DEFAULT_SIZE)
        self.setMinimumSize(*MIN_SIZE)      # P2-4：避免視窗過小造成內容擠壓

        # 載入各頁
        from src.ui.home_page import HomePage
        from src.ui.entry_page import EntryPage
        from src.ui.records_page import RecordsPage
        from src.ui.statistics_page import StatisticsPage
        from src.ui.settings_page import SettingsPage

        self.home = HomePage(context)
        self.entry = EntryPage(context)
        self.records = RecordsPage(context)
        self.stats = StatisticsPage(context)
        self.settings_page = SettingsPage(context, on_theme_changed=self.set_dark)
        self.pages = [self.home, self.entry, self.records, self.stats,
                      self.settings_page]

        central = QWidget()
        outer = QHBoxLayout(central)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # --- 左側導航(P2-1：寬度/間距/active state/icon-label 精修) ---
        sidebar = QFrame()
        sidebar.setObjectName("Sidebar")
        sidebar.setFixedWidth(SIDEBAR_WIDTH)
        sb = QVBoxLayout(sidebar)
        sb.setContentsMargins(10, 16, 10, 16)
        sb.setSpacing(2)

        # 品牌列：程式圖示(Fluent 清單勾選圖示＋主色底) + 名稱
        logo = QLabel()
        logo.setObjectName("BrandLogo")
        logo.setAlignment(Qt.AlignCenter)
        logo.setPixmap(icons.app_icon().pixmap(40, 40))
        sb.addWidget(logo)
        sb.addSpacing(4)
        brand = QLabel("OQC 登打小幫手")
        brand.setObjectName("Brand")
        brand.setAlignment(Qt.AlignCenter)
        brand.setWordWrap(False)
        sb.addWidget(brand)

        # 側欄版本標籤：讓使用者隨時看得到目前版本(不必點進［設定］)。
        ver_lbl = QLabel(version_text())
        ver_lbl.setObjectName("BrandVersion")
        ver_lbl.setAlignment(Qt.AlignCenter)
        ver_lbl.setToolTip(f"目前版本 {version_with_date()}")
        sb.addWidget(ver_lbl)
        self.version_lbl = ver_lbl
        sb.addSpacing(8)

        self._nav_buttons = []
        for i, (name, icon) in enumerate(PAGES):
            btn = QPushButton(f"  {name}")
            btn.setObjectName("Nav")
            icons.set_icon(btn, icon, role="nav", size=icons.NAV_ICON_SIZE)
            btn.setCheckable(True)
            btn.setCursor(Qt.PointingHandCursor)
            btn.setToolTip(f"切換到「{name}」")
            btn.clicked.connect(lambda _=False, idx=i: self.switch_page(idx))
            sb.addWidget(btn)
            self._nav_buttons.append(btn)
        sb.addStretch(1)

        spacer = QHBoxLayout()
        spacer.setSpacing(6)
        current_theme = self.context.settings.get("theme", "light")
        light_btn = QPushButton("淺色"); dark_btn = QPushButton("深色")
        for b, tip in ((light_btn, "切換為淺色主題"),
                       (dark_btn, "切換為深色主題")):
            b.setObjectName("ThemeBtn")
            b.setCursor(Qt.PointingHandCursor)
            b.setToolTip(tip)
        icons.set_icon(light_btn, "light", role="nav")
        icons.set_icon(dark_btn, "dark", role="nav")
        light_btn.clicked.connect(lambda: self.set_dark("light"))
        dark_btn.clicked.connect(lambda: self.set_dark("dark"))
        spacer.addWidget(light_btn); spacer.addWidget(dark_btn)
        sb.addLayout(spacer)
        # 目前主題以按鈕標示(避免使用者在深色時找不到狀態)
        self._theme_buttons = {"light": light_btn, "dark": dark_btn}
        self._mark_active_theme(current_theme)

        # --- Stack ---
        self.stack = QStackedWidget()
        for page in self.pages:
            self.stack.addWidget(page)

        outer.addWidget(sidebar)
        outer.addWidget(self.stack, 1)
        self.setCentralWidget(central)

        # 狀態列右側固定顯示版號(常駐，不會被 showMessage 蓋掉)。
        # 為什麼放這裡：跨日訊息、錯誤訊息都用 statusBar 顯示，若版號也走
        # showMessage 會互相覆蓋；改用永久 widget 才能兩者並存。
        self._version_status = QLabel(version_text())
        self._version_status.setObjectName("Hint")
        self._version_status.setToolTip(f"目前版本 {version_with_date()}")
        self.statusBar().addPermanentWidget(self._version_status)

        self.switch_page(0)
        self._setup_system_tray()
        self._setup_day_guard()
        self._setup_local_bridge()
        self._apply_win11_titlebar(current_theme == "dark")
        # 舊版報告類型規則只檢查一次(第一次顯示視窗後)，避免啟動時擋住畫面。
        self._legacy_rules_checked = False

    def _apply_win11_titlebar(self, dark: bool) -> None:
        """在 Windows 10/11 上同步原生視窗標題列的深／淺色模式。"""
        import ctypes
        import sys
        if sys.platform != "win32":
            return
        try:
            hwnd = int(self.winId())
            val = ctypes.c_int(1 if dark else 0)
            ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, 20, ctypes.byref(val), ctypes.sizeof(val))
        except Exception:                       # pragma: no cover - 舊系統或 offscreen
            pass

    def showEvent(self, event):                 # noqa: N802 - Qt 命名
        super().showEvent(event)
        if not self._legacy_rules_checked:
            self._legacy_rules_checked = True
            QTimer.singleShot(0, self._check_legacy_keyword_rules)

    def _check_legacy_keyword_rules(self):
        """啟動後檢查 v1.7.2 自動建立的報告類型規則（只詢問一次）。"""
        from src.ui.keyword_manager_dialog import check_legacy_report_rules
        try:
            check_legacy_report_rules(self, self.context.settings)
        except Exception as exc:                # pragma: no cover - 防禦性
            log.warning("舊版關鍵字規則檢查失敗: %s", exc)

    # ------------------------------------------------------------------ #
    # 全域跨日守門員(2026/10)
    # ------------------------------------------------------------------ #
    def _setup_day_guard(self):
        """每 DAY_GUARD_MS 檢查一次系統日期，跨日就通知所有頁面。"""
        self._day_marker = date.today()
        self._day_timer = QTimer(self)
        self._day_timer.setTimerType(Qt.CoarseTimer)
        self._day_timer.setInterval(DAY_GUARD_MS)
        self._day_timer.timeout.connect(self.check_day_rollover)
        self._day_timer.start()

    def check_day_rollover(self) -> bool:
        """跨日時刷新所有頁面；回傳是否真的發生跨日。

        為什麼不只在首頁檢查：
        使用者常見情境是「下班不關機，隔天早上直接切到統計分析」。統計分析
        與紀錄管理頁讀的是 `context.current_records`（開機時載入的舊資料），
        若不正重新載入，畫面上會是前一天的結果而不自知。

        注意：這裡**只重新載入資料**，不強制把首頁的查詢區間搬到今天。
        首頁的 `_check_day_rollover()` 會依「使用者原本是否停在舊的今天」
        自行決定是否換日（手動查歷史日期時不該被硬拉走），兩者互不衝突。
        """
        today = date.today()
        if today == self._day_marker:
            return False
        self._day_marker = today
        self.context.reload()                  # 重新讀取資料庫(內部已吞例外)
        # 停在首頁或登打頁過夜時不會觸發 showEvent，由跨日守門員一併通知換日
        # （各自會判斷使用者是否原本停在舊的今天，手動查歷史日期時不會被拉走）。
        if hasattr(self, "home") and hasattr(self.home, "_check_day_rollover"):
            self.home._check_day_rollover()
        if hasattr(self, "entry") and hasattr(self.entry, "_check_day_rollover"):
            self.entry._check_day_rollover()
        self.refresh_all_pages()
        self.statusBar().showMessage(
            f"已跨日，資料自動重新載入（{today.strftime('%Y/%m/%d')}）", 6000)
        return True

    # ------------------------------------------------------------------ #
    # 系統匣(縮至工具列圖示)
    # ------------------------------------------------------------------ #
    def _setup_system_tray(self):
        self._tray_shown_once = False
        self._was_maximized = False      # 縮到系統匣前的最大化狀態
        self._tray_was_maximized = False  # 非最小化狀態下的最大化追蹤
        icon = self._build_tray_icon()
        self.setWindowIcon(icon)
        tray = QSystemTrayIcon(icon, self)
        tray.setToolTip("OQC 紀錄表登打小幫手")

        menu = QMenu(self)
        act_open = QAction("開啟主視窗", self)
        act_open.triggered.connect(self._restore_from_tray)
        act_quit = QAction("離開", self)
        act_quit.triggered.connect(self.request_quit)
        menu.addAction(act_open)
        menu.addSeparator()
        menu.addAction(act_quit)
        tray.setContextMenu(menu)

        tray.activated.connect(self._on_tray_activated)
        tray.show()
        self._tray = tray

    @staticmethod
    def _build_tray_icon() -> QIcon:
        """視窗與系統匣圖示：和 exe 檔案圖示(assets/app.ico)同一個畫法。

        主色圓角方塊＋白色 Fluent「清單勾選」圖示(MIT，見 THIRD_PARTY_NOTICES.md)。
        """
        return icons.app_icon()

    def _on_tray_activated(self, reason):
        if reason in (QSystemTrayIcon.Trigger, QSystemTrayIcon.DoubleClick):
            self._restore_from_tray()

    def _restore_from_tray(self):
        """由工具列(系統匣)圖示還原：依關閉前的狀態回復。

        修正：先前固定用 showNormal()，從工具列圖示點開會變回小視窗；
        現在若先前是最大化(或全螢幕)則還原成最大化，維持放大檢視。
        """
        if getattr(self, "_was_maximized", False):
            self.showMaximized()
        else:
            self.showNormal()
        self.raise_()
        self.activateWindow()

    # ------------------------------------------------------------------ #
    # 關閉前提醒(v1.12.0)：快速登打有未存內容時先確認，避免直接消失
    # ------------------------------------------------------------------ #
    def confirm_discard_unsaved(self) -> bool:
        """沒有未存內容、或使用者選擇放棄 → True；選擇返回 → False(並切到登打頁)。"""
        entry = getattr(self, "entry", None)
        if entry is None or not entry.has_unsaved_input():
            return True
        if not self.isVisible() or self.isMinimized():
            self._restore_from_tray()
        self.switch_page(self.pages.index(entry))
        from PySide6.QtWidgets import QMessageBox
        box = QMessageBox(QMessageBox.Warning, "還有資料沒存檔",
                          "快速登打還有尚未存檔的內容。\n確定要關閉程式嗎？(未存的內容會消失)",
                          parent=self)
        back = box.addButton("返回登打", QMessageBox.RejectRole)
        box.addButton("放棄並關閉", QMessageBox.DestructiveRole)
        box.setDefaultButton(back)
        box.exec()
        return box.clickedButton() is not back

    def request_quit(self):
        """系統匣「離開」：與按視窗關閉相同，先檢查未存內容。"""
        if self.confirm_discard_unsaved():
            self._quit_confirmed = True
            QApplication.instance().quit()

    def _setup_local_bridge(self):
        """啟動本機 127.0.0.1 橋接端點，支援雙向串接 WMS 條碼擴充功能。"""
        from src.services.local_bridge import LocalBridgeServer
        self._held_prefills: list[dict] = []
        self._prefill_prompting = False
        self._local_bridge = LocalBridgeServer(
            on_prefill=self.apply_external_prefill,
            on_scan_picked=self.entry.mark_wms_scan_picked,
            parent=self,
        )
        self.entry.wms_scan_requested.connect(self._on_wms_scan_requested)
        self._local_bridge.start()

    def _on_wms_scan_requested(self, barcode: str) -> None:
        self._local_bridge.queue_scan(barcode)
        self.statusBar().showMessage(f"已送出 WMS 條碼查詢：{barcode}", 4000)

    def apply_external_prefill(self, payload: dict) -> None:
        """接收外部推送的資料；快速登打有未存內容時先詢問，不直接覆蓋。"""
        if not payload.get("error") and (
                self._prefill_prompting or self.entry.has_unsaved_input()):
            self._held_prefills.append(payload)
            if not self._prefill_prompting:
                self._prefill_prompting = True
                # 延後詢問：先讓橋接端點回應 Chrome，避免對話框卡住連線而逾時
                QTimer.singleShot(0, self._process_held_prefills)
            return
        self._apply_prefill_now(payload)

    def _process_held_prefills(self) -> None:
        try:
            while self._held_prefills:
                payload = self._held_prefills.pop(0)
                doc_number = str(payload.get("doc_number") or "")
                if self.entry.has_unsaved_input():
                    self.entry.hold_wms_prefill(f"WMS 結果待確認：{doc_number}")
                    QApplication.alert(self, 0)
                    if not self._confirm_prefill_overwrite(doc_number):
                        self.entry.hold_wms_prefill(f"未帶入 {doc_number}（已保留目前內容）")
                        continue
                self._apply_prefill_now(payload)
        finally:
            self._prefill_prompting = False

    def _confirm_prefill_overwrite(self, doc_number: str) -> bool:
        from PySide6.QtWidgets import QMessageBox
        box = QMessageBox(QMessageBox.Warning, "還有資料沒存檔",
                          f"快速登打還有尚未存檔的內容。\n要改成 WMS 查到的 {doc_number} 嗎？(未存的內容會消失)",
                          parent=self)
        keep = box.addButton("保留目前內容", QMessageBox.RejectRole)
        replace = box.addButton("放棄並帶入", QMessageBox.DestructiveRole)
        box.setDefaultButton(keep)              # 掃描槍的 Enter 不會誤觸覆蓋
        box.exec()
        return box.clickedButton() is replace

    def _apply_prefill_now(self, payload: dict) -> None:
        """將外部推送的資料帶入快速登打頁，並於狀態列提示（不搶焦點）。"""
        doc_number = str(payload.get("doc_number") or "").strip()
        customer = str(payload.get("customer") or "").strip()
        error = str(payload.get("error") or "").strip()
        quantity = int(payload.get("quantity") or 0)
        boxes = int(payload.get("boxes") or 0)
        self.switch_page(self.pages.index(self.entry))
        self.entry.apply_prefill(
            doc_number=doc_number,
            customer=customer,
            quantity=quantity,
            boxes=boxes,
            error=error,
        )
        if error:
            self.statusBar().showMessage(f"WMS 查詢提示：{error}", 8000)
        else:
            parts = [p for p in (
                doc_number,
                f"客戶 {customer}" if customer else "",
                f"數量 {quantity:,}" if quantity else "",
                f"箱數 {boxes}" if boxes else "",
            ) if p]
            self.statusBar().showMessage(
                f"已從 WMS 帶入：{' / '.join(parts)}", 8000)
        QApplication.alert(self, 0)

    def closeEvent(self, event):                      # noqa: N802
        confirmed = getattr(self, "_quit_confirmed", False)
        self._quit_confirmed = False            # 用過即重置，避免殘留到下一次關閉
        if confirmed or self.confirm_discard_unsaved():
            if hasattr(self, "_local_bridge"):
                self._local_bridge.stop()
            if hasattr(self, "_day_timer"):
                self._day_timer.stop()
            tray = getattr(self, "_tray", None)
            if tray is not None:
                tray.hide()
            event.accept()
        else:
            event.ignore()

    def changeEvent(self, event):
        # 縮小到系統匣：最小化時把視窗隱藏，改由工具列圖示雙擊還原
        if event.type() == QEvent.WindowStateChange and self.isMinimized():
            # 先記住「最小化之前」是否為最大化，還原時才不會縮成小視窗
            self._was_maximized = bool(self._tray_was_maximized)
            super().changeEvent(event)
            tray_ok = getattr(self, "_tray", None) and \
                self._tray.isSystemTrayAvailable()
            if tray_ok:
                if not self._tray_shown_once:
                    self._tray.showMessage(
                        "OQC 登打小幫手", "已縮至系統匣，雙擊圖示即可還原。",
                        QSystemTrayIcon.Information, 2500)
                    self._tray_shown_once = True
                self.hide()
            return
        if event.type() == QEvent.WindowStateChange:
            # 未最小化時，持續追蹤最大化狀態，供還原判斷
            self._tray_was_maximized = self.isMaximized()
        super().changeEvent(event)

    # ------------------------------------------------------------------ #
    def switch_page(self, idx: int):
        self.stack.setCurrentIndex(idx)
        for i, btn in enumerate(self._nav_buttons):
            btn.setChecked(i == idx)

    def set_dark(self, theme: str):
        theme = theme if theme in ("light", "dark") else "light"
        if not self.context.set_theme(theme):
            from PySide6.QtWidgets import QMessageBox
            from src.ui.settings_page import SAVE_FAILED_TEXT
            QMessageBox.warning(self, "設定未儲存", SAVE_FAILED_TEXT)
            return
        apply_theme(QApplication.instance(), theme == "dark")
        self._apply_win11_titlebar(theme == "dark")
        self._mark_active_theme(theme)
        self.refresh_all_pages()

    def _mark_active_theme(self, theme: str):
        """以按鈕 enabled 狀態標示目前主題(P2-3：深色模式辨識度)。"""
        for key, btn in getattr(self, "_theme_buttons", {}).items():
            active = (key == theme)
            btn.setEnabled(not active)
            btn.setToolTip(("目前主題" if active
                            else "切換為" + ("淺色" if key == "light" else "深色")
                            + "主題"))


    def refresh_all_pages(self):
        # 重新讀取即刷新所有頁面；單一頁面失敗不得讓整個刷新中斷或崩潰，
        # 但也不能靜默吞掉：至少留下錯誤紀錄，方便事後追查。
        # 各頁 refresh_data 皆只反映 context.current_records(current cache)；
        # 呼叫端已先 context.reload()，故這裡不再重讀資料庫。
        for page in self.pages:
            try:
                page.refresh_data()
            except Exception as exc:
                log.error("頁面刷新失敗 (%s): %s", type(page).__name__, exc,
                          exc_info=True)

    def refresh_data_pages(self):
        """只刷新「資料頁」(首頁/快速登打/紀錄管理/統計)，**排除設定頁**。

        寫入後的輕量刷新用：設定頁的 refresh_data 會另外查詢資料庫狀態，
        不需要因為每筆存檔就多查一次。
        """
        from src.ui.settings_page import SettingsPage
        for page in self.pages:
            if isinstance(page, SettingsPage):
                continue
            try:
                page.refresh_data()
            except Exception as exc:
                log.error("頁面刷新失敗 (%s): %s", type(page).__name__, exc,
                          exc_info=True)

    # ------------------------------------------------------------------ #
    # 首次啟動引導(2026/11 DB 遷移)
    # ------------------------------------------------------------------ #
    def offer_first_run_setup(self) -> str:
        """資料庫不存在或是空的 → 說明並引導匯入；回傳使用者的選擇。

        "import"：開啟匯入對話框；"create"：建立空白資料庫；"later"：稍後再說
        (程式照常開啟，各頁顯示「尚無資料」)；"none"：不需要引導。
        """
        from PySide6.QtWidgets import QMessageBox
        ctx = self.context
        if not ctx.needs_import():
            return "none"
        if ctx.has_database():
            return "none"          # 已有(空白)資料庫：使用者刻意從空白開始
        box = QMessageBox(self)
        box.setWindowTitle("歡迎使用新版")
        lines = ["新版改用內建資料庫保存紀錄，不再直接寫入 Excel。",
                 "", f"資料庫位置：{ctx.db_path}", ""]
        if ctx.excel_path:
            lines += ["偵測到舊版使用的 Excel：", ctx.excel_path, "",
                      "建議先「從 Excel 匯入」：會先備份 Excel、匯入後逐筆核對，"
                      "一致才啟用；Excel 本身不會被修改。"]
        else:
            lines += ["若有舊的 OQC 紀錄表 Excel，請按「從 Excel 匯入」；"
                      "沒有舊資料可直接「建立空白資料庫」。"]
        lines += ["", "選「稍後再說」也能先看看畫面，之後可在［設定］匯入。"]
        box.setText("\n".join(lines))
        btn_import = box.addButton("從 Excel 匯入", QMessageBox.AcceptRole)
        btn_create = None
        if not ctx.excel_path:
            btn_create = box.addButton("建立空白資料庫", QMessageBox.ActionRole)
        box.addButton("稍後再說", QMessageBox.RejectRole)
        box.exec()
        clicked = box.clickedButton()
        if clicked is btn_import:
            self.switch_page(self.pages.index(self.settings_page))
            self.settings_page.open_import_dialog()
            return "import"
        if btn_create is not None and clicked is btn_create:
            self.switch_page(self.pages.index(self.settings_page))
            self.settings_page.create_empty_database(confirm=False)
            return "create"
        self.statusBar().showMessage(ctx.last_error or "", 8000)
        return "later"

    def show_error_if_any(self):
        if self.context.last_error:
            self.statusBar().showMessage(self.context.last_error, 6000)
