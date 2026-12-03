"""
ImportDialog — Excel 正式匯入對話框(DB 遷移第 3 天)
==================================================
選 Excel → 自動備份 → 匯入到新資料庫 → 逐筆核對 → 顯示結果。
實際流程在 src.services.formal_import.run_formal_import()，本視窗只負責
選檔、在背景執行緒執行、顯示進度與結果。

本視窗**不寫入設定**：核對一致時發出 import_succeeded(資料庫路徑)，
由呼叫端(第 4 天的設定頁)決定是否改用新資料庫。
"""
from __future__ import annotations

import os

from PySide6.QtCore import QObject, QThread, QUrl, Signal, Slot
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (QCheckBox, QDialog, QFileDialog, QFormLayout,
                               QHBoxLayout, QLabel, QLineEdit, QMessageBox,
                               QPlainTextEdit, QProgressBar, QPushButton,
                               QVBoxLayout, QWidget)

from src.ui import icons
from src.services import formal_import as fi
from src.utils.logger import get_logger

log = get_logger("import_dialog")


class _ImportWorker(QObject):
    progress = Signal(int, str)
    finished = Signal(object)        # FormalImportOutcome
    failed = Signal(str)

    def __init__(self, xlsx: str, sheet: str | None, db: str, rebuild: bool):
        super().__init__()
        self._args = (xlsx, sheet, db, rebuild)

    @Slot()
    def run(self) -> None:
        xlsx, sheet, db, rebuild = self._args
        try:
            out = fi.run_formal_import(
                xlsx, sheet, db, rebuild=rebuild,
                progress=lambda p, t: self.progress.emit(int(p), str(t)))
        except Exception as exc:             # 前置條件不符／備份失敗／匯入失敗
            log.error("匯入失敗: %s", exc, exc_info=True)
            self.failed.emit(str(exc))
            return
        self.finished.emit(out)


class ImportDialog(QDialog):
    import_succeeded = Signal(str)       # 核對一致、已啟用的資料庫路徑

    def __init__(self, excel_path: str = "", sheet_name: str = "",
                 db_path: str = "", parent: QWidget | None = None):
        super().__init__(parent)
        self.setWindowTitle("從 Excel 匯入到內建資料庫")
        self.setMinimumWidth(620)
        self.outcome: fi.FormalImportOutcome | None = None
        self.error_text = ""
        self._thread: QThread | None = None
        self._worker: _ImportWorker | None = None
        self._build(excel_path, sheet_name, db_path)

    # ------------------------------------------------------------------ #
    def _build(self, excel_path: str, sheet_name: str, db_path: str) -> None:
        lay = QVBoxLayout(self)
        tip = QLabel("匯入前會先自動備份 Excel；匯入後逐筆核對，"
                     "核對一致才會建立正式資料庫。來源 Excel 不會被修改。")
        tip.setWordWrap(True)
        lay.addWidget(tip)

        form = QFormLayout()
        self.excel_edit = QLineEdit(excel_path)
        self.pick_excel_btn = QPushButton("選擇…")
        icons.set_icon(self.pick_excel_btn, "folder")
        self.pick_excel_btn.clicked.connect(self._pick_excel)
        form.addRow("來源 Excel：", self._row(self.excel_edit, self.pick_excel_btn))
        self.sheet_edit = QLineEdit(sheet_name)
        self.sheet_edit.setPlaceholderText("空白＝第一張工作表")
        form.addRow("工作表：", self.sheet_edit)
        self.db_edit = QLineEdit(db_path)
        self.pick_db_btn = QPushButton("選擇…")
        icons.set_icon(self.pick_db_btn, "folder")
        self.pick_db_btn.clicked.connect(self._pick_db)
        form.addRow("目標資料庫：", self._row(self.db_edit, self.pick_db_btn))
        self.rebuild_chk = QCheckBox(
            "重建（目標資料庫已有資料時，先備份舊資料庫再重新匯入）")
        form.addRow("", self.rebuild_chk)
        lay.addLayout(form)

        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.status_label = QLabel("尚未開始")
        lay.addWidget(self.progress_bar)
        lay.addWidget(self.status_label)

        self.result_box = QPlainTextEdit()
        self.result_box.setReadOnly(True)
        self.result_box.setMinimumHeight(180)
        lay.addWidget(self.result_box)

        btns = QHBoxLayout()
        self.start_btn = QPushButton("開始匯入")
        self.start_btn.setObjectName("Primary")
        icons.set_icon(self.start_btn, "import", role="on_accent")
        self.start_btn.clicked.connect(self.start_import)
        self.report_btn = QPushButton("開啟核對報告")
        icons.set_icon(self.report_btn, "report")
        self.report_btn.setEnabled(False)
        self.report_btn.clicked.connect(self._open_report)
        self.close_btn = QPushButton("關閉")
        icons.set_icon(self.close_btn, "close")
        self.close_btn.clicked.connect(self.reject)
        btns.addWidget(self.start_btn)
        btns.addWidget(self.report_btn)
        btns.addStretch(1)
        btns.addWidget(self.close_btn)
        lay.addLayout(btns)

    @staticmethod
    def _row(edit: QLineEdit, btn: QPushButton) -> QWidget:
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        h.addWidget(edit, 1)
        h.addWidget(btn)
        return w

    def _pick_excel(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, "選擇來源 Excel", self.excel_edit.text(), "Excel 檔 (*.xlsx *.xlsm)")
        if path:
            self.excel_edit.setText(path)

    def _pick_db(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self, "選擇目標資料庫", self.db_edit.text() or "oqc_records.db",
            "資料庫檔 (*.db)", options=QFileDialog.DontConfirmOverwrite)
        if path:
            self.db_edit.setText(path)

    # ------------------------------------------------------------------ #
    def is_running(self) -> bool:
        return self._thread is not None

    def start_import(self) -> bool:
        """開始匯入(背景執行)。輸入不完整時回 False。"""
        if self.is_running():
            return False
        xlsx = self.excel_edit.text().strip()
        db = self.db_edit.text().strip()
        if not xlsx or not db:
            QMessageBox.warning(self, "資料不完整", "請選擇來源 Excel 與目標資料庫。")
            return False
        if self.rebuild_chk.isChecked():
            ans = QMessageBox.question(
                self, "確認重建",
                "若目標資料庫已有資料，將先備份舊資料庫，再以 Excel 內容重新建立。\n確定要繼續嗎？")
            if ans != QMessageBox.Yes:
                return False
        self.outcome, self.error_text = None, ""
        self.result_box.clear()
        self.progress_bar.setValue(0)
        self.report_btn.setEnabled(False)
        self._set_busy(True)

        self._thread = QThread(self)
        self._worker = _ImportWorker(xlsx, self.sheet_edit.text().strip() or None,
                                     db, self.rebuild_chk.isChecked())
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._worker.progress.connect(self._on_progress)
        self._worker.finished.connect(self._on_finished)
        self._worker.failed.connect(self._on_failed)
        self._worker.finished.connect(self._thread.quit)
        self._worker.failed.connect(self._thread.quit)
        self._thread.finished.connect(self._cleanup_thread)
        self._thread.start()
        return True

    def _set_busy(self, busy: bool) -> None:
        for w in (self.start_btn, self.close_btn, self.excel_edit, self.sheet_edit,
                  self.db_edit, self.rebuild_chk, self.pick_excel_btn, self.pick_db_btn):
            w.setEnabled(not busy)

    @Slot(int, str)
    def _on_progress(self, pct: int, text: str) -> None:
        self.progress_bar.setValue(pct)
        self.status_label.setText(text)

    @Slot(object)
    def _on_finished(self, out: fi.FormalImportOutcome) -> None:
        self.outcome = out
        v, r = out.verify_result, out.import_result
        lines = [("✔ " if out.ok else "✘ ") + out.message, ""]
        if r and v:
            lines += [
                f"匯入總筆數：{r.total_rows}（未刪除 {r.active_rows}、已刪除 {r.deleted_rows}）",
                f"有效筆數 Excel／資料庫：{v.excel_active}／{v.db_active}",
                f"已刪除筆數 Excel／資料庫：{v.excel_deleted}／{v.db_deleted}",
                f"數量合計：{'一致' if v.qty_equal else '不一致'}　"
                f"箱數合計：{'一致' if v.box_equal else '不一致'}",
                f"非預期差異：{sum(v.diffs.values())} 處",
                f"異常標記：{len(r.flag_counts)} 種、共 {sum(r.flag_counts.values())} 個"
                "（只標記、不修改資料；明細見報告）",
            ]
        lines.append("")
        if out.excel_backup_path:
            lines.append(f"Excel 備份：{out.excel_backup_path}")
        if out.db_backup_path:
            lines.append(f"舊資料庫備份：{out.db_backup_path}")
        if out.failed_db_path:
            lines.append(f"未啟用的匯入結果：{out.failed_db_path}")
        if out.report_path:
            lines.append(f"核對報告：{out.report_path}")
        if out.report_error:
            lines.append(f"⚠ 核對報告未建立：{out.report_error}"
                         + ("（資料庫已啟用，不影響使用）" if out.ok else ""))
        self.result_box.setPlainText("\n".join(lines))
        self.report_btn.setEnabled(bool(out.report_path))
        if out.ok:
            self.import_succeeded.emit(out.db_path)

    @Slot(str)
    def _on_failed(self, message: str) -> None:
        self.error_text = message
        self.status_label.setText("已中止")
        self.result_box.setPlainText("✘ 匯入未執行或已取消：\n" + message
                                     + "\n\n（目標資料庫與來源 Excel 均未被修改）")

    @Slot()
    def _cleanup_thread(self) -> None:
        if self._worker is not None:
            self._worker.deleteLater()
        if self._thread is not None:
            self._thread.deleteLater()
        self._worker, self._thread = None, None
        self._set_busy(False)

    def _open_report(self) -> None:
        if self.outcome and self.outcome.report_path and os.path.exists(
                self.outcome.report_path):
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.outcome.report_path))

    def reject(self) -> None:
        if self.is_running():                # 匯入進行中不允許關閉
            return
        super().reject()

    def closeEvent(self, event) -> None:      # noqa: N802
        if self.is_running():
            event.ignore()
            return
        super().closeEvent(event)
