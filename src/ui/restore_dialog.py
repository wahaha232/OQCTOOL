"""
RestoreDialog
=============
設定頁「從備份還原…」(v1.12.0)：列出資料庫的備份(最新在前)，選一份還原。

還原前會先把目前的資料庫另存一份「還原前」備份；選錯了可以再從那份還原回來。
"""
from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QAbstractItemView, QDialog, QHBoxLayout, QLabel,
                               QMessageBox, QPushButton, QTableWidget,
                               QTableWidgetItem, QVBoxLayout)

from src.services import db_restore
from src.ui import icons
from src.ui.widgets import autosize, setup_table
from src.utils.logger import get_logger

log = get_logger("restore")

COLUMNS = ["備份時間", "類型", "有效筆數", "已刪除", "大小", "狀態"]


class RestoreDialog(QDialog):
    def __init__(self, db_path: str, parent=None):
        super().__init__(parent)
        self.db_path = db_path
        self.restored = False
        self.before_restore_path = ""
        self.backups: list[db_restore.BackupInfo] = []
        self.setWindowTitle("從備份還原資料庫")
        self.resize(760, 460)
        v = QVBoxLayout(self)
        tip = QLabel("選一份備份還原。還原前會先把目前的資料庫另存一份「還原前」備份，"
                     "選錯了可以再從那份還原回來。\n"
                     "注意：還原後，這份備份之後新增／修改的資料會不見。")
        tip.setWordWrap(True)
        tip.setObjectName("Hint")
        v.addWidget(tip)
        self.table = QTableWidget(0, len(COLUMNS))
        self.table.setHorizontalHeaderLabels(COLUMNS)
        setup_table(self.table, center_columns=(0, 1, 5), right_columns=(2, 3, 4),
                    stretch_last=True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.itemSelectionChanged.connect(self._sync_buttons)
        self.table.cellDoubleClicked.connect(lambda _r, _c: self.restore_selected())
        v.addWidget(self.table, 1)
        row = QHBoxLayout()
        self.summary = QLabel("")
        row.addWidget(self.summary)
        row.addStretch(1)
        self.restore_btn = QPushButton("還原這份備份")
        self.restore_btn.setObjectName("Primary")
        icons.set_icon(self.restore_btn, "refresh", role="on_accent")
        self.restore_btn.clicked.connect(self.restore_selected)
        row.addWidget(self.restore_btn)
        close_btn = QPushButton("關閉")
        icons.set_icon(close_btn, "close")
        close_btn.clicked.connect(self.reject)
        row.addWidget(close_btn)
        v.addLayout(row)
        self.load()

    def load(self) -> None:
        try:
            self.backups = db_restore.list_backups(self.db_path)
        except Exception as exc:
            log.error("列出備份失敗: %s", exc, exc_info=True)
            self.backups = []
            QMessageBox.warning(self, "無法讀取備份清單", f"讀取備份資料夾失敗：{exc}")
        self.table.setRowCount(len(self.backups))
        for i, b in enumerate(self.backups):
            vals = [b.time.strftime("%Y/%m/%d %H:%M:%S") if b.time else "—",
                    b.label,
                    f"{b.active:,}" if b.active is not None else "—",
                    f"{b.deleted:,}" if b.deleted is not None else "—",
                    f"{b.size / 1024:,.0f} KB",
                    "可還原" if b.ok else f"不可用：{b.problem}"]
            for c, text in enumerate(vals):
                item = QTableWidgetItem(text)
                item.setTextAlignment(Qt.AlignCenter if c in (0, 1, 5)
                                      else Qt.AlignRight | Qt.AlignVCenter)
                if c == 0:
                    item.setToolTip(b.path)
                self.table.setItem(i, c, item)
        autosize(self.table)
        usable = sum(1 for b in self.backups if b.ok)
        self.summary.setText(f"共 {len(self.backups)} 份備份，可還原 {usable} 份"
                             if self.backups else "目前沒有任何備份。")
        if self.backups:
            self.table.selectRow(0)
        self._sync_buttons()

    def selected(self) -> db_restore.BackupInfo | None:
        row = self.table.currentRow()
        return self.backups[row] if 0 <= row < len(self.backups) else None

    def _sync_buttons(self) -> None:
        b = self.selected()
        self.restore_btn.setEnabled(bool(b and b.ok))

    def restore_selected(self, confirm: bool = True) -> bool:
        b = self.selected()
        if b is None or not b.ok:
            return False
        if confirm:
            when = b.time.strftime("%Y/%m/%d %H:%M:%S") if b.time else ""
            answer = QMessageBox.question(
                self, "確認還原",
                f"確定要把資料庫還原成這份備份？\n\n備份時間：{when}（{b.label}）\n"
                f"有效筆數：{b.active:,}　已刪除：{b.deleted:,}\n\n"
                "還原前會先另存目前的資料庫，之後仍可再還原回來。",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if answer != QMessageBox.Yes:
                return False
        try:
            self.before_restore_path = db_restore.restore_from_backup(self.db_path, b.path)
        except db_restore.RestoreError as exc:
            QMessageBox.warning(self, "無法還原", str(exc))
            return False
        except Exception as exc:                      # pragma: no cover - 防禦性
            log.error("還原失敗: %s", exc)
            QMessageBox.critical(self, "還原錯誤", f"還原失敗，正式資料庫未被修改：{exc}")
            return False
        self.restored = True
        if confirm:
            QMessageBox.information(
                self, "完成",
                f"✓ 已還原（{b.active:,} 筆有效紀錄）。\n\n還原前的資料庫已另存：\n"
                f"{self.before_restore_path}")
        self.accept()
        return True
