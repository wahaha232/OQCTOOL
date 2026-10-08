"""
日期輸入框（共用元件）
====================
修正「年份會無故跳到下一年」問題（實際案例：2026 → 2027）。

原因（已實測重現）
------------------
`QDateEdit` 的年／月／日各欄位是**獨立可捲動**的，所以會出現
「月、日都對，只有年份 +1」的錯誤，使用者當下看到的是合理日期，
存進 Excel 之後才發現首頁統計不到：

1. **滑鼠滾輪**：游標停在年份欄位上滾一格 → 年 +1。
   實測 `QDateEdit` 送一個滾輪事件：`2026/09/23` → **`2027/09/23`**，
   與實際災情的錯誤值完全一致。
2. **PageUp / PageDown**：誤按一下就會大幅跳年
   （實測 `2026/09/23` → `2036/09/23`）。

對策
----
包裝 `QDateEdit`，在事件層直接攔掉上述兩種來源，並預設套用
``helpers.plausible_date_window()`` 的合理年份範圍作為第二道防線。
對外介面與 `QDateEdit` 完全相容（``date()`` / ``setDate()`` /
``setDateRange()`` 等），呼叫端不需改寫。
"""
from __future__ import annotations

from PySide6.QtCore import QDate, Qt
from PySide6.QtWidgets import QDateEdit

from src.utils import helpers


class SafeDateEdit(QDateEdit):
    """不會因滾輪／PageUp／輸入溢位而誤改年份的 QDateEdit。

    - 滾輪事件直接忽略（避免靜默改值；需要改值請用日曆或鍵盤明打）。
    - PageUp / PageDown 忽略，避免整欄進位。
    - 預設套用 ``helpers.plausible_date_window()`` 的合理區間，
      杜絕 2026 → 2027 這類年份多打一位的值被寫入。
    """

    def __init__(self, parent=None, plausible_range: bool = True):
        super().__init__(parent)
        self.setCalendarPopup(True)
        self.setDisplayFormat("yyyy/MM/dd")
        # 不讓滾輪搶走焦點/改值；改值一律走日曆或鍵盤輸入
        self.setFocusPolicy(Qt.StrongFocus)
        if plausible_range:
            self.apply_plausible_range()

    # ------------------------------------------------------------------ #
    def apply_plausible_range(self, today: "date | None" = None):
        """套用「合理日期」區間作為可選範圍。"""
        earliest, latest = helpers.plausible_date_window(today)
        super().setDateRange(QDate(earliest.year, earliest.month, earliest.day),
                             QDate(latest.year, latest.month, latest.day))

    def setDateRange(self, minimum: QDate, maximum: QDate):   # noqa: N802
        super().setDateRange(minimum, maximum)

    # ---- 顯示既有(可能異常)的日期 ------------------------------------ #
    def show_date_faithfully(self, value):
        """忠實顯示指定日期，即使超出合理範圍也不夾住。

        用於「編輯既有資料」：若該列年份已被登打錯誤(例 2027)，必須讓
        使用者看到實際值，否則會被夾到上限而誤以為資料沒問題。

        注意：Qt 的 ``QDateEdit.setDate`` 不是 virtual，Python 端覆寫攔截
        不到，因此另立這個明確的方法「先放寬範圍再設定」。
        ``value`` 可為 date / datetime / OQCRecord。
        """
        d = helpers.record_date(value)
        if d is None:
            return
        target = QDate(d.year, d.month, d.day)
        lo, hi = self.minimumDate(), self.maximumDate()
        if target < lo:
            super().setMinimumDate(target)
        elif target > hi:
            super().setMaximumDate(target)
        super().setDate(target)

    # ---- 攔掉兩條會誤改年份的路徑 ------------------------------------ #
    def wheelEvent(self, event):
        """忽略滾輪，避免登打時游標停在欄位上滾一格就讓年份 +1。"""
        event.ignore()

    def keyPressEvent(self, event):
        """忽略 PageUp / PageDown，避免整欄(年)進位。"""
        if event.key() in (Qt.Key_PageUp, Qt.Key_PageDown):
            event.ignore()
            return
        super().keyPressEvent(event)
