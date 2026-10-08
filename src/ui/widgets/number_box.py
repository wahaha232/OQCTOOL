"""
數量／箱數輸入框（共用元件）
============================
修正「輸入框打不進數字 / 上下按鈕無效」問題。

原因
----
原本使用 `QSpinBox` + `setSpecialValueText("未填")`。值為 0 時欄位顯示的
「未填」不是數字，QSpinBox 內建的驗證器會判定整段文字無效
（`validate("未填1", 2) == Invalid`），因此當游標停在文字中間
（例如用滑鼠點進欄位）再按數字鍵時，Qt 會**丟棄整段輸入**。

對策
----
改用 `QLineEdit` + 正規表示式驗證器（只允許 0-9 與千分位逗號），
空值時顯示 placeholder「未填」，不再有「顯示文字非數字」的衝突；
上下按鈕以右側 QToolButton 實作，並支援長按連發與鍵盤上下鍵。
"""
from __future__ import annotations

from PySide6.QtCore import QRegularExpression, Qt
from PySide6.QtGui import QRegularExpressionValidator
from PySide6.QtWidgets import QHBoxLayout, QLineEdit, QToolButton, QWidget

from src.utils import helpers

UNFILLED_TEXT = "未填"          # 空值提示文字


class NumberBox(QWidget):
    """整數輸入框：可打字輸入、有上下按鈕、空值顯示「未填」。

    對外介面刻意與 QSpinBox 相容(``value()`` / ``setValue()`` / ``text()``
    / ``clear()``)，讓既有呼叫端不必大改。
    """

    def __init__(self, maximum: int = 99_999_999, parent=None):
        super().__init__(parent)
        self._max = int(maximum)
        # 讓 Tab 鍵與滑鼠點擊都直接落在內部輸入框（容器本身不需焦點）
        self.setFocusPolicy(Qt.NoFocus)
        self.setAttribute(Qt.WA_StyledBackground, False)

        self._edit = QLineEdit(self)
        self._edit.setObjectName("NumberEdit")
        self._edit.setValidator(QRegularExpressionValidator(
            QRegularExpression(r"^[0-9]{0,12}$"), self._edit))
        self._edit.setPlaceholderText(UNFILLED_TEXT)
        self._edit.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self._edit.setToolTip("可直接輸入數字；留空表示未填。")
        self._edit.textChanged.connect(self._on_text_changed)

        self._up = self._make_button(Qt.UpArrow)
        self._down = self._make_button(Qt.DownArrow)
        self._up.clicked.connect(lambda: self._step(+1))
        self._down.clicked.connect(lambda: self._step(-1))

        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        lay.addWidget(self._edit, 1)
        lay.addWidget(self._up)
        lay.addWidget(self._down)
        self.setFixedHeight(self._edit.sizeHint().height())
        self.setMinimumWidth(150)            # 避免過窄導致數字看不清楚

    # ------------------------------------------------------------------ #
    @staticmethod
    def _make_button(arrow) -> QToolButton:
        btn = QToolButton()
        btn.setObjectName("SpinButton")
        btn.setArrowType(arrow)
        btn.setAutoRepeat(True)              # 長按連發
        btn.setAutoRepeatDelay(400)
        btn.setAutoRepeatInterval(60)
        btn.setFixedWidth(20)
        btn.setFocusPolicy(Qt.NoFocus)       # 不搶輸入焦點
        return btn

    # ---- QSpinBox 相容介面 -------------------------------------------- #
    def value(self) -> int:
        return helpers.to_int_number(self._edit.text(), 0)

    def setValue(self, value: int):
        v = max(0, min(int(value or 0), self._max))
        self._edit.setText("" if v == 0 else str(v))

    def text(self) -> str:
        return self._edit.text()

    def clear(self):
        self._edit.clear()

    def setMaximum(self, maximum: int):
        self._max = int(maximum)

    def maximum(self) -> int:
        return self._max

    def setToolTip(self, text: str):         # noqa: N802 (Qt 命名)
        super().setToolTip(text)
        self._edit.setToolTip(text)

    def lineEdit(self) -> QLineEdit:          # 方便測試/相容
        return self._edit

    def setFocus(self, reason=Qt.TabFocusReason):     # noqa: N802 (Qt 命名)
        """把焦點交給內部的輸入框，避免只聚焦到外層容器而打不進字。"""
        super().setFocus(reason)
        self._edit.setFocus(reason)

    # ---- 內部 --------------------------------------------------------- #
    def _step(self, delta: int):
        new = max(0, min(self.value() + delta, self._max))
        self.setValue(new)

    def _on_text_changed(self, text: str):
        """輸入超過上限時即時截為上限值(避免存檔時數值爆掉)。"""
        digits = text.replace(",", "")
        if digits and int(digits) > self._max:
            self.setValue(self._max)

    def focusInEvent(self, event):
        super().focusInEvent(event)
        self._edit.setFocus()
        self._edit.selectAll()

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Up:
            self._step(+1)
            return
        if event.key() == Qt.Key_Down:
            self._step(-1)
            return
        super().keyPressEvent(event)
