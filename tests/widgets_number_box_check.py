"""驗證新 NumberBox 元件：可輸入、上下按鈕、空值顯示未填。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from PySide6.QtCore import Qt                              # noqa: E402
from PySide6.QtTest import QTest                           # noqa: E402
from PySide6.QtWidgets import QApplication, QVBoxLayout, QWidget  # noqa: E402

from src.ui.theme import apply_theme                       # noqa: E402
from src.ui.widgets import NumberBox                       # noqa: E402


def main() -> int:
    app = QApplication.instance() or QApplication([])
    apply_theme(app, dark=False)

    w = QWidget(); w.resize(400, 160); lay = QVBoxLayout(w)
    nb = NumberBox(99_999_999); lay.addWidget(nb)
    small = NumberBox(999_999); lay.addWidget(small)
    w.show(); QTest.qWait(300)

    ok = True

    def check(label, cond, detail=""):
        nonlocal ok
        ok &= bool(cond)
        print(f"  [{'OK ' if cond else 'BAD'}] {label}  {detail}")

    print("=== 基本輸入 ===")
    nb.setValue(0)
    nb.lineEdit().setFocus()
    QTest.qWait(50)
    QTest.keyClicks(nb.lineEdit(), "12345")
    check("游標在欄位輸入 12345", nb.value() == 12345, f"→ {nb.text()!r}")

    print()
    print("=== 非全選狀態下輸入(原故障情境) ===")
    nb.setValue(0)
    nb.lineEdit().setSelection(0, 0)
    nb.lineEdit().setFocus()
    QTest.qWait(50)
    QTest.keyClicks(nb.lineEdit(), "678")
    check("游標在開頭輸入 678", nb.value() == 678, f"→ {nb.text()!r}")

    print()
    print("=== 滑鼠點擊後輸入(真實情境) ===")
    nb.setValue(0)
    QTest.qWait(20)
    QTest.mouseClick(nb.lineEdit(), Qt.LeftButton, Qt.NoModifier,
                     nb.lineEdit().rect().center())
    QTest.qWait(50)
    QTest.keyClicks(nb.lineEdit(), "999")
    check("滑鼠點擊後輸入 999", nb.value() == 999, f"→ {nb.text()!r}")

    print()
    print("=== Tab 進入時自動全選(方便直接覆蓋) ===")
    nb.setValue(12345)
    w.setFocus()
    QTest.qWait(30)
    nb.setFocus(Qt.TabFocusReason)
    QTest.qWait(50)
    QTest.keyClicks(nb.lineEdit(), "8")
    check("Tab 聚焦後打 8 覆蓋舊值", nb.value() == 8, f"→ {nb.text()!r}")

    print()
    print("=== 手動全選後輸入(一般操作) ===")
    nb.setValue(12345)
    nb.lineEdit().setFocus()
    nb.lineEdit().selectAll()
    QTest.qWait(30)
    QTest.keyClicks(nb.lineEdit(), "77")
    check("全選後輸入 77", nb.value() == 77, f"→ {nb.text()!r}")

    print()
    print("=== 空值顯示未填 placeholder ===")
    nb.setValue(0)
    QTest.qWait(30)
    check("value() == 0", nb.value() == 0)
    check("text() 為空", nb.text() == "", f"→ {nb.text()!r}")
    check("placeholder = 未填", nb.lineEdit().placeholderText() == "未填",
          f"→ {nb.lineEdit().placeholderText()!r}")

    print()
    print("=== 上下按鈕(真實滑鼠點擊) ===")
    nb.setValue(100)
    QTest.mouseClick(nb._up, Qt.LeftButton)
    QTest.qWait(30)
    check("點上按鈕 100→101", nb.value() == 101, f"→ {nb.value()}")
    QTest.mouseClick(nb._down, Qt.LeftButton)
    QTest.qWait(30)
    check("點下按鈕 101→100", nb.value() == 100, f"→ {nb.value()}")
    nb.setValue(0)
    QTest.mouseClick(nb._down, Qt.LeftButton)
    QTest.qWait(30)
    check("0 時按下不為負", nb.value() == 0, f"→ {nb.value()}")

    print()
    print("=== 長按連發 ===")
    nb.setValue(0)
    QTest.mousePress(nb._up, Qt.LeftButton)
    QTest.qWait(700)
    QTest.mouseRelease(nb._up, Qt.LeftButton)
    QTest.qWait(50)
    check("長按 0.7s 有累加", nb.value() > 1, f"→ {nb.value()}")

    print()
    print("=== 鍵盤上下鍵 ===")
    nb.setValue(50)
    nb.setFocus()
    nb.lineEdit().setFocus()
    QTest.keyClick(nb.lineEdit(), Qt.Key_Up)
    QTest.qWait(30)
    check("上方向鍵 50→51", nb.value() == 51, f"→ {nb.value()}")

    print()
    print("=== 最大值限制 ===")
    small.setFocus()
    QTest.keyClicks(small, "9999999")
    QTest.qWait(50)
    check("箱數上限 999999", small.value() <= 999_999, f"→ {small.value()}")

    print()
    print("=== 非數字被擋掉 ===")
    nb.setValue(0)
    nb.setFocus()
    QTest.keyClicks(nb, "abc")
    check("輸入 abc 無效", nb.value() == 0, f"→ {nb.text()!r}")

    w.close()
    print()
    print("NumberBox 檢查:", "全部通過" if ok else "有問題")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
