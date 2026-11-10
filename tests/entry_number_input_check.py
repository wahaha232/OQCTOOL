"""在真實 Windows 平台驗證快速登打頁的數量/箱數輸入框修復成果。"""
import os
import sys

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)

from PySide6.QtCore import Qt                              # noqa: E402
from PySide6.QtTest import QTest                           # noqa: E402
from PySide6.QtWidgets import QApplication                 # noqa: E402

from src.ui.app_context import AppContext                  # noqa: E402
from src.ui.main_window import MainWindow                  # noqa: E402
from src.ui.theme import apply_theme                       # noqa: E402
from src.utils.settings_manager import SettingsManager     # noqa: E402


class Check:
    def __init__(self):
        self.ok = 0
        self.bad = 0

    def __call__(self, label, cond, detail=""):
        if cond:
            self.ok += 1
        else:
            self.bad += 1
        print(f"  [{'OK ' if cond else 'BAD'}] {label}  {detail}")
        return cond


def main() -> int:
    app = QApplication.instance() or QApplication([])
    print("Qt platform:", app.platformName())
    # 2026/11：改用暫存設定＋暫存資料庫(不讀寫正式 config)
    import tempfile
    from tests._db_helpers import make_db, make_settings
    tmp = tempfile.mkdtemp(prefix="oqc_entry_num_")
    ctx = AppContext(make_settings(tmp, make_db(tmp)))
    ctx.reload()
    win = MainWindow(ctx)
    win.show()
    win.switch_page(1)
    QTest.qWait(400)
    entry = win.entry
    ck = Check()

    for label, nb in (("數量", entry.quantity_edit), ("箱數", entry.box_edit)):
        print(f"--- {label} ---")
        e = nb.lineEdit()

        # 1. 滑鼠點擊後輸入(使用者最常見的操作)
        nb.setValue(0)
        QTest.mouseClick(e, Qt.LeftButton, Qt.NoModifier, e.rect().center())
        QTest.qWait(50)
        QTest.keyClicks(e, "1234")
        ck(f"{label} 滑鼠點擊後輸入 1234", nb.value() == 1234, f"→ {nb.text()!r}")

        # 2. 游標置於開頭(原故障情境)
        nb.setValue(0)
        e.setSelection(0, 0)
        e.setFocus()
        QTest.qWait(50)
        QTest.keyClicks(e, "567")
        ck(f"{label} 游標在開頭輸入 567", nb.value() == 567, f"→ {nb.text()!r}")

        # 3. 上下按鈕(真實滑鼠點擊)
        nb.setValue(10)
        QTest.mouseClick(nb._up, Qt.LeftButton)
        QTest.qWait(40)
        ck(f"{label} 點上按鈕 10→11", nb.value() == 11, f"→ {nb.value()}")
        QTest.mouseClick(nb._down, Qt.LeftButton)
        QTest.qWait(40)
        ck(f"{label} 點下按鈕 11→10", nb.value() == 10, f"→ {nb.value()}")

        # 4. 長按連發
        nb.setValue(0)
        QTest.mousePress(nb._up, Qt.LeftButton)
        QTest.qWait(600)
        QTest.mouseRelease(nb._up, Qt.LeftButton)
        QTest.qWait(50)
        ck(f"{label} 長按上按鈕會累加", nb.value() > 1, f"→ {nb.value()}")

        # 5. 空值顯示未填
        nb.setValue(0)
        QTest.qWait(20)
        ck(f"{label} 未填顯示 placeholder",
           nb.text() == "" and e.placeholderText() == "未填",
           f"→ text={nb.text()!r} placeholder={e.placeholderText()!r}")

        entry.clear_form()
        QTest.qWait(30)
        ck(f"{label} clear_form 後歸零", nb.value() == 0, f"→ {nb.value()}")
        print()

    # 收集到紀錄
    print("--- 收集至 OQCRecord ---")
    entry.quantity_edit.setValue(2500)
    entry.box_edit.setValue(13)
    rec = entry._collect_record()
    ck("quantity 寫入紀錄", rec.quantity == 2500, f"→ {rec.quantity}")
    ck("box_count 寫入紀錄", rec.box_count == 13, f"→ {rec.box_count}")
    entry.clear_form()

    print()
    print(f"結果: {ck.ok} 通過 / {ck.bad} 失敗")
    win.close()
    return 1 if ck.bad else 0


if __name__ == "__main__":
    sys.exit(main())
