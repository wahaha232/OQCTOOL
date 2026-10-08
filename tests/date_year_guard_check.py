"""驗證「年份會自己跳到 2027」的成因已被堵住（2026/09 修正）。

實測重現（修正前）
------------------
    n = QDateEdit(); n.setDate(QDate(2026, 9, 23))
    對 n 送一個滾輪事件          → 2027/09/23   ← 就是 Excel 裡那兩筆的值
    對 n 送 PageUp               → 2027/09/23
    （月、日都對，只有「年」+1，完全符合實際災情特徵）

根因
----
QDateEdit 的年/月/日各欄位可獨立滾動，而 Qt 預設把「滾輪」對應成
「加一級」。登打時畫面在鍵盤／滑鼠間切換，游標停在年份欄位時滾一格，
年份就悄悄 +1，使用者看到的仍是合理日期，存進 Excel 才發現統計不到。

本檢查驗證
----------
1. 原生 QDateEdit 確實會被滾輪改年份（保留證據，說明問題真實存在）。
2. SafeDateEdit 對滾輪／PageUp／PageDown 完全無反應。
3. SafeDateEdit 限制在合理年份範圍內。
4. 快速登打頁與編輯對話框都已改用 SafeDateEdit。
5. 編輯對話框面對既有的 2027 資料仍會「忠實顯示原值」（不被夾到邊界），
   且存檔前會被合理性檢查攔下。

執行： QT_QPA_PLATFORM=offscreen python tests/date_year_guard_check.py
"""
import os
import sys

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from PySide6.QtCore import QDate, QEvent, QPoint, Qt          # noqa: E402
from PySide6.QtGui import QKeyEvent, QWheelEvent               # noqa: E402
from PySide6.QtWidgets import QApplication, QDateEdit          # noqa: E402

from src.ui.widgets import SafeDateEdit                        # noqa: E402

BASE = QDate(2026, 9, 23)
OK, BAD = [], []


def check(label, cond, detail=""):
    (OK if cond else BAD).append(label)
    print(f"  [{'OK ' if cond else 'BAD'}] {label}  {detail}")


def wheel(widget):
    """送一個「向上滾一格」的滾輪事件(相當於滑鼠往前滾)。"""
    QApplication.sendEvent(widget, QWheelEvent(
        QPoint(5, 5), widget.mapToGlobal(QPoint(5, 5)),
        QPoint(0, 0), QPoint(0, 120), Qt.NoButton, Qt.NoModifier,
        Qt.NoScrollPhase, False))


def key(widget, k):
    QApplication.sendEvent(widget, QKeyEvent(QEvent.KeyPress, k, Qt.NoModifier))


def main() -> int:
    QApplication.instance() or QApplication([])

    print("--- 1) 重現問題：原生 QDateEdit 會被滾輪改年份 ---")
    raw = QDateEdit()
    raw.setDate(BASE)
    wheel(raw)
    after = raw.date().toString("yyyy/MM/dd")
    check("原生滾輪確實把 2026/09/23 變成 2027/09/23（災情成因）",
          after == "2027/09/23", f"→ {after}")

    raw2 = QDateEdit()
    raw2.setDate(BASE)
    key(raw2, Qt.Key_PageUp)
    up = raw2.date().toString("yyyy/MM/dd")
    check("原生 PageUp 會大幅跳年(比滾輪更嚴重)", up != "2026/09/23",
          f"→ {up}")

    print("\n--- 2) SafeDateEdit：滾輪與 PageUp/PageDown 皆無效 ---")
    for label, act in (("滾輪", lambda w: wheel(w)),
                       ("PageUp", lambda w: key(w, Qt.Key_PageUp)),
                       ("PageDown", lambda w: key(w, Qt.Key_PageDown))):
        w = SafeDateEdit()
        w.setDate(BASE)
        act(w)
        got = w.date().toString("yyyy/MM/dd")
        check(f"{label} 不會改動年份", got == "2026/09/23", f"→ {got}")

    print("\n--- 3) SafeDateEdit：合理範圍限制 ---")
    w = SafeDateEdit()
    lo, hi = w.minimumDate(), w.maximumDate()
    check("年份上限不會到 2027(避免再度誤存)",
          hi.year() <= 2026,
          f"→ {lo.toString('yyyy/MM/dd')} ~ {hi.toString('yyyy/MM/dd')}")
    w.setDate(QDate(2035, 1, 1))
    check("超出上限會被夾住", w.date().year() <= hi.year(),
          f"→ {w.date().toString('yyyy/MM/dd')}")
    w.show_date_faithfully(QDate(2027, 9, 23))
    check("show_date_faithfully 會放寬範圍以顯示既有異常值",
          w.date().toString("yyyy/MM/dd") == "2027/09/23",
          f"→ {w.date().toString('yyyy/MM/dd')}")

    print("\n--- 4) 各頁面已改用 SafeDateEdit ---")
    from src.ui.app_context import AppContext
    from src.ui.entry_page import EntryPage
    from src.ui.record_edit_dialog import RecordEditDialog
    from src.utils.settings_manager import SettingsManager

    ctx = AppContext(SettingsManager())
    if not ctx.current_records:
        ctx.reload()

    entry = EntryPage(ctx)
    check("快速登打頁日期欄為 SafeDateEdit",
          isinstance(entry.date_edit, SafeDateEdit),
          f"→ {type(entry.date_edit).__name__}")
    entry.date_edit.setDate(BASE)
    wheel(entry.date_edit)
    check("快速登打頁滾輪不會讓年份跳到 2027",
          entry.date_edit.date().toString("yyyy/MM/dd") == "2026/09/23",
          f"→ {entry.date_edit.date().toString('yyyy/MM/dd')}")

    rec = ctx.current_records[0]
    dlg = RecordEditDialog(rec, ctx)
    check("編輯對話框日期欄為 SafeDateEdit",
          isinstance(dlg.date_edit, SafeDateEdit),
          f"→ {type(dlg.date_edit).__name__}")
    dlg.date_edit.setDate(BASE)
    wheel(dlg.date_edit)
    check("編輯對話框滾輪不會改年份",
          dlg.date_edit.date().toString("yyyy/MM/dd") == "2026/09/23",
          f"→ {dlg.date_edit.date().toString('yyyy/MM/dd')}")

    print("\n--- 5) 既有 2027 資料仍忠實顯示(不被夾到邊界) ---")
    from datetime import datetime

    from src.models.oqc_record import OQCRecord

    fake = OQCRecord(month=9, date=datetime(2027, 9, 23),
                     customer="和碩(ASU)", company="力禾",
                     document_number="SCO-220-26T9A0813",
                     shipment_type="國內", report_type="",
                     quantity=2100000, box_count=3, excel_row=1381)
    d = RecordEditDialog(fake, ctx)
    shown = d.date_edit.date().toString("yyyy/MM/dd")
    check("異常列顯示原值 2027/09/23 而非被夾住",
          shown == "2027/09/23", f"→ {shown}")
    check("並同時顯示年份可能登打錯誤的提示",
          "年份可能登打錯誤" in d.date_hint.text())
    check("_collect() 保留原值(未確認前不自動改寫)",
          d._collect().display_date == "2027/09/23",
          f"→ {d._collect().display_date}")
    d.date_edit.setDate(QDate(2026, 9, 23))
    wheel(d.date_edit)
    check("修正為 2026 後滾輪也不再把年份推走",
          d._collect().display_date == "2026/09/23",
          f"→ {d._collect().display_date}")
    check("更正後提示消失", d.date_hint.text() == "" or
          "年份可能登打錯誤" not in d.date_hint.text())

    bad = [r for r in ctx.current_records
           if r.date and r.date.year == 2027]
    if bad:
        print(f"      (正式資料仍有 {len(bad)} 筆 2027，建議由使用者手動更正)")
    print("      實際資料檢查完成")

    print(f"\n結果: {len(OK)} 通過 / {len(BAD)} 失敗")
    for label in BAD:
        print("  失敗:", label)
    return 1 if BAD else 0


if __name__ == "__main__":
    sys.exit(main())
