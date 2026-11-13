"""快速登打介面最佳化(2026/11 第 1 天)檢查：全部用暫存假資料，不碰正式設定與資料庫。

執行： QT_QPA_PLATFORM=offscreen python tests/entry_quick_ui_check.py

涵蓋：
  A 存檔成功不跳視窗、提示列內容正確並自動隱藏
  B 多項確認只出現一個視窗；取消不寫入、不備份；一項也只一個；沒有項目不跳
  C 出通單號即時重複提示(含大小寫、前後空白)，存檔時仍會確認
  D 保留欄位勾選／不勾的清空結果、設定重開仍保留、保留客戶後仍檢查客戶規則
  E 最近登打清單新增、雙擊編輯後更新、刪除後移除；1366×768 版面不擠壓表單
"""
import os
import shutil
import sys
import tempfile
from datetime import datetime

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from PySide6.QtCore import QDate, QTimer                # noqa: E402
from PySide6.QtTest import QTest                        # noqa: E402
from PySide6.QtWidgets import QApplication, QMessageBox  # noqa: E402

from src.services import keyword_service as kws         # noqa: E402
from src.services.record_repository import find_duplicate_in  # noqa: E402
from src.ui import entry_page as entry_mod               # noqa: E402
from src.ui import record_edit_dialog as edit_mod        # noqa: E402
from src.ui import save_confirm                          # noqa: E402
from src.ui.app_context import AppContext                # noqa: E402
from src.ui.entry_page import KEEP_FIELDS_KEY, EntryPage  # noqa: E402
from src.utils.settings_manager import SettingsManager   # noqa: E402
from tests._db_helpers import make_context, sample_record  # noqa: E402

state = {"ok": 0, "bad": 0}


def check(label, cond, detail=""):
    state["ok" if cond else "bad"] += 1
    print(f"  [{'OK ' if cond else 'BAD'}] {label}  {detail}")
    return cond


def db_count(ctx):
    return len(ctx.make_repository().list_records())


def file_snapshot(folder):
    """資料夾內所有檔案(排除 SQLite 暫存檔)，用來確認有沒有產生備份。"""
    out = set()
    for root, _dirs, files in os.walk(folder):
        for f in files:
            if f.endswith(("-wal", "-shm", "-journal")):
                continue
            out.add(os.path.join(root, f))
    return out


class DialogSpy:
    """攔截所有 QMessageBox：靜態函式記錄；exec() 的視窗依指定按鈕文字回應。"""

    def __init__(self, answer="取消"):
        self.static = []
        self.execs = []
        self.answer = answer

    def install(self):
        self._orig = (QMessageBox.information, QMessageBox.warning,
                      QMessageBox.critical, QMessageBox.question,
                      QMessageBox.exec)
        spy = self

        def _static(kind):
            def fn(*a, **k):
                spy.static.append((kind, a[1] if len(a) > 1 else "",
                                   a[2] if len(a) > 2 else ""))
                return QMessageBox.Yes if kind == "question" else QMessageBox.Ok
            return staticmethod(fn)

        QMessageBox.information = _static("information")
        QMessageBox.warning = _static("warning")
        QMessageBox.critical = _static("critical")
        QMessageBox.question = _static("question")

        def _exec(box):
            spy.execs.append({
                "title": box.windowTitle(), "text": box.text(),
                "info": box.informativeText(),
                "default": box.defaultButton().text()
                if box.defaultButton() else ""})
            for b in box.buttons():
                if b.text() == spy.answer:
                    box._clicked = b
                    break
            return 0
        QMessageBox.exec = _exec
        self._orig_clicked = QMessageBox.clickedButton
        QMessageBox.clickedButton = lambda box: getattr(box, "_clicked", None)
        return self

    def reset(self, answer=None):
        self.static.clear()
        self.execs.clear()
        if answer:
            self.answer = answer

    def uninstall(self):
        (QMessageBox.information, QMessageBox.warning, QMessageBox.critical,
         QMessageBox.question, QMessageBox.exec) = self._orig
        QMessageBox.clickedButton = self._orig_clicked


def fill(page, doc, customer="客戶甲", qty=0, box=0, merged=""):
    page.customer_combo.setEditText(customer)
    page.doc_edit.setText(doc)
    page.radio_export.setChecked(True)
    page.radio_air.setChecked(True)
    page.chk_paper.setChecked(True)
    page.date_edit.setDate(QDate.currentDate())
    page.quantity_edit.setValue(qty)
    page.box_edit.setValue(box)
    page.merged_box_edit.setText(merged)


def main() -> int:
    app = QApplication.instance() or QApplication([])
    tmp = tempfile.mkdtemp(prefix="oqc_entry_ui_")
    spy = DialogSpy().install()
    try:
        seed = [sample_record(1, customer="客戶A", document_number="SCO-SEED-01",
                              merged_box="M1",
                              date=datetime(2026, 11, 2)),
                sample_record(2, customer="客戶B", document_number="SCO-SEED-02")]
        ctx = make_context(tmp, seed)
        assert ctx.last_error is None, ctx.last_error
        kws.save_rules(ctx.settings, [{
            "id": "r1", "enabled": True, "scope": "客戶名稱",
            "keyword": "警示客戶", "match": "exact_ci", "reason": "需附檢驗報告"}])
        page = EntryPage(ctx)
        page.resize(1000, 700)
        page.show()
        QTest.qWait(30)

        print("--- A) 存檔成功：不跳視窗、提示列內容正確、自動隱藏 ---")
        page.SAVE_BANNER_MS = 300
        fill(page, "SCO-A-0001", qty=2000, box=3, merged="Z9")
        n0 = db_count(ctx)
        page.save_record()
        check("已寫入一筆", db_count(ctx) == n0 + 1)
        check("沒有任何 QMessageBox", not spy.static and not spy.execs,
              f"→ {spy.static} {spy.execs}")
        txt = page.save_banner.text()
        check("提示列顯示", page.save_banner.isVisible())
        check("提示列含單號／公司／登錄時間",
              "SCO-A-0001" in txt and "公司：" in txt and "登錄時間：" in txt,
              f"→ {txt!r}")
        check("提示列含數量／箱數／併箱摘要",
              "數量：2K" in txt and "箱數：3" in txt and "併箱：Z9" in txt)
        QTest.qWait(500)
        check("約 5 秒(測試縮短為 0.3 秒)後自動隱藏", page.save_banner.isHidden())
        # 開始輸入下一筆 → 立即收起
        page.SAVE_BANNER_MS = 60_000
        fill(page, "SCO-A-0002")
        page.save_record()
        check("第二次存檔提示列更新為新單號",
              "SCO-A-0002" in page.save_banner.text())
        QTest.keyClicks(page.doc_edit, "S")
        check("開始輸入 → 提示列立即收起", page.save_banner.isHidden())
        page.clear_form()

        print("\n--- A2) 存檔失敗仍用視窗 ---")
        spy.reset()
        fill(page, "QQQ-UNKNOWN-1")
        page.save_record()
        check("未知公司代碼 → 警告視窗(不是提示列)",
              any(k == "warning" for k, *_ in spy.static)
              and page.save_banner.isHidden(), f"→ {spy.static}")
        page.clear_form()

        print("\n--- B) 多項確認 → 只出現一個視窗；取消不寫入、不備份 ---")
        # 先刪掉暫存備份，讓「下一次寫入一定會備份」：確認取消時真的不會觸發備份
        bdir = ctx.make_backup_service().backup_dir
        shutil.rmtree(bdir, ignore_errors=True)
        check("前提：現在寫入會觸發備份", ctx.make_backup_service().is_backup_due())
        before_files = file_snapshot(tmp)
        spy.reset("取消")
        fill(page, "sco-seed-01", customer="警示客戶", merged="M1")
        n0 = db_count(ctx)
        page.save_record()
        check("只出現一個確認視窗", len(spy.execs) == 1 and not spy.static,
              f"→ execs={len(spy.execs)} static={spy.static}")
        info = spy.execs[0]["info"] if spy.execs else ""
        check("視窗分段列出關鍵字／併箱／重複單號",
              "關鍵字警告" in info and "併箱代號提醒" in info
              and "重複單號" in info and "需附檢驗報告" in info, f"→ {info!r}")
        check("重複單號段落顯示已登打那筆的日期", "2026/11/02" in info)
        check("預設按鈕為「取消」",
              bool(spy.execs) and spy.execs[0]["default"] == "取消")
        check("取消 → 不寫入", db_count(ctx) == n0)
        check("取消 → 不建立備份", file_snapshot(tmp) == before_files,
              f"→ 新增 {file_snapshot(tmp) - before_files}")
        check("取消 → 表單保留", page.doc_edit.text() == "SCO-SEED-01")

        spy.reset("仍要儲存")
        page.save_record()
        check("仍要儲存 → 只一個視窗並寫入",
              len(spy.execs) == 1 and db_count(ctx) == n0 + 1)
        check("寫入時才建立備份(證明前一項檢查有效)",
              len(file_snapshot(tmp) - before_files) >= 1)

        spy.reset("取消")
        fill(page, "SCO-SEED-02", customer="客戶丙")
        page.save_record()
        check("只有一項(重複單號) → 一個視窗",
              len(spy.execs) == 1 and "重複單號" in spy.execs[0]["info"]
              and "關鍵字" not in spy.execs[0]["info"])
        page.clear_form()

        spy.reset()
        fill(page, "SCO-B-0003", customer="客戶丙")
        page.save_record()
        check("沒有項目 → 不出現視窗", not spy.execs and not spy.static)
        page.clear_form()

        print("\n--- C) 出通單號即時重複提示 ---")
        check("比對函式：大小寫與前後空白一致",
              find_duplicate_in(ctx.current_records, "  sco-seed-02 ") is not None
              and find_duplicate_in(ctx.current_records, "SCO-NONE") is None)
        page.doc_edit.setText("sco-seed-02")
        check("防抖：剛輸入尚未比對", page.doc_dup_label.isHidden())
        QTest.qWait(400)
        check("小寫輸入 → 顯示已登打過與日期",
              page.doc_dup_label.isVisible()
              and "此單號已登打過（日期 2026/09/08）" in page.doc_dup_label.text(),
              f"→ {page.doc_dup_label.text()!r}")
        page.doc_edit.setText("  SCO-SEED-02  ")
        QTest.qWait(400)
        check("前後空白 → 仍判定重複", page.doc_dup_label.isVisible())
        page.doc_edit.setText("SCO-C-NEW")
        QTest.qWait(400)
        check("不重複 → 不顯示", page.doc_dup_label.isHidden())
        page.doc_edit.setText("SCO-SEED-02")
        QTest.qWait(400)
        spy.reset("取消")
        fill(page, "SCO-SEED-02", customer="客戶丁")
        page.save_record()
        check("存檔時仍會確認重複單號",
              len(spy.execs) == 1 and "重複單號" in spy.execs[0]["info"])
        page.clear_form()
        check("清空後提示隱藏", page.doc_dup_label.isHidden())

        print("\n--- D) 存檔後保留客戶與出貨別 ---")
        check("預設不勾", not page.keep_fields_chk.isChecked())
        spy.reset()
        fill(page, "SCO-D-0001", customer="客戶戊", qty=10, box=1, merged="K1")
        page.save_record()
        check("不勾 → 全部清空",
              page.customer_combo.currentText() == ""
              and not page.radio_export.isChecked()
              and not page.chk_paper.isChecked()
              and page.doc_edit.text() == "" and page.quantity_edit.value() == 0)

        page.keep_fields_chk.setChecked(True)
        check("勾選寫入設定檔",
              SettingsManager(ctx.settings.file_path).get_bool(KEEP_FIELDS_KEY))
        page.date_edit.setDate(QDate.currentDate().addDays(-1))
        fill(page, "SCO-D-0002", customer="客戶戊", qty=10, box=1, merged="K2")
        page.date_edit.setDate(QDate.currentDate().addDays(-1))
        page.save_record()
        QTest.qWait(20)
        check("勾選 → 保留客戶／出口／AIR／報告類型／日期",
              page.customer_combo.currentText() == "客戶戊"
              and page.radio_export.isChecked() and page.radio_air.isChecked()
              and page.chk_paper.isChecked()
              and page.date_edit.date() == QDate.currentDate().addDays(-1))
        check("勾選 → 清空單號／數量／箱數／併箱",
              page.doc_edit.text() == "" and page.quantity_edit.value() == 0
              and page.box_edit.value() == 0 and page.merged_box_edit.text() == "")
        check("游標移到出通單號", page.focusWidget() is page.doc_edit,
              f"→ {page.focusWidget()}")
        page.clear_btn.click()
        check("按「清空」→ 一律全部清空",
              page.customer_combo.currentText() == ""
              and not page.radio_export.isChecked())
        page2 = EntryPage(AppContext(SettingsManager(ctx.settings.file_path)))
        check("重開(新設定物件)仍保留勾選", page2.keep_fields_chk.isChecked())
        page2.deleteLater()

        # 保留客戶時，客戶關鍵字規則下一筆存檔仍會檢查
        reminders = []
        entry_mod.show_keyword_reminder = lambda p, hits: reminders.append(hits)
        spy.reset("仍要儲存")
        fill(page, "SCO-D-0003", customer="警示客戶")
        page._on_customer_committed()
        QTest.qWait(20)
        check("輸入當下即時提醒一次", len(reminders) == 1)
        page.save_record()
        check("已提醒過 → 第一筆存檔不再擋客戶規則", not spy.execs,
              f"→ {spy.execs}")
        check("保留了客戶名稱", page.customer_combo.currentText() == "警示客戶")
        spy.reset("仍要儲存")
        page.doc_edit.setText("SCO-D-0004")
        page.save_record()
        check("下一筆存檔仍檢查客戶規則(彙整視窗列出)",
              len(spy.execs) == 1 and "警示客戶" in spy.execs[0]["info"],
              f"→ {spy.execs}")
        page.keep_fields_chk.setChecked(False)
        page.clear_form()

        print("\n--- E) 最近登打清單 ---")
        t = page.recent_table
        check("最多 5 筆", t.rowCount() == 5, f"→ {t.rowCount()}")
        check("最新一筆在最上面", t.item(0, 2).text() == "SCO-D-0004",
              f"→ {t.item(0, 2).text()}")
        check("欄位：日期、客戶、出通單號、數量、箱數、登錄時間",
              [t.horizontalHeaderItem(i).text() for i in range(6)]
              == ["日期", "客戶", "出通單號", "數量", "箱數", "登錄時間"])

        class FakeEdit(edit_mod.RecordEditDialog):
            def exec(self):
                self.customer_edit.setText("客戶己")
                self._validate_and_accept()
                return self.result()

        orig_dlg = entry_mod.RecordEditDialog
        entry_mod.RecordEditDialog = FakeEdit
        spy.reset("仍要儲存")
        page._on_recent_double_clicked(0, 0)
        entry_mod.RecordEditDialog = orig_dlg
        check("雙擊編輯後清單同步更新", t.item(0, 1).text() == "客戶己",
              f"→ {t.item(0, 1).text()}")
        # 外部刪除(紀錄管理) → 清單移除
        target = [r for r in ctx.current_records
                  if r.document_number == "SCO-D-0004"][0]
        ctx.make_repository().soft_delete_record(target.record_id,
                                                 target.document_number)
        ctx.reload()
        page.refresh_data()
        check("刪除後清單移除該筆",
              all(t.item(i, 2).text() != "SCO-D-0004"
                  for i in range(t.rowCount())))
        page.recent_toggle.setChecked(False)
        check("可收合", t.isHidden())
        page.recent_toggle.setChecked(True)

        print("\n--- E2) 編輯紀錄也用同一個彙整視窗 ---")
        spy.reset("取消")
        rec = [r for r in ctx.current_records
               if r.document_number == "SCO-B-0003"][0]
        dlg = edit_mod.RecordEditDialog(rec, ctx)
        dlg.customer_edit.setText("警示客戶")
        dlg.doc_edit.setText("SCO-SEED-02")
        dlg._validate_and_accept()
        ctx.reload()
        after = [r for r in ctx.current_records if r.record_id == rec.record_id][0]
        check("編輯：關鍵字＋重複單號只出現一個視窗",
              len(spy.execs) == 1 and "關鍵字警告" in spy.execs[0]["info"]
              and "重複單號" in spy.execs[0]["info"], f"→ {spy.execs}")
        check("編輯：取消不寫入", after.customer == "客戶丙"
              and after.document_number == "SCO-B-0003")

        print("\n--- E3) 1366×768 版面 ---")
        from src.ui.main_window import MainWindow
        win = MainWindow(ctx)
        win.resize(1366, 728)               # 扣掉工作列後的可用高度
        win.show()
        entry = win.entry
        win_switch = getattr(win, "switch_page", None) or getattr(win, "show_page", None)
        try:
            win.stack.setCurrentWidget(entry)
        except Exception:
            if callable(win_switch):
                win_switch(entry)
        QTest.qWait(50)
        card = entry.doc_edit.parentWidget()
        while card is not None and card.objectName() != "Card":
            card = card.parentWidget()
        need = card.minimumSizeHint().height() if card else 0
        got = card.height() if card else 0
        check("表單卡片高度不小於需要高度(未被擠壓)", card is not None and got >= need,
              f"→ {got} / 需要 {need}")
        check("最近登打清單可見", entry.recent_table.isVisible()
              and entry.recent_table.height() > 0)
        check("儲存按鈕可見", entry.save_btn.isVisible()
              and entry.save_btn.mapTo(entry, entry.save_btn.rect().bottomLeft()).y()
              <= entry.height())
        win.close()

        print("\n--- 純函式：彙整文字 ---")
        text = save_confirm.format_items(
            [save_confirm.merged_box_item("代號 X 已用於客戶A"),
             save_confirm.duplicate_item("sco-1")], "新增紀錄")
        check("彙整文字分段編號", "【1】併箱代號提醒" in text and "【2】重複單號" in text
              and "SCO-1" in text)
        check("confirm_before_save：全是 None 不跳窗",
              save_confirm.confirm_before_save(None, [None, None], "x") is True)
    finally:
        spy.uninstall()
        QTimer.singleShot(0, lambda: None)
        app.processEvents()
        shutil.rmtree(tmp, ignore_errors=True)

    total = state["ok"] + state["bad"]
    print(f"\n結果：{state['ok']}/{total} 通過")
    return 0 if state["bad"] == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
