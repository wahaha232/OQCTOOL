"""端到端：關鍵字警告新流程（登打即時提醒／存檔最後檢查／編輯／刪除）。
僅在 temp 樣本 Excel 上操作，不碰正式資料。

流程重點：
  1) 客戶名稱不在清單 → 不跳任何視窗
  2) 客戶名稱在清單 → 提醒一次；重複 editingFinished 不再跳
  3) 勾選紙本／電子 → 不跳任何視窗
  4) 存檔時已提醒過的客戶規則不再擋；其他範圍仍會擋
  5) 刪除紀錄不跳關鍵字警告
  6) 手動「加入提醒」按鈕才會開規則視窗

執行： QT_QPA_PLATFORM=offscreen python tests/keyword_warning_e2e.py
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

import openpyxl                                        # noqa: E402
from PySide6.QtCore import QDate, Qt                    # noqa: E402
from PySide6.QtTest import QTest                        # noqa: E402
from PySide6.QtWidgets import (QApplication, QDialog,       # noqa: E402
                               QMessageBox)

from src.services import keyword_service as kws         # noqa: E402
from src.ui import entry_page as entry_mod               # noqa: E402
from src.ui import keyword_manager_dialog as km_mod      # noqa: E402
from src.ui import keyword_warning as warn_mod           # noqa: E402
from src.ui import record_edit_dialog as edit_mod        # noqa: E402
from src.ui import records_page as rec_mod               # noqa: E402
from src.ui.app_context import AppContext                # noqa: E402
from src.ui.entry_page import EntryPage                  # noqa: E402
from src.ui.keyword_manager_dialog import _RuleEditDialog  # noqa: E402
from src.ui.record_edit_dialog import RecordEditDialog   # noqa: E402
from src.ui.records_page import RecordsPage              # noqa: E402
from src.utils.settings_manager import SettingsManager   # noqa: E402

HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
           "報告類型(1紙本/2電子)", "數量", "箱數", "登錄時間", "刪除註記"]

state = {"ok": 0, "bad": 0}


def check(label, cond, detail=""):
    state["ok" if cond else "bad"] += 1
    print(f"  [{'OK ' if cond else 'BAD'}] {label}  {detail}")
    return cond


def make_sample(path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    for i, h in enumerate(HEADERS, start=1):
        ws.cell(row=1, column=i).value = h
    ws.cell(row=2, column=1).value = 10
    ws.cell(row=2, column=2).value = datetime(2026, 10, 1)
    ws.cell(row=2, column=3).value = "客戶A"
    ws.cell(row=2, column=4).value = "力禾"
    ws.cell(row=2, column=5).value = "SCO-SEED"
    ws.cell(row=2, column=6).value = "出口"
    ws.cell(row=2, column=7).value = "1"
    wb.save(path)
    wb.close()


def count(path):
    """目前未刪除筆數(2026/11：讀樣本 Excel 匯入後的暫存資料庫)。"""
    from tests._db_helpers import db_records
    return len(db_records(os.path.splitext(path)[0] + ".db"))


def patch_mboxes():
    QMessageBox.information = staticmethod(lambda *a, **k: None)
    QMessageBox.warning = staticmethod(lambda *a, **k: None)
    QMessageBox.critical = staticmethod(lambda *a, **k: None)
    QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)


def kw_adapter(fn):
    """2026/11 介面最佳化：存檔前確認改為單一彙整視窗(confirm_before_save)。

    把舊式「只看關鍵字命中」的假確認函式轉成彙整視窗的替身：
    - 有關鍵字項目 → 呼叫 fn(parent, hits, operation)，回傳值即是否儲存。
    - 沒有關鍵字項目(只有併箱／重複單號或什麼都沒有) → 視為「仍要儲存」，
      相當於舊版 QMessageBox.question 被替換成 Yes 的行為。
    """
    def wrapper(parent, items, operation):
        items = [i for i in (items or []) if i is not None]
        kw = [i for i in items if i.kind == "keyword"]
        if not kw:
            return True
        return fn(parent, kw[0].payload, operation)
    return wrapper


def pump(app):
    """讓 0ms 的延後提醒有機會執行(不阻塞)。"""
    app.processEvents()
    app.processEvents()


def main() -> int:
    tmp = tempfile.mkdtemp(prefix="oqc_kw_")
    try:
        app = QApplication.instance() or QApplication([])
        patch_mboxes()
        xlsx = os.path.join(tmp, "sample.xlsx")
        make_sample(xlsx)
        ctx = AppContext(SettingsManager(os.path.join(tmp, "settings.json")))
        from tests._db_helpers import use_excel_as_db
        use_excel_as_db(ctx, xlsx)      # 2026/11：樣本 Excel 匯入暫存資料庫
        assert ctx.reload(), ctx.last_error

        customer_rule = {
            "id": "k1", "enabled": True, "scope": "客戶名稱",
            "keyword": "測試客戶A", "match": "exact_ci",
            "reason": "請先提供檢驗報告"}
        assert kws.save_rules(ctx.settings, [customer_rule]), "save rule failed"

        print("--- 0) 彙整文字（純函式）---")
        h1 = kws.KeywordHit("客戶名稱", "測試客戶A", "請先提供檢驗報告",
                            "測試客戶A", "exact_ci")
        h2 = kws.KeywordHit("報告類型", "紙本", "紙本需簽核", "紙本", "exact")
        text = warn_mod.format_hits([h1, h2], "新增紀錄")
        check("彙整列出兩個關鍵字", "測試客戶A" in text and "紙本" in text)
        check("彙整列出原因", "請先提供檢驗報告" in text and "紙本需簽核" in text)
        reminder_text = warn_mod.format_reminder([h1])
        check("即時提醒文字含關鍵字與原因",
              "測試客戶A" in reminder_text and "請先提供檢驗報告" in reminder_text)

        print("\n--- 1) 不在清單的客戶 → 不跳任何視窗 ---")
        shows = []
        entry_mod.show_keyword_reminder = (
            lambda parent, hits: shows.append(list(hits)))
        page = EntryPage(ctx)
        page.customer_combo.setEditText("測試客戶B")
        page._on_customer_committed()
        pump(app)
        check("未命中 → 不顯示提醒", shows == [], f"→ {shows}")

        print("\n--- 2) 清單中的客戶 → 提醒一次，重複觸發不重複 ---")
        page.customer_combo.setEditText("測試客戶A")
        page._on_customer_committed()
        pump(app)
        check("命中 → 顯示提醒一次", len(shows) == 1, f"→ {len(shows)}")
        check("提醒內容含關鍵字",
              bool(shows) and shows[0][0].keyword == "測試客戶A")
        page._on_customer_committed()            # Enter＋離開焦點等連續觸發
        pump(app)
        check("同一名稱再觸發 → 不重複提醒", len(shows) == 1, f"→ {len(shows)}")

        print("\n--- 3) 勾選紙本／電子 → 不跳任何視窗 ---")
        rules_before = len(kws.load_rules(ctx.settings))
        called = []
        entry_mod.prompt_new_rule = (
            lambda *a, **k: called.append(a) or False)
        page.chk_paper.setChecked(True)
        page.chk_electronic.setChecked(True)
        check("勾選不呼叫新增規則視窗", called == [], f"→ {called}")
        check("勾選不新增規則",
              len(kws.load_rules(ctx.settings)) == rules_before)

        print("\n--- 4) 存檔：已提醒的客戶規則不再擋，其他範圍仍會擋 ---")
        doc_rule = {
            "id": "k2", "enabled": True, "scope": "出通單號",
            "keyword": "SCO-KW", "match": "contains_ci",
            "reason": "此單號需人工確認"}
        assert kws.save_rules(ctx.settings, [customer_rule, doc_rule])
        captured = []

        def fake_confirm(parent, hits, operation):
            captured.append((operation, list(hits)))
            return True

        entry_mod.confirm_before_save = kw_adapter(fake_confirm)
        page.doc_edit.setText("SCO-KW-0100")
        page.radio_export.setChecked(True)
        page.date_edit.setDate(QDate.currentDate())
        before = count(xlsx)
        page.save_record()
        check("存檔成功（客戶規則未重複擋）", count(xlsx) == before + 1,
              f"{before} -> {count(xlsx)}")
        scopes = [h.scope for h in captured[0][1]] if captured else []
        check("存檔只檢查其他範圍（出通單號）",
              "出通單號" in scopes and "客戶名稱" not in scopes,
              f"→ {scopes}")

        print("\n--- 4b) 未提醒過的客戶規則，存檔仍會擋 ---")
        page2 = EntryPage(ctx)
        confirmed = []

        def deny_confirm(parent, hits, operation):
            confirmed.append([h.scope for h in hits])
            return False

        entry_mod.confirm_before_save = kw_adapter(deny_confirm)
        page2.customer_combo.setEditText("測試客戶A")   # 不觸發 editingFinished
        page2.doc_edit.setText("SCO-NO-0002")
        page2.radio_export.setChecked(True)
        page2.date_edit.setDate(QDate.currentDate())
        before2 = count(xlsx)
        page2.save_record()
        check("未提醒 → 存檔仍檢查客戶規則並可取消",
              count(xlsx) == before2
              and any("客戶名稱" in s for s in confirmed),
              f"{before2} -> {count(xlsx)} / {confirmed}")

        print("\n--- 4c) 延後提醒：觸發後立刻存檔仍會正常寫入 ---")
        entry_mod.show_keyword_reminder = (
            lambda parent, hits: shows.append(list(hits)))
        entry_mod.confirm_before_save = kw_adapter(lambda *a, **k: True)
        page5 = EntryPage(ctx)
        page5.customer_combo.setEditText("測試客戶A")
        page5._on_customer_committed()           # 已排入延後提醒(尚未顯示)
        page5.doc_edit.setText("SCO-NOW-0004")
        page5.radio_export.setChecked(True)
        page5.date_edit.setDate(QDate.currentDate())
        before4 = count(xlsx)
        page5.save_record()                      # 模擬直接按「儲存紀錄」
        pump(app)
        check("直接存檔仍成功", count(xlsx) == before4 + 1,
              f"{before4} -> {count(xlsx)}")
        check("存檔後不再彈出過期提醒", len(shows) == 1,
              f"→ 提醒次數 {len(shows)}（前段已提醒 1 次）")

        print("\n--- 5) 編輯紀錄：維持存檔前檢查 ---")
        assert ctx.reload()
        seed = [r for r in ctx.current_records
                if r.document_number == "SCO-SEED"][0]
        edit_mod.confirm_before_save = kw_adapter(lambda *a, **k: False)
        dlg = RecordEditDialog(seed, ctx)
        dlg.customer_edit.setText("測試客戶A")
        dlg._validate_and_accept()
        after_cancel = [r for r in ctx.current_records
                        if r.document_number == "SCO-SEED"][0]
        check("編輯取消 → 客戶名未變", after_cancel.customer == "客戶A",
              f"→ {after_cancel.customer!r}")

        print("\n--- 6) 刪除紀錄：不跳關鍵字警告 ---")
        check("records_page 不再匯入關鍵字警告",
              not hasattr(rec_mod, "confirm_keyword_warnings"))
        rpage = RecordsPage(ctx)
        rpage.refresh_data()
        rpage.table.selectRow(0)
        n_before = count(xlsx)
        rpage.delete_selected()
        check("刪除照常完成（只保留原本確認流程）",
              count(xlsx) == n_before - 1,
              f"{n_before} -> {count(xlsx)}")

        print("\n--- 7) 手動「加入提醒」才開規則視窗 ---")
        calls = []

        def fake_accept(parent, settings, scope, keyword, match=None, reason=""):
            calls.append((scope, keyword, match))
            rules = kws.load_rules(settings)
            rules.append(kws.new_rule(scope=scope, keyword=keyword,
                                      match=match, reason="測試原因"))
            return kws.save_rules(settings, rules)

        entry_mod.prompt_new_rule = fake_accept
        page3 = EntryPage(ctx)
        page3.customer_combo.setEditText("測試客戶C")
        page3._on_add_reminder_clicked()
        check("手動加入 → 範圍客戶名稱、exact_ci",
              calls and calls[-1][0] == "客戶名稱"
              and calls[-1][1] == "測試客戶C"
              and calls[-1][2] == "exact_ci",
              f"→ {calls[-1] if calls else None}")

        print("\n--- 7a) 已存在的客戶 → 顯示提示；加入後同一筆不再擋 ---")
        info_msgs = []
        original_info = QMessageBox.information
        QMessageBox.information = staticmethod(
            lambda *a, **k: info_msgs.append(a))
        calls_before = len(calls)
        page3._on_add_reminder_clicked()
        QMessageBox.information = original_info
        check("已存在客戶 → 顯示「已在提醒清單中」",
              len(calls) == calls_before and info_msgs
              and "已在提醒清單" in info_msgs[-1][2],
              f"→ {info_msgs[-1][2] if info_msgs else None}")
        check("剛加入的客戶 → 同一筆視為已提醒",
              page3._reminded_customer == "測試客戶c"
              and page3._last_committed_customer == "測試客戶c",
              f"→ {page3._reminded_customer}")

        def _no_confirm(*a, **k):
            raise AssertionError("剛加入提醒後，存檔不應再檢查客戶規則")

        entry_mod.confirm_before_save = kw_adapter(_no_confirm)
        page3.doc_edit.setText("SCO-P4-0005")
        page3.radio_export.setChecked(True)
        page3.date_edit.setDate(QDate.currentDate())
        before_p4 = count(xlsx)
        page3.save_record()
        check("剛加入提醒後 → 同一筆存檔不再擋客戶規則",
              count(xlsx) == before_p4 + 1,
              f"{before_p4} -> {count(xlsx)}")

        print("\n--- 7b) 新增客戶規則預設值與警告原因必填 ---")
        dlg = _RuleEditDialog(kws.new_rule(), page3)
        dlg.keyword_combo.setCurrentText("測試客戶D")
        new_rule = dlg.rule()
        check("新客戶規則預設 exact_ci",
              new_rule["scope"] == "客戶名稱"
              and new_rule["match"] == "exact_ci",
              f"→ {new_rule['scope']} / {new_rule['match']}")
        dlg.reason_edit.setText("")
        dlg._on_accept()
        check("警告原因空白 → 不可按確定", dlg.result() != QDialog.Accepted,
              f"→ result={dlg.result()}")
        dlg.reason_edit.setText("測試原因")
        dlg._on_accept()
        check("填寫警告原因 → 可按確定", dlg.result() == QDialog.Accepted,
              f"→ result={dlg.result()}")

        print("\n--- 8) 總開關關閉 → 即時提醒不跳、存檔照常 ---")
        kws.set_enabled(ctx.settings, False)

        def _should_not_call(*a, **k):
            raise AssertionError("停用時不應呼叫警告")

        entry_mod.show_keyword_reminder = _should_not_call
        entry_mod.confirm_before_save = kw_adapter(_should_not_call)
        assert ctx.reload()
        before3 = count(xlsx)
        page4 = EntryPage(ctx)
        page4.customer_combo.setEditText("測試客戶A")
        page4._on_customer_committed()
        pump(app)
        page4.doc_edit.setText("SCO-OFF-0003")
        page4.radio_export.setChecked(True)
        page4.date_edit.setDate(QDate.currentDate())
        page4.save_record()
        check("停用時仍可正常寫入", count(xlsx) == before3 + 1,
              f"{before3} -> {count(xlsx)}")

        print("\n--- 9) 真實滑鼠點擊儲存：即時提醒不吃掉點擊 ---")
        kws.set_enabled(ctx.settings, True)
        kws.save_rules(ctx.settings, [customer_rule])
        assert ctx.reload()
        mouse_shows = []
        save_checks = []
        entry_mod.show_keyword_reminder = (
            lambda parent, hits: mouse_shows.append(list(hits)))
        entry_mod.confirm_before_save = kw_adapter(
            lambda parent, hits, op:
            (save_checks.append([h.scope for h in hits]) or True))

        def _mouse_save(customer: str, doc: str):
            page = EntryPage(ctx)
            page.show()
            QTest.qWait(50)
            page.doc_edit.setText(doc)
            page.radio_export.setChecked(True)
            page.date_edit.setDate(QDate.currentDate())
            line = page.customer_combo.lineEdit()
            line.setFocus()
            QTest.qWait(20)
            page.customer_combo.setEditText(customer)
            before = count(xlsx)
            QTest.mousePress(page.save_btn, Qt.LeftButton)
            for _ in range(12):                 # 模擬使用者按住約 120ms
                QTest.qWait(10)
            committed = page._last_committed_customer
            QTest.mouseRelease(page.save_btn, Qt.LeftButton)
            QTest.qWait(100)
            return page, before, committed

        page_m, before_m, committed_m = _mouse_save(
            "測試客戶A", "SCO-MOUSE-0001")
        check("滑鼠按下確實讓客戶欄完成輸入(測試前提)",
              committed_m == "測試客戶a", f"→ {committed_m}")
        check("命中的客戶：未跳出即時提醒", mouse_shows == [],
              f"→ {mouse_shows}")
        check("命中的客戶：點擊有執行存檔", count(xlsx) == before_m + 1,
              f"{before_m} -> {count(xlsx)}")
        check("命中的客戶：存檔檢查包含客戶規則",
              bool(save_checks) and "客戶名稱" in save_checks[-1],
              f"→ {save_checks}")
        page_m.close()

        mouse_shows.clear()
        save_checks.clear()
        page_m2, before_m2, _ = _mouse_save("測試客戶B", "SCO-MOUSE-0002")
        check("未命中的客戶：沒有即時提醒", mouse_shows == [],
              f"→ {mouse_shows}")
        check("未命中的客戶：點擊有執行存檔",
              count(xlsx) == before_m2 + 1,
              f"{before_m2} -> {count(xlsx)}")
        page_m2.close()

        print("\n--- 9b) 真實滑鼠點擊「加入提醒」 ---")
        mouse_shows.clear()
        info_msgs = []
        prompt_calls = []
        add_save_checks = []
        original_info = QMessageBox.information
        QMessageBox.information = staticmethod(
            lambda *a, **k: info_msgs.append(a))
        entry_mod.prompt_new_rule = (
            lambda *a, **k: (prompt_calls.append(a) or False))
        entry_mod.confirm_before_save = kw_adapter(
            lambda parent, hits, op:
            (add_save_checks.append([h.scope for h in hits]) or True))

        # A) 已在清單：不跳即時提醒，顯示「已在清單中」並附警告原因
        page_add = EntryPage(ctx)
        page_add.show()
        QTest.qWait(50)
        page_add.doc_edit.setText("SCO-ADD-0001")
        page_add.radio_export.setChecked(True)
        page_add.date_edit.setDate(QDate.currentDate())
        line = page_add.customer_combo.lineEdit()
        line.setFocus()
        QTest.qWait(20)
        page_add.customer_combo.setEditText("測試客戶A")
        QTest.mouseMove(page_add.add_reminder_btn)
        QTest.qWait(10)
        QTest.mousePress(page_add.add_reminder_btn, Qt.LeftButton)
        for _ in range(12):                     # 模擬使用者按住約 120ms
            QTest.qWait(10)
        committed_add = page_add._last_committed_customer
        QTest.mouseRelease(page_add.add_reminder_btn, Qt.LeftButton)
        QTest.qWait(100)
        check("加入提醒：滑鼠按下確實讓客戶欄完成輸入(測試前提)",
              committed_add == "測試客戶a", f"→ {committed_add}")
        check("加入提醒(已存在)：未跳即時提醒", mouse_shows == [],
              f"→ {mouse_shows}")
        msg = info_msgs[-1][2] if info_msgs else ""
        check("加入提醒(已存在)：顯示「已在提醒清單中」",
              "已在提醒清單中" in msg, f"→ {msg!r}")
        check("加入提醒(已存在)：列出警告原因",
              "請先提供檢驗報告" in msg, f"→ {msg!r}")
        check("加入提醒(已存在)：不開規則視窗", prompt_calls == [],
              f"→ {prompt_calls}")
        check("加入提醒(已存在)：標記為已提醒",
              page_add._reminded_customer == "測試客戶a",
              f"→ {page_add._reminded_customer}")
        before_add = count(xlsx)
        page_add.save_record()
        check("加入提醒(已存在)：之後存檔不再擋客戶規則",
              count(xlsx) == before_add + 1 and add_save_checks == [],
              f"{before_add} -> {count(xlsx)} / {add_save_checks}")
        page_add.close()

        # B) 不在清單：不跳即時提醒，正常開啟新增規則視窗
        mouse_shows.clear()
        prompt_calls.clear()

        def fake_prompt(parent, settings, scope, keyword, match=None, reason=""):
            prompt_calls.append((scope, keyword, match, reason))
            return False                        # 模擬取消，不寫入規則

        entry_mod.prompt_new_rule = fake_prompt
        page_add2 = EntryPage(ctx)
        page_add2.show()
        QTest.qWait(50)
        page_add2.doc_edit.setText("SCO-ADD-0002")
        page_add2.radio_export.setChecked(True)
        page_add2.date_edit.setDate(QDate.currentDate())
        line2 = page_add2.customer_combo.lineEdit()
        line2.setFocus()
        QTest.qWait(20)
        page_add2.customer_combo.setEditText("測試客戶B")
        QTest.mouseMove(page_add2.add_reminder_btn)
        QTest.qWait(10)
        QTest.mousePress(page_add2.add_reminder_btn, Qt.LeftButton)
        for _ in range(12):
            QTest.qWait(10)
        QTest.mouseRelease(page_add2.add_reminder_btn, Qt.LeftButton)
        QTest.qWait(100)
        check("加入提醒(不在清單)：未跳即時提醒", mouse_shows == [],
              f"→ {mouse_shows}")
        check("加入提醒(不在清單)：開啟新增規則視窗",
              prompt_calls and prompt_calls[-1] == (
                  "客戶名稱", "測試客戶B", "exact_ci", ""),
              f"→ {prompt_calls[-1] if prompt_calls else None}")
        page_add2.close()
        QMessageBox.information = original_info

        print("\n--- 9c) Tab 離開客戶欄 → 即時提醒照常出現 ---")
        mouse_shows.clear()
        entry_mod.show_keyword_reminder = (
            lambda parent, hits: mouse_shows.append(list(hits)))
        entry_mod.confirm_before_save = kw_adapter(lambda *a, **k: True)
        page_tab = EntryPage(ctx)
        page_tab.show()
        QTest.qWait(50)
        page_tab.doc_edit.setText("SCO-TAB-0003")
        line_tab = page_tab.customer_combo.lineEdit()
        line_tab.setFocus()
        QTest.qWait(20)
        page_tab.customer_combo.setEditText("測試客戶A")
        QTest.keyClick(line_tab, Qt.Key_Tab)
        QTest.qWait(100)
        check("Tab 離開客戶欄 → 即時提醒照常出現",
              len(mouse_shows) == 1, f"→ {len(mouse_shows)}")
        page_tab.close()

        print("\n--- 10) 舊版報告類型規則：刪除／保留／只詢問一次 ---")

        def _legacy_rule(keyword: str) -> dict:
            return {"id": "legacy-" + keyword, "enabled": True,
                    "scope": "報告類型", "keyword": keyword,
                    "match": "exact",
                    "reason": kws.LEGACY_REPORT_TYPE_REASONS[keyword]}

        def _run_legacy(answer: bool, tag: str):
            cfg = os.path.join(tmp, f"legacy_{tag}.json")
            sm = SettingsManager(cfg)
            kws.save_rules(sm, [
                _legacy_rule("紙本"),
                _legacy_rule("電子"),
                {"id": "manual-report", "enabled": True,
                 "scope": "報告類型", "keyword": "電子",
                 "match": "contains_ci", "reason": "手動建立"},
                {"id": "manual-cust", "enabled": True,
                 "scope": "客戶名稱", "keyword": "測試客戶A",
                 "match": "exact_ci", "reason": "手動建立"},
            ])
            asked = []
            original_ask = km_mod._ask_remove_legacy_rules
            km_mod._ask_remove_legacy_rules = (
                lambda parent, n: asked.append(n) or answer)
            try:
                km_mod.check_legacy_report_rules(None, sm)
                km_mod.check_legacy_report_rules(None, sm)   # 第二次不再問
            finally:
                km_mod._ask_remove_legacy_rules = original_ask
            rules = kws.load_rules(SettingsManager(cfg))
            return asked, rules, kws.legacy_report_check_done(sm)

        asked, rules, done = _run_legacy(True, "delete")
        keywords = sorted(r["keyword"] for r in rules)
        check("刪除：只詢問一次", asked == [2], f"→ {asked}")
        check("刪除：舊規則移除、手動規則保留",
              keywords == ["測試客戶A", "電子"] and done is True,
              f"→ {keywords} / checked={done}")

        asked2, rules2, done2 = _run_legacy(False, "keep")
        keywords2 = sorted(r["keyword"] for r in rules2)
        check("保留：只詢問一次", asked2 == [2], f"→ {asked2}")
        check("保留：舊規則仍在、手動規則不受影響",
              keywords2 == sorted(["紙本", "電子", "電子", "測試客戶A"])
              and done2 is True,
              f"→ {keywords2} / checked={done2}")

        print(f"\n結果: {state['ok']} 通過 / {state['bad']} 失敗")
        return 1 if state["bad"] else 0
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
