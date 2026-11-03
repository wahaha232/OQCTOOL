"""端到端：關鍵字警告（快速登打／編輯／刪除）＋ 取消/繼續/多命中/停用。
僅在 temp 樣本 Excel 上操作，不碰正式資料。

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
from PySide6.QtCore import QDate                       # noqa: E402
from PySide6.QtWidgets import QApplication, QMessageBox  # noqa: E402

from src.services import keyword_service as kws         # noqa: E402
from src.services.excel_service import ExcelService      # noqa: E402
from src.ui import entry_page as entry_mod               # noqa: E402
from src.ui import keyword_warning as warn_mod           # noqa: E402
from src.ui import record_edit_dialog as edit_mod        # noqa: E402
from src.ui import records_page as rec_mod               # noqa: E402
from src.ui.app_context import AppContext                # noqa: E402
from src.ui.entry_page import EntryPage                  # noqa: E402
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
    svc = ExcelService(path, "NEW")
    svc.load()
    n = len(svc.read_all())
    svc.close()
    return n


def patch_mboxes():
    QMessageBox.information = staticmethod(lambda *a, **k: None)
    QMessageBox.warning = staticmethod(lambda *a, **k: None)
    QMessageBox.critical = staticmethod(lambda *a, **k: None)
    QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)


def main() -> int:
    tmp = tempfile.mkdtemp(prefix="oqc_kw_")
    try:
        app = QApplication.instance() or QApplication([])
        patch_mboxes()
        xlsx = os.path.join(tmp, "sample.xlsx")
        make_sample(xlsx)
        ctx = AppContext(SettingsManager(os.path.join(tmp, "settings.json")))
        ctx.configure(xlsx, "NEW")
        assert ctx.reload(), ctx.last_error

        rule = {"id": "k1", "enabled": True, "scope": "客戶名稱",
                "keyword": "Cal-Comp", "match": "contains_ci",
                "reason": "請先提供檢驗報告"}
        assert kws.save_rules(ctx.settings, [rule]), "save rule failed"

        print("--- 0) 多命中彙整文字（純函式）---")
        h1 = kws.KeywordHit("客戶名稱", "Cal-Comp", "請先提供檢驗報告", "x", "contains_ci")
        h2 = kws.KeywordHit("報告類型", "紙本", "紙本需簽核", "紙本", "exact")
        text = warn_mod.format_hits([h1, h2], "新增紀錄")
        check("彙整列出兩個關鍵字", "Cal-Comp" in text and "紙本" in text)
        check("彙整列出原因", "請先提供檢驗報告" in text and "紙本需簽核" in text)

        print("\n--- 1) 快速登打：客戶名命中 → 取消(不寫入) ---")
        page = EntryPage(ctx)
        page.customer_combo.setEditText("Cal-Comp 科技")
        page.doc_edit.setText("SCO-KW-0001")
        page.radio_export.setChecked(True)
        page.date_edit.setDate(QDate.currentDate())
        before = count(xlsx)
        entry_mod.confirm_keyword_warnings = lambda *a, **k: False
        page.save_record()
        check("取消後列數不變(未寫入)", count(xlsx) == before,
              f"{before} -> {count(xlsx)}")

        print("\n--- 2) 快速登打：繼續 → 寫入 ---")
        entry_mod.confirm_keyword_warnings = lambda *a, **k: True
        page.save_record()
        check("繼續後新增 1 筆", count(xlsx) == before + 1,
              f"{before} -> {count(xlsx)}")
        assert ctx.reload()

        print("\n--- 3) 編輯紀錄：取消/繼續 ---")
        seed = [r for r in ctx.current_records if r.document_number == "SCO-SEED"][0]
        edit_mod.confirm_keyword_warnings = lambda *a, **k: False
        dlg = RecordEditDialog(seed, ctx)
        dlg.customer_edit.setText("Cal-Comp 修改")
        dlg._validate_and_accept()
        after_cancel = [r for r in ctx.current_records
                        if r.document_number == "SCO-SEED"][0]
        check("編輯取消 → 客戶名未變", after_cancel.customer == "客戶A",
              f"→ {after_cancel.customer!r}")
        edit_mod.confirm_keyword_warnings = lambda *a, **k: True
        dlg2 = RecordEditDialog(after_cancel, ctx)
        dlg2.customer_edit.setText("Cal-Comp 修改")
        dlg2._validate_and_accept()
        assert ctx.reload()
        after_ok = [r for r in ctx.current_records
                    if r.document_number == "SCO-SEED"][0]
        check("編輯繼續 → 客戶名已更新", after_ok.customer == "Cal-Comp 修改",
              f"→ {after_ok.customer!r}")

        print("\n--- 4) 刪除紀錄：取消/繼續 ---")
        rpage = RecordsPage(ctx)
        rpage.refresh_data()
        rpage.table.selectRow(0)
        target = rpage._rows[0].document_number
        rec_mod.confirm_keyword_warnings = lambda *a, **k: False
        n_before = count(xlsx)
        rpage.delete_selected()
        check("刪除取消 → 未刪除", count(xlsx) == n_before,
              f"{n_before} -> {count(xlsx)}")
        rec_mod.confirm_keyword_warnings = lambda *a, **k: True
        rpage.delete_selected()
        check("刪除繼續 → 該筆已軟刪除(不再列出)", count(xlsx) == n_before - 1,
              f"target={target} {n_before} -> {count(xlsx)}")

        print("\n--- 5) 功能停用 → 不彈窗、照常寫入 ---")
        kws.set_enabled(ctx.settings, False)
        def _should_not_call(*a, **k):
            raise AssertionError("停用時不應呼叫警告")
        entry_mod.confirm_keyword_warnings = _should_not_call
        assert ctx.reload()
        before2 = count(xlsx)
        page2 = EntryPage(ctx)
        page2.customer_combo.setEditText("Cal-Comp 停用測試")
        page2.doc_edit.setText("SCO-KW-0002")
        page2.radio_export.setChecked(True)
        page2.date_edit.setDate(QDate.currentDate())
        page2.save_record()   # 不應拋出(未呼叫警告)
        check("停用時仍可正常寫入", count(xlsx) == before2 + 1,
              f"{before2} -> {count(xlsx)}")

        print("\n--- 6) 規則清單為空 → 不彈窗 ---")
        kws.set_enabled(ctx.settings, True)
        kws.save_rules(ctx.settings, [])
        entry_mod.confirm_keyword_warnings = _should_not_call
        assert ctx.reload()
        before3 = count(xlsx)
        page3 = EntryPage(ctx)
        page3.customer_combo.setEditText("Cal-Comp 空清單測試")
        page3.doc_edit.setText("SCO-KW-0003")
        page3.radio_export.setChecked(True)
        page3.date_edit.setDate(QDate.currentDate())
        page3.save_record()
        check("空清單仍可正常寫入", count(xlsx) == before3 + 1,
              f"{before3} -> {count(xlsx)}")

        print("\n--- 7) 輸入/勾選 → 跳出編輯對話框(以 fake 模擬確認/取消) ---")
        kws.save_rules(ctx.settings, [])          # 清空
        calls = []

        def fake_accept(parent, settings, scope, keyword, match=None, reason=""):
            calls.append((scope, keyword, match))
            rules = kws.load_rules(settings)
            rules.append(kws.new_rule(scope=scope, keyword=keyword,
                                      match=match or kws.DEFAULT_MATCH,
                                      reason=reason))
            return kws.save_rules(settings, rules)

        entry_mod.prompt_new_rule = fake_accept
        p = EntryPage(ctx)
        p.chk_paper.setChecked(True)              # 勾選「紙本」
        rules = kws.load_rules(ctx.settings)
        check("勾選紙本 → 對話框並加入(報告類型)",
              len(rules) == 1 and rules[0]["scope"] == "報告類型"
              and rules[0]["keyword"] == "紙本"
              and calls[-1][0] == "報告類型" and calls[-1][1] == "紙本"
              and calls[-1][2] == "exact",
              f"→ {rules}")

        entry_mod.prompt_new_rule = lambda *a, **k: False   # 模擬取消
        p.chk_electronic.setChecked(True)
        check("對話框取消 → 不加入", len(kws.load_rules(ctx.settings)) == 1,
              f"→ {len(kws.load_rules(ctx.settings))}")

        entry_mod.prompt_new_rule = fake_accept
        p.customer_combo.setEditText("Cal-Comp 客戶")
        p._on_customer_committed()                # 模擬離開欄位
        check("客戶名稱輸入完成 → 對話框(範圍=客戶名稱、包含不分大小寫)",
              calls[-1][0] == "客戶名稱" and calls[-1][1] == "Cal-Comp 客戶"
              and calls[-1][2] == "contains_ci",
              f"→ {calls[-1]}")

        print(f"\n結果: {state['ok']} 通過 / {state['bad']} 失敗")
        return 1 if state["bad"] else 0
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
