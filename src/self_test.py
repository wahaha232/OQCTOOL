"""
打包後冒煙測試(2026/11 v1.8.0)
==============================
用法(維護人員用，一般使用者不需要)：

    OQC紀錄表登打小幫手.exe --self-test <空的測試資料夾>

只在 <測試資料夾> 內產生假資料：設定檔、樣本 Excel、資料庫、匯出檔，
**不會讀寫正式設定與正式資料**。流程：
  1. 產生假資料樣本 Excel(3 筆，其中 1 筆已刪除)。
  2. 建立主視窗(不顯示) → 確認首次啟動狀態(沒有資料庫)。
  3. 用正式匯入流程(run_formal_import)匯入 → 核對一致 → 設定頁啟用資料庫。
  4. 快速登打新增 1 筆。
  5. 紀錄管理匯出 Excel → 用 openpyxl 讀回確認筆數與型別。
  6～8. 統計分析頁切換期間、匯出統計 Excel、空期間匯出(v1.9.0)。
  9～11. 首頁雙擊編輯後各頁同步、紀錄管理篩選、匯出篩選結果(v1.9.1)。
結果寫到 <測試資料夾>\\self_test_result.json；全部通過回傳 0，否則 1。
"""
from __future__ import annotations

import json
import os
import traceback
from datetime import datetime


def _make_sample_excel(path: str) -> None:
    import openpyxl
    now = datetime.now()
    d1 = datetime(now.year, now.month, 1)
    d2 = datetime(now.year, now.month, 2)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
               "報告類型(1紙本/2電子)", "數量", "箱數", "併箱", "運送方式",
               "登錄時間", "刪除註記"])
    ws.append([now.month, d1, "客戶A", "力禾", "SCO-SELF-0001", "出口",
               1, 1200, 2, None, "AIR", d1.replace(hour=9), None])
    ws.append([None, None, "客戶B", "力垣", "LIP-SELF-0002", "國內",
               2, 500, 1, None, None, None, None])
    ws.append([now.month, d2, "客戶C", "交邦", "KOH-SELF-0003", "出口",
               1, 300, 1, None, "BOAT", None, f"DEL:{d2.strftime('%Y/%m/%d')}"])
    wb.save(path)
    wb.close()


def run(folder: str) -> int:
    import sys
    folder = os.path.abspath(folder)
    try:
        os.makedirs(folder, exist_ok=True)
    except OSError as exc:
        print(f"無法建立測試資料夾 {folder}: {exc}", file=sys.stderr)
        return 1
    result: dict = {"folder": folder, "steps": {}, "ok": False}
    steps = result["steps"]

    def check(name: str, cond: bool, detail="") -> bool:
        steps[name] = {"ok": bool(cond), "detail": str(detail)}
        return bool(cond)

    orig_patches: list[tuple[object, str, object]] = []
    try:
        if not getattr(sys, "frozen", False):
            # 原始碼執行可用 offscreen；打包版為瘦身未含 offscreen 外掛，
            # 改用一般平台但「不顯示任何視窗」(主視窗不 show、對話框全部攔截)。
            os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication, QMessageBox

        from src.services import formal_import as fi
        from src.ui.app_context import AppContext
        from src.ui.main_window import MainWindow

        def _patch(obj, attr: str, value) -> None:
            orig_patches.append((obj, attr, getattr(obj, attr)))
            setattr(obj, attr, value)

        def _no_tray(self):                    # 測試中不在系統匣放圖示
            self._tray_shown_once = True
            self._was_maximized = False
            self._tray_was_maximized = False
            self._tray = None
        _patch(MainWindow, "_setup_system_tray", _no_tray)
        from src.utils.settings_manager import SettingsManager
        from src.version import __version__

        app = QApplication.instance() or QApplication([])
        # 測試中不跳出任何對話框
        _patch(QMessageBox, "information", staticmethod(lambda *a, **k: QMessageBox.Ok))
        _patch(QMessageBox, "warning", staticmethod(lambda *a, **k: QMessageBox.Ok))
        _patch(QMessageBox, "critical", staticmethod(lambda *a, **k: QMessageBox.Ok))
        _patch(QMessageBox, "question", staticmethod(lambda *a, **k: QMessageBox.Yes))
        _patch(QMessageBox, "exec", lambda self: 0)
        result["version"] = __version__

        xlsx = os.path.join(folder, "sample.xlsx")
        db = os.path.join(folder, "data", "oqc_records.db")
        cfg = os.path.join(folder, "config", "settings.json")
        _make_sample_excel(xlsx)
        sm = SettingsManager(cfg)
        sm.set("excel_file", xlsx)
        sm.set("sheet_name", "NEW")
        sm.set("db_file", db)
        sm.save(force=True)

        ctx = AppContext(SettingsManager(cfg))
        ctx.reload()
        win = MainWindow(ctx)
        win.refresh_all_pages()
        check("1_啟動且首次狀態正確", ctx.needs_import() and not ctx.has_database()
              and win.offer_first_run_setup() == "later")

        out = fi.run_formal_import(xlsx, "NEW", db)
        check("2_匯入核對一致", out.ok, getattr(out, "summary", ""))
        win.settings_page._on_import_succeeded(out.db_path)
        check("3_啟用資料庫", ctx.has_database() and len(ctx.current_records) == 2,
              len(ctx.current_records))

        entry = win.entry
        entry.customer_combo.setEditText("客戶D")
        entry.doc_edit.setText("SCO-SELF-0004")
        entry.radio_domestic.setChecked(True)
        entry.quantity_edit.setValue(800)
        entry.box_edit.setValue(3)
        entry.save_record()
        docs = [r.document_number for r in ctx.current_records]
        check("4_新增一筆", "SCO-SELF-0004" in docs and len(docs) == 3, len(docs))

        export = os.path.join(folder, "export.xlsx")
        n = win.records.export_to(export, include_deleted=True)
        import openpyxl
        wb_exp = openpyxl.load_workbook(export)
        try:
            ws = wb_exp["NEW"]
            row2 = [c.value for c in ws[2]]
            check("5_匯出", n == 4 and ws.max_row == 5
                  and isinstance(row2[1], datetime) and row2[7] == 1200
                  and ws.cell(row=1, column=13).value == "刪除註記", f"{n} 筆")
        finally:
            wb_exp.close()

        # 6～8. 統計分析頁：切換期間＋匯出統計(v1.9.0)
        stats = win.stats
        win.switch_page(win.pages.index(stats))
        seen = {}
        for key in ("本月", "上月", "本季", "今年", "全部"):
            stats.set_period(key, save=False)
            seen[key] = int(stats.cards["month"].text())
        check("6_統計切換期間", seen["全部"] == len(ctx.current_records)
              and seen["本月"] == len(ctx.current_records)
              and all(v <= seen["全部"] for v in seen.values()), seen)
        sx_path = stats.export_to(os.path.join(folder, "stats_all.xlsx"),
                                  quiet=True)
        wb = openpyxl.load_workbook(sx_path) if sx_path else None
        try:
            ov = wb["總覽"] if wb else None
            head = next((r for r in range(1, ov.max_row + 1)
                         if ov.cell(r, 1).value == "項目"), 0) if ov else 0
            total = ov.cell(head + 1, 2).value if head else None
            check("7_匯出統計", bool(wb) and len(wb.sheetnames) == 6
                  and total == seen["全部"] and isinstance(total, int),
                  f"{wb.sheetnames if wb else None} 件數={total}")
        finally:
            if wb is not None:
                wb.close()
        stats.set_period("自訂", datetime(2001, 1, 1).date(),
                         datetime(2001, 1, 31).date(), save=False)
        empty = stats.export_to(os.path.join(folder, "stats_empty.xlsx"),
                                quiet=True)
        check("8_空期間匯出", bool(empty) and os.path.exists(empty), empty)

        # 9～11. 介面最佳化(v1.9.1)：雙擊編輯、紀錄管理篩選、匯出篩選結果
        import dataclasses
        from src.ui import record_edit_dialog as _edit_mod

        class _FakeEdit:                       # 只在測試資料夾的資料庫改客戶名
            def __init__(self, rec, context, parent=None):
                self.rec, self.context = rec, context
                self.data_changed = True

            def exec(self):
                new = dataclasses.replace(self.rec, customer="客戶雙擊")
                self.context.make_repository().update_record(
                    self.rec.record_id, new,
                    expected_doc=self.rec.document_number, allow_duplicate=True)
                self.context.reload()
                return 1

            def deleteLater(self):             # noqa: N802
                pass
        _orig_edit = _edit_mod.RecordEditDialog
        _edit_mod.RecordEditDialog = _FakeEdit
        try:
            home = win.home
            win.switch_page(0)
            home.apply_quick_key("全部")
            if home.table.rowCount() > 0:
                home.table.setCurrentCell(0, 0)
                home.table.cellDoubleClicked.emit(0, 0)
        finally:
            _edit_mod.RecordEditDialog = _orig_edit
        check("9_雙擊編輯並同步", any(r.customer == "客戶雙擊"
                                      for r in win.records._rows)
              and any(r.customer == "客戶雙擊" for r in home._range_rows))
        rec_page = win.records
        rec_page.clear_filters()
        rec_page.ship_filter.setCurrentText("國內")
        want = sum(1 for r in ctx.current_records if r.shipment_type == "國內")
        check("10_紀錄管理篩選", len(rec_page._rows) == want
              and rec_page.count_lbl.text().startswith(f"符合 {want} 筆"),
              rec_page.count_lbl.text())
        fx = os.path.join(folder, "export_filtered.xlsx")
        nf = rec_page.export_to(fx, only_filtered=True)
        wb_f = openpyxl.load_workbook(fx)
        try:
            f_rows = wb_f["NEW"].max_row
        finally:
            wb_f.close()
        check("11_匯出篩選結果", nf == want and f_rows == want + 1, f"{nf} 筆")
        rec_page.clear_filters()
        win.hide()
        app.processEvents()
        result["ok"] = all(s["ok"] for s in steps.values())
    except Exception:
        result["error"] = traceback.format_exc()
    finally:
        for obj, attr, orig in reversed(orig_patches):
            setattr(obj, attr, orig)
    try:
        with open(os.path.join(folder, "self_test_result.json"), "w",
                  encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
    except OSError as exc:
        print(f"無法寫入自測結果: {exc}", file=sys.stderr)
        return 1
    return 0 if result["ok"] else 1
