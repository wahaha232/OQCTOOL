"""資料庫切換端對端檢查(2026/11 DB 遷移第 4 天，offscreen)。

涵蓋：首次啟動空資料庫、建立空白資料庫、新增、編輯、刪除、匯出(openpyxl 讀回型別)、
設定頁變更即生效(重開仍在)、存檔失敗還原、換資料庫位置、立即備份、
舊設定檔含 auto_refresh 鍵仍可啟動、跨日換日。

執行： QT_QPA_PLATFORM=offscreen python tests/db_switch_e2e.py
全部使用 %TEMP% 暫存資料夾與假資料，不碰正式設定與資料，結束後刪除。
"""
import json
import os
import shutil
import sys
import tempfile
from datetime import date, datetime, timedelta

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

import openpyxl                                    # noqa: E402
from PySide6.QtWidgets import QApplication, QMessageBox  # noqa: E402

from src.models.oqc_record import OQCRecord        # noqa: E402
from src.ui.app_context import AppContext          # noqa: E402
from src.utils.settings_manager import SettingsManager  # noqa: E402
from tests._db_helpers import db_records, make_db, sample_record  # noqa: E402

OK, BAD = [], []
SEEN = {"warn": [], "info": [], "crit": []}


def check(label, cond, detail=""):
    (OK if cond else BAD).append(label)
    print(f"  [{'OK ' if cond else 'BAD'}] {label}  {detail}")
    return cond


def patch_boxes():
    QMessageBox.information = staticmethod(
        lambda *a, **k: SEEN["info"].append(a[2] if len(a) > 2 else "") or QMessageBox.Ok)
    QMessageBox.warning = staticmethod(
        lambda *a, **k: SEEN["warn"].append(a[2] if len(a) > 2 else "") or QMessageBox.Ok)
    QMessageBox.critical = staticmethod(
        lambda *a, **k: SEEN["crit"].append(a[2] if len(a) > 2 else "") or QMessageBox.Ok)
    QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)
    QMessageBox.exec = lambda self: 0          # 自訂按鈕視窗：視為按「取消/稍後」


def main() -> int:
    app = QApplication.instance() or QApplication([])
    patch_boxes()
    tmp = tempfile.mkdtemp(prefix="oqc_db_e2e_")
    try:
        return run(app, tmp)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def run(app, tmp) -> int:
    from src.ui.main_window import MainWindow

    cfg = os.path.join(tmp, "config", "settings.json")
    db = os.path.join(tmp, "data", "oqc_records.db")
    os.makedirs(os.path.dirname(cfg))
    # 舊設定檔：有 Excel 路徑、自動刷新與自動補欄等舊鍵
    with open(cfg, "w", encoding="utf-8") as f:
        json.dump({"excel_file": os.path.join(tmp, "old.xlsx"), "sheet_name": "NEW",
                   "auto_refresh_enabled": True, "auto_refresh_secs": 5,
                   "auto_add_columns": True, "theme": "light",
                   "db_file": db}, f, ensure_ascii=False)

    print("--- 1) 首次啟動：資料庫不存在 ---")
    ctx = AppContext(SettingsManager(cfg))
    check("需要引導匯入", ctx.needs_import())
    check("reload 回 False 且不崩潰", ctx.reload() is False, ctx.last_error or "")
    check("各頁尚無資料", ctx.current_records == [])
    win = MainWindow(ctx)
    win.refresh_all_pages()
    win.show()
    app.processEvents()
    check("舊設定含 auto_refresh 鍵仍可啟動、首頁無自動刷新計時器",
          not hasattr(win.home, "_auto_timer"))
    choice = win.offer_first_run_setup()
    check("選「稍後再說」程式照常", choice == "later", choice)
    check("首頁筆數 0", win.home.data_labels["range"].text() == "0",
          win.home.data_labels["range"].text())
    SEEN["warn"].clear()
    win.entry.save_record()
    check("沒有資料庫時存檔會提示、不崩潰",
          any("資料庫" in w for w in SEEN["warn"]), str(SEEN["warn"][-1:]))
    check("沒有自動建立資料庫", not os.path.exists(db))

    print("\n--- 2) 建立空白資料庫 ---")
    sp = win.settings_page
    check("建立空白資料庫", sp.create_empty_database(confirm=False) is True)
    check("資料庫已存在", os.path.exists(db))
    check("設定已記住資料庫位置",
          SettingsManager(cfg).get("db_file") == os.path.abspath(db))
    check("不再需要首次引導", win.offer_first_run_setup() == "none")

    print("\n--- 3) 新增(快速登打) ---")
    entry = win.entry
    today = date.today()
    entry.customer_combo.setEditText("客戶A")
    entry.doc_edit.setText("SCO-220-26T9A0001")
    entry.radio_export.setChecked(True)
    entry.quantity_edit.setValue(2500)
    entry.box_edit.setValue(3)
    SEEN["warn"].clear()
    SEEN["crit"].clear()
    entry.save_record()
    recs = db_records(ctx)
    check("資料庫有 1 筆", len(recs) == 1, f"{len(recs)} / warn={SEEN['warn']}")
    check("首頁同步顯示 1 筆", win.home.data_labels["range"].text() == "1",
          win.home.data_labels["range"].text())
    check("紀錄管理同步 1 筆", win.records.table.rowCount() == 1)
    first = recs[0] if recs else None
    check("登錄時間自動記錄", first is not None and first.created_at is not None)

    print("\n--- 4) 編輯 ---")
    from src.ui.record_edit_dialog import RecordEditDialog
    dlg = RecordEditDialog(ctx.current_records[0], ctx)
    dlg.customer_edit.setText("客戶B")
    dlg._validate_and_accept()
    check("編輯已寫入資料庫", db_records(ctx)[0].customer == "客戶B",
          db_records(ctx)[0].customer)

    print("\n--- 5) 匯出(從資料庫，型別正確) ---")
    repo = ctx.make_repository()
    repo.add_record(OQCRecord(month=0, date=datetime(today.year, today.month, 1),
                              customer="客戶C", company="力垣",
                              document_number="LIP-0002", shipment_type="國內",
                              report_type="", quantity=0, box_count=0,
                              created_at_text="手動補登"))
    repo.add_record(sample_record(5, document_number="SCO-DEL-1"))
    ctx.reload()
    win.records.refresh_data()
    out = os.path.join(tmp, "export.xlsx")
    n = win.records.export_to(out)
    check("匯出 3 筆(未刪除)", n == 3, str(n))
    ws = openpyxl.load_workbook(out)["NEW"]
    head = [c.value for c in ws[1]]
    check("欄位與原 OQC 紀錄表一致",
          head[:7] == ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
                       "報告類型(1紙本/2電子)"] and head[-1] == "登錄時間", str(head))
    check("表頭凍結", ws.freeze_panes == "A2", str(ws.freeze_panes))
    r2 = [c.value for c in ws[2]]
    check("日期是 datetime", isinstance(r2[1], datetime), repr(r2[1]))
    check("日期格式 yyyy/mm/dd", ws.cell(row=2, column=2).number_format == "yyyy/mm/dd")
    check("月份是數值", isinstance(r2[0], int), repr(r2[0]))
    check("數量是數值", r2[7] == 2500, repr(r2[7]))
    check("箱數是數值", r2[8] == 3, repr(r2[8]))
    check("登錄時間是 datetime", isinstance(r2[11], datetime), repr(r2[11]))
    check("登錄時間格式", ws.cell(row=2, column=12).number_format == "yyyy/mm/dd hh:mm:ss")
    r3 = [c.value for c in ws[3]]
    check("未填數量/箱數為 None、月份依日期(v1.12.1)", r3[7] is None and r3[8] is None
          and r3[0] == (r3[1].month if r3[1] else None),
          repr((r3[0], r3[7], r3[8])))
    check("空報告類型為 None", r3[6] is None, repr(r3[6]))
    check("無法解析的登錄時間以文字寫入", r3[11] == "手動補登", repr(r3[11]))
    check("沒有空字串儲存格", all(c.value != "" for row in ws.iter_rows() for c in row))

    print("\n--- 6) 刪除＋匯出全部(含刪除註記) ---")
    rp = win.records
    rp.refresh_data()
    target = next(i for i, r in enumerate(rp._rows) if r.document_number == "SCO-DEL-1")
    for row in range(rp.table.rowCount()):
        if rp.table.item(row, 0).data(0x0100) == target:
            rp.table.setCurrentCell(row, 0)
    rp.delete_selected()
    check("刪除後剩 2 筆", len(db_records(ctx)) == 2, str(len(db_records(ctx))))
    check("紀錄管理同步剩 2 筆", rp.table.rowCount() == 2, str(rp.table.rowCount()))
    check("統計頁快取同步", len(win.stats.context.current_records) == 2)
    out2 = os.path.join(tmp, "export_all.xlsx")
    n2 = rp.export_to(out2, include_deleted=True)
    ws2 = openpyxl.load_workbook(out2)["NEW"]
    check("匯出全部 3 筆", n2 == 3, str(n2))
    check("多一欄刪除註記", ws2.cell(row=1, column=13).value == "刪除註記")
    notes = [ws2.cell(row=r, column=13).value for r in range(2, ws2.max_row + 1)]
    check("已刪除那筆有 DEL 註記、其他為 None",
          sum(1 for v in notes if v and str(v).startswith("DEL:")) == 1
          and notes.count(None) == 2, str(notes))
    out3 = os.path.join(tmp, "export_filtered.xlsx")
    rp.search_edit.setText("客戶B")
    check("只匯出篩選結果 1 筆", rp.export_to(out3, only_filtered=True) == 1)
    rp.search_edit.setText("")
    check("不可覆蓋資料庫", rp.export_to(ctx.db_path) is None)

    print("\n--- 7) 設定變更即生效(重開仍在) ---")
    sp.refresh_data()
    sp.keyword_chk.setChecked(not sp.keyword_chk.isChecked())
    want_kw = sp.keyword_chk.isChecked()
    check("關鍵字開關已存檔",
          SettingsManager(cfg).get_bool("keyword_warning_enabled") == want_kw)
    sp.keep_edit.setText("12")
    sp._keep_edited()
    check("備份保留份數已存檔", SettingsManager(cfg).get_int("keep_backups") == 12)
    SEEN["warn"].clear()
    sp.keep_edit.setText("abc")
    sp._keep_edited()
    check("不合理數值提示並還原",
          sp.keep_edit.text() == "12" and SEEN["warn"], sp.keep_edit.text())
    sp.keep_edit.setText("-3")
    sp._keep_edited()
    check("負數也還原", sp.keep_edit.text() == "12")
    sp.theme_combo.setCurrentIndex(sp.theme_combo.findData("dark"))
    check("主題變更即存檔", SettingsManager(cfg).get("theme") == "dark")
    sp.theme_combo.setCurrentIndex(sp.theme_combo.findData("light"))
    sp2 = type(sp)(AppContext(SettingsManager(cfg)))
    sp2.refresh_data()
    check("重開設定頁值仍在",
          sp2.keep_edit.text() == "12" and sp2.keyword_chk.isChecked() == want_kw
          and sp2.theme_combo.currentData() == "light")
    check("設定頁沒有「套用並存檔」按鈕",
          not any(b.text() == "套用並存檔" for b in sp.findChildren(
              __import__("PySide6.QtWidgets", fromlist=["QPushButton"]).QPushButton)))

    print("\n--- 8) 存檔失敗 → 提示並還原 ---")
    orig_save = ctx.settings.save
    ctx.settings.save = lambda force=False: False
    before = sp.keyword_chk.isChecked()
    SEEN["warn"].clear()
    sp.keyword_chk.setChecked(not before)
    check("勾選框還原成實際生效值", sp.keyword_chk.isChecked() == before)
    check("有提示存檔失敗", any("無法存檔" in w for w in SEEN["warn"]))
    check("記憶體設定也還原",
          ctx.settings.get_bool("keyword_warning_enabled") == before)
    ctx.settings.save = orig_save

    print("\n--- 9) 立即備份 ---")
    bk = sp.backup_now(notify=False)
    check("備份檔已建立", bool(bk) and os.path.exists(bk), str(bk))

    print("\n--- 10) 換資料庫位置 ---")
    os.makedirs(os.path.join(tmp, "other"))
    other = make_db(os.path.join(tmp, "other"), [sample_record(7), sample_record(8)])
    check("切換到另一個資料庫", sp.change_db_location(other) is True)
    check("畫面改顯示新資料庫 2 筆", len(ctx.current_records) == 2,
          str(len(ctx.current_records)))
    check("設定已存新位置",
          SettingsManager(cfg).get("db_file") == os.path.abspath(other))
    junk = os.path.join(tmp, "junk.db")
    with open(junk, "wb") as f:
        f.write(b"not a database" * 100)
    check("非資料庫檔拒絕切換", sp.change_db_location(junk) is False)
    check("拒絕後仍是原資料庫", os.path.normcase(ctx.db_path) == os.path.normcase(other))
    sp.change_db_location(db)

    print("\n--- 11) 跨日換日仍正常 ---")
    win._day_marker = date.today() - timedelta(days=1)
    check("主視窗偵測跨日並重新載入", win.check_day_rollover() is True)
    check("跨日後資料仍在", len(ctx.current_records) == 2,
          str(len(ctx.current_records)))
    win.hide()

    print(f"\n結果: {len(OK)} 通過 / {len(BAD)} 失敗")
    for label in BAD:
        print("  失敗:", label)
    return 1 if BAD else 0


if __name__ == "__main__":
    sys.exit(main())
