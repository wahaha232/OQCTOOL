"""介面最佳化第 2 天(2026/11)檢查：全部用暫存假資料，不碰正式設定與資料庫。

執行： QT_QPA_PLATFORM=offscreen python tests/ui_day2_check.py

涵蓋：
  A 首頁：各快捷與「全部」、預設今天、卡片只留 5 張、狀態列文字、
    「查看完整統計」切到統計頁並帶入相同期間(不改記住的統計期間)
  B 紀錄管理：日期區間／出口國內／報告類型篩選與組合(AND)、清除篩選、
    「符合 N 筆」、匯出為篩選結果
  C 首頁／紀錄管理／快速登打最近登打：雙擊與 Enter 開啟編輯、編輯後各頁同步、
    保留選取列
  D2 併箱：全形/半形客戶與代號算 1 箱；首頁、統計頁、匯出統計三處箱數一致
"""
import dataclasses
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

from PySide6.QtCore import QDate, Qt                    # noqa: E402
from PySide6.QtTest import QTest                        # noqa: E402
from PySide6.QtWidgets import QApplication, QMessageBox  # noqa: E402

from src.ui import entry_page as entry_mod               # noqa: E402
from src.ui import record_edit_dialog as edit_mod        # noqa: E402
from tests._db_helpers import make_context, sample_record  # noqa: E402

state = {"ok": 0, "bad": 0}


def check(label, cond, detail=""):
    state["ok" if cond else "bad"] += 1
    print(f"  [{'OK ' if cond else 'BAD'}] {label}  {detail}")
    return cond


T = date.today()


def dt(d: date) -> datetime:
    return datetime(d.year, d.month, d.day)


def build_records():
    """假資料：今天 3 筆、3 天前 1 筆、20 天前 1 筆、60 天前 1 筆。"""
    d3, d20, d60 = T - timedelta(days=3), T - timedelta(days=20), T - timedelta(days=60)
    rows = [
        sample_record(1, date=dt(T), month=T.month, customer="客戶A",
                      shipment_type="出口", report_type="紙本", box_count=2,
                      merged_box="", document_number="SCO-D2-001"),
        sample_record(2, date=dt(T), month=T.month, customer="客戶B",
                      shipment_type="國內", report_type="電子", box_count=3,
                      document_number="LIP-D2-002", company="力垣"),
        sample_record(3, date=dt(T), month=T.month, customer="客戶C",
                      shipment_type="出口", report_type="紙本＋電子", box_count=1,
                      document_number="SCO-D2-003"),
        sample_record(4, date=dt(d3), month=d3.month, customer="客戶A",
                      shipment_type="", report_type="", box_count=4,
                      document_number="SCO-D2-004"),
        sample_record(5, date=dt(d20), month=d20.month, customer="客戶D",
                      shipment_type="國內", report_type="紙本+電子", box_count=5,
                      document_number="220-D2-005", company="健略"),
        sample_record(6, date=dt(d60), month=d60.month, customer="客戶E",
                      shipment_type="出口", report_type="電子", box_count=6,
                      document_number="SCO-D2-006"),
    ]
    return rows


class FakeEditDialog:
    """取代 RecordEditDialog：記錄被開啟的紀錄，並把客戶名稱改掉存回資料庫。"""
    opened = []
    new_customer = None

    def __init__(self, rec, context, parent=None):
        self.rec, self.context = rec, context

    def exec(self):
        FakeEditDialog.opened.append(self.rec.document_number)
        if FakeEditDialog.new_customer:
            newrec = dataclasses.replace(self.rec,
                                         customer=FakeEditDialog.new_customer)
            self.context.make_repository().update_record(
                self.rec.record_id, newrec,
                expected_doc=self.rec.document_number, allow_duplicate=True)
            self.context.reload()
            return 1
        return 0


def main():
    app = QApplication.instance() or QApplication([])
    tmp = tempfile.mkdtemp(prefix="oqctool_uiday2_")
    infos = []
    orig_info = QMessageBox.information
    QMessageBox.information = staticmethod(lambda *a, **k: infos.append(a) or QMessageBox.Ok)
    try:
        ctx = make_context(tmp, build_records())
        from src.ui.main_window import MainWindow
        win = MainWindow(ctx)
        win.resize(1366, 768)
        win.show()
        app.processEvents()
        win.refresh_all_pages()
        home, records, entry, stats = win.home, win.records, win.entry, win.stats
        stats_saved_before = ctx.settings.get("stats_period")

        print("--- A 首頁 ---")
        check("預設快捷為今天", home.current_range() == "今天", home.current_range())
        check("今天 3 筆", home.data_labels["range"].text() == "3",
              home.data_labels["range"].text())
        check("卡片只留件數/出口/國內/箱數/數量",
              set(home.data_labels) == {"range", "export", "domestic", "boxes", "quantity"})
        check("沒有範圍下拉、最近日期、今天按鈕",
              not any(hasattr(home, n) for n in ("range_combo", "btn_latest", "btn_today")))
        expect = {"今天": 3, "近 7 天": 4, "近 30 天": 5, "全部": 6}
        for key, n in expect.items():
            home.quick_by_key[key].click()
            check(f"快捷「{key}」= {n} 筆", home.data_labels["range"].text() == str(n)
                  and home.quick_by_key[key].isChecked(),
                  home.data_labels["range"].text())
        home.quick_by_key["本月"].click()
        first = date(T.year, T.month, 1)
        n_month = sum(1 for r in ctx.current_records if r.date and r.date.date() >= first)
        check("快捷「本月」筆數", home.data_labels["range"].text() == str(n_month),
              f"{home.data_labels['range'].text()} / 期望 {n_month}")
        st = home.status_lbl.text()
        check("狀態列文字：快捷｜期間｜共 N 筆，無「列表最多」",
              st.startswith("本月｜") and f"共 {n_month} 筆" in st and "列表最多" not in st, st)

        # 查看完整統計：近 7 天 → 統計頁自訂同期間；本月 → 本月；全部 → 全部
        home.quick_by_key["近 7 天"].click()
        home.btn_full_stats.click()
        check("查看完整統計切到統計頁", win.stack.currentWidget() is stats)
        check("帶入近 7 天(自訂)", stats.period_key == "自訂"
              and stats.custom_start == T - timedelta(days=6) and stats.custom_end == T,
              f"{stats.period_key} {stats.custom_start}~{stats.custom_end}")
        check("統計頁件數與首頁一致",
              stats.cards["month"].text() == home.data_labels["range"].text(),
              f"{stats.cards['month'].text()} vs {home.data_labels['range'].text()}")
        home.quick_by_key["本月"].click()
        home.open_full_statistics()
        check("本月 → 統計頁本月", stats.period_key == "本月", stats.period_key)
        home.quick_by_key["全部"].click()
        home.open_full_statistics()
        check("全部 → 統計頁全部", stats.period_key == "全部", stats.period_key)
        check("不改使用者記住的統計期間",
              ctx.settings.get("stats_period") == stats_saved_before)
        win.switch_page(0)

        print("--- B 紀錄管理篩選 ---")
        records.clear_filters()
        check("無篩選＝符合 6 筆", records.count_lbl.text() == "符合 6 筆",
              records.count_lbl.text())
        records.ship_filter.setCurrentText("出口")
        check("出口 3 筆", len(records._rows) == 3, records.count_lbl.text())
        check("符合 N 筆（共 M 筆）", records.count_lbl.text() == "符合 3 筆（共 6 筆）",
              records.count_lbl.text())
        records.ship_filter.setCurrentText("未填")
        check("出口/國內未填 1 筆", [r.document_number for r in records._rows] == ["SCO-D2-004"])
        records.ship_filter.setCurrentText("全部")
        records.report_filter.setCurrentText("紙本＋電子")
        check("報告類型紙本＋電子(含半形+) 2 筆",
              sorted(r.document_number for r in records._rows)
              == ["220-D2-005", "SCO-D2-003"])
        records.report_filter.setCurrentText("未填")
        check("報告類型未填 1 筆", len(records._rows) == 1)
        records.report_filter.setCurrentText("全部")
        records.set_date_range(T - timedelta(days=7), None)
        check("日期起日(迄日留空) 4 筆", len(records._rows) == 4, records.count_lbl.text())
        records.set_date_range(None, T - timedelta(days=10))
        check("日期迄日(起日留空) 2 筆", len(records._rows) == 2)
        records.set_date_range(T - timedelta(days=30), T - timedelta(days=1))
        check("日期區間 2 筆", len(records._rows) == 2)
        records.set_date_range(T - timedelta(days=1), T - timedelta(days=30))
        check("起迄顛倒自動對調", len(records._rows) == 2)
        # 組合(AND)：近 30 天 + 國內 + 紙本＋電子 → 只剩 220-D2-005
        records.set_date_range(T - timedelta(days=30), T)
        records.ship_filter.setCurrentText("國內")
        records.report_filter.setCurrentText("紙本＋電子")
        check("組合條件為 AND", [r.document_number for r in records._rows] == ["220-D2-005"])
        records.company_filter.setCurrentText("力禾")
        check("再加公司 → 0 筆", len(records._rows) == 0, records.count_lbl.text())
        records.company_filter.setCurrentText("健略")
        records.search_edit.setText("客戶D")
        check("搜尋有防抖(打字當下先排程重繪)", records._search_timer.isActive())
        records.flush_search()
        check("再加關鍵字 → 1 筆", len(records._rows) == 1)
        check("有篩選時匯出預設篩選結果", records.has_filters())
        out = os.path.join(tmp, "filtered.xlsx")
        n = records.export_to(out, only_filtered=True)
        import openpyxl
        wb = openpyxl.load_workbook(out, read_only=True)
        data_rows = [r for r in wb.active.iter_rows(min_row=2, values_only=True)
                     if any(v not in (None, "") for v in r)]
        wb.close()
        check("匯出筆數＝篩選結果 1 筆", n == 1 and len(data_rows) == 1, f"{n}/{len(data_rows)}")
        from src.ui.records_page import ExportOptionsDialog
        dlg = ExportOptionsDialog(1, 6, records, prefer_filtered=records.has_filters())
        check("匯出視窗預設選篩選結果", dlg.filtered_radio.isChecked())
        check("匯出按鈕提示寫明匯出篩選結果", "篩選結果" in records.export_btn.toolTip())
        records.clear_filters()
        check("清除篩選回到全部", len(records._rows) == 6 and not records.has_filters()
              and records.search_edit.text() == ""
              and records.date_from.specialValueText() == records.date_from.text())

        print("--- C 雙擊 / Enter 開啟編輯 ---")
        orig_edit = edit_mod.RecordEditDialog
        orig_entry = entry_mod.RecordEditDialog
        edit_mod.RecordEditDialog = FakeEditDialog
        entry_mod.RecordEditDialog = FakeEditDialog
        try:
            # 紀錄管理：選第 3 列 → 雙擊
            win.switch_page(win.pages.index(records))
            app.processEvents()
            records.table.sortItems(4, Qt.AscendingOrder)
            records.table.setCurrentCell(2, 0)
            target = records._rows[records.table.item(2, 0).data(Qt.UserRole)]
            FakeEditDialog.new_customer = "客戶甲"
            records.table.setCurrentCell(2, 1)
            records.table.cellDoubleClicked.emit(2, 1)
            check("紀錄管理雙擊開啟該列", FakeEditDialog.opened[-1:] == [target.document_number],
                  str(FakeEditDialog.opened))
            check("編輯後紀錄管理已更新且保留選取列",
                  records._selected_record_id() == target.record_id
                  and any(r.customer == "客戶甲" for r in records._rows))
            home.quick_by_key["全部"].click()
            check("編輯後首頁同步", any(r.customer == "客戶甲" for r in home._range_rows))
            # 紀錄管理 Enter
            FakeEditDialog.new_customer = None
            records.table.setFocus()
            records.table.setCurrentCell(0, 0)
            first_doc = records._rows[records.table.item(0, 0).data(Qt.UserRole)].document_number
            QTest.keyClick(records.table, Qt.Key_Return)
            check("紀錄管理 Enter 開啟", FakeEditDialog.opened[-1] == first_doc,
                  FakeEditDialog.opened[-1])

            # 首頁：雙擊第 1 列
            win.switch_page(0)
            app.processEvents()
            home.quick_by_key["今天"].click()
            doc0 = home.record_at_row(1).document_number
            FakeEditDialog.new_customer = "客戶乙"
            home.table.setCurrentCell(1, 1)
            home.table.cellDoubleClicked.emit(1, 1)
            check("首頁雙擊開啟該列", FakeEditDialog.opened[-1] == doc0, FakeEditDialog.opened[-1])
            check("首頁編輯後同步並保留選取列",
                  home.table.currentRow() == 1
                  and home.record_at_row(1).customer == "客戶乙",
                  f"row={home.table.currentRow()}")
            check("紀錄管理同步首頁的編輯", any(r.customer == "客戶乙" for r in records._rows))
            FakeEditDialog.new_customer = None
            home.table.setFocus()
            home.table.setCurrentCell(0, 0)
            QTest.keyClick(home.table, Qt.Key_Enter)
            check("首頁 Enter 開啟", FakeEditDialog.opened[-1]
                  == home.record_at_row(0).document_number)

            # 快速登打最近登打：放入一筆再雙擊 / Enter
            win.switch_page(win.pages.index(entry))
            app.processEvents()
            rec = next(r for r in ctx.current_records if r.document_number == "SCO-D2-003")
            entry._add_recent(rec)
            FakeEditDialog.new_customer = "客戶丙"
            entry.recent_table.setCurrentCell(0, 1)
            entry.recent_table.cellDoubleClicked.emit(0, 1)
            check("最近登打雙擊開啟", FakeEditDialog.opened[-1] == "SCO-D2-003")
            check("最近登打編輯後同步", entry.recent_table.item(0, 1).text() == "客戶丙")
            check("其他頁同步最近登打的編輯",
                  any(r.customer == "客戶丙" for r in records._rows))
            FakeEditDialog.new_customer = None
            entry.recent_table.setFocus()
            entry.recent_table.setCurrentCell(0, 0)
            n_before = len(FakeEditDialog.opened)
            QTest.keyClick(entry.recent_table, Qt.Key_Return)
            check("最近登打 Enter 開啟", len(FakeEditDialog.opened) == n_before + 1)
            check("統計頁表格沒有雙擊編輯",
                  not any(t.receivers("2cellDoubleClicked(int,int)") > 0
                          for t in stats.findChildren(type(home.table))))
        finally:
            edit_mod.RecordEditDialog = orig_edit
            entry_mod.RecordEditDialog = orig_entry

        print("--- D2 併箱套用客戶名稱歸併 ---")
        from src.utils import helpers
        from src.models.oqc_record import OQCRecord
        mk = lambda c, code, sh="出口": OQCRecord(date=dt(T), customer=c, merged_box=code,
                                                  box_count=1, shipment_type=sh)
        check("全形/半形客戶＋同代號算 1 箱",
              helpers.effective_box_count([mk("客戶A", "M1"), mk("客戶Ａ", "M1")]) == 1)
        check("全形代號與半形代號算 1 箱",
              helpers.effective_box_count([mk("客戶A", "Ｍ１"), mk("客戶A", " m1 ")]) == 1)
        check("不同客戶同代號仍算 2 箱",
              helpers.effective_box_count([mk("客戶A", "M1"), mk("客戶B", "M1")]) == 2)
        check("不同客戶同代號仍會提醒",
              helpers.merged_box_conflict([mk("客戶A", "M1")], mk("客戶B", "M1")) != "")
        check("只差全形半形的客戶不再提醒",
              helpers.merged_box_conflict([mk("客戶A", "M1")], mk(" 客戶Ａ ", "Ｍ1")) == "")
        # 三處一致：寫入兩筆全形/半形併箱
        repo = ctx.make_repository()
        for c, code in (("客戶Z", "Z9"), ("客戶Ｚ", "Ｚ９")):
            repo.add_record(sample_record(90, date=dt(T), month=T.month, customer=c,
                                          merged_box=code, box_count=1,
                                          document_number=f"SCO-Z-{code}"),
                            allow_duplicate=True)
        ctx.reload()
        win.refresh_data_pages()
        home.quick_by_key["今天"].click()
        home.open_full_statistics()
        from src.services import statistics_exporter
        xl = os.path.join(tmp, "stats.xlsx")
        stats.export_to(xl) if hasattr(stats, "export_to") else None
        home_box = home.data_labels["boxes"].text()
        stats_box = stats.cards["box"].text()
        exp_box = None
        if os.path.exists(xl):
            wb = openpyxl.load_workbook(xl, read_only=True)
            for row in wb.worksheets[0].iter_rows(values_only=True):
                if row and row[0] and "箱數" in str(row[0]):
                    exp_box = row[1]
                    break
            wb.close()
        expect_box = 2 + 3 + 1 + 1        # 今天三筆 6 箱 + 併箱 1 箱
        check("首頁箱數(併箱歸併後)", home_box == str(expect_box), home_box)
        check("統計頁箱數一致", stats_box.replace(",", "") == str(expect_box), stats_box)
        check("匯出統計箱數一致", exp_box is not None
              and str(exp_box).replace(",", "") == str(expect_box), str(exp_box))
        win.close()
    finally:
        QMessageBox.information = orig_info
        shutil.rmtree(tmp, ignore_errors=True)

    print(f"\n結果: {state['ok']} 通過 / {state['bad']} 失敗")
    return 0 if state["bad"] == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
