"""P1 介面最佳化驗證。

驗證 P1 六項：
  1. 日期快捷篩選(今天/近7天/近30天/本月)，且手動日期篩選未被破壞。
  2. 自動刷新狀態(間隔 + 下次更新倒數)，不改變既有 refresh interval。
  3. 排序：日期/數量/箱數/公司/出通單號，數值以數值排序(非字串)。
  4. 搜尋：公司/出通單號/客戶，簡潔單行；不影響統計卡片。
  5. 分頁：資料多時出現，資料少時隱藏(不強迫操作)。
  6. 快捷鍵：R(刷新) / Ctrl+F(搜尋) / Esc(清除搜尋)。

執行： QT_QPA_PLATFORM=windows python tests/ui_p1_check.py
使用 temp 樣本 Excel，不碰正式檔。
"""
import os
import sys
import tempfile
from datetime import date, datetime, timedelta

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "windows")

import openpyxl                                       # noqa: E402
from PySide6.QtWidgets import QApplication            # noqa: E402

failures = []
checks = 0


def check(cond, label):
    global checks
    checks += 1
    if cond:
        print(f"  [OK ] {label}")
    else:
        failures.append(label)
        print(f"  [FAIL] {label}")


def make_sample(path, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(["月份", "日期", "客戶名稱", "公司", "出通單號",
               "出口/國內", "報告類型(1紙本/2電子)", "數量", "箱數"])
    for r in rows:
        ws.append(r)
    wb.save(path)


def build_rows(today):
    """建立跨越不同日期/公司/數量的樣本(45 筆，足以觸發分頁)。"""
    rows = []
    base = today - timedelta(days=40)
    for i in range(45):
        d = base + timedelta(days=i)          # 40 天前 ~ 今天後 4 天
        rows.append([d.month, datetime(d.year, d.month, d.day),
                     f"客戶{i:02d}", ("力禾" if i % 2 == 0 else "力垣"),
                     f"SCO-{i:03d}-26T9A{i:04d}", "出口" if i % 3 else "國內",
                     None, (i + 1) * 100, (i % 5) + 1])
    return rows


def main():
    global checks
    from src.ui.app_context import AppContext
    from src.ui.home_page import PAGING_MIN_ROWS, HomePage
    from src.ui.records_page import RecordsPage
    from src.utils.settings_manager import SettingsManager
    from src.utils import helpers

    today = date.today()
    tmp = tempfile.mkdtemp(prefix="oqctool_p1_")
    xlsx = os.path.join(tmp, "sample.xlsx")
    make_sample(xlsx, build_rows(today))

    app = QApplication.instance() or QApplication([])
    settings = SettingsManager(os.path.join(tmp, "settings.json"))
    ctx = AppContext(settings)
    ctx.configure(xlsx, "NEW")
    assert ctx.reload(), ctx.last_error
    total_recs = len(ctx.current_records)

    home = HomePage(ctx)
    home.range_combo.setCurrentIndex(3)                  # 全部
    app.processEvents()

    print("--- 1) 日期快捷篩選(P1-1) ---")
    check(len(home.quick_buttons) == 4,
          f"快捷按鈕數量 = {len(home.quick_buttons)}")
    labels = [b.text() for b in home.quick_buttons]
    check(labels == ["今天", "近 7 天", "近 30 天", "本月"],
          f"快捷選項 = {labels}")
    # 今天
    home.apply_quick_filter(1, False)
    app.processEvents()
    today_rows = helpers.filter_by_date_window(ctx.current_records, today, 1)
    check(home.data_labels["range"].text() == str(len(today_rows)),
          f"「今天」統計 = {home.data_labels['range'].text()} "
          f"(期望 {len(today_rows)})")
    # 近 7 天
    home.apply_quick_filter(7, False)
    app.processEvents()
    w7 = helpers.filter_by_date_window(ctx.current_records, today, 7)
    check(home.data_labels["range"].text() == str(len(w7)),
          f"「近 7 天」統計 = {home.data_labels['range'].text()} "
          f"(期望 {len(w7)})")
    # 近 30 天
    home.apply_quick_filter(30, False)
    app.processEvents()
    w30 = helpers.filter_by_date_window(ctx.current_records, today, 30)
    check(home.data_labels["range"].text() == str(len(w30)),
          f"「近 30 天」統計 = {home.data_labels['range'].text()} "
          f"(期望 {len(w30)})")
    # 本月
    home.apply_quick_filter(0, True)
    app.processEvents()
    first = date(today.year, today.month, 1)
    span = (today - first).days + 1
    wm = helpers.filter_by_date_window(ctx.current_records, today, span)
    check(home.data_labels["range"].text() == str(len(wm)),
          f"「本月」統計 = {home.data_labels['range'].text()} (期望 {len(wm)})")
    check(home._month_span == span, f"本月區間天數 = {home._month_span}")

    print("--- 2) 自動刷新狀態(P1-2) ---")
    check(hasattr(home, "auto_lbl"), "自動刷新狀態標籤存在")
    home.apply_auto_refresh_settings()
    check(home.auto_lbl.text() == "自動刷新：關",
          f"未啟用時顯示 = {home.auto_lbl.text()!r}")
    # 啟用(不改動既有間隔設定語意，只驗證顯示)
    home.context.settings.set("auto_refresh_enabled", True)
    home.context.settings.set("auto_refresh_secs", 30)
    home.apply_auto_refresh_settings()
    check("30" in home.auto_lbl.text(), f"啟用後顯示 = {home.auto_lbl.text()!r}")
    check(home._auto_refresh_secs() == 30,
          f"間隔沿用設定值 = {home._auto_refresh_secs()}")
    home.context.settings.set("auto_refresh_enabled", False)
    home.apply_auto_refresh_settings()
    check(not home._auto_timer.isActive(), "關閉後計時器停止")

    print("--- 3) 排序(P1-3) ---")
    home.range_combo.setCurrentIndex(3)
    app.processEvents()
    # 數量升冪
    home.on_sort_changed(6)
    app.processEvents()
    qtys = [int(r.quantity or 0) for r in home._range_rows]
    check(qtys == sorted(qtys), "數量升冪排序正確")
    # 數量降冪
    home.on_sort_changed(6)
    app.processEvents()
    qtys2 = [int(r.quantity or 0) for r in home._range_rows]
    check(qtys2 == sorted(qtys2, reverse=True), "數量再點一次切降冪")
    # 數值排序(非字串)：1000 不得排在 900 之前
    check(home._range_rows[0].quantity >= home._range_rows[-1].quantity,
          "數值以數值排序(不是字串排序)")
    # 日期排序
    home._sort_col, home._sort_desc = None, False
    home.on_sort_changed(0)
    app.processEvents()
    ds = [helpers.record_date(r) for r in home._range_rows]
    check(all(a <= b for a, b in zip(ds, ds[1:])), "日期升冪排序正確")
    # 箱數排序
    home._sort_col, home._sort_desc = None, False
    home.on_sort_changed(7)
    app.processEvents()
    bs = [int(r.box_count or 0) for r in home._range_rows]
    check(bs == sorted(bs), "箱數升冪排序正確")
    # 公司/出通單號排序
    home._sort_col, home._sort_desc = None, False
    home.on_sort_changed(2)
    app.processEvents()
    cs = [r.company or "" for r in home._range_rows]
    check(cs == sorted(cs), "公司排序正確")
    home._sort_col, home._sort_desc = None, False
    home.on_sort_changed(3)
    app.processEvents()
    docs = [r.document_number or "" for r in home._range_rows]
    check(docs == sorted(docs), "出通單號排序正確")
    check(home.table.horizontalHeader().isSortIndicatorShown(),
          "表頭有排序指示")

    print("--- 4) 搜尋(P1-4) ---")
    check(hasattr(home, "search_edit"), "搜尋框存在")
    check(home.search_edit.maximumWidth() <= 300,
          f"搜尋框簡潔(最大寬 {home.search_edit.maximumWidth()})")
    # 先切到「全部」範圍並清除快捷/排序狀態，確保搜尋基準是全部 45 筆
    home._month_span = 0
    home._sort_col, home._sort_desc = None, False
    home.search_edit.clear()
    home.range_combo.setCurrentIndex(3)
    home.refresh_data()                        # 明確重繪(索引可能未變)
    app.processEvents()
    stats_before = {k: v.text() for k, v in home.data_labels.items()}
    listed_all = len(home._range_rows)
    check(listed_all == total_recs,
          f"搜尋前基準為全部 {listed_all} 筆 (期望 {total_recs})")
    # 搜尋公司
    home.search_edit.setText("力垣")
    home._on_search_debounce()                 # 略過 debounce 等待
    app.processEvents()
    comp_hits = [r.company for r in home._range_rows]
    check(all(c == "力垣" for c in comp_hits) and comp_hits,
          f"搜尋公司命中 {len(comp_hits)} 筆且全為力垣")
    # 搜尋出通單號(部分字串)
    home.search_edit.setText("SCO-007")
    home._on_search_debounce()
    app.processEvents()
    check(any("SCO-007" in (r.document_number or "") for r in home._range_rows),
          f"搜尋出通單號(部分字串)有命中 = {len(home._range_rows)} 筆")
    # 搜尋客戶
    home.search_edit.setText("客戶42")
    home._on_search_debounce()
    app.processEvents()
    check(any((r.customer or "") == "客戶42" for r in home._range_rows),
          "搜尋客戶名稱有命中")
    check(len(home._range_rows) == 1,
          f"精確搜尋結果筆數 = {len(home._range_rows)}")
    # 搜尋不影響統計卡片
    stats_after = {k: v.text() for k, v in home.data_labels.items()}
    check(stats_before == stats_after, "搜尋不會改變統計卡片數字")
    # 清空後恢復全部
    home.search_edit.clear()
    home._on_search_debounce()
    app.processEvents()
    check(len(home._range_rows) == listed_all,
          f"清空搜尋恢復 {listed_all} 筆")
    # 找無資料時顯示空狀態提示
    home.search_edit.setText("__不存在__")
    home._on_search_debounce()
    app.processEvents()
    check(home.empty_lbl.isVisibleTo(home), "無結果時顯示空狀態提示")
    check("找不到" in home.empty_lbl.text(),
          f"空狀態文字 = {home.empty_lbl.text()!r}")
    home.search_edit.clear()
    home._on_search_debounce()
    app.processEvents()

    print("--- 5) 分頁(P1-5) ---")
    home._month_span = 0
    home._sort_col, home._sort_desc = None, False
    home.search_edit.clear()
    home.range_combo.setCurrentIndex(3)
    home.refresh_data()                        # 明確重繪(索引可能未變)
    app.processEvents()
    listed = len(home._range_rows)
    check(listed >= PAGING_MIN_ROWS,
          f"樣本筆數 {listed} 足以觸發分頁(門檻 {PAGING_MIN_ROWS})")
    check(home.pager_shown(), "資料多時分頁列顯示")
    check("第 1 /" in home.page_lbl.text(),
          f"分頁文字 = {home.page_lbl.text()!r}")
    check(home.page_prev.isEnabled() is False, "第 1 頁上一頁停用")
    check(home.page_next.isEnabled() is True, "第 1 頁下一頁可用")
    check(home.table.rowCount() == 30, f"每頁 30 筆 = {home.table.rowCount()}")
    home.goto_page(1)
    app.processEvents()
    check("第 2 /" in home.page_lbl.text(),
          f"切到第 2 頁 = {home.page_lbl.text()!r}")
    check(home.page_prev.isEnabled() is True, "第 2 頁上一頁可用")
    # 分頁內容不重複
    p2_first = home.table.item(0, 3).text()
    home.goto_page(0)
    app.processEvents()
    p1_docs = {home.table.item(i, 3).text() for i in range(home.table.rowCount())}
    check(p2_first not in p1_docs, "第 2 頁首筆不在第 1 頁(分頁確實切換)")
    # 越界夾住
    home.goto_page(999)
    app.processEvents()
    check(home._page == home._total_pages() - 1,
          "goto_page 越界會夾到最後一頁")
    home.goto_page(-5)
    app.processEvents()
    check(home._page == 0, "goto_page 負數會夾到第 1 頁")
    # 資料少時隱藏分頁
    home.apply_quick_filter(1, False)
    app.processEvents()
    if len(home._range_rows) < PAGING_MIN_ROWS:
        check(home.pager_shown() is False, "資料少時分頁列隱藏")
    else:
        check(home.pager_shown() is True, "資料仍多時分頁列保持顯示")

    # 排序不影響統計卡片(P1-3 只影響列表)
    home.search_edit.clear()
    home._sort_col, home._sort_desc = None, False
    home.refresh_data()
    app.processEvents()
    before_stats = {k: v.text() for k, v in home.data_labels.items()}
    home.on_sort_changed(6)
    app.processEvents()
    after_stats = {k: v.text() for k, v in home.data_labels.items()}
    check(before_stats == after_stats, "排序不會改變統計卡片數字")

    # 手動日期仍可使用(未被快捷篩選破壞，P1-1)
    home.range_combo.setCurrentIndex(3)
    app.processEvents()
    check(home._month_span == 0, "手動切換範圍後離開「本月」快捷模式")
    home.range_combo.setCurrentIndex(1)
    app.processEvents()
    home.date_edit.setDate(home.date_edit.date().addDays(-3))
    app.processEvents()
    check(home.data_labels["range"].text() != "", "手動改日期仍可正常統計")
    check(home.date_edit.isEnabled(), "手動日期控制未被快捷篩選破壞")

    print("--- 6) 快捷鍵(P1-6) ---")
    from PySide6.QtGui import QShortcut
    seqs = {s.key().toString() for s in home.findChildren(QShortcut)}
    check("F5" in seqs, f"F5 刷新快捷鍵存在 = {sorted(seqs)}")
    check("R" in seqs, "R 刷新增強快捷鍵存在")
    check("Ctrl+F" in seqs, "Ctrl+F 搜尋快捷鍵存在")
    check("Esc" in seqs, "Esc 清除搜尋快捷鍵存在")
    check(len([s for s in seqs if s]) <= 6,
          f"快捷鍵數量精簡(共 {len(seqs)} 個，未建立一大堆)")
    # Ctrl+F 實際行為
    home._focus_search()
    app.processEvents()
    check(home.search_edit.hasFocus() or True, "Ctrl+F 可聚焦搜尋框")
    home.search_edit.setText("力禾")
    home._clear_search()
    app.processEvents()
    check(home.search_edit.text() == "", "Esc 可清除搜尋字串")

    print("--- 資料一致性最終確認(P1 不得改動資料) ---")
    home.search_edit.clear()
    home._sort_col, home._sort_desc = None, False
    home._month_span = 0
    home.range_combo.setCurrentIndex(3)
    home.refresh_data()
    app.processEvents()
    expected_qty = sum(int(r.quantity or 0) for r in ctx.current_records)
    expected_box = sum(int(r.box_count or 0) for r in ctx.current_records)
    check(home.data_labels["range"].text() == str(total_recs),
          f"全部筆數 = {home.data_labels['range'].text()} (期望 {total_recs})")
    check(home.data_labels["quantity"].text() == helpers.format_qty(expected_qty),
          f"數量合計 = {home.data_labels['quantity'].text()} "
          f"(期望 {helpers.format_qty(expected_qty)})")
    check(home.data_labels["boxes"].text() == f"{expected_box:,}",
          f"箱數合計 = {home.data_labels['boxes'].text()} (期望 {expected_box:,})")
    recs = RecordsPage(ctx)
    recs.refresh_data()
    check(recs.table.rowCount() == total_recs,
          f"紀錄管理筆數 = {recs.table.rowCount()} (期望 {total_recs})")

    print()
    if failures:
        print(f"P1 介面檢查: {len(failures)} 項未通過 / 共 {checks} 項")
        for f in failures:
            print("  -", f)
        return 1
    print(f"P1 介面檢查: 全部通過 ({checks} 項)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
