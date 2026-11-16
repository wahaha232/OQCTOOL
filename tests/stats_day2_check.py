"""統計分析頁第 2 天(GUI, offscreen)：上一期比較、排序、前 12/全部、報告類型、
運送方式、月趨勢，以及 1366×768 / 1920×1080 版面檢查與截圖。

全部使用暫存資料庫、暫存設定檔與假資料，不碰正式設定與資料庫。
截圖存到暫存資料夾(執行結果會印出路徑)。
執行： QT_QPA_PLATFORM=offscreen python tests/stats_day2_check.py
"""
import os
import sys
import tempfile
from datetime import date, datetime, timedelta

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import Qt                       # noqa: E402
from PySide6.QtWidgets import QApplication, QLabel  # noqa: E402

from src.models.oqc_record import OQCRecord         # noqa: E402
from src.ui.theme import apply_theme                # noqa: E402

fails = []
T = date.today()


def check(label, cond, extra=""):
    print(f"  [{'OK ' if cond else 'FAIL'}] {label} {extra}")
    if not cond:
        fails.append(label)


def mk(d, cust, n, ship="出口", qty=100, box=1, transport="AIR",
       report="電子", company="公司A", merged=""):
    return OQCRecord(month=d.month, date=datetime(d.year, d.month, d.day),
                     customer=cust, company=company,
                     document_number=f"SCO-{cust}-{d:%Y%m%d}-{n}",
                     shipment_type=ship, report_type=report,
                     quantity=qty, box_count=box, transport=transport,
                     merged_box=merged)


def build_records():
    recs = []
    n = 0
    # 本月：15 位客戶，客戶i 有 i+1 筆(客戶14 最多)
    for i in range(15):
        for _ in range(i + 1):
            n += 1
            recs.append(mk(T, f"客戶{i:02d}", n, qty=10 * (15 - i), box=1,
                           company="公司A" if i % 2 else "公司B"))
    # 本月報告類型／運送方式樣本
    n += 1; recs.append(mk(T, "客戶X", n, report="紙本", transport="BOAT", box=0, merged="M1"))
    n += 1; recs.append(mk(T, "客戶X", n, report="紙本+電子", transport="BOAT", box=0, merged="M1"))
    n += 1; recs.append(mk(T, "客戶X", n, report="", transport=""))
    n += 1; recs.append(mk(T, "客戶X", n, report="紙本＋電子", ship="國內", transport=""))
    # 上月同期：4 筆
    prev = (T.replace(day=1) - timedelta(days=1)).replace(day=1)
    for k in range(4):
        n += 1
        recs.append(mk(prev, "客戶Y", n, qty=50, box=2))
    return recs


def _squashed(frames):
    """回傳文字被壓扁的標籤(換行標籤以目前寬度所需高度判斷)。"""
    bad = []
    for key, fr in frames:
        if not fr.isVisible():
            continue
        for lbl in fr.findChildren(QLabel):
            if not lbl.isVisible():
                continue
            need = (lbl.heightForWidth(lbl.width()) if lbl.wordWrap()
                    else lbl.sizeHint().height())
            if lbl.height() < need - 1:
                bad.append(f"{key}:{lbl.height()}<{need}")
    return bad


def main():
    from tests._db_helpers import make_context
    from src.ui.main_window import MainWindow
    app = QApplication.instance() or QApplication([])
    apply_theme(app, False)
    tmp = tempfile.mkdtemp(prefix="oqc_stats_day2_")
    recs = build_records()
    ctx = make_context(tmp, recs)
    total_now = sum(1 for r in recs if r.date.date() == T)

    win = MainWindow(ctx)
    page = win.stats
    win.switch_page(win.pages.index(page))
    page.set_period("本月", save=False)
    app.processEvents()

    print("--- 1) 上一期比較 ---")
    cmp_txt = page.card_frames["month"]._cmp.text()
    diff = total_now - 4
    want = f"+{diff:,}（{diff * 100 / 4:+.1f}%）"
    check("件數卡顯示與上一期相比", want in cmp_txt, f"→ {cmp_txt!r} 期望含 {want}")
    check("箱數卡有比較列", page.card_frames["box"]._cmp.text().startswith("與上一期相比"))
    check("數量卡有比較列", page.card_frames["qty"]._cmp.text().startswith("與上一期相比"))
    check("期間列顯示上一期", "上一期：" in page.period_label.text(),
          f"→ {page.period_label.text()!r}")
    page.set_period("全部", save=False)
    check("全部期間：不顯示比較", page.card_frames["month"]._cmp.text() == "")
    page.set_period("上月", save=False)
    check("上月(上一期為 0)：百分比顯示「—」",
          "（—）" in page.card_frames["month"]._cmp.text(),
          f"→ {page.card_frames['month']._cmp.text()!r}")
    page.set_period("本月", save=False)

    print("--- 2) 客戶表：欄位、預設排序、前 12／全部 ---")
    ct = page.customer_table
    heads = [ct.horizontalHeaderItem(i).text() for i in range(ct.columnCount())]
    check("客戶表欄位", heads == ["客戶名稱", "件數", "出口", "國內", "箱數", "數量"],
          f"→ {heads}")
    check("預設前 12 名", ct.rowCount() == 12, f"→ {ct.rowCount()}")
    counts = [int(ct.item(r, 1).text().replace(",", "")) for r in range(ct.rowCount())]
    check("預設依件數降冪", counts == sorted(counts, reverse=True), f"→ {counts}")
    check("第一名為客戶14", ct.item(0, 0).text() == "客戶14")
    page.customer_scope.setCurrentIndex(1)
    app.processEvents()
    # 本月客戶：客戶00～客戶14(15 位)＋客戶X ＝ 16 位(客戶Y 只在上月)
    check("切換全部 → 16 位", ct.rowCount() == 16, f"→ {ct.rowCount()}")
    check("標題顯示全部", "全部 16 位" in page.customer_title.text(),
          f"→ {page.customer_title.text()!r}")
    # 點表頭：數量欄(第 5 欄)
    ct.horizontalHeader().sectionClicked.emit(5)
    ct.sortItems(5, Qt.AscendingOrder)
    qtys = [int(ct.item(r, 5).text().replace(",", "")) for r in range(ct.rowCount())]
    check("依數量升冪(數值排序，非文字)", qtys == sorted(qtys), f"→ {qtys[:6]}…")
    ct.sortItems(0, Qt.AscendingOrder)
    names = [ct.item(r, 0).text() for r in range(ct.rowCount())]
    check("依名稱排序", names == sorted(names, key=str.casefold))
    page.refresh_data()
    check("重新整理後保留使用者排序欄",
          ct.horizontalHeader().sortIndicatorSection() == 0)
    page.customer_scope.setCurrentIndex(0)
    ct.sortItems(1, Qt.DescendingOrder)
    app.processEvents()
    check("切回前 12 名", ct.rowCount() == 12)

    print("--- 3) 公司表 ---")
    cpt = page.company_table
    heads = [cpt.horizontalHeaderItem(i).text() for i in range(cpt.columnCount())]
    check("公司表欄位", heads == ["公司", "件數", "出口", "國內", "箱數", "數量"],
          f"→ {heads}")
    cpt.sortItems(4, Qt.AscendingOrder)
    boxes = [int(cpt.item(r, 4).text().replace(",", "")) for r in range(cpt.rowCount())]
    check("公司表可依箱數排序", boxes == sorted(boxes), f"→ {boxes}")

    print("--- 4) 報告類型、運送方式 ---")
    c = page.cards
    check("紙本 = 1", c["paper"].text() == "1", f"→ {c['paper'].text()}")
    check("紙本＋電子 = 2(半形併入)", c["both"].text() == "2", f"→ {c['both'].text()}")
    check("未填 = 1", c["report_none"].text() == "1", f"→ {c['report_none'].text()}")
    check("電子 = 本月其餘", c["elec"].text() == str(total_now - 4),
          f"→ {c['elec'].text()}")
    check("BOAT 件數 = 2", c["boat"].text() == "2")
    check("BOAT 箱數 = 1(併箱去重)",
          page.card_frames["boat"]._sub.text() == "箱數 1",
          f"→ {page.card_frames['boat']._sub.text()!r}")
    check("出口未填運送方式 = 1", c["transport_none"].text() == "1")

    print("--- 5) 月趨勢 ---")
    tt = page.trend_table
    check("本月 → 最近 12 個月", tt.rowCount() == 12, f"→ {tt.rowCount()}")
    check("最後一列為本月", tt.item(11, 0).text() == f"{T.year}/{T.month:02d}")
    check("本月件數", tt.item(11, 1).text() == str(total_now))
    check("趨勢規則說明", "最近 12 個月" in page.trend_rule.text())

    print("--- 6) 版面 1366×768 / 1920×1080 ---")
    shot_dir = os.path.join(tmp, "shots")
    os.makedirs(shot_dir, exist_ok=True)
    for (w, h) in ((1366, 768), (1920, 1080)):
        win.resize(w, h)
        win.show()
        app.processEvents()
        tag = f"{w}x{h}"
        check(f"{tag} 視窗尺寸", win.width() == w and win.height() == h,
              f"→ {win.width()}x{win.height()}")
        page.tabs.setCurrentIndex(1)
        app.processEvents()
        squashed = _squashed((k, page.card_frames[k])
                             for k in ("month", "exp", "dom", "qty", "box"))
        check(f"{tag} 摘要卡文字未被壓扁", not squashed, f"→ {squashed}")
        check(f"{tag} 期間列按鈕完整",
              all(b.width() >= b.sizeHint().width() - 2
                  for b in page.period_buttons.values()))
        check(f"{tag} 頁面未被壓到最小尺寸以下",
              page.height() >= page.minimumSizeHint().height(),
              f"→ {page.height()} / min {page.minimumSizeHint().height()}")
        for i in range(page.tabs.count()):
            page.tabs.setCurrentIndex(i)
            app.processEvents()
            name = page.tabs.tabText(i)
            if i == 0:
                bad = _squashed((k, page.card_frames[k]) for k in
                                ("exp_box", "dom_box", "air", "boat",
                                 "transport_none", "paper", "elec", "both",
                                 "report_none"))
                check(f"{tag} 總覽卡片完整", not bad, f"→ {bad}")
            elif name == "圖表":                     # v1.11.0 新增的圖表分頁
                check(f"{tag} 月趨勢圖可見", page.chart_trend.isVisible()
                      and page.chart_trend.width() > 300 and page.chart_trend.height() >= 240,
                      f"→ {page.chart_trend.width()}x{page.chart_trend.height()}")
            else:
                table = {"客戶": page.customer_table, "公司": page.company_table,
                         "月趨勢": page.trend_table}[name]
                vis = table.viewport().height() // 24
                check(f"{tag} {name}表可見 ≥ 6 列", vis >= 6,
                      f"→ 約 {vis} 列（表格高 {table.height()}px）")
            path = os.path.join(shot_dir, f"stats_{tag}_{i}_{name}.png")
            win.grab().save(path)
        print(f"  {tag}：統計頁 {page.width()}x{page.height()}，"
              f"分頁區 {page.tabs.width()}x{page.tabs.height()}")
    page.tabs.setCurrentIndex(0)
    print("  截圖資料夾：", shot_dir)
    win.hide()

    print()
    if fails:
        print(f"FAILED {len(fails)}: {fails}")
        return 1
    print("STATS DAY2 CHECK OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
