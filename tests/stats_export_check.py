"""統計分析頁第 3 天(GUI, offscreen)：匯出統計 Excel 與首頁一致性檢查。

1. 「匯出統計」按鈕存在；預設檔名 OQC統計_<起日>_<迄日>.xlsx。
2. 各期間匯出的數字＝畫面卡片／表格數字；數值型別為數字；工作表齊全。
3. 空期間(沒有資料)也能匯出；不可覆蓋資料庫檔。
4. 首頁區間統計與統計頁(同一期間)的件數、出口、國內、箱數、數量一致。
5. 匯出後資料庫內容不變(只讀)。

全部使用暫存資料庫、暫存設定檔與假資料，不碰正式設定與資料庫。
執行： QT_QPA_PLATFORM=offscreen python tests/stats_export_check.py
"""
import hashlib
import os
import sys
import tempfile
from datetime import date, datetime, timedelta

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import openpyxl                                     # noqa: E402
from PySide6.QtWidgets import QApplication          # noqa: E402

from src.models.oqc_record import OQCRecord         # noqa: E402
from src.services import statistics_exporter as sx  # noqa: E402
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
                     document_number=f"SCO-{n:05d}",
                     shipment_type=ship, report_type=report,
                     quantity=qty, box_count=box, transport=transport,
                     merged_box=merged)


def build_records():
    recs, n = [], 0
    for back in range(0, 75, 3):                  # 近 75 天每 3 天一批
        d = T - timedelta(days=back)
        for i in range(back % 4 + 1):
            n += 1
            recs.append(mk(d, f"客戶{i}", n, qty=250 * (i + 1), box=i,
                           ship="國內" if i == 2 else "出口",
                           company="公司B" if i % 2 else "公司A",
                           transport="BOAT" if i == 1 else "AIR"))
    n += 1; recs.append(mk(T, "客戶Ｍ", n, box=0, merged="M1"))
    n += 1; recs.append(mk(T, "客戶m ", n, box=0, merged="M1"))   # 併箱＋名稱歸併
    n += 1; recs.append(mk(T, "客戶Z", n, ship="", qty=0, box=0, report=""))
    return recs


def num(text):
    return int(str(text).replace(",", ""))


def table_rows(t):
    return [tuple([t.item(r, 0).text()] +
                  [num(t.item(r, c).text()) for c in range(1, t.columnCount())])
            for r in range(t.rowCount())]


def sheet_rows(ws, ncol):
    return [tuple(c.value for c in row[:ncol]) for row in ws.iter_rows(min_row=2)]


def overview(ws):
    head = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "項目")
    return {ws.cell(r, 1).value: ws.cell(r, 2).value
            for r in range(head + 1, ws.max_row + 1)}


def compare_page_to_file(page, path, tag):
    wb = openpyxl.load_workbook(path)
    check(f"{tag} 工作表齊全", tuple(wb.sheetnames) == sx.SHEET_NAMES,
          f"→ {wb.sheetnames}")
    ov = overview(wb["總覽"])
    c = page.cards
    check(f"{tag} 件數一致", ov["件數"] == num(c["month"].text()))
    check(f"{tag} 出口/國內件數一致",
          ov["出口件數"] == num(c["exp"].text())
          and ov["國內件數"] == num(c["dom"].text()))
    check(f"{tag} 數量一致", ov["數量合計"] == num(c["qty"].toolTip()))
    check(f"{tag} 箱數一致", ov["箱數合計"] == num(c["box"].text()))
    check(f"{tag} 出口/國內箱數一致",
          ov["出口箱數"] == num(c["exp_box"].text())
          and ov["國內箱數"] == num(c["dom_box"].text()))
    check(f"{tag} 數值型別", all(isinstance(ov[k], int) for k in
                                ("件數", "數量合計", "箱數合計")))
    page.customer_scope.setCurrentIndex(1)          # 全部
    QApplication.processEvents()
    screen = sorted(table_rows(page.customer_table))
    filed = sorted(sheet_rows(wb["客戶"], 6))
    check(f"{tag} 客戶表(全部)一致", screen == filed,
          f"→ 畫面 {len(screen)} 列 / 檔案 {len(filed)} 列")
    page.customer_scope.setCurrentIndex(0)
    QApplication.processEvents()
    check(f"{tag} 公司別一致",
          sorted(table_rows(page.company_table)) == sorted(sheet_rows(wb["公司別"], 6)))
    check(f"{tag} 月趨勢一致",
          table_rows(page.trend_table) == sheet_rows(wb["月趨勢"], 6))
    rp = dict(sheet_rows(wb["報告類型"], 2))
    check(f"{tag} 報告類型一致",
          [rp["紙本"], rp["電子"], rp["紙本＋電子"], rp["未填"]] ==
          [num(c[k].text()) for k in ("paper", "elec", "both", "report_none")])
    tr = {r[0]: r for r in sheet_rows(wb["運送方式"], 3)}
    check(f"{tag} 運送方式一致",
          tr["AIR"][1] == num(c["air"].text())
          and tr["BOAT"][1] == num(c["boat"].text())
          and tr["未填運送方式"][1] == num(c["transport_none"].text()))
    return wb


def db_digest(path):
    with open(path, "rb") as f:
        return hashlib.sha256(f.read()).hexdigest()


def main():
    from tests._db_helpers import make_context
    from src.ui.main_window import MainWindow
    app = QApplication.instance() or QApplication([])
    apply_theme(app, False)
    tmp = tempfile.mkdtemp(prefix="oqc_stats_export_")
    out = os.path.join(tmp, "out")
    os.makedirs(out)
    ctx = make_context(tmp, build_records())
    digest = db_digest(ctx.db_path)

    win = MainWindow(ctx)
    page = win.stats
    win.switch_page(win.pages.index(page))
    app.processEvents()

    print("--- 1) 按鈕與預設檔名 ---")
    check("有「匯出統計」按鈕", page.btn_export.text() == "匯出統計")
    page.set_period("本月", save=False)
    want = f"OQC統計_{T.replace(day=1):%Y%m%d}_{T:%Y%m%d}.xlsx"
    check("預設檔名", sx.default_filename(page.last_snapshot) == want,
          f"→ {sx.default_filename(page.last_snapshot)}")

    print("--- 2) 各期間：匯出＝畫面 ---")
    for key in ("本月", "上月", "本季", "今年", "全部"):
        page.set_period(key, save=False)
        app.processEvents()
        path = page.export_to(os.path.join(out, f"{key}.xlsx"), quiet=True)
        check(f"{key} 匯出成功", path is not None and os.path.exists(path))
        if path:
            compare_page_to_file(page, path, key)
    page.set_period("自訂", T - timedelta(days=40), T - timedelta(days=5), save=False)
    path = page.export_to(os.path.join(out, "custom"), quiet=True)
    check("自訂期間匯出(自動補 .xlsx)", path and path.endswith(".xlsx"))
    if path:
        wb = compare_page_to_file(page, path, "自訂")
        check("客戶表有『合併的寫法』欄", wb["客戶"].cell(1, 7).value == "合併的寫法")
    page.set_period("本月", save=False)
    wb = openpyxl.load_workbook(page.export_to(os.path.join(out, "m.xlsx"), quiet=True))
    merged = {r[0]: r[6] for r in wb["客戶"].iter_rows(min_row=2, values_only=True)}
    check("客戶名稱歸併並列出寫法",
          any(v and "客戶Ｍ" in v and "客戶m" in v for v in merged.values()),
          f"→ {[v for v in merged.values() if v]}")

    print("--- 3) 空期間、不可覆蓋資料庫 ---")
    page.set_period("自訂", date(2001, 1, 1), date(2001, 1, 31), save=False)
    path = page.export_to(os.path.join(out, "empty.xlsx"), quiet=True)
    check("空期間匯出不崩潰", path is not None)
    if path:
        wb = openpyxl.load_workbook(path)
        check("空期間：件數 0、客戶表只有表頭",
              overview(wb["總覽"])["件數"] == 0 and wb["客戶"].max_row == 1)
    check("不可覆蓋資料庫檔", page.export_to(ctx.db_path, quiet=True) is None)

    print("--- 4) 首頁區間統計 vs 統計頁 ---")
    home = win.home
    win.switch_page(win.pages.index(home))
    for days, idx in ((1, 0), (7, 1), (30, 2)):
        home._month_span = 0
        home._end_date = T
        home._sync_date_edit(T)
        home._sync_range_edit(idx)
        home.refresh_data()
        hl = home.data_labels
        page.set_period("自訂", T - timedelta(days=days - 1), T, save=False)
        c = page.cards
        same = (num(hl["range"].text()) == num(c["month"].text())
                and num(hl["export"].text()) == num(c["exp"].text())
                and num(hl["domestic"].text()) == num(c["dom"].text())
                and num(hl["boxes"].text()) == num(c["box"].text())
                and num(hl["quantity"].toolTip()) == num(c["qty"].toolTip()))
        check(f"近 {days} 天：件數/出口/國內/箱數/數量一致", same,
              f"→ 首頁 {hl['range'].text()}/{hl['boxes'].text()}/{hl['quantity'].toolTip()}"
              f" 統計 {c['month'].text()}/{c['box'].text()}/{c['qty'].toolTip()}")
    home.apply_quick_filter(0, is_month=True)
    page.set_period("本月", save=False)
    check("本月：首頁與統計頁件數/箱數/數量一致",
          num(home.data_labels["range"].text()) == num(page.cards["month"].text())
          and num(home.data_labels["boxes"].text()) == num(page.cards["box"].text())
          and num(home.data_labels["quantity"].toolTip())
          == num(page.cards["qty"].toolTip()))
    home._month_span = 0
    home._sync_range_edit(3)                      # 全部
    home.refresh_data()
    page.set_period("全部", save=False)
    check("全部：首頁與統計頁件數/箱數/數量一致",
          num(home.data_labels["range"].text()) == num(page.cards["month"].text())
          and num(home.data_labels["boxes"].text()) == num(page.cards["box"].text())
          and num(home.data_labels["quantity"].toolTip())
          == num(page.cards["qty"].toolTip()))

    print("--- 5) 只讀 ---")
    check("匯出後資料庫內容不變", db_digest(ctx.db_path) == digest)

    win.close()
    print(f"\n暫存資料夾：{tmp}")
    print("RESULT:", "PASS" if not fails else f"FAIL {len(fails)} 項 → {fails}")
    return 0 if not fails else 1


if __name__ == "__main__":
    sys.exit(main())
