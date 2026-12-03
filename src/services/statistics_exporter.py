"""
StatisticsExporter — 匯出統計 Excel(2026/11 統計改善第 3 天)
============================================================
把統計分析頁「目前所選期間」的統計結果寫成一個**新的** .xlsx 檔；
不寫回任何既有檔案(資料庫、舊的正式 Excel 皆不動)，也不修改任何紀錄。

資料來源：
  一律由統計頁畫面用的同一個 ``StatisticsService`` 物件(已 set_period)
  經 ``build_snapshot`` 取數字，所以匯出內容與畫面數字完全一致。

工作表：
  - 總覽：期間、上一期期間、各卡片數字、與上一期比較、資料完整度提示
  - 客戶：全部客戶(不只前 12 名)；名稱用歸併後的顯示名稱，另一欄列出被合併的寫法
  - 公司別、月趨勢、報告類型、運送方式
數字一律寫成數值(不是文字)；比較百分比寫成小數並套用 0.0% 格式，
上一期為 0 時百分比留空白。各表頭以粗體顯示並凍結。
"""
from __future__ import annotations

import os
from dataclasses import dataclass, field
from datetime import date, datetime

import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from src.services.statistics_service import (StatisticsService,
                                             format_period)
from src.utils import helpers

SHEET_NAMES = ("總覽", "客戶", "公司別", "月趨勢", "報告類型", "運送方式")
SUMMARY_HEADERS = ["件數", "出口", "國內", "箱數", "數量"]
TREND_HEADERS = ["月份", "件數", "出口件數", "國內件數", "箱數", "數量"]
OVERVIEW_HEADERS = ["項目", "本期", "上一期", "增減", "增減(%)", "說明"]
NUMBER_FORMAT = "#,##0"
PERCENT_FORMAT = "0.0%"
SIGNED_FORMAT = "+#,##0;-#,##0;0"


@dataclass
class StatsSnapshot:
    """某一期間的全部統計數字(畫面與匯出共用)。"""
    period_key: str
    period_text: str
    prev_text: str                       # 上一期期間文字；全部期間為 ""
    start: date | None
    end: date | None
    count: int = 0
    export_count: int = 0
    domestic_count: int = 0
    quantity: int = 0
    box: int = 0
    export_box: int = 0
    domestic_box: int = 0
    compare: dict | None = None          # {"count"/"box"/"qty": compare_values}
    completeness: dict = field(default_factory=dict)
    date_anomalies: int = 0
    customers: list = field(default_factory=list)   # (名稱, 件數, 出口, 國內, 箱數, 數量)
    customer_variants: dict = field(default_factory=dict)  # 顯示名 → [寫法…]
    companies: list = field(default_factory=list)
    trend: list = field(default_factory=list)        # (月份, 件數, 出口, 國內, 箱數, 數量)
    trend_rule: str = ""
    report_types: dict = field(default_factory=dict)  # 紙本/電子/紙本＋電子/未填
    transport: dict = field(default_factory=dict)     # AIR/BOAT {"count","box"}, 未填


def trend_rule_text(service: StatisticsService) -> str:
    months, in_period = service.trend_months()
    if in_period:
        return "所選期間涵蓋的每個月一列（只計期間內的日子）。"
    span = (f"{months[0][0]}/{months[0][1]:02d}～"
            f"{months[-1][0]}/{months[-1][1]:02d}") if months else ""
    return f"所選期間少於 2 個月，改顯示最近 12 個月（整月計算）：{span}"


def build_snapshot(service: StatisticsService, period_key: str,
                   prev_start=None, prev_end=None) -> StatsSnapshot:
    """由「已 set_period 的 StatisticsService」取出全部統計數字。

    統計頁畫面與匯出都呼叫這裡，避免兩邊各算一套。
    """
    s = service
    sh = s.shipment_stats()
    bx = s.box_count_by_shipment()
    cmp = s.compare_previous(prev_start, prev_end)
    extra, _dates = helpers.find_out_of_window_dates(s.all_records, s.today)
    variants = dict(s.merged_customer_groups())
    return StatsSnapshot(
        period_key=period_key,
        period_text=s.period_text,
        prev_text=(format_period(prev_start, prev_end)
                   if cmp is not None else ""),
        start=s.period_start, end=s.period_end,
        count=s.period_count(),
        export_count=sh["出口"], domestic_count=sh["國內"],
        quantity=s.total_quantity(), box=s.total_box_count(),
        export_box=bx["出口"], domestic_box=bx["國內"],
        compare=cmp,
        completeness=s.completeness(),
        date_anomalies=len(extra),
        customers=s.customer_summary(top=None),
        customer_variants=variants,
        companies=s.company_summary(),
        trend=s.month_trend(),
        trend_rule=trend_rule_text(s),
        report_types=s.report_type_counts(),
        transport=s.transport_summary(),
    )


def default_filename(snap: StatsSnapshot, today: date | None = None) -> str:
    """預設檔名「OQC統計_<起日>_<迄日>.xlsx」(日期 YYYYMMDD)。

    全部期間沒有起訖日 → 「OQC統計_全部期間_<今天>.xlsx」。
    """
    if snap.start is not None and snap.end is not None:
        return f"OQC統計_{snap.start:%Y%m%d}_{snap.end:%Y%m%d}.xlsx"
    if snap.start is not None:
        return f"OQC統計_{snap.start:%Y%m%d}起.xlsx"
    if snap.end is not None:
        return f"OQC統計_至{snap.end:%Y%m%d}.xlsx"
    t = today or date.today()
    return f"OQC統計_全部期間_{t:%Y%m%d}.xlsx"


# ---------------------------------------------------------------------- #
# 寫檔
# ---------------------------------------------------------------------- #
def _text_width(value) -> int:
    """估計儲存格顯示寬度(中日韓全形字算 2)。"""
    if value is None:
        return 0
    if isinstance(value, (int, float)):
        return len(f"{value:,.0f}") + 2
    if isinstance(value, datetime):
        return 19
    w = 0
    for ch in str(value):
        w += 2 if ord(ch) > 0x2E80 else 1
    return w


def _autosize(ws, min_width: int = 8, max_width: int = 60):
    widths: dict[int, int] = {}
    for row in ws.iter_rows():
        for cell in row:
            widths[cell.column] = max(widths.get(cell.column, 0),
                                      _text_width(cell.value))
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = \
            max(min_width, min(max_width, w + 2))


def _header(ws, row: int, headers):
    bold = Font(bold=True)
    for c, title in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=c, value=title)
        cell.font = bold
        cell.alignment = Alignment(horizontal="center")


def _num(cell):
    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
        cell.number_format = NUMBER_FORMAT


def _write_table(ws, headers, rows, start_row: int = 1):
    """表頭在 start_row，資料接在下面；數字欄套千分位格式。"""
    _header(ws, start_row, headers)
    for i, row in enumerate(rows, start=start_row + 1):
        for c, value in enumerate(row, start=1):
            _num(ws.cell(row=i, column=c, value=value))
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1).coordinate


def _write_overview(ws, snap: StatsSnapshot, exported_at: datetime):
    info = [
        ("統計期間", f"{snap.period_key}（{snap.period_text}）"),
        ("上一期", snap.prev_text or "全部期間不做上一期比較"),
        ("月趨勢範圍", snap.trend_rule),
        ("匯出時間", exported_at.strftime("%Y/%m/%d %H:%M:%S")),
        ("定義", "件數＝紀錄筆數；箱數＝箱數欄加總，同一天同客戶＋同併箱代號只算 1 箱；"
                 "已刪除的紀錄不列入"),
    ]
    bold = Font(bold=True)
    for r, (k, v) in enumerate(info, start=1):
        ws.cell(row=r, column=1, value=k).font = bold
        ws.cell(row=r, column=2, value=v)
    head_row = len(info) + 2
    cmp = snap.compare or {}
    comp = snap.completeness

    def metric(name, value, key=None, note=""):
        c = cmp.get(key) if key else None
        if c is None:
            return [name, value, None, None, None, note]
        pct = None if c["pct"] is None else c["pct"] / 100.0
        if c["pct"] is None:
            zero_note = "上一期為 0，不計算百分比"
            note = f"{note}；{zero_note}" if note else zero_note
        return [name, value, c["prev"], c["diff"], pct, note]

    rows = [
        metric("件數", snap.count, "count",
               f"另有 {comp.get('ship', 0)} 筆未填出口/國內"
               if comp.get("ship") else ""),
        metric("出口件數", snap.export_count),
        metric("國內件數", snap.domestic_count),
        metric("數量合計", snap.quantity, "qty",
               f"另有 {comp.get('qty', 0)} 筆未填數量" if comp.get("qty") else ""),
        metric("箱數合計", snap.box, "box",
               f"另有 {comp.get('box', 0)} 筆未填箱數" if comp.get("box") else ""),
        metric("出口箱數", snap.export_box),
        metric("國內箱數", snap.domestic_box),
        ["資料完整度", None, None, None, None, "以下為期間內未填的筆數；0 表示都有填"],
        metric("未填出口/國內(筆)", comp.get("ship", 0)),
        metric("未填數量(筆)", comp.get("qty", 0)),
        metric("未填箱數(筆)", comp.get("box", 0),
               note="箱數 0 且未填併箱代號"),
        metric("出口未填運送方式(筆)", comp.get("transport", 0)),
        metric("日期年份異常(筆)", snap.date_anomalies,
               note="全部紀錄中日期年份明顯異常者，可能未列入所選期間；"
                    "請至［紀錄管理］更正" if snap.date_anomalies else ""),
    ]
    _header(ws, head_row, OVERVIEW_HEADERS)
    for i, row in enumerate(rows, start=head_row + 1):
        for c, value in enumerate(row, start=1):
            cell = ws.cell(row=i, column=c, value=value)
            if c == 4 and isinstance(value, int):
                cell.number_format = SIGNED_FORMAT
            elif c == 5 and isinstance(value, float):
                cell.number_format = PERCENT_FORMAT
            else:
                _num(cell)
        if row[0] == "資料完整度":
            ws.cell(row=i, column=1).font = bold
    ws.freeze_panes = ws.cell(row=head_row + 1, column=1).coordinate


def write_workbook(path: str, snap: StatsSnapshot,
                   exported_at: datetime | None = None) -> str:
    """把 snapshot 寫成新的 .xlsx；先寫暫存檔再改名，失敗不留半個檔。"""
    exported_at = exported_at or datetime.now()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET_NAMES[0]
    _write_overview(ws, snap, exported_at)

    ws = wb.create_sheet(SHEET_NAMES[1])
    _write_table(ws, ["客戶名稱"] + SUMMARY_HEADERS + ["合併的寫法"],
                 [list(r) + ["、".join(snap.customer_variants.get(r[0], []))
                             or None]
                  for r in snap.customers])

    ws = wb.create_sheet(SHEET_NAMES[2])
    _write_table(ws, ["公司"] + SUMMARY_HEADERS, snap.companies)

    ws = wb.create_sheet(SHEET_NAMES[3])
    _write_table(ws, TREND_HEADERS, snap.trend)

    ws = wb.create_sheet(SHEET_NAMES[4])
    rp = snap.report_types
    rows = [(k, rp.get(k, 0)) for k in ("紙本", "電子", "紙本＋電子", "未填")]
    rows.append(("合計", sum(v for _k, v in rows)))
    _write_table(ws, ["報告類型", "件數"], rows)

    ws = wb.create_sheet(SHEET_NAMES[5])
    tr = snap.transport or {}
    air = tr.get("AIR") or {}
    boat = tr.get("BOAT") or {}
    rows = [("AIR", air.get("count", 0), air.get("box", 0)),
            ("BOAT", boat.get("count", 0), boat.get("box", 0)),
            ("未填運送方式", tr.get("未填", 0), None)]
    _write_table(ws, ["出口運送方式", "件數", "箱數"], rows)
    ws.cell(row=len(rows) + 3, column=1,
            value="只計出口紀錄；箱數同一天同客戶＋同併箱代號只算 1 箱。")

    for sheet in wb.worksheets:
        _autosize(sheet)
    # 總覽 B 欄放期間/說明長文字，不必撐到最寬
    wb[SHEET_NAMES[0]].column_dimensions["B"].width = 26
    wb[SHEET_NAMES[0]].column_dimensions["F"].width = 48

    folder = os.path.dirname(os.path.abspath(path))
    os.makedirs(folder, exist_ok=True)
    import tempfile
    fd, tmp = tempfile.mkstemp(dir=folder, prefix="~oqc_", suffix=".xlsx")
    os.close(fd)
    try:
        helpers.neutralize_excel_formulas(wb)      # 防公式注入
        wb.save(tmp)
        wb.close()
        os.replace(tmp, path)
    finally:
        try:
            wb.close()
        except Exception:
            pass
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
    return path
