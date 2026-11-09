"""舊 Excel 資料唯讀掃描(DB 遷移第 1 天)。

用途：在轉入 SQLite 之前，找出會影響轉檔的資料狀況。

安全原則：
  - 只讀：先把正式檔「複製」到 %TEMP% 的暫存資料夾再讀，讀完刪除複本；
    不修改、不移動正式檔，也不寫 config/settings.json。
  - 輸出只含「類型、筆數、Excel 列號」，不輸出客戶名稱、單號、數量值。

用法：
  .venv\\Scripts\\python.exe -X utf8 tools\\scan_legacy_excel.py            (讀 settings.json 指定的檔)
  .venv\\Scripts\\python.exe -X utf8 tools\\scan_legacy_excel.py <xlsx> [工作表]
"""
from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
from collections import defaultdict
from datetime import date, datetime

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)

from src.services import company_detector as cd  # noqa: E402
from src.services.excel_service import ExcelService  # noqa: E402
from src.utils import helpers  # noqa: E402

REPORT_OK_RAW = {"1", "2", "1+2"}
REPORT_OK_TEXT = {"", "紙本", "電子", "紙本＋電子", "紙本+電子"}
TRANSPORT_OK = {"", "AIR", "BOAT"}
MAX_ROWS_SHOWN = 40


def _rows(rows: list[int]) -> str:
    rows = sorted(rows)
    if not rows:
        return "—"
    shown = "、".join(str(r) for r in rows[:MAX_ROWS_SHOWN])
    if len(rows) > MAX_ROWS_SHOWN:
        shown += f" …(另 {len(rows) - MAX_ROWS_SHOWN} 列)"
    return shown


def _blank(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


def _kind(v) -> str:
    if v is None:
        return "空白"
    if isinstance(v, bool):
        return "布林"
    if isinstance(v, datetime):
        return "日期時間"
    if isinstance(v, date):
        return "日期"
    if isinstance(v, int):
        return "整數"
    if isinstance(v, float):
        return "整數型小數" if float(v).is_integer() else "非整數小數"
    if isinstance(v, str):
        if v.startswith("="):
            return "公式"
        return "空字串" if not v.strip() else "文字"
    return type(v).__name__


def scan(path: str, sheet: str | None) -> list[str]:
    svc = ExcelService(path, sheet_name=sheet)
    svc.load()
    ws = svc.worksheet
    cmap = dict(svc.column_map)
    records = svc.read_all()                # 現有解析規則(未刪除的紀錄)
    by_row = {r.excel_row: r for r in records}
    out: list[str] = []
    p = out.append

    def cell(r, fld):
        c = cmap.get(fld)
        return ws.cell(row=r, column=c).value if c else None

    p(f"- 工作表：使用中工作表 1 張(活頁簿共 {len(svc.workbook.sheetnames)} 張)；"
      f"表頭在第 {svc.header_row} 列；最後一列 {ws.max_row}；最右欄 {ws.max_column}")
    mapped = {k: v for k, v in cmap.items()}
    missing = [k for k in ("month", "date", "customer", "company",
                           "document_number", "shipment_type", "report_type",
                           "quantity", "box_count", "merged_box", "transport",
                           "created_at", "deleted") if k not in mapped]
    p(f"- 已對應欄位 {len(mapped)} 個；未對應欄位：{('、'.join(missing)) or '無'}")
    header_vals = [ws.cell(row=svc.header_row, column=c).value
                   for c in range(1, ws.max_column + 1)]
    mapped_cols = set(mapped.values())
    extra_cols = [c for c, v in enumerate(header_vals, 1)
                  if not _blank(v) and c not in mapped_cols]
    p(f"- 未被程式使用的其他表頭欄：{len(extra_cols)} 欄"
      + (f"(第 {'、'.join(map(str, extra_cols))} 欄)" if extra_cols else ""))
    p(f"- 合併儲存格範圍：{len(ws.merged_cells.ranges)} 個")

    # ---------- 逐列原始儲存格檢查 ----------
    key_fields = ("date", "customer", "company", "document_number",
                  "shipment_type")
    all_fields = [f for f in mapped if f != "deleted"]
    data_rows, deleted_rows, other_mark_rows = [], [], []
    skipped_partial = []                    # 關鍵欄全空但其他欄有值(read_all 會略過)
    date_blank, date_text_ok, date_bad, date_serial, date_implausible = [], [], [], [], []
    date_has_time = []
    month_blank, month_bad, month_mismatch = [], [], []
    qty_issue = defaultdict(list)
    box_issue = defaultdict(list)
    rep_issue, rep_vals = [], defaultdict(int)
    ship_blank, ship_bad = [], []
    tr_bad, tr_domestic, tr_lower = [], [], []
    ca_text_ok, ca_text_bad, ca_other = [], [], []
    doc_blank, doc_ws, doc_lower, doc_inner_ws = [], [], [], []
    cust_comp_blank = []
    cust_blank = []
    comp_blank, comp_mismatch, comp_unknown, comp_noprefix_bad = [], [], [], []
    formula_rows = []
    docs_active: dict[str, list[int]] = defaultdict(list)
    docs_all: dict[str, list[int]] = defaultdict(list)
    mbox_customers: dict[str, set] = defaultdict(set)
    mbox_rows: dict[str, list[int]] = defaultdict(list)

    for r in range(svc.header_row + 1, ws.max_row + 1):
        mark = cell(r, "deleted")
        is_del = not _blank(mark) and str(mark).strip().startswith("DEL:")
        keys_blank = all(_blank(cell(r, f)) for f in key_fields)
        if keys_blank:
            if any(not _blank(cell(r, f)) for f in all_fields) or \
                    (not _blank(mark)):
                skipped_partial.append(r)
            continue
        data_rows.append(r)
        if is_del:
            deleted_rows.append(r)
        elif not _blank(mark):
            other_mark_rows.append(r)

        if any(isinstance(cell(r, f), str) and str(cell(r, f)).startswith("=")
               for f in all_fields):
            formula_rows.append(r)

        doc_raw = cell(r, "document_number")
        doc = helpers.clean_text(str(doc_raw or ""), upper=True)
        if _blank(doc_raw):
            doc_blank.append(r)
        else:
            s = str(doc_raw)
            if s != s.strip():
                doc_ws.append(r)
            if any(ch.isspace() for ch in s.strip()):
                doc_inner_ws.append(r)
            if s.strip() != s.strip().upper():
                doc_lower.append(r)
            docs_all[doc].append(r)
            if not is_del:
                docs_active[doc].append(r)

        if _blank(cell(r, "customer")):
            cust_blank.append(r)
            if _blank(cell(r, "company")):
                cust_comp_blank.append(r)

        # 日期
        dv = cell(r, "date")
        if _blank(dv):
            date_blank.append(r)
        else:
            parsed = helpers.excel_date_to_datetime(dv)
            if parsed is None and isinstance(dv, str):
                parsed = helpers.parse_date_string(dv)
            if parsed is None:
                date_bad.append(r)
            else:
                if isinstance(dv, str):
                    date_text_ok.append(r)
                elif isinstance(dv, (int, float)):
                    date_serial.append(r)
                if isinstance(dv, datetime) and (dv.hour or dv.minute or dv.second):
                    date_has_time.append(r)
                if not helpers.is_plausible_date(parsed):
                    date_implausible.append(r)

        # 月份
        mv = cell(r, "month")
        if _blank(mv):
            month_blank.append(r)
        else:
            try:
                m = int(str(mv).strip())
                if not 1 <= m <= 12:
                    month_bad.append(r)
                else:
                    pd = helpers.excel_date_to_datetime(dv) if not _blank(dv) else None
                    if pd is not None and pd.month != m:
                        month_mismatch.append(r)
            except (TypeError, ValueError):
                month_bad.append(r)

        # 數量 / 箱數
        for fld, bucket in (("quantity", qty_issue), ("box_count", box_issue)):
            if fld not in cmap:
                continue
            v = cell(r, fld)
            k = _kind(v)
            if k in ("空白", "整數", "空字串"):
                if k == "整數" and v < 0:
                    bucket["負數"].append(r)
                elif k == "整數" and v == 0:
                    bucket["填 0"].append(r)
                continue
            if k == "整數型小數":
                bucket["小數格式但為整數值(如 12.0)"].append(r)
            elif k == "非整數小數":
                bucket["非整數小數"].append(r)
            elif k == "文字":
                n = helpers.to_int_number(v, default=-1)
                if n == -1:
                    bucket["文字且無法轉成數字"].append(r)
                else:
                    bucket["文字但可轉成數字(如含逗號/單位/K)"].append(r)
            else:
                bucket[f"其他型別({k})"].append(r)

        # 報告類型
        rv = cell(r, "report_type")
        if not _blank(rv):
            raw = str(rv).strip()
            text = helpers.report_value_to_text(rv)
            if raw not in REPORT_OK_RAW and text not in REPORT_OK_TEXT:
                rep_issue.append(r)
                # 不輸出原始內容(可能含人名/數量)；只分類
                label = ("含數字的文字" if any(ch.isdigit() for ch in raw)
                         else "純文字(備註類)")
                rep_vals[label] += 1

        # 出口/國內
        sv = cell(r, "shipment_type")
        ship = str(sv or "").strip()
        if _blank(sv):
            ship_blank.append(r)
        elif ship not in helpers.SHIPMENT_TYPES:
            ship_bad.append(r)

        # 運送方式
        if "transport" in cmap:
            tv = cell(r, "transport")
            if not _blank(tv):
                t = str(tv).strip()
                if t.upper() not in TRANSPORT_OK:
                    tr_bad.append(r)
                elif t != t.upper():
                    tr_lower.append(r)
                if ship == "國內":
                    tr_domestic.append(r)

        # 登錄時間
        if "created_at" in cmap:
            cv = cell(r, "created_at")
            if not _blank(cv):
                if isinstance(cv, (datetime, date)):
                    pass
                elif isinstance(cv, str):
                    if helpers.parse_datetime_string(cv.strip()) is None:
                        ca_text_bad.append(r)
                    else:
                        ca_text_ok.append(r)
                else:
                    ca_other.append(r)

        # 公司別 vs 單號判別
        comp = str(cell(r, "company") or "").strip()
        if not _blank(doc_raw):
            det = cd.analyze(str(doc_raw))
            if not comp:
                comp_blank.append(r)
            if det.status == "known" and comp and comp != det.company:
                comp_mismatch.append(r)
            elif det.status == "unknown":
                comp_unknown.append(r)
            elif det.status == "no_prefix" and comp and comp not in cd.ALL_COMPANIES:
                comp_noprefix_bad.append(r)
        elif not comp:
            comp_blank.append(r)

        # 併箱
        if "merged_box" in cmap and not is_del:
            mb = cell(r, "merged_box")
            if not _blank(mb):
                code = str(mb).strip()
                mbox_customers[code].add(str(cell(r, "customer") or "").strip())
                mbox_rows[code].append(r)

    active_rows = [r for r in data_rows if r not in set(deleted_rows)]
    p("")
    p("### 筆數")
    p(f"- 有資料的列(關鍵欄任一有值)：{len(data_rows)} 列")
    p(f"- 已刪除註記(DEL:)：{len(deleted_rows)} 列")
    p(f"- 未刪除：{len(active_rows)} 列；現有解析規則 read_all() 讀到 {len(records)} 筆"
      + ("(一致)" if len(active_rows) == len(records) else "(**不一致**)"))
    p(f"- 刪除註記欄有值但不是 DEL: 開頭(程式視為未刪除)：{len(other_mark_rows)} 列；列號 {_rows(other_mark_rows)}")
    p(f"- 關鍵欄(日期/客戶/公司/單號/出口國內)全空、但其他欄有值(現在會被略過)：{len(skipped_partial)} 列；列號 {_rows(skipped_partial)}")
    p(f"- 含公式的資料儲存格所在列：{len(formula_rows)} 列；列號 {_rows(formula_rows)}")

    dup_active = {d: rs for d, rs in docs_active.items() if len(rs) > 1}
    dup_all = {d: rs for d, rs in docs_all.items() if len(rs) > 1}
    dup_mixed = {d: rs for d, rs in dup_all.items() if d not in dup_active}
    p("")
    p("### 出通單號")
    p(f"- 未刪除資料中重複：{len(dup_active)} 組、{sum(len(v) for v in dup_active.values())} 列")
    for i, (_d, rs) in enumerate(sorted(dup_active.items(), key=lambda x: x[1][0]), 1):
        if i > 30:
            p(f"  - …(另 {len(dup_active) - 30} 組)")
            break
        p(f"  - 第 {i} 組：列 {_rows(rs)}")
    p(f"- 只在「含已刪除列」時才重複(例如刪除後重打)：{len(dup_mixed)} 組、"
      f"{sum(len(v) for v in dup_mixed.values())} 列")
    p(f"- 單號空白：{len(doc_blank)} 列；列號 {_rows(doc_blank)}")
    p(f"- 單號前後有多餘空白(讀取時已自動去除)：{len(doc_ws)} 列；列號 {_rows(doc_ws)}")
    p(f"- 單號中間含空白：{len(doc_inner_ws)} 列；列號 {_rows(doc_inner_ws)}")
    p(f"- 單號含小寫英文：{len(doc_lower)} 列；列號 {_rows(doc_lower)}")

    p("")
    p("### 日期 / 月份")
    p(f"- 日期空白(讀取時沿用上一列日期)：{len(date_blank)} 列；列號 {_rows(date_blank)}")
    p(f"- 日期是文字但可解析：{len(date_text_ok)} 列；列號 {_rows(date_text_ok)}")
    p(f"- 日期是數字序號：{len(date_serial)} 列；列號 {_rows(date_serial)}")
    p(f"- 日期無法解析：{len(date_bad)} 列；列號 {_rows(date_bad)}")
    p(f"- 日期不在合理範圍(今天往前 {helpers.PAST_DAYS_LIMIT} 天～往後 {helpers.FUTURE_DAYS_LIMIT} 天)：{len(date_implausible)} 列；列號 {_rows(date_implausible)}")
    p(f"- 日期帶時分秒：{len(date_has_time)} 列；列號 {_rows(date_has_time)}")
    p(f"- 月份空白(讀取時沿用上一列)：{len(month_blank)} 列；列號 {_rows(month_blank)}")
    p(f"- 月份不是 1～12 的整數：{len(month_bad)} 列；列號 {_rows(month_bad)}")
    p(f"- 月份與日期的月份不一致：{len(month_mismatch)} 列；列號 {_rows(month_mismatch)}")

    p("")
    p("### 數量 / 箱數")
    for title, bucket, fld in (("數量", qty_issue, "quantity"),
                               ("箱數", box_issue, "box_count")):
        if fld not in cmap:
            p(f"- {title}：Excel 沒有此欄")
            continue
        if not bucket:
            p(f"- {title}：全部為空白或正整數")
        for k, rs in bucket.items():
            p(f"- {title}「{k}」：{len(rs)} 列；列號 {_rows(rs)}")

    p("")
    p("### 報告類型 / 出口國內 / 運送方式")
    p(f"- 報告類型非預期值(不是 1、2、1+2、紙本、電子)：{len(rep_issue)} 列；列號 {_rows(rep_issue)}")
    if rep_vals:
        p("  - 值分布：" + "、".join(f"「{k}」{v} 列" for k, v in sorted(rep_vals.items())))
    p(f"- 出口/國內空白：{len(ship_blank)} 列；列號 {_rows(ship_blank)}")
    p(f"- 出口/國內非預期值：{len(ship_bad)} 列；列號 {_rows(ship_bad)}")
    if "transport" in cmap:
        p(f"- 運送方式非 AIR/BOAT：{len(tr_bad)} 列；列號 {_rows(tr_bad)}")
        p(f"- 運送方式為小寫(讀取時會轉大寫)：{len(tr_lower)} 列；列號 {_rows(tr_lower)}")
        p(f"- 國內卻填了運送方式：{len(tr_domestic)} 列；列號 {_rows(tr_domestic)}")
    else:
        p("- 運送方式：Excel 沒有此欄")

    p("")
    p("### 登錄時間")
    if "created_at" in cmap:
        p(f"- 文字格式但可解析：{len(ca_text_ok)} 列；列號 {_rows(ca_text_ok)}")
        p(f"- 文字格式且無法解析：{len(ca_text_bad)} 列；列號 {_rows(ca_text_bad)}")
        p(f"- 其他型別(數字等)：{len(ca_other)} 列；列號 {_rows(ca_other)}")
        filled = sum(1 for r in active_rows if not _blank(cell(r, "created_at")))
        p(f"- 未刪除資料中有登錄時間：{filled} 列；空白 {len(active_rows) - filled} 列")
    else:
        p("- Excel 沒有登錄時間欄")

    p("")
    p("### 公司別 / 客戶")
    p(f"- 公司別空白：{len(comp_blank)} 列；列號 {_rows(comp_blank)}")
    p(f"- 公司別與單號前綴判別結果不一致：{len(comp_mismatch)} 列；列號 {_rows(comp_mismatch)}")
    p(f"- 單號前綴為未知公司代碼：{len(comp_unknown)} 列；列號 {_rows(comp_unknown)}")
    p(f"- 無前綴單號且公司別不在公司清單：{len(comp_noprefix_bad)} 列；列號 {_rows(comp_noprefix_bad)}")
    p(f"- 客戶名稱空白：{len(cust_blank)} 列；列號 {_rows(cust_blank)}")
    p(f"  - 其中客戶與公司同時空白：{len(cust_comp_blank)} 列")
    if "merged_box" in cmap:
        multi = {c: rs for c, rs in mbox_rows.items() if len(mbox_customers[c]) > 1}
        p(f"- 併箱代號：共 {len(mbox_rows)} 個代號、{sum(len(v) for v in mbox_rows.values())} 列；"
          f"同一代號用在不同客戶：{len(multi)} 個代號"
          + (f"(列 {_rows([r for rs in multi.values() for r in rs])})" if multi else ""))
    svc.close()
    return out


def main(argv: list[str]) -> int:
    if len(argv) > 1:
        src = argv[1]
        sheet = argv[2] if len(argv) > 2 else None
    else:
        with open(os.path.join(PJ, "config", "settings.json"), encoding="utf-8") as fh:
            cfg = json.load(fh)              # 唯讀
        src, sheet = cfg.get("excel_file", ""), cfg.get("sheet_name")
    if not src or not os.path.exists(src):
        print("找不到要掃描的 Excel 檔")
        return 2
    tmp = tempfile.mkdtemp(prefix="oqcscan_")
    try:
        dst = os.path.join(tmp, "scan_copy.xlsx")
        shutil.copy2(src, dst)
        lines = scan(dst, sheet)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    print("\n".join(lines))
    print(f"\n(暫存複本已刪除：{not os.path.exists(tmp)})")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
