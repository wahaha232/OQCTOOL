"""在「正式 Excel 的副本」上實測需求 5：自動補上「數量」「箱數」欄。

可重複執行：正式檔「尚未補欄」時會補欄並驗證寫入；「已補欄」時則驗證
既有欄位可正常寫入讀回。兩種情境都必須保證：
  1. 「刪除註記」仍在最右側欄，既有 DEL 標記(列號+內容)完全保留。
  2. 正式檔本身不被修改(只操作副本)。

執行： python tests/live_auto_column_check.py
"""
import os
import shutil
import sys
import tempfile
from datetime import datetime

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)

import json                                       # noqa: E402
import openpyxl                                   # noqa: E402

from src.models.oqc_record import OQCRecord       # noqa: E402
from src.services.excel_service import ExcelService  # noqa: E402


def _header_row(ws) -> list:
    """第 1 列表頭(依 max_column 長度)。"""
    return [ws.cell(row=1, column=c).value
            for c in range(1, ws.max_column + 1)]


def _del_col_of(row1: list) -> int:
    """「刪除註記」的欄號；找不到時回傳 0(舊檔可能沒有此欄)。"""
    return row1.index("刪除註記") + 1 if "刪除註記" in row1 else 0


def _del_marks(ws, del_col: int) -> list:
    """收集所有 DEL 標記(列號 + 值)，供補欄前後比對。"""
    if not del_col:
        return []
    out = []
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=del_col).value
        if str(v or "").startswith("DEL:"):
            out.append((r, str(v)))
    return out


def main() -> int:
    with open(os.path.join(PJ, "config", "settings.json"), encoding="utf-8") as fh:
        src = json.load(fh).get("excel_file", "")
    if not src or not os.path.exists(src):
        print("略過：未設定可讀的 Excel 檔")
        return 0

    tmp = tempfile.mkdtemp(prefix="oqclivecol_")
    dst = os.path.join(tmp, os.path.basename(src))
    shutil.copy2(src, dst)

    # 先記錄原始狀態(既有的「刪除註記」標記必須保留)
    wb = openpyxl.load_workbook(dst)
    ws = wb["NEW"]
    orig_row1 = _header_row(ws)
    orig_max_col = ws.max_column
    orig_rows = ws.max_row
    orig_del_col = _del_col_of(orig_row1)
    orig_marks = _del_marks(ws, orig_del_col)
    wb.close()
    already = "數量" in orig_row1 and "箱數" in orig_row1
    print(f"副本原始狀態: max_col={orig_max_col} max_row={orig_rows} "
          f"刪除註記={orig_del_col or '(無)'}｜DEL 標記 {len(orig_marks)} 筆"
          f"｜{'已' if already else '尚未'}補欄")

    svc = ExcelService(dst, "NEW")
    svc.load()
    before = len(svc.read_all())
    added = svc.ensure_optional_columns_in_file()
    print("本次補欄結果:", added or "(無需補欄)")

    if already:
        # 已補欄情境：不可再重複插入，欄位對應仍須正確
        assert added == [], f"已補欄卻又插入: {added}"
    else:
        assert "數量" in added and "箱數" in added, added

    svc = ExcelService(dst, "NEW")
    svc.load()
    doc = "SCO-QA-AUTOCOL-1"
    svc.add_record(OQCRecord(
        month=datetime.now().month, date=datetime.now(),
        customer="QA自動補欄", company="力禾", document_number=doc,
        shipment_type="出口", report_type="紙本",
        quantity=999, box_count=11))
    svc.close()

    svc2 = ExcelService(dst, "NEW")
    svc2.load()
    hit = [r for r in svc2.read_all() if r.document_number == doc]
    assert hit and hit[0].quantity == 999 and hit[0].box_count == 11, \
        (hit[0].quantity if hit else None, hit[0].box_count if hit else None)
    assert len(svc2.read_all()) == before + 1
    svc2.close()

    # 補欄後仍要能讀到「刪除註記」，既有標記(列號+內容)必須完全保留
    wb = openpyxl.load_workbook(dst)
    ws = wb["NEW"]
    row1 = _header_row(ws)
    del_col = _del_col_of(row1)
    new_marks = _del_marks(ws, del_col)
    max_col = ws.max_column
    wb.close()
    assert row1.count("數量") == 1 and row1.count("箱數") == 1, row1
    assert new_marks == orig_marks, f"刪除標記被破壞: {orig_marks} → {new_marks}"
    assert del_col == max_col, "「刪除註記」應仍在最右側欄"
    print("補欄後表頭尾段:", row1[-6:],
          f"｜刪除註記第 {del_col} 欄｜標記保留 {len(new_marks)} 筆")

    print("LIVE 自動補欄 OK（僅操作副本，正式檔未被修改）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
