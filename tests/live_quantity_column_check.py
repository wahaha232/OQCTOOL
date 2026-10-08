"""在「正式 Excel 的副本」上實測數量／箱數端到端流程(絕不動正式檔)。

流程：
  1. 複製正式檔 → 暫存。
  2. 副本若還沒有「數量」「箱數」表頭，就補在「刪除註記」左側(模擬人員加欄)；
     若已有(正式檔已補欄)，直接沿用既有欄位。
  3. ExcelService 新增一筆含數量/箱數的紀錄 → 讀回驗證欄位與值 → 軟刪除該列清理。
  4. 驗證「刪除註記」與既有欄位皆未被破壞。

執行： python tests/live_quantity_column_check.py
"""
import json
import os
import shutil
import sys
import tempfile
from datetime import datetime

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)

import openpyxl                                     # noqa: E402

from src.models.oqc_record import OQCRecord         # noqa: E402
from src.services.excel_service import ExcelService  # noqa: E402


def _header_row(ws) -> list:
    return [ws.cell(row=1, column=c).value
            for c in range(1, ws.max_column + 1)]


def main() -> int:
    settings_path = os.path.join(PJ, "config", "settings.json")
    with open(settings_path, encoding="utf-8") as fh:
        src = json.load(fh).get("excel_file", "")
    if not src or not os.path.exists(src):
        print("略過：config/settings.json 未設定可讀的 Excel 檔")
        return 0

    tmp = tempfile.mkdtemp(prefix="oqclive_")
    dst = os.path.join(tmp, os.path.basename(src))
    shutil.copy2(src, dst)
    print("副本:", dst)

    # 2) 確保副本有「數量」「箱數」表頭(已補欄則沿用)
    wb = openpyxl.load_workbook(dst)
    ws = wb["NEW"]
    row1 = _header_row(ws)
    if "數量" in row1 and "箱數" in row1:
        qty_col, box_col = row1.index("數量") + 1, row1.index("箱數") + 1
        print(f"副本已補欄，沿用既有: 數量@{qty_col} 箱數@{box_col}")
    else:
        base = row1.index("刪除註記") + 1 if "刪除註記" in row1 else ws.max_column + 1
        ws.insert_cols(base, 2)
        ws.cell(row=1, column=base).value = "數量"
        ws.cell(row=1, column=base + 1).value = "箱數"
        qty_col, box_col = base, base + 1
        print(f"已於副本補上表頭: 數量@{qty_col} 箱數@{box_col}")
    wb.save(dst)
    wb.close()

    # 3) 新增 → 讀回
    svc = ExcelService(dst, "NEW")
    svc.load()
    assert svc.column_map.get("quantity") == qty_col, svc.column_map
    assert svc.column_map.get("box_count") == box_col, svc.column_map
    before = len(svc.read_all())
    doc = "SCO-QA-QTY-0001"
    row = svc.add_record(OQCRecord(
        month=datetime.now().month, date=datetime.now(),
        customer="QA數量測試", company="力禾", document_number=doc,
        shipment_type="出口", report_type="紙本", quantity=1788, box_count=42))
    svc.close()

    svc2 = ExcelService(dst, "NEW")
    svc2.load()
    recs = svc2.read_all()
    hit = [r for r in recs if r.document_number == doc]
    assert hit, "新增後讀回找不到"
    assert hit[0].quantity == 1788 and hit[0].box_count == 42, \
        (hit[0].quantity, hit[0].box_count)
    assert len(recs) == before + 1
    assert hit[0].company == "力禾"
    # 既有資料仍可讀(未破壞)
    assert all(r.document_number for r in recs if r.customer)
    print(f"新增+讀回 OK: {doc} 數量={hit[0].quantity} 箱數={hit[0].box_count}")

    # 4) 軟刪除清理(只在副本)
    svc2.soft_delete_record(hit[0].excel_row)
    svc2.close()
    svc3 = ExcelService(dst, "NEW")
    svc3.load()
    assert doc not in {r.document_number for r in svc3.read_all()}
    assert len(svc3.read_all()) == before
    svc3.close()
    print("軟刪除清理 OK（列數回到原狀）")

    print("LIVE 數量/箱數 端到端 OK（正式檔未被修改）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
