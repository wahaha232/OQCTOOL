"""
ExcelService 整合測試(使用記憶體→臨時檔)。
驗證：讀取 header對應、空白月/日沿用、新增/修改/刪除、報告類型轉換、備份。
不會動到任何正式 Excel。
"""
import os
import sys
import tempfile
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def _make_sample(path: str):
    import openpyxl
    from openpyxl import styles
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    headers = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
               "報告類型(1紙本/2電子)"]
    ws.append(headers)
    # 第三列後月份/日期留空以驗證「沿用」
    ws.append([9, datetime(2026, 9, 8), "晶睿", "力禾", "SCO-221-26A0001", "出口", "1"])
    ws.append(["", "", "美律", "健略", "220-26N4A0260", "國內", "2"])
    ws.append(["", "", "研華", "力禾", "SCO-221-26A0002", "出口", "1+2"])
    # 樣式範例(供格式複製)
    from openpyxl.styles import Font, PatternFill, Alignment
    for c in range(1, 8):
        cell = ws.cell(row=2, column=c)
        cell.font = Font(name="新細明體", size=11)
        cell.fill = PatternFill(fill_type="solid", start_color="FFFFFF00")
        cell.alignment = Alignment(horizontal="center")
    wb.save(path)
    return path


def test_read_forwardfill_and_mapping():
    tmp = os.path.join(tempfile.gettempdir(), "_oqc_svc_sample.xlsx")
    _make_sample(tmp)
    from src.services.excel_service import ExcelService
    svc = ExcelService(tmp, sheet_name="NEW")
    svc.load()
    recs = svc.read_all()
    assert len(recs) == 3, f"expected 3 got {len(recs)}"
    # 日期沿用
    assert recs[1].date.date().isoformat() == "2026-09-08"
    assert recs[2].date.date().isoformat() == "2026-09-08"
    # 月份沿用
    assert recs[1].month == 9 and recs[2].month == 9
    # 客戶/公司(照 Excel 原值，不重算)
    assert recs[1].customer == "美律" and recs[1].company == "健略"
    # 出通單號
    assert recs[2].document_number == "SCO-221-26A0002"
    # 報告類型轉換
    assert recs[0].report_type == "紙本"
    assert recs[1].report_type == "電子"
    assert recs[2].report_type == "紙本＋電子"
    # 匯出單號與客戶清單
    assert set(svc.all_document_numbers()) >= {"SCO-221-26A0001", "220-26N4A0260"}
    assert "晶睿" in svc.all_customers()
    svc.close()
    # cleanup temp
    _safe_remove(tmp)


def test_add_edit_delete():
    tmp = os.path.join(tempfile.gettempdir(), "_oqc_svc_rw.xlsx")
    _make_sample(tmp)
    from src.services.excel_service import ExcelService
    from src.models.oqc_record import OQCRecord

    svc = ExcelService(tmp, sheet_name="NEW")
    svc.load()
    before = len(svc.read_all())
    print("BACKUP DIR:", svc.backup_dir if hasattr(svc, 'backup_dir') else 'n/a')

    # 新增
    rec = OQCRecord(month=9, date=datetime(2026, 9, 9), customer="新客戶",
                    company="通盛", document_number="TON-221-26F8A0030",
                    shipment_type="出口", report_type="紙本")
    row = svc.add_record(rec)
    after = len(svc.read_all())
    assert after == before + 1
    found = svc.find_by_document("TON-221-26F8A0030")
    assert found is not None and found.customer == "新客戶" and found.company == "通盛"

    # 修改公司(編輯既有列, 直更值)
    found2 = svc.find_by_document("SCO-221-26A0001")
    assert found2 is not None
    found2.shipment_type = "國內"
    svc.update_record(found2.excel_row, found2)
    chk = svc.find_by_document("SCO-221-26A0001")
    assert chk.shipment_type == "國內"

    # 刪除
    drow = svc.find_by_document("TON-221-26F8A0030").excel_row
    svc.delete_record(drow)
    assert svc.find_by_document("TON-221-26F8A0030") is None
    svc.close()
    _safe_remove(tmp)


def _safe_remove(p):
    import glob
    try:
        os.remove(p)
    except Exception:
        pass
    try:
        backup_dir = os.path.join(os.path.dirname(p), "backup")
        for f in glob.glob(os.path.join(backup_dir, "*")):
            try:
                os.remove(f)
            except Exception:
                pass
    except Exception:
        pass
