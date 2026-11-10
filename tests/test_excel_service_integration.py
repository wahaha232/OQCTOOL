"""
ExcelService(唯讀解析，供匯入用)整合測試(使用臨時檔)。
驗證：讀取 header 對應、空白月/日沿用、報告類型轉換。
(2026/11 第 5 天：新增/修改/刪除 Excel 的測試隨寫入功能刪除。)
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
    # 單號與客戶清單(2026/11：改由解析結果取得)
    assert {r.document_number for r in recs} >= {"SCO-221-26A0001", "220-26N4A0260"}
    assert "晶睿" in [r.customer for r in recs]
    svc.close()
    # cleanup temp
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
