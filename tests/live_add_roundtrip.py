"""拷貝正式檔至暫存，做 新增→讀回→刪除 的端到端驗證(不碰正式檔)。

新增: 數字開頭出通單號(220-26Z9A9999), 公司手動填 力禾 → 驗證寫入公司為 力禾 而非健略。
同時驗證 known(英前綴)單號也能自動帶出正取公司。
最後把新增的列清空(模擬刪除)，再確認該步驟不破壞版式。
"""
import os
import shutil
import sys
import tempfile

from datetime import datetime
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from src.models.oqc_record import OQCRecord
from src.services import validation_service as vs
from src.services.excel_service import ExcelService

SRC = r"D:\eddie-wu\Downloads\待續\新增 Microsoft Excel 工作表.xlsx"
work = tempfile.mkdtemp(prefix="oqcqa_")
dst = os.path.join(work, "新增 Microsoft Excel 工作表.xlsx")
shutil.copy2(SRC, dst)
print("COPY:", dst)

# --- 單元: 判別與驗證 ---
# digit no-prefix with explicit 力禾 must pass & adopt 力禾
r = OQCRecord(month=9, date=datetime(2026, 9, 8, 0, 0), customer="QA測試",
              company="力禾", document_number="220-26Z9A9999",
              shipment_type="出口", report_type="紙本")
res = vs.validate_for_save(r, is_new=True, existing_document_numbers=[])
print("no_prefix+力禾 has_error=", res.has_error, "company=", r.company, "errs=", res.error_text())
assert not res.has_error and r.company == "力禾"

# digit with (default 健略) must pass as it is in allowlist
r2 = OQCRecord(month=9, date=datetime(2026, 9, 8, 0, 0), customer="QA2",
               company="健略", document_number="120-26Z900999",
               shipment_type="出口", report_type="電子")
res2 = vs.validate_for_save(r2, is_new=True, existing_document_numbers=[])
print("no_prefix+健略 has_error=", res2.has_error, "company=", r2.company)
assert not res2.has_error

# digit with company blank => error
r3 = OQCRecord(month=9, date=datetime(2026, 9, 8, 0, 0), customer="QA3",
               company="", document_number="220-26Z9A9998",
               shipment_type="出口", report_type="紙本")
res3 = vs.validate_for_save(r3, is_new=True, existing_document_numbers=[])
print("no_prefix+blank has_error=", res3.has_error, "company=", r3.company)
assert res3.has_error

# unknown english prefix => still blocked on new
r4 = OQCRecord(month=9, date=datetime(2026, 9, 8, 0, 0), customer="QA4",
               company="", document_number="QQQ-1", shipment_type="出口", report_type="紙本")
res4 = vs.validate_for_save(r4, is_new=True, existing_document_numbers=[])
print("unknown-prefix has_error=", res4.has_error)
assert res4.has_error

# known english prefix auto with no manual
r5 = OQCRecord(month=9, date=datetime(2026, 9, 8, 0, 0), customer="QA5", company="",
               document_number="SCO-1", shipment_type="出口", report_type="紙本")
res5 = vs.validate_for_save(r5, is_new=True, existing_document_numbers=[])
print("known SCO has_error=", res5.has_error, "company=", r5.company)
assert not res5.has_error and r5.company == "力禾"

# --- 端到端: 新增 digit row(公司=力禾) 到拷貝檔 ---
svc = ExcelService(dst, "NEW")
svc.load()
before = set(x.document_number for x in svc.read_all())
row = svc.add_record(r)
svc.close()
svc2 = ExcelService(dst, "NEW")
svc2.load()
after = {x.document_number: x.company for x in svc2.read_all()}
assert r.document_number in after, "新增後讀回找不到"
assert after[r.document_number] == "力禾", "公司寫入應為手選之 力禾, got=" + after[r.document_number]
print("端到端新增 OK: %s -> 公司 %s @excel_row %d" % (r.document_number, after[r.document_number], row))
# 刪除(清空)該列
svc2.delete_record(row)
svc3 = ExcelService(dst, "NEW")
svc3.load()
final = {x.document_number for x in svc3.read_all()}
assert r.document_number not in final, "刪除後不應再讀到"
print("端到端刪除 OK")
svc3.close()
print("QA 全通過")
