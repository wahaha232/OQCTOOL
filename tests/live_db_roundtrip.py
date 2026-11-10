"""正式資料「複本」端對端驗證(2026/11 取代 live_add_roundtrip.py 等 Excel 版 live 腳本)。

流程(絕不動正式檔)：
  1. 唯讀讀取 config/settings.json 的 excel_file / sheet_name(不經 SettingsManager，不寫回)。
  2. 把正式 Excel 複製到 %TEMP% 暫存資料夾，匯入成暫存資料庫並核對。
  3. 在暫存資料庫上：新增「無英文前綴單號＋手選公司」與「已知前綴單號」→ 讀回驗證
     → 軟刪除 → 確認不再列出、筆數回到原值。
  4. 刪除暫存資料夾；比對正式 Excel 與 settings.json 前後雜湊。

只輸出筆數與通過/失敗，不輸出客戶名稱或數量。
執行： .venv\\Scripts\\python.exe tests/live_db_roundtrip.py
"""
import hashlib
import json
import os
import shutil
import sys
import tempfile
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from src.models.oqc_record import OQCRecord                    # noqa: E402
from src.services import validation_service as vs              # noqa: E402
from src.services.excel_importer import import_excel, verify_import  # noqa: E402
from src.services.sqlite_repository import SqliteRecordRepository  # noqa: E402
from src.utils.settings_manager import default_config_path     # noqa: E402


def _fingerprint(path):
    with open(path, "rb") as f:
        return os.path.getmtime(path), hashlib.sha256(f.read()).hexdigest()


def main() -> int:
    cfg = default_config_path()
    with open(cfg, encoding="utf-8") as f:
        settings = json.load(f)
    src = settings.get("excel_file") or ""
    sheet = settings.get("sheet_name") or None
    if not src or not os.path.exists(src):
        print("找不到設定中的正式 Excel，略過。")
        return 0
    before = (_fingerprint(src), _fingerprint(cfg))
    work = tempfile.mkdtemp(prefix="oqc_live_db_")
    try:
        copy = os.path.join(work, "copy.xlsx")
        shutil.copy2(src, copy)
        db = os.path.join(work, "live.db")
        import_excel(copy, sheet, db)
        ver = verify_import(copy, sheet, db)
        print(f"匯入核對：{'一致' if ver.ok else '不一致'}"
              f"(未刪除 {ver.db_active} 筆、已刪除 {ver.db_deleted} 筆)")
        assert ver.ok

        # --- 判別與驗證(與原 live_add_roundtrip 相同) ---
        r = OQCRecord(month=9, date=datetime(2026, 9, 8), customer="QA測試",
                      company="力禾", document_number="220-26Z9A9999",
                      shipment_type="出口", report_type="紙本")
        res = vs.validate_for_save(r, is_new=True, existing_document_numbers=[])
        assert not res.has_error and r.company == "力禾"
        r5 = OQCRecord(month=9, date=datetime(2026, 9, 8), customer="QA5",
                       company="", document_number="SCO-QA-0001",
                       shipment_type="出口", report_type="紙本")
        res5 = vs.validate_for_save(r5, is_new=True, existing_document_numbers=[])
        assert not res5.has_error and r5.company == "力禾"
        r3 = OQCRecord(month=9, date=datetime(2026, 9, 8), customer="QA3",
                       company="", document_number="220-26Z9A9998",
                       shipment_type="出口", report_type="紙本")
        assert vs.validate_for_save(r3, is_new=True,
                                    existing_document_numbers=[]).has_error
        print("單號判別/驗證 OK")

        # --- 端到端：新增 → 讀回 → 軟刪除 ---
        repo = SqliteRecordRepository(db)
        n0 = len(repo.list_records())
        rid = repo.add_record(r, allow_duplicate=True)
        rid5 = repo.add_record(r5, allow_duplicate=True)
        back = {x.record_id: x for x in repo.list_records()}
        assert back[rid].company == "力禾", "手選公司應保留"
        assert back[rid5].company == "力禾"
        assert len(back) == n0 + 2
        print("新增讀回 OK(公司正確)")
        repo.soft_delete_record(rid, r.document_number)
        repo.soft_delete_record(rid5, r5.document_number)
        assert len(repo.list_records()) == n0
        print("軟刪除 OK(筆數回到原值)")
    finally:
        shutil.rmtree(work, ignore_errors=True)
    after = (_fingerprint(src), _fingerprint(cfg))
    print("暫存資料夾已刪除：", not os.path.exists(work))
    print("正式 Excel 與設定檔未變：", before == after)
    assert before == after
    print("LIVE DB ROUNDTRIP OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
