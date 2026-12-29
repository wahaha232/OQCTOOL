"""正式匯入工具試跑(用正式 Excel 的複本，DB 遷移第 3 天)。

  1. 唯讀讀取 config/settings.json 取得 excel_file / sheet_name(不經 SettingsManager)。
  2. 把正式 Excel 複製到 %TEMP% 暫存資料夾。
  3. 對複本執行 run_formal_import()(含自動備份、匯入、核對、報告)。
  4. 再以「重建」模式跑第二次，確認兩次結果完全相同(可重複執行)。
  5. 刪除整個暫存資料夾；比對正式 Excel 與 settings.json 前後雜湊。

輸出只有筆數與一致／不一致，不輸出客戶名稱、單號、數量值或列號明細。

用法：.venv\\Scripts\\python.exe -X utf8 tools\\formal_import_trial.py
"""
from __future__ import annotations

import hashlib
import json
import os
import shutil
import sqlite3
import sys
import tempfile

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)

from src.services import formal_import as fi  # noqa: E402
from src.utils.settings_manager import default_config_path  # noqa: E402


def _stamp(path: str) -> tuple:
    if not os.path.exists(path):
        return (None, None)
    with open(path, "rb") as f:
        return os.path.getmtime(path), hashlib.sha256(f.read()).hexdigest()


def _rows(db: str) -> list:
    conn = sqlite3.connect(db)
    try:
        cols = [r[1] for r in conn.execute("PRAGMA table_info(records)")
                if r[1] != "updated_at"]
        # 離線驗證腳本；cols 來自 SQLite 自身 PRAGMA table_info
        return conn.execute(f"SELECT {', '.join(cols)} FROM records ORDER BY id").fetchall()  # nosemgrep: python.sqlalchemy.security.sqlalchemy-execute-raw-query.sqlalchemy-execute-raw-query
    finally:
        conn.close()


def main() -> int:
    cfg_path = default_config_path()
    with open(cfg_path, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    src, sheet = cfg.get("excel_file", ""), cfg.get("sheet_name") or None
    if not src or not os.path.exists(src):
        print("找不到來源 Excel，請確認設定。")
        return 2
    before_src, before_cfg = _stamp(src), _stamp(cfg_path)
    work = tempfile.mkdtemp(prefix="oqc_formal_trial_")
    ok = False
    try:
        xdir = os.path.join(work, "excel")
        os.makedirs(xdir)
        copy = os.path.join(xdir, "source_copy" + os.path.splitext(src)[1])
        shutil.copy2(src, copy)
        db = os.path.join(work, "data", "oqc_records.db")

        o1 = fi.run_formal_import(copy, sheet, db)
        r1 = _rows(db) if o1.ok else None
        o2 = fi.run_formal_import(copy, sheet, db, rebuild=True)
        r2 = _rows(db) if o2.ok else None
        v, r = o1.verify_result, o1.import_result

        print("== 正式匯入工具試跑（正式 Excel 複本）==")
        print(f"第 1 次：{'一致' if o1.ok else '不一致'}")
        print(f"  匯入總筆數：{r.total_rows}（未刪除 {r.active_rows}、已刪除 {r.deleted_rows}）")
        print(f"  有效筆數 Excel／資料庫：{v.excel_active}／{v.db_active}")
        print(f"  已刪除筆數 Excel／資料庫：{v.excel_deleted}／{v.db_deleted}")
        print(f"  數量合計：{'一致' if v.qty_equal else '不一致'}；箱數合計：{'一致' if v.box_equal else '不一致'}")
        print(f"  逐筆比對：{v.rows_compared} 筆；非預期差異：{sum(v.diffs.values())} 處")
        print(f"  刻意差異：{dict(v.expected_diffs)}")
        print(f"  異常標記：{len(r.flag_counts)} 種、共 {sum(r.flag_counts.values())} 個")
        for code, n in sorted(r.flag_counts.items()):
            print(f"    - {code}：{n}")
        print(f"  Excel 備份已建立：{'是' if o1.excel_backup_path and os.path.exists(o1.excel_backup_path) else '否'}")
        print(f"  核對報告已建立：{'是' if o1.report_path and os.path.exists(o1.report_path) else '否'}")
        print(f"第 2 次（重建）：{'一致' if o2.ok else '不一致'}；"
              f"舊資料庫已備份：{'是' if o2.db_backup_path and os.path.exists(o2.db_backup_path) else '否'}")
        same = r1 is not None and r1 == r2
        print(f"兩次匯入結果完全相同：{'是' if same else '否'}（{len(r1 or [])} 列）")
        ok = o1.ok and o2.ok and same
    finally:
        shutil.rmtree(work, ignore_errors=True)
        print(f"暫存資料夾已刪除：{'是' if not os.path.exists(work) else '否'}")
    unchanged = _stamp(src) == before_src and _stamp(cfg_path) == before_cfg
    print(f"正式 Excel 與 settings.json 前後未變：{'是' if unchanged else '否'}")
    print(f"總結：{'一致' if ok and unchanged else '不一致'}")
    return 0 if ok and unchanged else 1


if __name__ == "__main__":
    sys.exit(main())
