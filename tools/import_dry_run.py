"""Excel → SQLite 匯入試跑(dry-run，DB 遷移第 2 天)。

不建立正式資料庫：
  1. 唯讀讀取 config/settings.json 取得 excel_file / sheet_name(不經 SettingsManager，
     避免任何寫回)。
  2. 把正式 Excel 複製到 %TEMP% 的暫存資料夾。
  3. 匯入到同一暫存資料夾裡的試跑資料庫，再逐筆核對。
  4. 刪除整個暫存資料夾(複本與試跑資料庫)。
  5. 比對正式 Excel 與 settings.json 在試跑前後的修改時間與雜湊，確認完全未變。

輸出只有筆數、一致／不一致、差異類型與筆數；不輸出客戶名稱、單號或數量值。

用法：
  .venv\\Scripts\\python.exe -X utf8 tools\\import_dry_run.py
  .venv\\Scripts\\python.exe -X utf8 tools\\import_dry_run.py <xlsx> [工作表]
"""
from __future__ import annotations

import hashlib
import json
import os
import shutil
import sys
import tempfile

PJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PJ)

from src.services import excel_importer as imp  # noqa: E402
from src.utils.settings_manager import default_config_path  # noqa: E402


def _stamp(path: str) -> tuple:
    if not os.path.exists(path):
        return (None, None)
    with open(path, "rb") as f:
        return os.path.getmtime(path), hashlib.sha256(f.read()).hexdigest()


def main(argv: list[str]) -> int:
    cfg_path = default_config_path()
    if len(argv) > 1:
        src, sheet = argv[1], (argv[2] if len(argv) > 2 else None)
    else:
        with open(cfg_path, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        src, sheet = cfg.get("excel_file", ""), cfg.get("sheet_name") or None
    if not src or not os.path.exists(src):
        print("找不到來源 Excel，請確認設定。")
        return 2

    before_src, before_cfg = _stamp(src), _stamp(cfg_path)
    work = tempfile.mkdtemp(prefix="oqc_import_dry_")
    try:
        copy = os.path.join(work, "source_copy" + os.path.splitext(src)[1])
        shutil.copy2(src, copy)
        db = os.path.join(work, "dry_run.db")

        res = imp.import_excel(copy, sheet, db)
        v = imp.verify_import(copy, sheet, db)

        print("== 匯入試跑結果 ==")
        print(f"工作表：{'設定的工作表' if res.sheet_name == sheet else '第一張工作表(找不到設定的工作表)'}")
        print(f"匯入總筆數：{res.total_rows}（未刪除 {res.active_rows}、已刪除 {res.deleted_rows}）")
        print(f"Excel 有效筆數 = 資料庫筆數：{'一致' if v.excel_active == v.db_active else '不一致'}"
              f"（{v.excel_active} / {v.db_active}）")
        print(f"已刪除筆數：{'一致' if v.excel_deleted == v.db_deleted else '不一致'}"
              f"（{v.excel_deleted} / {v.db_deleted}）")
        print(f"數量合計：{'一致' if v.qty_equal else '不一致'}")
        print(f"箱數合計：{'一致' if v.box_equal else '不一致'}")
        print(f"逐筆比對筆數：{v.rows_compared}")
        if v.diffs:
            print("非預期差異：")
            for k, n in sorted(v.diffs.items()):
                print(f"  - {k}：{n} 筆")
        else:
            print("非預期差異：無")
        if v.expected_diffs:
            print("依使用者決定而刻意不同：")
            for k, n in sorted(v.expected_diffs.items()):
                print(f"  - {k}：{n} 筆")
        print("匯入標記統計：")
        for code, n in sorted(res.flag_counts.items()):
            print(f"  - {imp.FLAG_LABELS.get(code, code)}（{code}）：{n} 筆")
        print(f"總結：{'一致' if v.ok else '不一致'}")
        ok = v.ok
    finally:
        shutil.rmtree(work, ignore_errors=True)
        print(f"暫存資料夾已刪除：{'是' if not os.path.exists(work) else '否'}")

    unchanged = _stamp(src) == before_src and _stamp(cfg_path) == before_cfg
    print(f"正式 Excel 與 settings.json 前後未變：{'是' if unchanged else '否'}")
    return 0 if ok and unchanged else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
