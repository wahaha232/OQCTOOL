"""建立 OQC_Analysis_Package：唯讀複製必要檔案。

本腳本只讀取原始專案，不修改任何原始檔案。
輸出位置：d:\\Visual Studio Code\\PROJECT\\OQC_Analysis_Package

佈局（source/ 之下與原始專案一致，便於逐檔比對）：
  source/main.py          <- <ROOT>/main.py
  source/src/...          <- <ROOT>/src/...
  source/tests/...        <- <ROOT>/tests/...  （僅 3 支代表測試）
"""
from __future__ import annotations

import json
import shutil
from pathlib import Path

SRC_ROOT = Path(r"D:\Visual Studio Code\PROJECT\OQCTOOL")
PKG = Path(r"D:\Visual Studio Code\PROJECT\OQC_Analysis_Package")

SOURCE_FILES = [
    "main.py",
    "src/__init__.py",
    "src/models/__init__.py",
    "src/models/oqc_record.py",
    "src/services/__init__.py",
    "src/services/backup_service.py",
    "src/services/company_detector.py",
    "src/services/excel_service.py",
    "src/services/statistics_service.py",
    "src/services/validation_service.py",
    "src/ui/__init__.py",
    "src/ui/app_context.py",
    "src/ui/app_state.py",
    "src/ui/entry_page.py",
    "src/ui/home_page.py",
    "src/ui/main_window.py",
    "src/ui/record_edit_dialog.py",
    "src/ui/records_page.py",
    "src/ui/settings_page.py",
    "src/ui/statistics_page.py",
    "src/ui/theme.py",
    "src/ui/widgets/__init__.py",
    "src/ui/widgets/number_box.py",
    "src/ui/widgets/safe_date_edit.py",
    "src/ui/widgets/table_style.py",
    "src/utils/__init__.py",
    "src/utils/helpers.py",
    "src/utils/logger.py",
    "src/utils/settings_manager.py",
]

TEST_FILES = [
    "tests/test_company_detector.py",
    "tests/test_excel_service_integration.py",
    "tests/gui_smoke_check.py",
]


def rebuild_source_tree():
    """只重建 source/ 與 config/，保留根目錄既有分析文件。"""
    src_dir = PKG / "source"
    if src_dir.exists():
        shutil.rmtree(src_dir)

    for rel in SOURCE_FILES + TEST_FILES:
        s = SRC_ROOT / rel
        d = src_dir / rel
        d.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(s, d)

    docs = PKG / "docs"
    docs.mkdir(parents=True, exist_ok=True)
    shutil.copy2(SRC_ROOT / "README.md", docs / "README.md")

    shutil.copy2(SRC_ROOT / "requirements.txt", PKG / "requirements.txt")
    shutil.copy2(SRC_ROOT / ".gitignore", PKG / ".gitignore")

    raw = json.loads((SRC_ROOT / "config" / "settings.json").read_text(encoding="utf-8"))
    sanitized = dict(raw)
    sanitized["excel_file"] = ""
    sanitized["backup_dir"] = ""
    cfg = PKG / "config"
    cfg.mkdir(parents=True, exist_ok=True)
    for old in cfg.glob("settings*.json"):
        old.unlink()
    (cfg / "settings.example.json").write_text(
        json.dumps(sanitized, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    return len(SOURCE_FILES), len(TEST_FILES)


if __name__ == "__main__":
    n_src, n_test = rebuild_source_tree()
    print(f"source/  : {n_src} 檔")
    print(f"tests/   : {n_test} 檔")
    print("重建完成（根目錄分析文件保留）")
