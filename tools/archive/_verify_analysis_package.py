"""驗證 OQC_Analysis_Package：完整性 + 敏感資訊掃描。

只讀取，不修改任何檔案。
"""
from __future__ import annotations

import hashlib
import json
import re
from pathlib import Path

SRC_ROOT = Path(r"D:\Visual Studio Code\PROJECT\OQCTOOL")
PKG = Path(r"D:\Visual Studio Code\PROJECT\OQC_Analysis_Package")

# ---- 1. 完整性驗證：source/ 內每個檔案與原始專案比對 SHA256 ----------------
print("=" * 70)
print("1. 完整性驗證（source/ vs 原始專案，SHA256）")
print("=" * 70)

mismatch = []
checked = 0
for f in sorted((PKG / "source").rglob("*")):
    if not f.is_file():
        continue
    rel = f.relative_to(PKG / "source")
    # 分析包內 source/ 之下的佈局與原始專案一致：
    #   source/main.py  ->  <ROOT>/main.py
    #   source/src/...  ->  <ROOT>/src/...
    #   source/tests/.. ->  <ROOT>/tests/..
    orig = SRC_ROOT / rel
    if not orig.exists():
        mismatch.append((str(rel), "原始檔不存在"))
        continue
    h1 = hashlib.sha256(f.read_bytes()).hexdigest()
    h2 = hashlib.sha256(orig.read_bytes()).hexdigest()
    checked += 1
    if h1 != h2:
        mismatch.append((str(rel), "內容不符"))
    else:
        print(f"  OK   {rel}")

print()
print(f"比對 {checked} 個檔案，不符 {len(mismatch)} 個")
for rel, why in mismatch:
    print(f"  !! {rel}  ({why})")

# ---- 2. 敏感資訊掃描 -------------------------------------------------------
print()
print("=" * 70)
print("2. 敏感資訊掃描（分析包全文）")
print("=" * 70)

PATTERNS = {
    "個人路徑 eddie-wu": r"eddie-wu",
    "疑似密碼欄位": r"(?i)\bpassword\b\s*[:=]",
    "疑似 API Key": r"(?i)\bapi[_-]?key\b\s*[:=]",
    "疑似 Token": r"(?i)\btoken\b\s*[:=]",
    "疑似私鑰": r"BEGIN (RSA|PRIVATE|OPENSSH)",
    "資料庫連線字串": r"(?i)(mysql|postgres|sqlserver|mongodb)://",
    "真實 Excel 絕對路徑": r"[A-Za-z]:\\\\?[^\"\n]*\.xlsx",
}

hits = []
text_exts = {".py", ".txt", ".md", ".json", ".gitignore", ""}
for f in sorted(PKG.rglob("*")):
    if not f.is_file():
        continue
    if f.suffix.lower() not in text_exts:
        continue
    try:
        txt = f.read_text(encoding="utf-8", errors="replace")
    except Exception:
        continue
    for name, pat in PATTERNS.items():
        for m in re.finditer(pat, txt):
            line_no = txt[:m.start()].count("\n") + 1
            snippet = txt.splitlines()[line_no - 1].strip()[:100]
            hits.append((str(f.relative_to(PKG)), line_no, name, snippet))

if hits:
    for rel, ln, name, snip in hits:
        print(f"  [{name}] {rel}:{ln}")
        print(f"      {snip}")
else:
    print("  未發現任何敏感資訊樣式")

# ---- 3. settings.example.json 內容確認 ------------------------------------
print()
print("=" * 70)
print("3. config/settings.example.json 去識別化確認")
print("=" * 70)
d = json.loads((PKG / "config" / "settings.example.json").read_text(encoding="utf-8"))
for k, v in d.items():
    flag = " <-- 已清空" if k in ("excel_file", "backup_dir") and v == "" else ""
    print(f"  {k:24} = {v!r}{flag}")
assert d["excel_file"] == "", "excel_file 未清空!"
assert d["backup_dir"] == "", "backup_dir 未清空!"
print("\n  OK: excel_file / backup_dir 皆已清空")

# ---- 4. 確認原始專案未被修改 ----------------------------------------------
print()
print("=" * 70)
print("4. 原始專案檔案未被修改之確認")
print("=" * 70)
orig_cfg = (SRC_ROOT / "config" / "settings.json").read_text(encoding="utf-8")
print("  原始 config/settings.json 仍存在且含原路徑:",
      "eddie-wu" in orig_cfg)
print("  原始 main.py 仍存在:", (SRC_ROOT / "main.py").exists())
print("  原始 src/ 檔案數:", len(list((SRC_ROOT / "src").rglob("*.py"))))
