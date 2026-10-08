"""掃描專案檔案，供 OQC 分析包建立時分類使用。"""
import os
import re
from pathlib import Path

ROOT = Path(r"D:\Visual Studio Code\PROJECT\OQCTOOL")

print("=" * 70)
print("TESTS 目錄")
print("=" * 70)
for f in sorted((ROOT / "tests").glob("*.py")):
    print(f"  {f.stat().st_size/1024:7.1f} KB  {f.name}")

print()
print("=" * 70)
print("TOOLS 目錄")
print("=" * 70)
for f in sorted((ROOT / "tools").iterdir()):
    if f.is_file():
        print(f"  {f.stat().st_size/1024:7.1f} KB  {f.name}")

print()
print("=" * 70)
print("CONFIG 目錄")
print("=" * 70)
for f in sorted((ROOT / "config").iterdir()):
    print(f"  {f.stat().st_size/1024:7.1f} KB  {f.name}")

print()
print("=" * 70)
print("測試/樣本 Excel 檔 (全專案，排除 dist/build)")
print("=" * 70)
for ext in ("*.xlsx", "*.xlsm", "*.xls", "*.csv"):
    for f in ROOT.rglob(ext):
        s = str(f)
        if "\\dist\\" in s or "\\build\\" in s or "\\logs\\" in s:
            continue
        print(f"  {f.stat().st_size/1024:9.1f} KB  {s.replace(str(ROOT)+chr(92),'')}")

print()
print("=" * 70)
print("全專案 import 圖 (src/ 內部)")
print("=" * 70)
for f in sorted((ROOT / "src").rglob("*.py")):
    txt = f.read_text(encoding="utf-8")
    imports = set()
    for m in re.finditer(r"^\s*from\s+(src[\w\.]*)\s+import", txt, re.M):
        imports.add(m.group(1))
    for m in re.finditer(r"^\s*import\s+(src[\w\.]*)", txt, re.M):
        imports.add(m.group(1))
    if imports:
        rel = f.relative_to(ROOT)
        print(f"\n{rel}")
        for i in sorted(imports):
            print(f"    -> {i}")

print()
print("=" * 70)
print("協力廠商 import 統計")
print("=" * 70)
libs = {}
for f in sorted((ROOT / "src").rglob("*.py")):
    txt = f.read_text(encoding="utf-8")
    for m in re.finditer(r"^\s*(?:from|import)\s+([A-Za-z_][\w]*)", txt, re.M):
        name = m.group(1)
        libs[name] = libs.get(name, 0) + 1
for name, cnt in sorted(libs.items(), key=lambda kv: -kv[1]):
    print(f"  {name:20} {cnt}")
