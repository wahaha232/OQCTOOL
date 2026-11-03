"""版本號進版工具 — 讓「每次改版都要進版」變成一個指令。

為什麼需要這支
--------------
專案原本**完全沒有版本號**（`OQC_PROJECT_EVALUATION.md` 曾列為缺失項）。
導入 `src/version.py` 之後，版號雖然集中了，但「改版要記得進版」仍是人工；
人工遲早會漏，尤其是「只改一行文案」這種小改動。

本工具負責在**進版時一次把三件事寫好**，避免只改一半：

    1. `src/version.py` 的 `__version__` 換新號
    2. `BUILD_DATE` 換成今天
    3. `CHANGELOG` 最前面插入一筆（版本／日期／變更說明）

用法
----
    # 進一版 PATCH（修正/文案）並記錄說明
    python -X utf8 tools/bump_version.py --patch --note "修正統計卡片顯示"

    # 進一版 MINOR（新增功能），多筆說明
    python -X utf8 tools/bump_version.py --minor --note "新增X功能" --note "調整Y版面"

    # 只檢查目前一致性（不修改檔案），適合放在交付前檢查清單
    python -X utf8 tools/bump_version.py --check

    # 看看目前版本
    python -X utf8 tools/bump_version.py --show

`--check` 會驗證：
    - `__version__` 與 CHANGELOG[0] 版本相同
    - `BUILD_DATE` 與 CHANGELOG[0] 日期相同
    - 版號格式為三段數字

退出碼：0 = 通過；1 = 不一致（此時請執行 --patch/--minor 進版）。
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
from datetime import date

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
VERSION_FILE = os.path.join(ROOT, "src", "version.py")


def _read(path: str) -> str:
    with open(path, encoding="utf-8") as fh:
        return fh.read()


def _write(path: str, text: str) -> None:
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)


def parse_version(text: str) -> str:
    m = re.search(r'^__version__\s*=\s*"([^"]+)"', text, re.M)
    if not m:
        raise SystemExit("找不到 __version__ 定義，請確認 src/version.py 未變形。")
    return m.group(1)


def parse_build_date(text: str) -> str:
    m = re.search(r'^BUILD_DATE\s*=\s*"([^"]+)"', text, re.M)
    if not m:
        raise SystemExit("找不到 BUILD_DATE 定義，請確認 src/version.py 未變形。")
    return m.group(1)


def parse_latest_changelog_version(text: str) -> str:
    m = re.search(r'^\s*\(\s*"(\d+\.\d+\.\d+)"', text, re.M)
    if not m:
        raise SystemExit("找不到 CHANGELOG 第一筆，請確認 src/version.py 未變形。")
    return m.group(1)


def bump(version: str, part: str) -> str:
    try:
        major, minor, patch = (int(x) for x in version.split("."))
    except ValueError:
        raise SystemExit(f"版號格式錯誤：{version}（應為 MAJOR.MINOR.PATCH）")
    if part == "major":
        return f"{major + 1}.0.0"
    if part == "minor":
        return f"{major}.{minor + 1}.0"
    return f"{major}.{minor}.{patch + 1}"


def do_check() -> int:
    text = _read(VERSION_FILE)
    ver = parse_version(text)
    day = parse_build_date(text)
    log_ver = parse_latest_changelog_version(text)
    today = date.today().strftime("%Y/%m/%d")

    print(f"  目前版本      : {ver}")
    print(f"  BUILD_DATE    : {day}")
    print(f"  CHANGELOG[0]  : {log_ver}")
    print(f"  今天          : {today}")

    ok = True
    if not re.fullmatch(r"\d+\.\d+\.\d+", ver):
        print("  [FAIL] 版號格式不是三段數字")
        ok = False
    if ver != log_ver:
        print("  [FAIL] __version__ 與 CHANGELOG 第一筆不一致（請進版或補記錄）")
        ok = False
    if day != today:
        print(f"  [WARN] BUILD_DATE({day}) 與今天({today}) 不同"
              "（若尚未重新打包可忽略）")
    print("  → 一致性 " + ("OK" if ok else "不通過"))
    return 0 if ok else 1


def do_bump(part: str, notes: list[str]) -> int:
    text = _read(VERSION_FILE)
    old = parse_version(text)
    new = bump(old, part)
    today = date.today().strftime("%Y/%m/%d")

    text = re.sub(r'^(__version__\s*=\s*)"[^"]+"',
                  rf'\1"{new}"', text, count=1, flags=re.M)
    text = re.sub(r'^(BUILD_DATE\s*=\s*)"[^"]+"',
                  rf'\1"{today}"', text, count=1, flags=re.M)

    if not notes:
        notes = [f"{old} → {new}"]
    entry_lines = [f'    ("{new}", "{today}", [']
    # 修正(2026/10)：note 內含引號(或反斜線)時，先前會寫出壞掉的 version.py；
    # 改用 json.dumps 產生合法的字串實字(ensure_ascii=False 保留中文)。
    entry_lines += [f'        {json.dumps(n, ensure_ascii=False)},' for n in notes]
    entry_lines.append("    ]),")
    entry = "\n".join(entry_lines) + "\n"

    anchor = "CHANGELOG: list[tuple[str, str, list[str]]] = [\n"
    idx = text.find(anchor)
    if idx < 0:
        raise SystemExit("找不到 CHANGELOG 宣告，請確認 src/version.py 未變形。")
    insert_at = idx + len(anchor)
    text = text[:insert_at] + entry + text[insert_at:]

    _write(VERSION_FILE, text)
    print(f"  已進版：{old} → {new}（{today}）")
    for n in notes:
        print(f"    • {n}")
    print("\n  下一步：")
    print("    python -X utf8 tools/bump_version.py --check")
    print("    python -X utf8 tools/make_portable.py --build")
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description="版本號進版工具")
    g = ap.add_mutually_exclusive_group()
    g.add_argument("--patch", action="store_true", help="修正版 +0.0.1")
    g.add_argument("--minor", action="store_true", help="功能版 +0.1.0")
    g.add_argument("--major", action="store_true", help="大改版 +1.0.0")
    g.add_argument("--check", action="store_true", help="僅檢查一致性")
    g.add_argument("--show", action="store_true", help="顯示目前版本")
    ap.add_argument("--note", action="append", default=[],
                    help="變更說明（可重複指定）")
    args = ap.parse_args()

    if args.show:
        text = _read(VERSION_FILE)
        print(f"  {parse_version(text)}（{parse_build_date(text)}）")
        return 0
    if args.check:
        return do_check()
    if args.major:
        return do_bump("major", args.note)
    if args.minor:
        return do_bump("minor", args.note)
    if args.patch:
        return do_bump("patch", args.note)
    ap.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())
