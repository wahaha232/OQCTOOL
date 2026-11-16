"""組裝「免安裝(可攜)版」資料夾 — 由 make_portable.bat 呼叫。

為什麼需要這支（2026/09/23 修正）
---------------------------------
原本 `make_portable.bat` 把所有步驟寫在批次檔裡，但批次檔內容是
**UTF-8 無 BOM**，而 `cmd.exe` 讀取 .bat 位元組時用的是「啟動當下的 OEM
字碼頁」(繁中 Windows 為 cp950)，`chcp 65001` 對**已經讀進來的這一行**
沒有幫助。結果：

    set PORTABLE=dist\\OQC攜帶版      ← 讀成亂碼
    mkdir "%PORTABLE%"                ← 變成 mkdir ""，失敗
    copy  ... "%PORTABLE%\\..."        ← 也跟著失敗

災難在於 **錯誤不會中止腳本**：`mkdir` 失敗後 `copy` 也失敗，但
`[4/4] 驗證` 驗的卻是「路徑不存在就回 2」之外的舊檔，於是**舊版 exe
留在 OQC攜帶版\\ 裡，畫面卻顯示成功**。使用者拿到的是沒有新修正的版本。

對策
----
把「含中文路徑」的檔案操作全部搬到 Python（UTF-8 處理正確），
批次檔只留下純 ASCII 的呼叫。本工具負責：

1. 建立 ``dist/OQC攜帶版/{config,logs}``
2. 複製剛打包好的 exe 進去
3. 寫入乾淨的預設 ``config/settings.json``

用法：
    python -X utf8 tools/make_portable.py
    python -X utf8 tools/make_portable.py --exe dist/OQC紀錄表登打小幫手.exe
"""
from __future__ import annotations

import argparse
import json
import shutil
import sys
import time
from pathlib import Path

# 可攜版固定名稱（集中在此，批次檔不再出現中文避免字碼頁問題）
APP_EXE_NAME = "OQC紀錄表登打小幫手.exe"
PORTABLE_DIR = "OQC攜帶版"

DEFAULT_SETTINGS = {
    "db_file": "",                   # 空白 = exe 旁的 data\oqc_records.db
    "excel_file": "",                # 只供「從 Excel 匯入」預帶來源
    "sheet_name": "NEW",
    "backup_dir": "",
    "keep_backups": 30,
    "theme": "light",
    "keyword_warning_enabled": True,
    "keyword_warnings": [],
}


def _remove_dir(path: Path) -> bool:
    """盡量刪除資料夾。遇到被鎖住的檔案（例：exe 正在執行、防毒掃描中）時
    改為「保留目錄、只清掉能刪的檔案」，回傳是否完全刪除。

    為什麼不直接讓例外往上拋：
    `logs\\` 裡的 .log 常被執行中的程式或防毒即時掃描鎖住，這與打包是否
    成功無關。若因此中斷，使用者會以為打包失敗，實際上只是舊 log 沒刪掉。
    """
    if not path.exists():
        return True
    try:
        shutil.rmtree(path)
        return True
    except OSError:
        pass

    # 退而求其次：保留目錄結構，只刪除可刪的檔案
    locked = []
    for item in sorted(path.rglob("*"), key=lambda p: len(p.parts), reverse=True):
        try:
            if item.is_file():
                item.unlink()
            elif item.is_dir():
                item.rmdir()
        except OSError:
            locked.append(item)
    if locked:
        print(f"[WARN] 有 {len(locked)} 個檔案被鎖住，保留原樣：")
        for item in locked[:5]:
            print(f"       {item.name}")
        print("       （通常是 logs 被執行中的程式或防毒鎖住，不影響本次打包）")
    return not locked


def build_portable(root: Path, exe: Path | None = None) -> Path:
    """建立可攜版資料夾並回傳其路徑。失敗時丟出例外。"""
    dist = root / "dist"
    target = dist / PORTABLE_DIR
    exe = exe or (dist / APP_EXE_NAME)

    if not exe.exists():
        raise FileNotFoundError(f"找不到剛打包的 exe：{exe}\n請先執行 PyInstaller 打包。")

    # 重建，避免殘留舊 exe 造成「看似成功、其實是舊版」
    _remove_dir(target)
    (target / "config").mkdir(parents=True, exist_ok=True)
    (target / "logs").mkdir(parents=True, exist_ok=True)

    # 先複製 exe：這是最關鍵的動作，必須在任何可能失敗的步驟之前完成
    try:
        shutil.copy2(exe, target / APP_EXE_NAME)
    except PermissionError:
        # 來源 exe 或目標 exe 被執行中的程式鎖住 → 先關掉再試一次
        print("[INFO] exe 被鎖住，嘗試關閉執行中的程式後重試...")
        _kill_running_app()
        time.sleep(1.5)
        shutil.copy2(exe, target / APP_EXE_NAME)

    settings_path = target / "config" / "settings.json"
    settings_path.write_text(
        json.dumps(DEFAULT_SETTINGS, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8")

    # v1.10.7：舊資料夾若因檔案被鎖而沒刪乾淨，可能殘留真實資料庫/備份；
    # 散布用的資料夾絕不可帶資料 → 發現就中止。
    leftovers = find_user_data(target)
    if leftovers:
        raise RuntimeError(
            "可攜版資料夾殘留使用者資料，已中止(請關閉從 dist 執行的程式後重試)：\n  "
            + "\n  ".join(str(p) for p in leftovers[:10]))
    return target


def find_user_data(target: Path) -> list[Path]:
    """可攜版資料夾內不該出現的使用者資料：data、backup 資料夾、*.db 系列、匯入報告。"""
    if not target.exists():
        return []
    found = [p for p in (target / "data", target / "backup") if p.exists()]
    for pattern in ("*.db", "*.db-*", "*.db.bak", "import_report_*.txt", "*.xlsx"):
        found += [p for p in target.rglob(pattern) if p not in found]
    return found


def _kill_running_app() -> None:
    """關閉「從本專案 dist 資料夾執行」的 App，避免 PyInstaller 無法覆蓋被鎖住的 exe。

    為什麼需要：
    `--onefile` 的 exe 啟動時會先開一個 bootloader 行程，再解壓出子行程；
    若使用者測試後直接關視窗（或行程未完全結束），殘留行程會**鎖住
    dist\\...exe**，PyInstaller 接著就會噴
    ``PermissionError: [WinError 5] os.remove(...)``。

    修正(2026/11)：原本用 ``taskkill /IM 同名exe`` 會連使用者放在其他資料夾、
    正在登打的正式版一起強制關閉(可能遺失輸入中的資料)。改為只結束
    執行檔路徑位於本專案 dist\\ 底下的行程。
    """
    import subprocess
    import sys as _sys

    if _sys.platform != "win32":
        return
    dist_dir = str((Path(__file__).resolve().parent.parent / "dist").resolve())
    script = (
        "$d = $env:OQC_DIST_DIR; "
        "Get-Process | Where-Object { $_.Path -and "
        "$_.Path.StartsWith($d, [System.StringComparison]::OrdinalIgnoreCase) } "
        "| Stop-Process -Force -ErrorAction SilentlyContinue")
    try:
        import os as _os
        env = dict(_os.environ, OQC_DIST_DIR=dist_dir + "\\")
        subprocess.run(["powershell", "-NoProfile", "-Command", script],
                       capture_output=True, text=True, env=env)
    except Exception:                              # noqa: BLE001 - 純盡力而為
        pass


def _is_locked(path: Path) -> bool:
    """檢查檔案是否被其他行程鎖住。"""
    if not path.exists():
        return False
    try:
        with open(path, "r+b"):
            return False
    except OSError:
        return True


def _build_python(root: Path) -> str:
    """打包用的 Python：有 .venv 就用它(乾淨環境，exe 較小)，否則退回目前的 Python。"""
    venv_python = root / ".venv" / "Scripts" / "python.exe"
    if venv_python.exists():
        return str(venv_python)
    print("[WARN] 找不到 .venv，改用目前的 Python 打包；"
          "若全域裝有 numpy/lxml 等套件，exe 會變大(spec 仍會排除)。")
    print("       建立方式：python -m venv .venv")
    print("                 .venv\\Scripts\\python -m pip install -r requirements.txt")
    return sys.executable


def run_build(root: Path) -> int:
    """呼叫 PyInstaller 打包 exe（名稱／路徑皆由 Python 決定，避開字碼頁問題）。"""
    import subprocess

    dist_exe = root / "dist" / APP_EXE_NAME
    exe_was_locked = _is_locked(dist_exe)
    if exe_was_locked:
        # 修正(2026/10)：只在 exe 確實被鎖定(正在執行)時才結束程式，
        # 不再無條件 taskkill，避免使用者只是開著其他視窗卻被強制關閉。
        print("[INFO] 偵測到舊版 exe 正在執行，先關閉它...")
        _kill_running_app()
        for _ in range(10):                        # 最多等 5 秒讓鎖釋放
            if not _is_locked(dist_exe):
                break
            time.sleep(0.5)
        if _is_locked(dist_exe):
            print("[FAIL] 無法關閉正在執行的舊版 exe，請手動結束後重試")
            print(f"       （或直接刪除 {dist_exe}）")
            return 1

    # 瘦身(2026/11)：改用 tools/oqc_portable.spec(排除用不到的套件/Qt 外掛；
    # exe 名稱、--windowed、--onefile 皆寫在 spec 內)，並優先用專案內乾淨的
    # .venv 打包，避免全域 Python 的 numpy/lxml 被帶入。
    python = _build_python(root)
    cmd = [python, "-m", "PyInstaller",
           "--noconfirm", "--clean",
           "--distpath", "dist",
           str(root / "tools" / "oqc_portable.spec")]
    print(f"[BUILD] 使用 Python：{python}")
    print("[BUILD] PyInstaller 打包中（約 1-3 分鐘）...")
    proc = subprocess.run(cmd, cwd=str(root))
    if proc.returncode != 0:
        print(f"[FAIL] PyInstaller 回傳 {proc.returncode}")
    return proc.returncode


def run_verify(root: Path) -> int:
    """驗證打包內容：先查版本一致性，再查 token，再查執行期方法定義。"""
    import subprocess

    exe = root / "dist" / PORTABLE_DIR / APP_EXE_NAME
    if not exe.exists():
        print(f"[FAIL] 找不到 {exe}")
        return 1

    # v1.10.7：散布資料夾不得含使用者資料(最優先檢查)
    leftovers = find_user_data(exe.parent)
    if leftovers:
        print("[FAIL] 可攜版資料夾含有使用者資料，不可散布：")
        for p in leftovers[:10]:
            print(f"       {p}")
        return 1

    # 先擋「忘記進版」：版號與 CHANGELOG 不一致就直接失敗。
    # 為什麼放在最前面：讀 exe 很慢，若版本本來就不合法，沒必要先跑完。
    print("\n--- 版本一致性 ---")
    bump = root / "tools" / "bump_version.py"
    if bump.exists():
        proc = subprocess.run([sys.executable, "-X", "utf8", str(bump), "--check"],
                              cwd=str(root))
        if proc.returncode != 0:
            print("[FAIL] 版本與 CHANGELOG 不同步，請先執行 bump_version.bat")
            return proc.returncode
    else:
        # v1.10.5：必要檢查缺少時不可當成通過。
        print("[FAIL] 找不到必要的版本檢查 tools/bump_version.py")
        return 1

    # 必要驗證腳本(全部必須存在且通過；目前沒有可略過的選用檢查)
    checks = [root / "tests" / "_verify_build_contains.py",
              root / "tests" / "_verify_runtime_date_guard.py"]
    missing = [s.name for s in checks if not s.exists()]
    if missing:
        print(f"[FAIL] 找不到必要的驗證腳本：{'、'.join(missing)}")
        return 1
    for script in checks:
        print(f"\n--- {script.name} ---")
        proc = subprocess.run([sys.executable, "-X", "utf8", str(script), str(exe)],
                              cwd=str(root))
        if proc.returncode != 0:
            print(f"[FAIL] {script.name} 回傳 {proc.returncode}")
            return proc.returncode
    print("\n[OK] 打包內容驗證全部通過")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="組裝 OQC 免安裝(可攜)版")
    parser.add_argument("--root", default=".", help="專案根目錄（預設：目前目錄）")
    parser.add_argument("--exe", default=None,
                        help="來源 exe（預設：dist/OQC紀錄表登打小幫手.exe）")
    parser.add_argument("--build", action="store_true", help="先執行 PyInstaller 打包")
    parser.add_argument("--verify", action="store_true", help="只驗證打包內容")
    args = parser.parse_args()

    root = Path(args.root).resolve()

    if args.build:
        rc = run_build(root)
        if rc != 0:
            return rc

    if args.verify:
        return run_verify(root)

    exe = Path(args.exe) if args.exe else None
    if exe is not None and not exe.is_absolute():
        exe = (root / exe).resolve()

    try:
        target = build_portable(root, exe)
    except Exception as exc:                       # noqa: BLE001 - 對使用者顯示原因
        print(f"[FAIL] 建立可攜版失敗：{exc}")
        return 1

    final_exe = target / APP_EXE_NAME
    size_mb = final_exe.stat().st_size / (1024 * 1024)
    print(f"[OK] 免安裝版位置：{target}")
    print(f"     exe 大小：{size_mb:.1f} MB")
    print(f"     exe 建置時間：{time.strftime('%Y/%m/%d %H:%M:%S', time.localtime(final_exe.stat().st_mtime))}")
    print(f"     內含：{APP_EXE_NAME}、config/settings.json、logs/")
    return 0


if __name__ == "__main__":
    sys.exit(main())
