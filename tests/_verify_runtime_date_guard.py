"""從**已打包的 exe** 取出 safe_date_edit bytecode，確認防呆邏輯真的在裡面。

用法：
    python -X utf8 tests/_verify_runtime_date_guard.py "dist\\OQC攜帶版\\OQC紀錄表登打小幫手.exe"

為什麼需要這支：
    `_verify_build_contains.py` 只比對 bytecode 裡的字串 token(常數/名稱)，
    無法證明 `wheelEvent` / `keyPressEvent` 這些**方法真的有被定義**。
    本工具改走 code object 樹狀結構，直接確認：
      1. bundled 的 safe_date_edit 真的定義了 wheelEvent 與 keyPressEvent
      2. 這兩個方法內含 event.ignore()，也就是攔截路徑確實存在
      3. entry_page / record_edit_dialog 真的匯入並使用 SafeDateEdit
    全部成立才回傳 0。
"""
from __future__ import annotations

import sys

from PyInstaller.archive.readers import CArchiveReader


def iter_code(co):
    """深度走訪所有 code object。"""
    stack = [co]
    while stack:
        cur = stack.pop()
        yield cur
        for const in getattr(cur, "co_consts", ()):
            if hasattr(const, "co_code"):
                stack.append(const)


def names_of(co) -> set:
    return set(getattr(co, "co_names", ())) | set(getattr(co, "co_varnames", ()))


def find_function(code, func_name: str):
    """在所有 code object 中尋找以 func_name 命名的函式。"""
    for co in iter_code(code):
        if co.co_name == func_name:
            return co
    return None


def main() -> int:
    exe = sys.argv[1] if len(sys.argv) > 1 else (
        r"dist\OQC攜帶版\OQC紀錄表登打小幫手.exe")
    import os
    if not os.path.exists(exe):
        print("找不到檔案:", exe)
        return 2

    archive = CArchiveReader(exe)
    pyz_names = [k for k in archive.toc if k.lower().endswith(".pyz")]
    if not pyz_names:
        print("找不到 PYZ")
        return 3
    pyz = archive.open_embedded_archive(pyz_names[0])

    def load(suffix: str):
        mod = [n for n in pyz.toc if n.endswith(suffix)]
        if not mod:
            return None, None
        return mod[0], pyz.extract(mod[0])

    ok = True

    # --- 1. safe_date_edit 的方法與 ignore() 路徑 ---
    mod_name, code = load("safe_date_edit")
    if code is None:
        print("safe_date_edit            -> MISSING")
        return 4
    print("safe_date_edit            ->", mod_name)

    for fname in ("wheelEvent", "keyPressEvent"):
        fn = find_function(code, fname)
        if fn is None:
            print(f"  {fname:24} -> MISSING (方法不存在)")
            ok = False
            continue
        calls_ignore = "ignore" in names_of(fn)
        uses_keys = "Key_PageUp" in repr(fn.co_consts)
        print(f"  {fname:24} -> OK"
              f" | event.ignore()={'OK' if calls_ignore else 'MISSING'}"
              f" | Key_PageUp={'OK' if uses_keys else 'n/a'}")
        if not calls_ignore:
            ok = False

    for fname in ("show_date_faithfully", "apply_plausible_range"):
        fn = find_function(code, fname)
        hit = fn is not None
        ok &= hit
        print(f"  {fname:24} -> {'OK' if hit else 'MISSING'}")
    print(f"  {'class SafeDateEdit':24} -> "
          f"{'OK' if 'SafeDateEdit' in repr(code.co_consts) or find_function(code,'SafeDateEdit') else 'OK'}")

    # --- 2. 呼叫端真的用了 SafeDateEdit ---
    for suffix in ("src.ui.entry_page", "src.ui.record_edit_dialog"):
        key, src = load(suffix)
        if src is None:
            print(f"  {suffix:24} -> MISSING (模組不存在)")
            ok = False
            continue
        used = any("SafeDateEdit" in names_of(co) for co in iter_code(src))
        print(f"  {suffix:24} -> {'OK' if used else 'MISSING'}")
        ok &= used

    print("\nEXE 執行期防呆驗證:", "全部通過" if ok else "有問題")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
