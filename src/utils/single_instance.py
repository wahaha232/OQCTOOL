"""
single_instance
===============
防止同一個資料庫被兩個程式視窗同時開啟(v1.10.1)。

為什麼需要：
    雙擊兩次 exe 會開出兩個視窗，各自持有舊的記憶體快取(畫面、重複單號
    即時提示)。SQLite 的交易雖然讓寫入不會互相破壞，但另一個視窗看到的
    資料不會更新，容易誤判。

做法：
    以「資料庫完整路徑」的雜湊命名一個 QLockFile，放在使用者暫存資料夾。
    - 不在資料庫旁建檔(不碰資料資料夾)。
    - 程式異常結束留下的鎖檔，QLockFile 會依檔內記錄的程序編號判斷為過期並接手。
    - 不同資料庫(例如測試用資料夾)互不影響。
"""
from __future__ import annotations

import hashlib
import os
import tempfile

from PySide6.QtCore import QLockFile

LOCK_DIR_NAME = "OQCTOOL_locks"


def lock_path_for(key_path: str) -> str:
    """依資料庫路徑產生鎖檔路徑(大小寫、相對路徑視為同一個)。"""
    norm = os.path.normcase(os.path.abspath(key_path or ""))
    digest = hashlib.sha1(norm.encode("utf-8")).hexdigest()[:16]
    folder = os.path.join(tempfile.gettempdir(), LOCK_DIR_NAME)
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, f"oqc_{digest}.lock")


def acquire(key_path: str) -> QLockFile | None:
    """取得鎖；成功回傳 QLockFile(呼叫端需保留參考到程式結束)，已被占用回 None。

    無法建立鎖檔(例如暫存資料夾不可寫)時不阻擋啟動，回傳一個未上鎖的物件。
    """
    try:
        lock = QLockFile(lock_path_for(key_path))
    except OSError:
        return QLockFile("")
    # 0 = 不依時間判定過期；只有持有者程序已不存在時才視為過期(可接手)。
    lock.setStaleLockTime(0)
    if lock.tryLock(0):
        return lock
    if lock.error() == QLockFile.LockFailedError:
        return None
    return lock                  # 權限或其他錯誤：不擋使用者開啟程式
