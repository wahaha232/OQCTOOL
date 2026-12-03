"""
Logger
======
提供 logs/app_YYYYMMDD.log 之記錄(提示詞 §38, §36, §59)。

設計要點（2026/10 修正）：
1. **單一 handler 共用**：所有具名 logger 都掛同一組 handler，避免
   `get_logger("a")` / `get_logger("b")` 各自開檔造成同一份 log 重複寫入。
2. **按日輪替**：使用 `TimedRotatingFileHandler(when="midnight")`，
   跨日時自動換檔，不再受限於「第一次呼叫時固定的檔名」。
3. **訊息分級**：正常但瑣碎的診斷（欄位對應、逐列讀取細節）應走 DEBUG；
   INFO 只留 startup / save / delete / backup / 重要狀態變更 / 錯誤復原。
"""
from __future__ import annotations

import logging
import os
from datetime import datetime
from logging.handlers import TimedRotatingFileHandler

# 預設 log 目錄：位於執行基礎旁之 logs/ (原始碼=專案根；frozen=exe 資料夾)
def default_log_dir() -> str:
    import sys
    if getattr(sys, "frozen", False):
        base = os.path.dirname(os.path.abspath(sys.executable))
    else:
        base = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    return os.path.join(base, "logs")

_initialized = False
_shared_handler: logging.Handler | None = None
_shared_handler_dir: str | None = None

_LOG_FORMAT = "%(asctime)s | %(levelname)-7s | %(name)s | %(message)s"
_LOG_DATEFMT = "%Y-%m-%d %H:%M:%S"


def _prune_old_logs(log_dir: str, keep_days: int = 30) -> None:
    """清理超過 keep_days 天的舊 app_*.log* 檔案，避免每次重啟產生的日誌檔無限累積。"""
    import time
    cutoff = time.time() - keep_days * 86400
    try:
        for entry in os.scandir(log_dir):
            if not entry.is_file() or not entry.name.startswith("app_"):
                continue
            try:
                if entry.stat().st_mtime < cutoff:
                    os.remove(entry.path)
            except OSError:
                pass
    except OSError:
        pass


def _build_handler(log_dir: str) -> logging.Handler:
    """建立一個「按日輪替」的檔案 handler（每次啟動僅建立一次）。"""
    _prune_old_logs(log_dir, keep_days=30)
    today = datetime.now().strftime("%Y%m%d")
    log_file = os.path.join(log_dir, f"app_{today}.log")
    handler = TimedRotatingFileHandler(
        log_file, when="midnight", backupCount=30, encoding="utf-8",
        delay=True)
    handler.setFormatter(logging.Formatter(_LOG_FORMAT, datefmt=_LOG_DATEFMT))
    return handler


def get_logger(name: str = "oqc", log_dir: str | None = None) -> logging.Logger:
    """回傳(並初始化)具共用按日輪替檔案的 logger。"""
    global _initialized, _shared_handler, _shared_handler_dir

    logger = logging.getLogger(name)
    target_dir = log_dir or default_log_dir()

    # 共用 handler 尚未建立，或指定了不同的 log 目錄 → (重)建立
    if _shared_handler is None or _shared_handler_dir != target_dir:
        os.makedirs(target_dir, exist_ok=True)
        handler = _build_handler(target_dir)
        if _shared_handler is not None:
            for lg in list(logging.Logger.manager.loggerDict.values()):
                if isinstance(lg, logging.Logger) and _shared_handler in lg.handlers:
                    lg.removeHandler(_shared_handler)
                    lg.addHandler(handler)
            _shared_handler.close()
        _shared_handler = handler
        _shared_handler_dir = target_dir
        _initialized = False

    if not _initialized:
        logger.addHandler(_shared_handler)
    elif _shared_handler not in logger.handlers:
        logger.addHandler(_shared_handler)

    logger.setLevel(logging.DEBUG)
    logger.propagate = False
    _initialized = True
    return logger

