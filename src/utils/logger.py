"""
Logger
======
提供 logs/app_YYYYMMDD.log 之記錄(提示詞 §38, §36, §59)。
以日期建立日誌檔，每次寫入錯誤/資訊都不會影響正式資料。
"""
from __future__ import annotations

import logging
import os
from datetime import datetime

# 預設 log 目錄：位於執行基礎旁之 logs/ (原始碼=專案根；frozen=exe 資料夾)
def default_log_dir() -> str:
    import sys
    if getattr(sys, "frozen", False):
        base = os.path.dirname(os.path.abspath(sys.executable))
    else:
        base = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    return os.path.join(base, "logs")

_initialized = False


def get_logger(name: str = "oqc", log_dir: str | None = None) -> logging.Logger:
    """回傳(並初始化)具每日檔案的 logger。"""
    global _initialized

    logger = logging.getLogger(name)
    if logger.handlers and _initialized:
        return logger

    _logger_setup_dir = log_dir or default_log_dir()
    os.makedirs(_logger_setup_dir, exist_ok=True)

    today = datetime.now().strftime("%Y%m%d")
    log_file = os.path.join(_logger_setup_dir, f"app_{today}.log")
    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setFormatter(
        logging.Formatter("%(asctime)s | %(levelname)-7s | %(name)s | %(message)s",
                          datefmt="%Y-%m-%d %H:%M:%S")
    )

    if not logger.handlers:
        logger.addHandler(file_handler)
    logger.setLevel(logging.DEBUG)
    logger.propagate = False
    _initialized = True
    return logger
