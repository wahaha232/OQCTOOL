"""
P1-3 測試：logger 瘦身與共用 handler。

驗證：
  1. 多個具名 logger 共用「同一個」日誌檔（不重複開檔）
  2. 每筆訊息只寫入一次（不會因 handler 重複而重複）
  3. 使用 TimedRotatingFileHandler（midnight rotation）
  4. 診斷訊息走 DEBUG、重要訊息走 INFO

不使用正式 logs/：以 temporary directory 為 log_dir。
"""
import logging
import os
import sys
import tempfile
from logging.handlers import TimedRotatingFileHandler

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import src.utils.logger as logmod      # noqa: E402


def _reset():
    """清除模組狀態與既有 logger handler，讓每個測試從乾淨狀態開始。"""
    for lg in list(logging.Logger.manager.loggerDict.values()):
        if isinstance(lg, logging.Logger):
            for h in list(lg.handlers):
                lg.removeHandler(h)
                try:
                    h.close()
                except Exception:
                    pass
    logmod._initialized = False
    logmod._shared_handler = None
    logmod._shared_handler_dir = None


def _file_lines(log_dir: str) -> list[str]:
    content = ""
    for name in os.listdir(log_dir):
        if name.endswith(".log"):
            with open(os.path.join(log_dir, name), encoding="utf-8") as f:
                content += f.read()
    return [ln for ln in content.splitlines() if ln.strip()]


def test_named_loggers_share_one_file():
    _reset()
    d = tempfile.mkdtemp()
    a = logmod.get_logger("unit_a", d)
    b = logmod.get_logger("unit_b", d)
    a.info("alpha")
    b.info("beta")
    for h in a.handlers:
        h.flush()
    logs = [n for n in os.listdir(d) if n.endswith(".log")]
    assert len(logs) == 1, f"應只有一個 log 檔，實際 {logs}"
    body = "\n".join(_file_lines(d))
    assert "alpha" in body and "beta" in body


def test_messages_written_exactly_once():
    _reset()
    d = tempfile.mkdtemp()
    a = logmod.get_logger("unit_c", d)
    a.info("once-only-marker")
    for h in a.handlers:
        h.flush()
    lines = _file_lines(d)
    hits = [ln for ln in lines if "once-only-marker" in ln]
    assert len(hits) == 1, f"訊息被重複寫入 {len(hits)} 次"


def test_handler_is_timed_rotating():
    _reset()
    d = tempfile.mkdtemp()
    a = logmod.get_logger("unit_d", d)
    kinds = [type(h) for h in a.handlers]
    assert TimedRotatingFileHandler in kinds
    handler = next(h for h in a.handlers
                   if isinstance(h, TimedRotatingFileHandler))
    assert handler.when.upper() == "MIDNIGHT"


def test_levels_are_split():
    _reset()
    d = tempfile.mkdtemp()
    a = logmod.get_logger("unit_e", d)
    a.debug("diag-detail")
    a.info("important-event")
    for h in a.handlers:
        h.flush()
    body = "\n".join(_file_lines(d))
    assert "diag-detail" in body and "important-event" in body
    assert "| DEBUG" in body and "| INFO" in body
