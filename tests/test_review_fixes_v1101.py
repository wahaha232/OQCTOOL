"""v1.10.1 程式碼審查修正的測試：設定檔深層複製、客戶清單去重、單一實例鎖。"""
import os
import subprocess
import sys
import time

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from src.utils import settings_manager as sm             # noqa: E402
from src.utils import single_instance                    # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


# ---------------------------------------------------------------- 設定檔
def test_settings_instances_do_not_share_lists(tmp_path):
    a = sm.SettingsManager(str(tmp_path / "a.json"))
    b = sm.SettingsManager(str(tmp_path / "b.json"))
    a.get("keyword_warnings").append({"keyword": "x"})
    assert b.get("keyword_warnings") == []
    assert sm.DEFAULTS["keyword_warnings"] == []


# ---------------------------------------------------------------- 客戶清單
def test_list_customers_keeps_first_seen_order(tmp_path):
    from datetime import datetime
    from src.models.oqc_record import OQCRecord
    from src.services import sqlite_repository as sq
    db = str(tmp_path / "t.db")
    sq.create_database(db)
    repo = sq.SqliteRecordRepository(db)
    for i, name in enumerate(["乙", "甲", "乙", "丙", "甲"]):
        repo.add_record(OQCRecord(date=datetime(2026, 10, 6), month=10,
                                  customer=name, document_number=f"D-{i}",
                                  quantity=1, box_count=1))
    assert repo.list_customers() == ["乙", "甲", "丙"]


# ---------------------------------------------------------------- 單一實例
_HOLDER = r"""
import sys, time
sys.path.insert(0, sys.argv[1])
from src.utils.single_instance import acquire
lock = acquire(sys.argv[2])
print("LOCKED" if lock is not None else "BUSY", flush=True)
time.sleep(60)
"""


def _start_holder(key):
    p = subprocess.Popen([sys.executable, "-c", _HOLDER, ROOT, key],
                         stdout=subprocess.PIPE, text=True)
    assert p.stdout.readline().strip() == "LOCKED"
    return p


def test_second_instance_is_refused_and_stale_lock_recovers(tmp_path):
    key = str(tmp_path / "db" / "oqc.db")
    holder = _start_holder(key)
    try:
        assert single_instance.acquire(key) is None          # 已有人開著
        other = single_instance.acquire(str(tmp_path / "other.db"))
        assert other is not None and other.isLocked()        # 別的資料庫不受影響
        other.unlock()
    finally:
        holder.kill()                                         # 模擬當機(不解鎖)
        holder.wait()
    time.sleep(0.2)
    lock = single_instance.acquire(key)                       # 過期鎖可接手
    assert lock is not None and lock.isLocked()
    lock.unlock()


def test_lock_path_is_case_insensitive_on_windows(tmp_path):
    a = single_instance.lock_path_for(str(tmp_path / "Data" / "OQC.db"))
    b = single_instance.lock_path_for(str(tmp_path / "data" / "oqc.db"))
    if os.name == "nt":
        assert a == b
    assert os.path.dirname(a).endswith(single_instance.LOCK_DIR_NAME)
