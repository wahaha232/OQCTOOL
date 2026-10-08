"""
P1-1 / P1-2 測試：settings.json 原子寫入與備份保留數量。

P1-1：SettingsManager.save() 必須
  - 內容未變時不寫檔（回 False、mtime 不變）
  - 內容有變時才原子寫入（回 True），且不留下 .tmp
  - 損毀的 JSON 可被 load() 容忍（退回 DEFAULTS 而非崩潰）

P1-2：BackupService 必須
  - keep>0 時只保留最新 N 份，最舊的自動刪除
  - 最新備份一定保留
  - 不會刪掉正式來源 Excel
  - 未指定 keep 時採用 settings.keep_backups

全程使用 temporary directory / temporary settings，不觸碰正式資料。
"""
import json
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from src.services.backup_service import (BackupService,   # noqa: E402
                                         DEFAULT_KEEP_BACKUPS)
from src.utils.settings_manager import SettingsManager    # noqa: E402


# --------------------------------------------------------------------- #
# P1-1 settings.json
# --------------------------------------------------------------------- #
def _tmp_cfg(tmp_path) -> str:
    return str(tmp_path / "config" / "settings.json")


def test_save_creates_file_and_roundtrips(tmp_path):
    path = _tmp_cfg(tmp_path)
    sm = SettingsManager(path)
    sm.set("theme", "dark")                  # 內容與初始快照不同
    assert sm.save() is True
    assert os.path.exists(path)
    stored = json.loads(open(path, encoding="utf-8").read())
    assert stored["theme"] == "dark"
    # 重新載入仍可取得
    assert SettingsManager(path).get("theme") == "dark"


def test_save_skips_when_unchanged(tmp_path):
    path = _tmp_cfg(tmp_path)
    sm = SettingsManager(path)
    sm.set("theme", "dark")
    assert sm.save() is True
    before = os.path.getmtime(path)
    time.sleep(0.01)
    # 沒有實際變更 → 不應寫檔
    assert sm.save() is False
    assert os.path.getmtime(path) == before


def test_save_writes_when_changed(tmp_path):
    path = _tmp_cfg(tmp_path)
    sm = SettingsManager(path)
    sm.set("theme", "dark")
    assert sm.save() is True                 # 第一次建立
    sm.set("theme", "light")
    assert sm.save() is True                 # 值真的變了 → 寫入
    assert SettingsManager(path).get("theme") == "light"


def test_save_force_overwrites(tmp_path):
    path = _tmp_cfg(tmp_path)
    sm = SettingsManager(path)
    sm.set("theme", "dark")
    sm.save()
    assert sm.save(force=True) is True


def test_save_leaves_no_tmp_file(tmp_path):
    path = _tmp_cfg(tmp_path)
    sm = SettingsManager(path)
    sm.set("theme", "dark")
    sm.save()
    leftovers = [n for n in os.listdir(os.path.dirname(path))
                 if n.endswith(".tmp")]
    assert leftovers == []


def test_load_tolerates_corrupt_json(tmp_path):
    path = _tmp_cfg(tmp_path)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        f.write("{ this is not json")
    sm = SettingsManager(path)
    assert sm.get("keep_backups") == DEFAULT_KEEP_BACKUPS   # 退回 DEFAULTS
    assert sm.get("sheet_name") == "NEW"


def test_load_tolerates_missing_file(tmp_path):
    sm = SettingsManager(_tmp_cfg(tmp_path))
    assert sm.get("theme") == "light"


# --------------------------------------------------------------------- #
# P1-2 backup rotation
# --------------------------------------------------------------------- #
def _make_source(tmp_path) -> str:
    src = str(tmp_path / "oqc.xlsx")
    with open(src, "wb") as f:
        f.write(b"PK\x03\x04 fake xlsx payload")
    return src


def _backups_of(backup_dir: str) -> list[str]:
    return sorted(n for n in os.listdir(backup_dir)
                  if n.endswith(".xlsx"))


def test_keep_zero_never_prunes(tmp_path):
    src = _make_source(tmp_path)
    bdir = str(tmp_path / "backup")
    svc = BackupService(src, bdir, keep=0)
    for _ in range(5):
        svc.create_backup()
    assert len(_backups_of(bdir)) == 5


def test_prunes_to_keep_count(tmp_path):
    src = _make_source(tmp_path)
    bdir = str(tmp_path / "backup")
    svc = BackupService(src, bdir, keep=3)
    for i in range(7):
        svc.create_backup()
        os.utime(os.path.join(bdir, _backups_of(bdir)[-1]),
                 (1000 + i, 1000 + i))       # 明確拉開 mtime 以確保排序
    names = _backups_of(bdir)
    assert len(names) == 3                   # 只留最新 3 份


def test_newest_backup_always_kept(tmp_path):
    src = _make_source(tmp_path)
    bdir = str(tmp_path / "backup")
    svc = BackupService(src, bdir, keep=2)
    last = None
    for i in range(5):
        last = svc.create_backup()
        os.utime(last, (1000 + i, 1000 + i))
    assert last is not None
    assert os.path.basename(last) in _backups_of(bdir)


def test_source_excel_never_deleted(tmp_path):
    src = _make_source(tmp_path)
    bdir = str(tmp_path / "backup")
    svc = BackupService(src, bdir, keep=1)
    for i in range(4):
        p = svc.create_backup()
        os.utime(p, (1000 + i, 1000 + i))
    assert os.path.exists(src)               # 正式來源檔必須存活
    assert len(_backups_of(bdir)) == 1


def test_default_keep_comes_from_settings(tmp_path, monkeypatch):
    """未指定 keep 時，應採用 settings.keep_backups（此處強制為 2）。"""
    cfg = _tmp_cfg(tmp_path)
    os.makedirs(os.path.dirname(cfg), exist_ok=True)
    with open(cfg, "w", encoding="utf-8") as f:
        json.dump({"keep_backups": 2}, f)
    monkeypatch.setenv("OQC_TEST_CFG", cfg)

    import src.utils.settings_manager as smmod
    monkeypatch.setattr(smmod, "default_config_path", lambda: cfg)

    src = _make_source(tmp_path)
    bdir = str(tmp_path / "backup")
    svc = BackupService(src, bdir)           # keep 未指定
    assert svc.keep == 2
    for i in range(5):
        p = svc.create_backup()
        os.utime(p, (1000 + i, 1000 + i))
    assert len(_backups_of(bdir)) == 2


def test_cleanup_failure_does_not_raise(tmp_path, monkeypatch):
    """cleanup 出錯時不得讓主要儲存流程崩潰。"""
    src = _make_source(tmp_path)
    bdir = str(tmp_path / "backup")
    svc = BackupService(src, bdir, keep=1)
    svc.create_backup()

    def boom(*_a, **_kw):
        raise OSError("simulated")

    monkeypatch.setattr(os, "remove", boom)
    out = svc.create_backup()                # 不應拋出
    assert out is not None
