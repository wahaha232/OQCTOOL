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


# --------------------------------------------------------------------- #
# R2：備份清理的前綴碰撞（prefix collision）
# --------------------------------------------------------------------- #
def _make_sibling(tmp_path, name: str) -> str:
    """在同一資料夾建立另一支同前綴的 Excel（模擬 OQC 與 OQC_2025）。"""
    p = str(tmp_path / name)
    with open(p, "wb") as f:
        f.write(b"PK\x03\x04 other workbook")
    return p


def test_prune_backups_prefix_collision(tmp_path):
    """R2 回歸：清理 OQC.xlsx 的備份時，不得刪除 OQC_2025.xlsx 的備份。

    舊版用 startswith(stem) 判斷，OQC_2025_... 會被誤認為 OQC 的備份。
    """
    bdir = str(tmp_path / "backup")
    os.makedirs(bdir, exist_ok=True)
    src = _make_source(tmp_path)                    # oqc.xlsx
    sibling = _make_sibling(tmp_path, "oqc_2025.xlsx")

    # 兩個不同來源檔、各自已有的備份（檔名樣式互為前綴）
    other_backups = [
        "oqc_2025_20260101_080000_001.xlsx",
        "oqc_2025_20260102_080000_001.xlsx",
        "oqc_2025_20260103_080000_001.xlsx",
    ]
    for name in other_backups:
        with open(os.path.join(bdir, name), "wb") as f:
            f.write(b"sibling backup")

    svc = BackupService(src, bdir, keep=2)
    for _ in range(4):
        svc.create_backup()                         # 產生 oqc_YYYYMMDD_...xlsx

    names = _backups_of(bdir)
    # 自己的備份被裁到 2 份
    assert len([n for n in names if n not in other_backups]) == 2
    # 兄弟檔的備份 3 份全部保留（不會被誤刪）
    for name in other_backups:
        assert name in names, f"誤刪了非本檔的備份: {name}"
    assert os.path.exists(sibling)                  # 兄弟檔本身存活
    assert os.path.exists(src)


def test_prune_never_removes_source_by_prefix(tmp_path):
    """R2：同名樣式的正式來源檔（如 oqc_2025.xlsx）不得被當成備份刪除。"""
    bdir = str(tmp_path / "backup")
    os.makedirs(bdir, exist_ok=True)
    src = _make_source(tmp_path)                    # oqc.xlsx
    sibling = _make_sibling(tmp_path, "oqc_2025.xlsx")

    svc = BackupService(src, bdir, keep=1)
    for _ in range(3):
        svc.create_backup()

    assert os.path.exists(sibling)                  # 未被列入清理
    assert os.path.exists(src)


def test_prune_keep_one_keeps_exactly_one(tmp_path):
    """R2：keep=1 時不得清成 0 份（最新那份一定要留）。"""
    src = _make_source(tmp_path)
    bdir = str(tmp_path / "backup")
    svc = BackupService(src, bdir, keep=1)
    last = None
    for _ in range(5):
        last = svc.create_backup()

    names = _backups_of(bdir)
    assert len(names) == 1                          # 恰好留 1 份
    assert last is not None
    assert os.path.basename(last) in names          # 且是剛建立的那份


def test_prune_orders_by_filename_not_mtime(tmp_path):
    """R2：排序依檔名時間戳，而非 mtime（copy2 會保留來源檔時間）。

    以未來時間戳的備份檔為基準，建立 4 份（含本次新備份），keep=3。
    若誤用 mtime 排序，「最舊」那份（mtime 被設成最新）會被留下，
    正確行為應依檔名時間戳刪掉它。
    """
    src = _make_source(tmp_path)
    bdir = str(tmp_path / "backup")
    svc = BackupService(src, bdir, keep=3)

    # 未來的時間戳 → 一定比本次新備份(現在時間)新，排序才有可預期基準
    names_created = ["oqc_20990101_080000_001.xlsx",
                     "oqc_20990201_080000_001.xlsx",
                     "oqc_20990301_080000_001.xlsx"]
    for name in names_created:
        with open(os.path.join(bdir, name), "wb") as f:
            f.write(b"payload")
    sibling_newest = "oqc_20990401_080000_001.xlsx"
    with open(os.path.join(bdir, sibling_newest), "wb") as f:
        f.write(b"payload")

    oldest_name = names_created[0]
    # 讓「最舊」那份的 mtime 變成最新，測出是否誤用 mtime 排序
    os.utime(os.path.join(bdir, oldest_name), (9_000_000_000, 9_000_000_000))

    svc.create_backup()                             # 觸發清理（共 5 份 → 留 3）
    names = _backups_of(bdir)

    # 依檔名時間戳：本次新備份(2026) 與 20990101 最舊 → 兩者被刪
    assert oldest_name not in names                 # 不得因 mtime 最新而留存
    assert "oqc_20990201_080000_001.xlsx" in names
    assert "oqc_20990301_080000_001.xlsx" in names
    assert sibling_newest in names                  # 檔名時間戳最新的必留
    assert len(names) == 3
