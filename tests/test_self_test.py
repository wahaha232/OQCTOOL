"""`main.py --self-test` 冒煙測試(另開行程執行，避免影響其他測試的對話框設定)。"""
import json
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def test_self_test_passes(tmp_path):
    env = dict(os.environ, QT_QPA_PLATFORM="offscreen")
    proc = subprocess.run([sys.executable, os.path.join(ROOT, "main.py"),
                           "--self-test", str(tmp_path)],
                          cwd=ROOT, env=env, capture_output=True, timeout=180)
    result = json.loads((tmp_path / "self_test_result.json").read_text("utf-8"))
    assert proc.returncode == 0, result
    assert result["ok"] and len(result["steps"]) == 11  # v1.9.0 統計 6～8、v1.9.1 介面 9～11


def test_self_test_requires_folder():
    proc = subprocess.run([sys.executable, os.path.join(ROOT, "main.py"),
                           "--self-test"], cwd=ROOT, capture_output=True,
                          timeout=60)
    assert proc.returncode == 2
