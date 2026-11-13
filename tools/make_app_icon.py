r"""
產生程式圖示 assets\app.ico（exe 檔案圖示用）。

畫法與 src/ui/icons.render_app_icon 相同：主色圓角方塊＋白色 Fluent UI
「clipboard_task_list_ltr」圖示（MIT 授權，見 THIRD_PARTY_NOTICES.md）。

.ico 內含 16、24、32、48、64、128、256 七種尺寸，每個尺寸以 PNG 格式存放
（Windows Vista 以後都支援），自己組檔頭，不需要額外套件。

用法： .venv\Scripts\python.exe tools/make_app_icon.py
改了圖示畫法後重新執行，並重新打包。
"""
from __future__ import annotations

import os
import struct
import sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, ROOT)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

SIZES = (16, 24, 32, 48, 64, 128, 256)


def build_ico(path: str) -> int:
    from PySide6.QtCore import QBuffer, QByteArray, QIODevice
    from PySide6.QtWidgets import QApplication

    from src.ui.icons import render_app_icon

    app = QApplication.instance() or QApplication([])   # noqa: F841 - QPixmap 需要
    images = []
    for s in SIZES:
        data = QByteArray()
        buf = QBuffer(data)
        buf.open(QIODevice.WriteOnly)
        render_app_icon(s).save(buf, "PNG")
        buf.close()
        images.append((s, bytes(data)))

    # ICONDIR(6 bytes) + ICONDIRENTRY(16 bytes)×N + 影像資料
    header = struct.pack("<HHH", 0, 1, len(images))
    offset = 6 + 16 * len(images)
    entries, blobs = b"", b""
    for s, png in images:
        dim = 0 if s >= 256 else s            # 256 在檔頭以 0 表示
        entries += struct.pack("<BBBBHHII", dim, dim, 0, 0, 1, 32,
                               len(png), offset)
        blobs += png
        offset += len(png)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as f:
        f.write(header + entries + blobs)
    return os.path.getsize(path)


if __name__ == "__main__":
    out = os.path.join(ROOT, "assets", "app.ico")
    size = build_ico(out)
    print(f"已產生 {out}（{size:,} bytes，尺寸 {', '.join(map(str, SIZES))}）")
