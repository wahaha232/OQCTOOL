"""Fluent 圖示(MIT)與程式圖示的測試(v1.10.0 介面重新設計)。"""
import os
import struct

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication, QPushButton  # noqa: E402

from src.ui import icons, theme                           # noqa: E402
from src.ui.app_state import PAGES                        # noqa: E402
from src.ui.fluent_icons_data import SVG                  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


@pytest.fixture(scope="module")
def app():
    return QApplication.instance() or QApplication([])


def test_every_icon_renders(app):
    for name in SVG:
        pm = icons.pixmap(name, "#123456", 16)
        assert not pm.isNull(), name
        img = pm.toImage()
        # 至少有一個不透明像素(真的畫出東西，不是空白)
        assert any(img.pixelColor(x, y).alpha() > 0
                   for x in range(img.width()) for y in range(img.height())), name


def test_svgs_are_safe_and_colorless():
    for name, svg in SVG.items():
        assert svg.startswith("<svg"), name
        assert "<script" not in svg and "href" not in svg, name


def test_nav_pages_use_known_icons():
    for label, ic in PAGES:
        assert ic in SVG, (label, ic)


def test_unknown_icon_raises(app):
    with pytest.raises(KeyError):
        icons.pixmap("不存在的圖示", "#000000", 16)


def test_icons_follow_theme(app):
    btn = QPushButton("儲存")
    icons.set_dark(False)
    icons.set_icon(btn, "save")
    light = btn.icon().pixmap(16, 16).toImage()
    theme.apply_theme(app, True)               # 會呼叫 refresh_icons()
    dark = btn.icon().pixmap(16, 16).toImage()
    theme.apply_theme(app, False)
    assert light != dark, "切換主題後圖示應重新上色"
    assert icons.color_for("text") == icons.ROLE_COLORS["text"][0]


def test_app_ico_has_all_sizes():
    path = os.path.join(ROOT, "assets", "app.ico")
    with open(path, "rb") as f:
        data = f.read()
    reserved, kind, count = struct.unpack_from("<HHH", data, 0)
    assert (reserved, kind) == (0, 1)
    sizes = sorted((struct.unpack_from("<B", data, 6 + 16 * i)[0] or 256)
                   for i in range(count))
    assert sizes == [16, 24, 32, 48, 64, 128, 256]


def test_dropdown_arrow_image(app):
    path = icons.arrow_image_path("#5A6B7D")
    assert path and os.path.exists(path)
    theme.apply_theme(app, False)
    assert "QComboBox::down-arrow" in app.styleSheet()


def test_third_party_notice_present():
    with open(os.path.join(ROOT, "THIRD_PARTY_NOTICES.md"), encoding="utf-8") as f:
        text = f.read()
    assert "Fluent UI System Icons" in text and "MIT License" in text
