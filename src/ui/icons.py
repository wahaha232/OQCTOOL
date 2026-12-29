"""
icons
=====
Fluent UI System Icons（微軟開源，MIT 授權）的載入與主題配色。

為什麼自己載入、不用 QIcon(檔案路徑)：
    - SVG 原檔沒有顏色，要依淺色／深色主題換色；這裡在繪製前把顏色注入 SVG。
    - 打包版排除了 Qt 的 SVG 圖片外掛(qsvg)與圖示引擎；改用 QtSvg 的
      QSvgRenderer 直接畫成點陣圖，不需要那些外掛，也不需要外部圖檔。

用法：
    set_icon(button, "save")                 # 依目前主題的文字色
    set_icon(button, "save", role="on_accent")  # 深色底按鈕(白色圖示)
    refresh_icons()                          # 切換主題後重新上色(theme.apply_theme 會呼叫)

圖示名稱見 src/ui/fluent_icons_data.py 的 SVG 字典(home、save、delete…)。
"""
from __future__ import annotations

from PySide6.QtCore import QByteArray, QRectF, QSize, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPixmap
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import QAbstractButton, QApplication

from src.ui.fluent_icons_data import SVG

# 按鈕上圖示的預設大小(邏輯像素)；導覽列用較大的 20。
BUTTON_ICON_SIZE = 16
NAV_ICON_SIZE = 20

# 目前主題(由 theme.apply_theme 設定)，決定圖示顏色。
_state = {"dark": False}
_cache: dict[tuple, QPixmap] = {}

# 角色 → (淺色主題顏色, 深色主題顏色)
ROLE_COLORS = {
    "text": ("#1A1A1A", "#F3F3F3"),        # 一般按鈕：跟文字同色
    "on_accent": ("#FFFFFF", "#0B1926"),   # 主色底按鈕(Primary)上的圖示
    "nav": ("#1F2937", "#E6EAF0"),         # Win11 Fluent 側欄導覽(淺灰／深灰底)
    "accent": ("#0078D4", "#60CDFF"),      # 強調用(Win11 Fluent 主色)
    "danger": ("#C42B1C", "#FF99A4"),      # 刪除等危險操作
}
DISABLED_COLORS = ("#9AA4B0", "#6B7684")

_PROP = "fluentIcon"        # 存在按鈕上的屬性：(名稱, 角色, 大小)


def set_dark(dark: bool) -> None:
    """記住目前主題；之後產生的圖示都用這個主題的顏色。"""
    _state["dark"] = bool(dark)


def is_dark() -> bool:
    """目前是否為深色主題(由 theme.apply_theme 設定)；圖表等自繪元件配色用。"""
    return _state["dark"]


def color_for(role: str) -> str:
    light, dark = ROLE_COLORS.get(role, ROLE_COLORS["text"])
    return dark if _state["dark"] else light


def pixmap(name: str, color: str, size: int, dpr: float = 2.0) -> QPixmap:
    """把指定圖示畫成點陣圖(帶裝置像素比，高 DPI 螢幕也清楚)。"""
    key = (name, color, size, dpr)
    if key in _cache:
        return _cache[key]
    svg = SVG.get(name)
    if svg is None:
        raise KeyError(f"沒有這個圖示：{name}")
    # 原檔路徑沒有 fill → 在 <svg> 根節點加上填色，所有路徑都會繼承。
    svg = svg.replace("<svg ", f'<svg fill="{color}" ', 1)
    renderer = QSvgRenderer(QByteArray(svg.encode("utf-8")))
    px = max(1, round(size * dpr))
    pm = QPixmap(px, px)
    pm.fill(Qt.transparent)
    painter = QPainter(pm)
    painter.setRenderHint(QPainter.Antialiasing)
    renderer.render(painter, QRectF(0, 0, px, px))
    painter.end()
    pm.setDevicePixelRatio(dpr)
    _cache[key] = pm
    return pm


def icon(name: str, role: str = "text", size: int = BUTTON_ICON_SIZE) -> QIcon:
    """依目前主題產生圖示(含停用狀態的灰色版本)。"""
    ic = QIcon()
    ic.addPixmap(pixmap(name, color_for(role), size), QIcon.Normal)
    disabled = DISABLED_COLORS[1 if _state["dark"] else 0]
    ic.addPixmap(pixmap(name, disabled, size), QIcon.Disabled)
    return ic


def set_icon(button: QAbstractButton, name: str, role: str = "text",
             size: int = BUTTON_ICON_SIZE) -> QAbstractButton:
    """替按鈕加上圖示，並記住設定，切換主題時 refresh_icons() 會重新上色。"""
    button.setProperty(_PROP, (name, role, size))
    button.setIcon(icon(name, role, size))
    button.setIconSize(QSize(size, size))
    return button


def refresh_icons() -> None:
    """切換主題後，把所有用 set_icon 設定過的按鈕重新上色。"""
    app = QApplication.instance()
    if app is None:
        return
    for top in app.topLevelWidgets():
        for btn in [top, *top.findChildren(QAbstractButton)]:
            spec = btn.property(_PROP) if isinstance(btn, QAbstractButton) else None
            if spec:
                name, role, size = spec
                btn.setIcon(icon(name, role, size))


def arrow_image_path(color: str) -> str:
    """下拉選單箭頭圖檔路徑(QSS 的 image: url() 只能讀檔案)。

    第一次使用時把 Fluent「chevron_down」畫成 PNG 放在暫存資料夾，之後沿用。
    回傳以 / 分隔的路徑；失敗回空字串(下拉選單只是少了箭頭，不影響功能)。
    """
    import os
    import tempfile
    try:
        folder = os.path.join(tempfile.gettempdir(), "OQCTOOL_icons")
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, f"chevron_down_{color.lstrip('#')}.png")
        if not os.path.exists(path):
            pixmap("chevron_down", color, 12, dpr=2.0).save(path, "PNG")
        return path.replace("\\", "/")
    except Exception:                                # pragma: no cover - 防禦性
        return ""


def checkmark_image_path(color: str = "#FFFFFF") -> str:
    """現代複選框勾勾圖檔路徑（2x 抗鋸齒 PNG，供 QCheckBox::indicator:checked）。"""
    import os
    import tempfile
    from PySide6.QtCore import QPointF
    from PySide6.QtGui import QPen
    try:
        folder = os.path.join(tempfile.gettempdir(), "OQCTOOL_icons")
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, f"check_{color.lstrip('#')}.png")
        if not os.path.exists(path):
            pm = QPixmap(24, 24)
            pm.fill(Qt.transparent)
            p = QPainter(pm)
            p.setRenderHint(QPainter.Antialiasing)
            pen = QPen(QColor(color), 3.4, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
            p.setPen(pen)
            p.drawPolyline([QPointF(5.0, 12.6), QPointF(10.0, 17.6), QPointF(19.2, 6.8)])
            p.end()
            pm.save(path, "PNG")
        return path.replace("\\", "/")
    except Exception:                                # pragma: no cover - 防禦性
        return ""


def radio_dot_image_path(color: str) -> str:
    """現代單選鈕內圓點圖檔路徑（2x 抗鋸齒 PNG，供 QRadioButton::indicator:checked）。"""
    import os
    import tempfile
    try:
        folder = os.path.join(tempfile.gettempdir(), "OQCTOOL_icons")
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, f"radio_{color.lstrip('#')}.png")
        if not os.path.exists(path):
            pm = QPixmap(24, 24)
            pm.fill(Qt.transparent)
            p = QPainter(pm)
            p.setRenderHint(QPainter.Antialiasing)
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(color))
            p.drawEllipse(QRectF(6.0, 6.0, 12.0, 12.0))
            p.end()
            pm.save(path, "PNG")
        return path.replace("\\", "/")
    except Exception:                                # pragma: no cover - 防禦性
        return ""


def app_icon() -> QIcon:
    """程式圖示：主色圓角方塊＋白色 Fluent「清單勾選」圖示(多種尺寸)。

    exe 檔案圖示用 tools/make_app_icon.py 以同一個畫法產生 assets/app.ico。
    """
    ic = QIcon()
    for s in (16, 24, 32, 48, 64, 128, 256):
        ic.addPixmap(render_app_icon(s))
    return ic


def render_app_icon(size: int) -> QPixmap:
    """畫出指定像素大小的程式圖示(不帶 DPR，供 .ico 與視窗圖示共用)。"""
    pm = QPixmap(size, size)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    p.setPen(Qt.NoPen)
    p.setBrush(QColor("#1F6FB2"))
    radius = size * 0.22
    p.drawRoundedRect(QRectF(0, 0, size, size), radius, radius)
    glyph = pixmap("app", "#FFFFFF", size, dpr=1.0)
    margin = size * 0.16
    p.drawPixmap(QRectF(margin, margin, size - 2 * margin, size - 2 * margin),
                 glyph, QRectF(0, 0, glyph.width(), glyph.height()))
    p.end()
    return pm
