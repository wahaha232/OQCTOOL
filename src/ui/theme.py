"""
Theme (Light / Dark)
====================
提供現代化外觀之樣式表切換(提示詞 §39)。深藍/白專業配色，支援 Light/Dark。

2026/11 介面重新設計(v1.10.0)：
  - 保留深藍主色(使用者已習慣)，統一圓角、間距與字級，參考 Windows 11 Fluent 外觀。
  - 圖示改用 Fluent UI System Icons(MIT，見 THIRD_PARTY_NOTICES.md)，
    由 src/ui/icons.py 依主題上色；切換主題時 apply_theme 會重新上色。
  - 淺色／深色共用同一份樣式範本(_build)，只換色票，避免兩邊改一邊忘一邊。
"""
from __future__ import annotations

LIGHT_ACCENT = "#0078D4"      # Windows 11 Fluent 藍
LIGHT_BG = "#F3F3F3"          # Win11 Mica 淺霧底
LIGHT_CARD = "#FFFFFF"
LIGHT_TEXT = "#1A1A1A"
DARK_ACCENT = "#60CDFF"       # Win11 Fluent 亮藍
DARK_BG = "#202020"           # Win11 Mica 深炭底
DARK_CARD = "#2B2B2B"
DARK_TEXT = "#F3F3F3"

COMMON_QSS = """
QWidget { font-family: "Segoe UI", "Microsoft JhengHei UI", "Microsoft JhengHei", sans-serif;
  font-size: 13px; }
QMessageBox, QDialog { }
QPushButton { padding: 6px 14px; border-radius: 6px; font-weight: 600; min-height: 18px; }
QPushButton:disabled { color: #9AA4B0; }
QLabel#SectionTitle { font-size: 21px; font-weight: 700; padding-bottom: 2px; }
QLabel#FieldLabel { font-weight: 600; }
/* --- 統計卡片(見 P0-2 視覺層級) --- */
QLabel#CardValue   { font-size: 28px; font-weight: 700; }   /* 一般卡片數值 */
QLabel#CardValueHi { font-size: 34px; font-weight: 700; }   /* 核心卡片-總筆數 */
QLabel#CardSub     { font-size: 11px; }                     /* 卡片附註(完整數字) */
/* --- 首頁緊湊卡片：值只出現在統計卡片內，縮小不影響統計分析頁 --- */
QFrame#Card QLabel#CardValue   { font-size: 18px; }
QFrame#Card QLabel#CardValueHi { font-size: 20px; }
/* --- 首頁日期快捷鈕：併入控制列，需比一般按鈕更窄 --- */
QPushButton#Quick { padding: 4px 10px; font-weight: 500; border-radius: 13px; }
/* --- 輔助說明文字(不再用 inline color: gray，才跟得上深色模式) --- */
QLabel#Hint { font-size: 12px; }
/* --- 表格相關 --- */
QLabel#TableHint { padding: 2px 4px; }
QLabel#CountBadge { padding: 2px 9px; border-radius: 10px; font-weight: 600; }
/* --- P2-1 Sidebar：品牌列與導覽按鈕的統一間距/active state --- */
QLabel#Brand { font-size: 16px; font-weight: 700; }
QLabel#BrandLogo { background: transparent; }
/* 側欄版號標籤(2026/10)：比品牌列小、低調但看得清楚 */
QLabel#BrandVersion { font-size: 11px; }
QPushButton#Nav { border-radius: 6px; margin: 1px 0px; font-weight: 600; }
QPushButton#ThemeBtn { padding: 5px 8px; border-radius: 6px; }
QLineEdit, QComboBox, QDateEdit, QSpinBox { padding: 5px 8px; border-radius: 6px; min-height: 20px; }
QToolButton#SpinButton { padding: 0px; }
QLineEdit#NumberEdit { padding: 5px 8px; border-top-right-radius: 0; border-bottom-right-radius: 0;
  border-right: none; }
QTabBar::tab { padding: 7px 16px; margin-right: 2px; border: none; font-weight: 600; }
QScrollBar:vertical { width: 12px; margin: 0px; }
QScrollBar:horizontal { height: 12px; margin: 0px; }
QScrollBar::handle { border-radius: 5px; min-height: 24px; min-width: 24px; }
QScrollBar::add-line, QScrollBar::sub-line { height: 0px; width: 0px; }
QScrollBar::add-page, QScrollBar::sub-page { background: transparent; }
"""

# 深/淺色共用的「Surface / Border / Text / Secondary / Accent」色票(P0-4b)
LIGHT_PALETTE = {
    "bg": LIGHT_BG, "card": LIGHT_CARD, "text": LIGHT_TEXT,
    "secondary": "#5F6368", "border": "#E5E5E5",
    "accent": LIGHT_ACCENT,
    "hover": "#F0F4F9", "selected": "#E5F1FB", "disabled": "#9E9E9E",
    "row_alt": "#FAFAFA",
    "accent_hover": "#106EBE", "accent_pressed": "#005A9E",
    "accent_disabled_bg": "#C7DDF0", "accent_disabled_fg": "#FFFFFF",
    "button": "#FFFFFF", "button_hover": "#F9F9F9", "button_pressed": "#F0F0F0",
    "button_border": "#D1D5DB",
    "input": "#FFFFFF", "input_border": "#D1D5DB", "input_disabled": "#F5F5F5",
    "header": "#F7F7F7", "header_text": "#4B5563", "header_hover": "#EEEEEE",
    "grid": "#ECECEC",
    # Win11 淺霧側邊欄（不再使用舊式硬色塊深藍）
    "sidebar": "#EAEFF5", "sidebar_text": "#1A1A1A", "sidebar_muted": "#5F6368",
    "nav_hover": "rgba(0,0,0,0.045)", "nav_checked": "rgba(0,120,212,0.11)",
    "nav_checked_fg": "#005A9E",
    "nav_bar": "#0078D4",
    "indicator_border": "#6B7280", "indicator_bg": "#FFFFFF",
    "scroll": "#C4C4C4", "scroll_hover": "#9E9E9E",
    "danger": "#C42B1C", "danger_hover_bg": "#FDE7E9", "danger_border": "#F1AEB5",
    "status": "#EAEFF5",
    "scan_bg": "#EBF4FC", "scan_border": "#B8D8F5",
    "badge_bg": "#DCEFFB", "badge_fg": "#005A9E",
    "sidebar_top": "#EEF3F8", "sidebar_bot": "#E8EEF4",
    "card_shadow": "#DCDCDC",
    "accent_top": "#0078D4", "accent_bot": "#0067B8",
    "ok_bg": "#DFF6DD", "ok_fg": "#107C10", "ok_border": "#A7E0A5",
}
DARK_PALETTE = {
    "bg": DARK_BG, "card": DARK_CARD, "text": DARK_TEXT,
    "secondary": "#A6A6A6", "border": "#3A3A3A",
    "accent": DARK_ACCENT,
    "hover": "#323232", "selected": "#263B4D", "disabled": "#707070",
    "row_alt": "#262626",
    "accent_hover": "#4CC2FF", "accent_pressed": "#38B6FF",
    "accent_disabled_bg": "#3A4654", "accent_disabled_fg": "#8A94A0",
    "button": "#333333", "button_hover": "#3C3C3C", "button_pressed": "#2A2A2A",
    "button_border": "#484848",
    "input": "#272727", "input_border": "#484848", "input_disabled": "#242424",
    "header": "#2D2D2D", "header_text": "#CFCFCF", "header_hover": "#383838",
    "grid": "#343434",
    "sidebar": "#1C1C1C", "sidebar_text": "#F3F3F3", "sidebar_muted": "#9E9E9E",
    "nav_hover": "rgba(255,255,255,0.06)", "nav_checked": "rgba(96,205,255,0.14)",
    "nav_checked_fg": "#FFFFFF",
    "nav_bar": "#60CDFF",
    "indicator_border": "#9E9E9E", "indicator_bg": "#2B2B2B",
    "scroll": "#555555", "scroll_hover": "#707070",
    "danger": "#FF99A4", "danger_hover_bg": "#442726", "danger_border": "#8E3B3B",
    "status": "#1C1C1C",
    "scan_bg": "#1F2D3A", "scan_border": "#2E4D6B",
    "badge_bg": "#233C52", "badge_fg": "#7DD3FC",
    "sidebar_top": "#1E1E1E", "sidebar_bot": "#181818",
    "card_shadow": "#141414",
    "accent_top": "#60CDFF", "accent_bot": "#4CC2FF",
    "ok_bg": "#1E3323", "ok_fg": "#6CCB5F", "ok_border": "#2E5438",
}


def palette(dark: bool) -> dict:
    """取得目前主題的色票；供程式端需要動態配色時使用(不破壞既有 QSS 架構)。"""
    return DARK_PALETTE if dark else LIGHT_PALETTE


def apply_theme(app, dark: bool):
    # v2.0.0：同步驅動 PySide6-Fluent-Widgets 主題與 Win11 強調色
    try:
        from qfluentwidgets import Theme, setTheme, setThemeColor
        setTheme(Theme.DARK if dark else Theme.LIGHT)
        setThemeColor(DARK_ACCENT if dark else LIGHT_ACCENT)
    except Exception:                       # pragma: no cover - 防禦性
        pass
    if dark:
        palette_qss = _build_dark()
    else:
        palette_qss = _build_light()
    app.setStyleSheet(COMMON_QSS + palette_qss)
    # 圖示依主題重新上色(Fluent 圖示本身沒有顏色)。
    try:
        from src.ui import icons
        icons.set_dark(dark)
        icons.refresh_icons()
    except Exception:                       # pragma: no cover - 圖示失敗不影響主題
        pass


def _build_light() -> str:
    return _build(LIGHT_PALETTE)


def _build_dark() -> str:
    return _build(DARK_PALETTE)


def _arrow_qss(p: dict) -> str:
    """下拉選單箭頭＋現代複選框／單選鈕圖檔樣式(QSS 的 image: url() 需讀實體檔)。"""
    parts: list[str] = []
    try:
        from src.ui.icons import (arrow_image_path, checkmark_image_path,
                                  radio_dot_image_path)
        arrow = arrow_image_path(p["secondary"])
        check = checkmark_image_path("#FFFFFF")
        radio = radio_dot_image_path(p["accent"])
    except Exception:                       # pragma: no cover - 沒有 QApplication 等情況
        arrow = check = radio = ""
    if arrow:
        parts.append(
            f"QComboBox::down-arrow, QDateEdit::down-arrow {{ image: url({arrow}); "
            f"width: 12px; height: 12px; }}")
    if check:
        parts.append(
            f"QCheckBox::indicator:checked {{ image: url({check}); }}")
    if radio:
        parts.append(
            f"QRadioButton::indicator:checked {{ image: url({radio}); }}")
    return ("\n".join(parts) + "\n") if parts else ""


def _build(p: dict) -> str:
    """依色票產生主題樣式(淺色／深色共用同一份範本)。"""
    return _arrow_qss(p) + f"""
QWidget {{ background: {p['bg']}; color: {p['text']}; }}
QFrame#Card {{ background: {p['card']}; border: 1px solid {p['border']};
  border-bottom: 2px solid {p['card_shadow']}; border-radius: 10px; }}
QFrame#Card QLabel, QFrame#Card QCheckBox, QFrame#Card QRadioButton {{ background: transparent; }}
QFrame#ScanCard {{ background: {p['scan_bg']}; border: 1px solid {p['scan_border']};
  border-left: 4px solid {p['accent']}; border-bottom: 2px solid {p['scan_border']};
  border-radius: 10px; }}
QFrame#ScanCard QLabel {{ background: transparent; }}
QLabel#QtyBadge {{ background: {p['badge_bg']}; color: {p['badge_fg']};
  border-radius: 10px; padding: 2px 9px; font-weight: 700; font-size: 12px; }}
QLabel#SaveBanner {{ background: {p['ok_bg']}; color: {p['ok_fg']};
  border: 1px solid {p['ok_border']}; border-radius: 8px; padding: 6px 12px; font-weight: 600; }}
QFrame#Sidebar {{
  background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
    stop:0 {p['sidebar_top']}, stop:1 {p['sidebar_bot']});
  border-right: 1px solid {p['border']};
}}
QFrame#Sidebar QLabel {{ background: transparent; color: {p['sidebar_text']}; }}
QFrame#Sidebar QLabel#BrandVersion {{ color: {p['sidebar_muted']}; }}
QPushButton {{
  background: {p['button']}; color: {p['text']}; border: 1px solid {p['button_border']};
}}
QPushButton:hover {{ background: {p['button_hover']}; }}
QPushButton:pressed {{ background: {p['button_pressed']}; }}
QPushButton:focus {{ border: 1px solid {p['accent']}; }}
QPushButton#Primary {{
  background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
    stop:0 {p['accent_top']}, stop:1 {p['accent_bot']});
  color: white; border: 1px solid {p['accent_bot']};
}}
QPushButton#Primary:hover {{ background: {p['accent_hover']}; border-color: {p['accent_hover']}; }}
QPushButton#Primary:pressed {{ background: {p['accent_pressed']}; }}
QPushButton#Primary:disabled {{ background: {p['accent_disabled_bg']}; color: {p['accent_disabled_fg']};
  border-color: {p['accent_disabled_bg']}; }}
QPushButton#Danger {{ color: {p['danger']}; border: 1px solid {p['danger_border']}; }}
QPushButton#Danger:hover {{ background: {p['danger_hover_bg']}; }}
QPushButton#Nav {{ background: transparent; color: {p['sidebar_text']}; border: none;
  border-left: 3px solid transparent; text-align: left; padding: 9px 12px; }}
QPushButton#Nav:hover {{ background: {p['nav_hover']}; }}
QPushButton#Nav:checked {{ background: {p['nav_checked']}; color: {p['nav_checked_fg']}; border-left: 3px solid {p['nav_bar']}; }}
QPushButton#Nav:checked:hover {{ background: {p['nav_checked']}; }}
QPushButton#ThemeBtn {{ background: transparent; color: {p['sidebar_text']};
  border: 1px solid {p['border']}; }}
QPushButton#ThemeBtn:hover {{ background: {p['nav_hover']}; }}
QPushButton#ThemeBtn:disabled {{ background: {p['nav_checked']}; color: {p['nav_checked_fg']};
  border: 1px solid {p['nav_bar']}; }}
QLineEdit, QComboBox, QDateEdit, QSpinBox {{
  background: {p['input']}; border: 1.5px solid {p['input_border']}; color: {p['text']};
}}
QLineEdit:hover, QComboBox:hover, QDateEdit:hover {{ border: 1.5px solid {p['secondary']}; }}
QLineEdit:focus, QComboBox:focus, QDateEdit:focus {{ border: 1.5px solid {p['accent']}; }}
QLineEdit:read-only {{ background: {p['input_disabled']}; }}
QComboBox::drop-down, QDateEdit::drop-down {{ subcontrol-origin: padding;
  subcontrol-position: top right; width: 22px; border: none; background: transparent; }}
QComboBox QAbstractItemView {{ background: {p['card']}; border: 1px solid {p['border']};
  selection-background-color: {p['selected']}; selection-color: {p['text']}; }}
QToolButton#SpinButton {{
  background: {p['button']}; border: 1px solid {p['input_border']}; color: {p['text']};
  border-radius: 0;
}}
QToolButton#SpinButton:hover {{ background: {p['button_hover']}; }}
QToolButton#SpinButton:pressed {{ background: {p['button_pressed']}; }}
QHeaderView::section {{ background: {p['header']}; color: {p['header_text']}; border: none;
  padding: 8px 8px; font-weight: 600; border-bottom: 1px solid {p['border']}; }}
QHeaderView::section:hover {{ background: {p['header_hover']}; }}
QTableWidget {{ background: {p['card']}; gridline-color: transparent;
  border: 1px solid {p['border']}; border-bottom: 2px solid {p['card_shadow']};
  border-radius: 8px; }}
QTableWidget::item {{ border-bottom: 1px solid {p['grid']}; padding: 4px 6px; }}
/* P0-6/7：hover 與 selected 狀態(清楚但不誇張，不用動畫) */
QTableWidget::item:hover {{ background: {p['hover']}; }}
QTableWidget::item:selected {{ background: {p['selected']}; color: {p['text']}; }}
QTableWidget::item:selected:hover {{ background: {p['selected']}; }}
QTableWidget QTableCornerButton::section {{ background: {p['header']}; border: none; }}
/* P0-9 狀態列的輔助文字 */
QLabel#Hint {{ color: {p['secondary']}; }}
QLabel#CardSub {{ color: {p['secondary']}; }}
QLabel#TableHint {{ color: {p['secondary']}; }}
QLabel#CountBadge {{ background: {p['header']}; color: {p['header_text']}; }}
QComboBox:disabled, QDateEdit:disabled, QLineEdit:disabled {{
  background: {p['input_disabled']}; color: {p['disabled']}; }}
QSplitter::handle {{ background: {p['border']}; }}
QSplitter::handle:hover {{ background: {p['accent']}; }}
QTabWidget::pane {{ border: 1px solid {p['border']}; border-radius: 8px; top: -1px;
  background: {p['card']}; }}
QTabBar::tab {{ background: transparent; color: {p['secondary']};
  border-bottom: 2px solid transparent; }}
QTabBar::tab:hover {{ color: {p['text']}; }}
QTabBar::tab:selected {{ color: {p['accent']}; border-bottom: 2px solid {p['accent']}; }}
QGroupBox {{ border: 1px solid {p['border']}; border-radius: 8px; margin-top: 12px;
  padding-top: 8px; font-weight: 600; }}
QGroupBox::title {{ subcontrol-origin: margin; left: 10px; padding: 0 4px; }}
QRadioButton, QCheckBox {{ spacing: 7px; color: {p['text']}; margin-right: 10px; }}
QRadioButton:disabled, QCheckBox:disabled {{ color: {p['disabled']}; }}
QRadioButton::indicator, QCheckBox::indicator {{
  width: 16px; height: 16px; background: {p['indicator_bg']};
  border: 2px solid {p['indicator_border']};   /* 框線加深，讓方塊明顯可見 */
  border-radius: 4px;
}}
QCheckBox::indicator {{ border-radius: 4px; }}
QRadioButton::indicator {{ border-radius: 9px; }}
QRadioButton::indicator:hover, QCheckBox::indicator:hover {{
  border: 2px solid {p['accent']};
}}
QCheckBox::indicator:checked {{
  background: {p['accent']}; border: 2px solid {p['accent']};
}}
QRadioButton::indicator:checked {{
  background: {p['indicator_bg']}; border: 2px solid {p['accent']};
}}
QRadioButton::indicator:disabled, QCheckBox::indicator:disabled {{
  border-color: {p['disabled']}; background: {p['input_disabled']};
}}
QStatusBar {{ background: {p['status']}; color: {p['header_text']};
  border-top: 1px solid {p['border']}; }}
QStatusBar QLabel, QStatusBar QWidget {{ background: transparent; }}
QToolTip {{ background: {p['card']}; color: {p['text']}; border: 1px solid {p['border']};
  padding: 4px 6px; }}
/* P2-4：捲軸配色 */
QScrollBar::handle {{ background: {p['scroll']}; }}
QScrollBar::handle:hover {{ background: {p['scroll_hover']}; }}
QScrollBar {{ background: transparent; border: none; }}
"""
