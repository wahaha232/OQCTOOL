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

LIGHT_ACCENT = "#1F6FB2"      # 深藍
LIGHT_BG = "#F4F6FA"
LIGHT_CARD = "#FFFFFF"
LIGHT_TEXT = "#1C2733"
DARK_ACCENT = "#3A8FD4"
DARK_BG = "#181C23"
DARK_CARD = "#222731"
DARK_TEXT = "#E6EAF0"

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
    "secondary": "#5A6B7D", "border": "#DCE3EB",
    "accent": LIGHT_ACCENT,
    "hover": "#EAF1F7", "selected": "#D8E7F5", "disabled": "#9AA4B0",
    "row_alt": "#FAFBFD",
    # 2026/11 重新設計新增
    "accent_hover": "#1B619E", "accent_pressed": "#17557F",
    "accent_disabled_bg": "#A8BDD0", "accent_disabled_fg": "#EEF3F8",
    "button": "#FFFFFF", "button_hover": "#F1F5F9", "button_pressed": "#E3E9F0",
    "button_border": "#CBD5E0",
    "input": "#FFFFFF", "input_border": "#C8D0DA", "input_disabled": "#EFF2F5",
    "header": "#EEF3F8", "header_text": "#33475B", "header_hover": "#E2EBF4",
    "grid": "#E8EDF2",
    "sidebar": "#16324A", "sidebar_text": "#DCE6F0", "sidebar_muted": "#9FB3C6",
    "nav_hover": "rgba(255,255,255,0.10)", "nav_checked": "rgba(255,255,255,0.16)",
    "nav_bar": "#7CC0F5",
    "indicator_border": "#47586B", "indicator_bg": "#FFFFFF",
    "scroll": "#C3CDD8", "scroll_hover": "#A9B6C4",
    "danger": "#B42318", "danger_hover_bg": "#FEF3F2", "danger_border": "#F3B8B2",
    "status": "#EEF3F8",
    "scan_bg": "#EDF5FC", "scan_border": "#BFD9F2",
    "badge_bg": "#E1EFFA", "badge_fg": "#155799",
    # v1.17.0 美術升級：微漸層側欄、柔和卡片底部陰影、主按鈕漸層、狀態橫幅
    "sidebar_top": "#173856", "sidebar_bot": "#0F2438",
    "card_shadow": "#CBD5E1",
    "accent_top": "#267BC2", "accent_bot": "#195E99",
    "ok_bg": "#ECFDF3", "ok_fg": "#166534", "ok_border": "#A7F3D0",
}
DARK_PALETTE = {
    "bg": DARK_BG, "card": DARK_CARD, "text": DARK_TEXT,
    "secondary": "#9AA7B6", "border": "#363E49",
    "accent": DARK_ACCENT,
    "hover": "#313945", "selected": "#2C3F55", "disabled": "#6B7684",
    "row_alt": "#232830",
    "accent_hover": "#4C9CDD", "accent_pressed": "#2F79B8",
    "accent_disabled_bg": "#3A4654", "accent_disabled_fg": "#7C8794",
    "button": "#323945", "button_hover": "#3B4351", "button_pressed": "#2B313B",
    "button_border": "#46505E",
    "input": "#20252D", "input_border": "#45515F", "input_disabled": "#232830",
    "header": "#2B313B", "header_text": "#C7D1DC", "header_hover": "#353D49",
    "grid": "#343C47",
    "sidebar": "#12161C", "sidebar_text": "#C7D1DC", "sidebar_muted": "#7F8C9B",
    "nav_hover": "rgba(255,255,255,0.07)", "nav_checked": "rgba(58,143,212,0.22)",
    "nav_bar": DARK_ACCENT,
    "indicator_border": "#9AA7B6", "indicator_bg": "#2B313B",
    "scroll": "#4A5563", "scroll_hover": "#5C6877",
    "danger": "#F97066", "danger_hover_bg": "#3A2526", "danger_border": "#7A3A36",
    "status": "#22272F",
    "scan_bg": "#1C2938", "scan_border": "#2F4B6B",
    "badge_bg": "#23384E", "badge_fg": "#8BC4F5",
    "sidebar_top": "#141922", "sidebar_bot": "#0D1117",
    "card_shadow": "#14181F",
    "accent_top": "#459AE0", "accent_bot": "#2D7CBF",
    "ok_bg": "#142B22", "ok_fg": "#6EE7B7", "ok_border": "#1F4E3B",
}


def palette(dark: bool) -> dict:
    """取得目前主題的色票；供程式端需要動態配色時使用(不破壞既有 QSS 架構)。"""
    return DARK_PALETTE if dark else LIGHT_PALETTE


def apply_theme(app, dark: bool):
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
QPushButton#Nav:checked {{ background: {p['nav_checked']}; color: white; border-left: 3px solid {p['nav_bar']}; }}
QPushButton#Nav:checked:hover {{ background: {p['nav_checked']}; }}
QPushButton#ThemeBtn {{ background: transparent; color: {p['sidebar_text']};
  border: 1px solid rgba(255,255,255,0.25); }}
QPushButton#ThemeBtn:hover {{ background: {p['nav_hover']}; }}
QPushButton#ThemeBtn:disabled {{ background: {p['nav_checked']}; color: white;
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
