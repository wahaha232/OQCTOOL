"""
Theme (Light / Dark)
====================
提供現代化外觀之樣式表切換(提示詞 §39)。深藍/白專業配色，支援 Light/Dark。
"""
from __future__ import annotations

LIGHT_ACCENT = "#1F6FB2"      # 深藍
LIGHT_BG = "#F4F6F9"
LIGHT_CARD = "#FFFFFF"
LIGHT_TEXT = "#1C2733"
DARK_ACCENT = "#3A8FD4"
DARK_BG = "#1E222A"
DARK_CARD = "#2A2F3A"
DARK_TEXT = "#E6EAF0"

COMMON_QSS = """
QWidget { font-family: "Segoe UI", "Microsoft JhengHei", sans-serif; }
QMessageBox, QDialog { }
QPushButton { padding: 6px 14px; border-radius: 4px; border: 1px solid transparent; font-weight: 600; }
QPushButton:disabled { color: #9AA4B0; }
QLabel#SectionTitle { font-size: 20px; font-weight: 700; }
QLabel#FieldLabel { font-weight: 600; }
/* --- 統計卡片(見 P0-2 視覺層級) --- */
QLabel#CardValue   { font-size: 28px; font-weight: 700; }   /* 一般卡片數值 */
QLabel#CardValueHi { font-size: 34px; font-weight: 700; }   /* 核心卡片-總筆數 */
QLabel#CardSub     { font-size: 11px; }                     /* 卡片附註(完整數字) */
/* --- 首頁緊湊卡片：值只出現在統計卡片內，縮小不影響統計分析頁 --- */
QFrame#Card QLabel#CardValue   { font-size: 18px; }
QFrame#Card QLabel#CardValueHi { font-size: 20px; }
/* --- 首頁日期快捷鈕：併入控制列，需比一般按鈕更窄 --- */
QPushButton#Quick { padding: 4px 10px; font-weight: 500; }
/* --- 輔助說明文字(不再用 inline color: gray，才跟得上深色模式) --- */
QLabel#Hint { font-size: 12px; }
/* --- 表格相關 --- */
QLabel#TableHint { padding: 2px 4px; }
QLabel#CountBadge { padding: 2px 8px; border-radius: 9px; font-weight: 600; }
/* --- P2-1 Sidebar：品牌列與導覽按鈕的統一間距/active state --- */
QLabel#Brand { font-size: 17px; font-weight: 700; margin-bottom: 10px; }
/* 側欄版號標籤(2026/10)：比品牌列小、低調但看得清楚 */
QLabel#BrandVersion { font-size: 11px; }
QPushButton#Nav { border-radius: 6px; margin: 1px 2px; }
QPushButton#ThemeBtn { padding: 5px 10px; }
QLineEdit, QComboBox, QDateEdit, QSpinBox { padding: 6px 8px; border-radius: 4px; }
QToolButton#SpinButton { padding: 0px; }
QLineEdit#NumberEdit { padding: 6px 8px; border-top-right-radius: 0; border-bottom-right-radius: 0;
  border-right: none; }
QScrollBar:vertical { width: 12px; margin: 0px; }
QScrollBar:horizontal { height: 12px; margin: 0px; }
QScrollBar::handle { border-radius: 5px; min-height: 24px; min-width: 24px; }
QScrollBar::add-line, QScrollBar::sub-line { height: 0px; width: 0px; }
QScrollBar::add-page, QScrollBar::sub-page { background: transparent; }
"""

# 深/淺色共用的「Surface / Border / Text / Secondary / Accent」色票(P0-4b)
LIGHT_PALETTE = {
    "bg": LIGHT_BG, "card": LIGHT_CARD, "text": LIGHT_TEXT,
    "secondary": "#5A6B7D", "border": "#D6DEE7",
    "accent": LIGHT_ACCENT,
    "hover": "#EAF1F7", "selected": "#D8E7F5", "disabled": "#9AA4B0",
    "row_alt": "#FAFBFD",
}
DARK_PALETTE = {
    "bg": DARK_BG, "card": DARK_CARD, "text": DARK_TEXT,
    "secondary": "#9AA7B6", "border": "#3A434E",
    "accent": DARK_ACCENT,
    "hover": "#333B47", "selected": "#2C3F55", "disabled": "#6B7684",
    "row_alt": "#262B34",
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



def _build_light() -> str:
    return f"""
QWidget {{ background: {LIGHT_BG}; color: {LIGHT_TEXT}; }}
QFrame#Card {{ background: {LIGHT_CARD}; border-radius: 8px; }}
QFrame#Sidebar {{ background: #16324a; }}
QPushButton {{
  background: #E6EAF0; color: {LIGHT_TEXT}; border: 1px solid #CBD5E0;
}}
QPushButton#Primary {{ background: {LIGHT_ACCENT}; color: white; }}
QPushButton#Primary:hover {{ background: #1B619E; }}
QPushButton#Primary:pressed {{ background: #17557F; }}
QPushButton#Primary:disabled {{ background: #A8BDD0; color: #EEF3F8; }}
QPushButton#Nav {{ background: transparent; color: white; border: none; text-align: left; padding: 10px 14px; }}
QPushButton#Nav:hover {{ background: rgba(255,255,255,0.10); }}
QPushButton#Nav:checked {{ background: rgba(255,255,255,0.18); border-left: 3px solid #FFFFFF; }}
QPushButton#Nav:checked:hover {{ background: rgba(255,255,255,0.22); }}
QPushButton#ThemeBtn {{ background: {LIGHT_ACCENT}; color: white; }}
QLineEdit, QComboBox, QDateEdit, QSpinBox {{
  background: white; border: 1px solid #C8D0DA; color:{LIGHT_TEXT};
}}
QToolButton#SpinButton {{
  background: #E6EAF0; border: 1px solid #C8D0DA; color: {LIGHT_TEXT};
  border-radius: 0;
}}
QToolButton#SpinButton:hover {{ background: #D3DAE3; }}
QToolButton#SpinButton:pressed {{ background: #BFC8D3; }}
QLineEdit:focus, QComboBox:focus, QDateEdit:focus {{ border: 1px solid {LIGHT_ACCENT}; }}
QHeaderView::section {{ background:#EAF1F7; color:#33475B; border:none; padding:6px; border-bottom:1px solid #D6E0EA; }}
QHeaderView::section:hover {{ background:#DEEAF3; }}
QTableWidget {{ background: white; gridline-color:#E5EAF0; }}
/* P0-6/7：hover 與 selected 狀態(清楚但不誇張，不用動畫) */
QTableWidget::item:hover {{ background: {LIGHT_PALETTE['hover']}; }}
QTableWidget::item:selected {{ background: {LIGHT_PALETTE['selected']}; color: {LIGHT_TEXT}; }}
QTableWidget::item:selected:hover {{ background: {LIGHT_PALETTE['selected']}; }}
/* 表頭不可拖動/固定：QHeaderView 已設 fixed，樣式上加強分隔線 */
QTableWidget QTableCornerButton::section {{ background:#EAF1F7; border:none; }}
/* P0-9 狀態列的輔助文字 */
QLabel#Hint {{ color: #5A6B7D; }}
QLabel#CardSub {{ color: #5A6B7D; }}
QLabel#TableHint {{ color: #5A6B7D; }}
QLabel#CountBadge {{ background:#EAF1F7; color:#33475B; }}
QComboBox:disabled, QDateEdit:disabled {{ background:#EFF2F5; color:#9AA4B0; }}
QSplitter::handle {{ background:#DDE3EA; }}
QTabWidget::pane {{ border:1px solid #D6DEE7; }}
QRadioButton, QCheckBox {{ spacing: 7px; color: {LIGHT_TEXT}; }}
QRadioButton::indicator, QCheckBox::indicator {{
  width: 16px; height: 16px; background: #FFFFFF;
  border: 2px solid #47586B;   /* 加深淺色模式框線，讓方塊明顯可見 */
  border-radius: 3px;
}}
QCheckBox::indicator {{ border-radius: 3px; }}
QRadioButton::indicator {{ border-radius: 8px; }}
QRadioButton::indicator:hover, QCheckBox::indicator:hover {{
  border: 2px solid {LIGHT_ACCENT};
}}
QCheckBox::indicator:checked {{
  background: {LIGHT_ACCENT}; border: 2px solid {LIGHT_ACCENT};
}}
QRadioButton::indicator:checked {{
  background: {LIGHT_ACCENT}; border: 2px solid {LIGHT_ACCENT};
}}
QStatusBar {{ background:#EAF1F7; color:#33475B; }}
/* P2-4：捲軸配色(淺色) */
QScrollBar::handle {{ background: #C3CDD8; }}
QScrollBar::handle:hover {{ background: #A9B6C4; }}
QScrollBar {{ background: transparent; border: none; }}
QSplitter::handle:hover {{ background: {LIGHT_ACCENT}; }}
"""


def _build_dark() -> str:
    return f"""
QWidget {{ background: {DARK_BG}; color: {DARK_TEXT}; }}
QFrame#Card {{ background: {DARK_CARD}; border-radius: 8px; }}
QFrame#Sidebar {{ background: #11161d; }}
QPushButton {{
  background: #39424F; color: {DARK_TEXT}; border: 1px solid #4A5563;
}}
QPushButton#Primary {{ background: {DARK_ACCENT}; color: white; }}
QPushButton#Primary:hover {{ background: #4C9CDD; }}
QPushButton#Primary:pressed {{ background: #2F79B8; }}
QPushButton#Primary:disabled {{ background: #3A4654; color: #7C8794; }}
QPushButton#Nav {{ background: transparent; color: {DARK_TEXT}; border: none; text-align:left; padding:10px 14px; }}
QPushButton#Nav:hover {{ background: rgba(255,255,255,0.08); }}
QPushButton#Nav:checked {{ background: rgba(255,255,255,0.14); border-left: 3px solid {DARK_ACCENT}; }}
QPushButton#Nav:checked:hover {{ background: rgba(255,255,255,0.18); }}
QPushButton#ThemeBtn {{ background: {DARK_ACCENT}; color: white; }}
QLineEdit, QComboBox, QDateEdit, QSpinBox {{
  background: {DARK_CARD}; border: 1px solid #45515F; color:{DARK_TEXT};
}}
QToolButton#SpinButton {{
  background: #39424F; border: 1px solid #45515F; color: {DARK_TEXT};
  border-radius: 0;
}}
QToolButton#SpinButton:hover {{ background: #46515F; }}
QToolButton#SpinButton:pressed {{ background: #2E3540; }}
QLineEdit:focus, QComboBox:focus, QDateEdit:focus {{ border: 1px solid {DARK_ACCENT}; }}
QHeaderView::section {{ background:#2E3540; color:#C7D1DC; border:none; padding:6px; }}
QHeaderView::section:hover {{ background:#37404D; }}
QTableWidget {{ background: {DARK_CARD}; gridline-color:#38414C; }}
/* P0-6/7：hover 與 selected(深色模式需明確可辨) */
QTableWidget::item:hover {{ background: {DARK_PALETTE['hover']}; }}
QTableWidget::item:selected {{ background: {DARK_PALETTE['selected']}; color: {DARK_TEXT}; }}
QTableWidget::item:selected:hover {{ background: {DARK_PALETTE['selected']}; }}
QTableWidget QTableCornerButton::section {{ background:#2E3540; border:none; }}
/* 輔助文字：深色模式需提高對比 */
QLabel#Hint {{ color: #9AA7B6; }}
QLabel#CardSub {{ color: #9AA7B6; }}
QLabel#TableHint {{ color: #9AA7B6; }}
QLabel#CountBadge {{ background:#37404D; color:#C7D1DC; }}
QComboBox:disabled, QDateEdit:disabled {{ background:#252A33; color:#6B7684; }}
QTabWidget::pane {{ border:1px solid #3A434E; }}
QStatusBar {{ background:#272D36; color:#C7D1DC; }}
/* P2-4：捲軸配色(深色) */
QScrollBar::handle {{ background: #4A5563; }}
QScrollBar::handle:hover {{ background: #5C6877; }}
QScrollBar {{ background: transparent; border: none; }}
QSplitter::handle:hover {{ background: {DARK_ACCENT}; }}
QRadioButton, QCheckBox {{ spacing: 7px; color: {DARK_TEXT}; }}
QRadioButton::indicator, QCheckBox::indicator {{
  width: 16px; height: 16px; background: #343B46;
  border: 2px solid #9AA7B6;
  border-radius: 3px;
}}
QCheckBox::indicator {{ border-radius: 3px; }}
QRadioButton::indicator {{ border-radius: 8px; }}
QRadioButton::indicator:hover, QCheckBox::indicator:hover {{
  border: 2px solid {DARK_ACCENT};
}}
QCheckBox::indicator:checked {{
  background: {DARK_ACCENT}; border: 2px solid {DARK_ACCENT};
}}
QRadioButton::indicator:checked {{
  background: {DARK_ACCENT}; border: 2px solid {DARK_ACCENT};
}}
"""
