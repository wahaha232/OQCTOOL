"""
表格共用樣式(P0-4 ~ P0-7)
=========================
把「日期置中、數字右對齊、識別碼等寬字體、固定表頭、hover、selected」
集中成一支，讓首頁與紀錄管理兩張表用同一套規則，避免同一功能寫兩次。

設計原則
--------
- 只處理「呈現」：不動任何資料、排序、篩選、統計邏輯。
- 以既有 PySide6 QTableWidget 為基礎，不引入新 framework / 新元件。
- 對齊與字體一律經由本模組，避免各頁自己寫一套而互相衝突。
"""
from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import QHeaderView, QTableWidget, QTableWidgetItem

# 欄位語意 -> 對齊 / 字體策略
ALIGN_CENTER = "center"     # 日期、月份、分類等短欄位
ALIGN_RIGHT = "right"       # 數字欄位(數量、箱數、筆數)
ALIGN_LEFT = "left"         # 文字欄位(客戶、公司)
MONO = "mono"               # 識別碼(出通單號)


def make_item(text, align: str = ALIGN_LEFT, mono: bool = False,
              tooltip: str | None = None, user_data=None) -> QTableWidgetItem:
    """建立已套用對齊 / 字體 / tooltip 的表格項目。

    align  : ALIGN_CENTER / ALIGN_RIGHT / ALIGN_LEFT
    mono   : True 時使用等寬字體(僅用於識別碼欄位，不會改動整個 APP)
    """
    item = QTableWidgetItem("" if text is None else str(text))
    if align == ALIGN_RIGHT:
        item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
    elif align == ALIGN_CENTER:
        item.setTextAlignment(Qt.AlignCenter)
    else:
        item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
    if mono:
        f = QFont("Consolas")
        f.setStyleHint(QFont.Monospace)
        item.setFont(f)
    if tooltip:
        item.setToolTip(str(tooltip))   # 一律轉字串，避免非字串參數造成 TypeError
    if user_data is not None:
        item.setData(Qt.UserRole, user_data)
    return item


def setup_table(table: QTableWidget, mono_columns=(), center_columns=(),
                right_columns=(), row_height: int = 26,
                stretch_last: bool = False):
    """套用共用表格設定(固定表頭、單列選取、hover 回饋、行高一致)。

    - 固定表頭：垂直捲動時欄位名稱保持可見(P0-5)。
    - 單列選取 + hover：讓使用者知道指向哪一筆(P0-6/P0-7)。
    - 行高一致：避免文字被切掉或行距忽大忽小(P0-4)。
    """
    table.setAlternatingRowColors(False)
    table.setShowGrid(True)
    table.setWordWrap(False)
    table.setCornerButtonEnabled(False)

    # 固定表頭(垂直捲動時不消失)
    vh = table.verticalHeader()
    vh.setVisible(False)                       # 左側列號對資料型表格無資訊價值
    vh.setDefaultSectionSize(row_height)
    vh.setSectionResizeMode(QHeaderView.Fixed)

    hh = table.horizontalHeader()
    hh.setHighlightSections(False)
    hh.setStretchLastSection(stretch_last)
    hh.setSectionsMovable(False)               # 避免使用者誤拖欄位造成困惑
    hh.setFixedHeight(max(hh.sizeHint().height(), 30))

    # hover 需要 mouse tracking 才會在整列上回饋
    table.setMouseTracking(True)
    table.setSelectionBehavior(QTableWidget.SelectRows)
    table.setSelectionMode(QTableWidget.SingleSelection)
    table.setEditTriggers(QTableWidget.NoEditTriggers)

    setattr(table, "_mono_columns", set(mono_columns))
    setattr(table, "_center_columns", set(center_columns))
    setattr(table, "_right_columns", set(right_columns))
    return table


def fill_row(table: QTableWidget, row: int, values, mono_columns=(),
             center_columns=(), right_columns=(), tooltips=None):
    """依欄位語意填入一列(對齊 + 等寬字體 + tooltip)。"""
    for c, val in enumerate(values):
        if c in right_columns:
            align = ALIGN_RIGHT
        elif c in center_columns:
            align = ALIGN_CENTER
        else:
            align = ALIGN_LEFT
        tip = tooltips.get(c) if tooltips else None
        text = "" if val is None else str(val)
        table.setItem(row, c, make_item(text, align=align,
                                        mono=(c in mono_columns),
                                        tooltip=tip or None))


def autosize(table: QTableWidget, min_widths: dict | None = None,
             max_width: int = 420):
    """依內容自動調整欄寬，並套用最小寬度(避免文字被切掉)。

    長文字處理(P0-4)：超過 max_width 就讓 ellipsis 生效，不會把重要欄位擠掉。
    """
    table.resizeColumnsToContents()
    if min_widths:
        for col, w in min_widths.items():
            if table.columnWidth(col) < w:
                table.setColumnWidth(col, w)
    for c in range(table.columnCount()):
        if table.columnWidth(c) > max_width:
            table.setColumnWidth(c, max_width)
