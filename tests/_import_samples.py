"""正式匯入測試用的樣本 Excel(全部為假資料) — DB 遷移第 3 天。

涵蓋：重複單號、只與已刪除列重複、日期/月份空白、日期無法解析、日期含時間、
文字數量(可轉／不可轉)、文字箱數、已刪除註記、報告類型備註文字、客戶/公司空白、單號空白。
"""
from __future__ import annotations

from datetime import datetime as D

import openpyxl

HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
           "報告類型(1紙本/2電子)", "數量", "箱數", "併箱", "運送方式",
           "登錄時間", "刪除註記"]

ROWS = [
    # 月份 日期 客戶 公司 單號 出口/國內 報告 數量 箱數 併箱 運送 登錄 刪除
    [9, D(2026, 9, 1), "客戶A", "力禾", "SCO-001", "出口", 1, 100, 1, None, "AIR", D(2026, 9, 1, 8, 0, 0), None],  # 2
    [None, None, "客戶B", "力禾", "SCO-002", "國內", 2, "1,200", 2, "A", None, None, None],   # 3 日期空白＋文字數量
    [None, None, None, None, "SCO-003", None, "1+2", 300, "約一箱", "A", None, "2026/09/01 10:11", None],  # 4 客戶/公司空白＋箱數文字
    [None, D(2026, 9, 2), "客戶C", "力禾", "SCO-001", "出口", "補寄報告", "2K", 0, None, "boat", None, None],  # 5 重複＋備註＋2K
    [None, None, "客戶D", "力禾", "SCO-004", "出口", 1, 50, 1, None, None, None, "DEL:2026/09/03"],  # 6 已刪除
    [10, D(2026, 10, 1), "客戶E", "力禾", "SCO-004", "國內", 1, 60, 1, None, None, None, None],     # 7 只與已刪除重複
    [None, "2026/13/45", "客戶F", "力禾", None, "國內", 1, 70, 1, None, None, None, None],          # 8 日期異常＋單號空白
    [None, D(2026, 10, 2, 15, 30), "客戶G", "力禾", "SCO-005", "出口", 2, "數量待補", "3 箱", None, None, None, None],  # 9 日期含時間＋文字
    [None, None, "客戶H", "力禾", "SCO-006", "出口", 1, 80, 1, None, None, None, "DEL:2026/10/03"],  # 10 已刪除
]

N_TOTAL = len(ROWS)
N_DELETED = 2
N_ACTIVE = N_TOTAL - N_DELETED


def make_book(path: str, rows=None) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(HEADERS)
    for r in (rows if rows is not None else ROWS):
        ws.append(r)
    wb.create_sheet("OTHER").append(["不匯入"])
    wb.save(path)
    wb.close()
