"""
P0-1 寫入前定位驗證測試（row identity guard）。

情境：畫面讀取後，Excel 於外部被插列 / 排序 / 刪列，導致畫面快取的
excel_row 不再是同一筆資料。ExcelService.update_record / soft_delete_record
必須：
  1. 單號仍相符 → 正常寫入原列
  2. 單號不符但全表僅一筆同單號 → 自動重新定位後寫入該列
  3. 找不到該單號 → 丟出 RecordRowMismatchError，且完全不寫入
  4. 出現多筆同單號 → 丟出 RecordRowMismatchError，且完全不寫入

全程使用 temporary Excel，不觸碰任何正式資料。
"""
import os
import sys
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl                                   # noqa: E402
import pytest                                     # noqa: E402

from src.models.oqc_record import OQCRecord       # noqa: E402
from src.services.excel_service import (ExcelService,          # noqa: E402
                                        ExcelSourceChangedError,
                                        RecordRowMismatchError)

HEADERS = ["月份", "日期", "客戶名稱", "公司", "出通單號", "出口/國內",
           "報告類型(1紙本/2電子)"]
DOC_COL = 5


def _make_book(path: str, docs: list[str]):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NEW"
    ws.append(HEADERS)
    for i, doc in enumerate(docs):
        ws.append([9, datetime(2026, 9, 8 + i), f"客戶{i}", "力禾", doc,
                   "出口", "1"])
    wb.save(path)


def _record(doc: str, **kw) -> OQCRecord:
    base = dict(month=9, date=datetime(2026, 9, 8), customer="客戶",
                company="力禾", document_number=doc, shipment_type="出口",
                report_type="紙本")
    base.update(kw)
    return OQCRecord(**base)


@pytest.fixture()
def book(tmp_path):
    """建立臨時 Excel 並回傳 (path, docs)。"""
    path = str(tmp_path / "oqc.xlsx")
    docs = ["DOC-A", "DOC-B", "DOC-C"]
    _make_book(path, docs)
    return path, docs


def _rows(path: str, sheet: str = "NEW") -> list[tuple]:
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet]
    data = [tuple(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    return data


def _rewrite_cells(path: str, edits: list[tuple[int, int, object]]):
    """一次載入 → 套用多個 (row, col, value) → 一次存檔。"""
    wb = openpyxl.load_workbook(path)
    ws = wb["NEW"]
    for row, col, value in edits:
        ws.cell(row=row, column=col).value = value
    wb.save(path)
    wb.close()


def _insert_row(path: str, at: int):
    wb = openpyxl.load_workbook(path)
    wb["NEW"].insert_rows(at)
    wb.save(path)
    wb.close()


def _delete_marker_col(path: str) -> int:
    wb = openpyxl.load_workbook(path)
    header = [c.value for c in wb["NEW"][1]]
    wb.close()
    return header.index("刪除註記") + 1


# --------------------------------------------------------------------- #
# 修改 (update_record)
# --------------------------------------------------------------------- #
def test_update_same_row_ok(book):
    """單號仍相符 → 可就地更新原列。"""
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    rec = svc.find_by_document("DOC-B")
    row = rec.excel_row
    rec.customer = "新客戶名"
    svc.update_record(row, rec)
    svc.close()

    svc2 = ExcelService(path, "NEW")
    svc2.load()
    again = svc2.find_by_document("DOC-B")
    assert again.customer == "新客戶名"
    assert again.excel_row == row            # 列號未變
    svc2.close()


def test_update_relocates_after_insert(book):
    """外部在資料上方插列 → 舊列號已變，需依單號重新定位。"""
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    rec = svc.find_by_document("DOC-B")
    stale_row = rec.excel_row

    # 模擬外部插列後重新載入（實際 UI 下一次操作必定重新 load）
    _insert_row(path, 2)
    svc.load()

    rec.customer = "插列後更新"
    svc.update_record(stale_row, rec)        # 傳入舊列號
    svc.close()

    svc2 = ExcelService(path, "NEW")
    svc2.load()
    moved = svc2.find_by_document("DOC-B")
    assert moved.customer == "插列後更新"
    assert moved.excel_row == stale_row + 1  # 已自動 +1 命中正確列
    assert svc2.find_by_document("DOC-A").customer == "客戶0"  # 未被波及
    svc2.close()


def test_update_aborts_when_doc_missing(book):
    """單號在 Excel 中已不存在 → 中止，且不得寫入任何內容。"""
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    rec = svc.find_by_document("DOC-B")
    stale_row = rec.excel_row

    _rewrite_cells(path, [(stale_row, DOC_COL, "DOC-X")])   # 外部改掉單號
    svc.load()

    before = _rows(path)
    rec.customer = "不應被寫入"
    with pytest.raises(RecordRowMismatchError):
        svc.update_record(stale_row, rec)
    svc.close()
    assert _rows(path) == before             # 檔案完全未被修改


def test_update_aborts_on_duplicate_doc(tmp_path):
    """全表出現多筆同單號 → 無法判定目標，中止且不寫入。"""
    path = str(tmp_path / "dup.xlsx")
    _make_book(path, ["DOC-A", "DOC-B", "DOC-C", "DOC-D"])
    svc = ExcelService(path, "NEW")
    svc.load()
    rec = svc.find_by_document("DOC-B")
    stale_row = rec.excel_row

    # 情境：原列(第三列)被外部改成別的單號，且第四、第五列都變成 DOC-B
    # → 原列號已非 DOC-B、且全表有兩筆 DOC-B，無法判定，必須中止
    _rewrite_cells(path, [(stale_row, DOC_COL, "DOC-Y"),
                          (stale_row + 1, DOC_COL, "DOC-B"),
                          (stale_row + 2, DOC_COL, "DOC-B")])
    svc.load()

    before = _rows(path)
    with pytest.raises(RecordRowMismatchError):
        svc.update_record(stale_row, rec)
    svc.close()
    assert _rows(path) == before


# --------------------------------------------------------------------- #
# 軟刪除 (soft_delete_record)
# --------------------------------------------------------------------- #
def test_soft_delete_same_row_ok(book):
    """軟刪除：單號相符 → 標記正確列，且該列不再出現在 read_all。"""
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    rec = svc.find_by_document("DOC-B")
    row = rec.excel_row
    svc.soft_delete_record(row, rec.document_number)
    svc.close()

    svc2 = ExcelService(path, "NEW")
    svc2.load()
    assert svc2.find_by_document("DOC-B") is None
    assert svc2.find_by_document("DOC-A") is not None
    assert svc2.find_by_document("DOC-C") is not None
    svc2.close()

    del_col = _delete_marker_col(path)
    wb = openpyxl.load_workbook(path)
    assert str(wb["NEW"].cell(row=row, column=del_col).value
               ).startswith("DEL:")
    wb.close()


def test_soft_delete_relocates_after_insert(book):
    """軟刪除：外部插列後，仍標記到正確的單號列，且不誤標鄰列。"""
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    rec = svc.find_by_document("DOC-B")
    stale_row = rec.excel_row

    _insert_row(path, 2)
    svc.load()

    svc.soft_delete_record(stale_row, rec.document_number)
    svc.close()

    del_col = _delete_marker_col(path)
    wb = openpyxl.load_workbook(path)
    ws = wb["NEW"]
    assert str(ws.cell(row=stale_row + 1, column=del_col).value
               ).startswith("DEL:")                     # DOC-B 被標記
    assert ws.cell(row=stale_row + 2, column=del_col).value in (None, "")
    wb.close()


def test_soft_delete_aborts_when_doc_missing(book):
    """軟刪除：單號已不存在 → 中止，不得產生任何 DEL 標記。"""
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    rec = svc.find_by_document("DOC-B")
    stale_row = rec.excel_row

    _rewrite_cells(path, [(stale_row, DOC_COL, "DOC-X")])
    svc.load()

    with pytest.raises(RecordRowMismatchError):
        svc.soft_delete_record(stale_row, rec.document_number)
    svc.close()

    wb = openpyxl.load_workbook(path)
    header = [c.value for c in wb["NEW"][1]]
    wb.close()
    assert "刪除註記" not in header          # 連欄都沒被建立


def test_no_document_number_aborts(tmp_path):
    """沒有單號的紀錄 → 拒絕寫入（無法確認身分）。"""
    path = str(tmp_path / "oqc.xlsx")
    _make_book(path, ["DOC-A"])
    svc = ExcelService(path, "NEW")
    svc.load()
    with pytest.raises(RecordRowMismatchError):
        svc.update_record(2, _record(""))
    svc.close()


# --------------------------------------------------------------------- #
# R1：修改出通單號（expected_doc = 編輯前的原始單號）
# --------------------------------------------------------------------- #
def test_update_changes_document_number(book):
    """R1 回歸：把單號 DOC-A 改成 DOC-NEW 必須成功，且寫入後為新單號。

    身分驗證須用「編輯前的原始單號」，否則原列單號(舊值)一定不符，
    再用新單號全表搜尋也找不到 → 會誤判為列號不符而拒絕。
    """
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    rec = svc.find_by_document("DOC-A")
    row = rec.excel_row
    original_doc = rec.document_number          # DOC-A（編輯前）
    assert original_doc == "DOC-A"

    rec.document_number = "DOC-NEW"             # 使用者改單號
    svc.update_record(row, rec, expected_doc=original_doc)
    svc.close()

    svc2 = ExcelService(path, "NEW")
    svc2.load()
    again = svc2.find_by_document("DOC-NEW")
    assert again is not None                    # Excel 最終單號 = DOC-NEW
    assert again.excel_row == row               # 就地更新，未新增/位移
    assert svc2.find_by_document("DOC-A") is None
    assert len(svc2.read_all()) == 3            # 列數不變
    svc2.close()


def test_update_doc_change_aborts_on_row_mismatch(book):
    """R1：改單號時身分驗證仍必須有效——原單號列已消失 → 不得寫入。"""
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    rec = svc.find_by_document("DOC-A")
    row = rec.excel_row
    original_doc = rec.document_number          # DOC-A

    # 外部把該列單號改掉 → 原始單號已找不到，無法確認身分
    _rewrite_cells(path, [(row, DOC_COL, "DOC-ZZZ")])
    svc.load()

    rec.document_number = "DOC-NEW"
    before = _rows(path)
    with pytest.raises(RecordRowMismatchError):
        svc.update_record(row, rec, expected_doc=original_doc)
    svc.close()
    assert _rows(path) == before                # 完全不寫入


def test_update_doc_change_relocates_after_insert(book):
    """R1：改單號＋外部插列 → 依原始單號重新定位到正確的新列號。"""
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    rec = svc.find_by_document("DOC-B")
    stale_row = rec.excel_row
    original_doc = rec.document_number          # DOC-B

    _insert_row(path, 2)                        # DOC-B 整體下移一列
    svc.load()

    rec.document_number = "DOC-RENAMED"
    svc.update_record(stale_row, rec, expected_doc=original_doc)
    svc.close()

    svc2 = ExcelService(path, "NEW")
    svc2.load()
    again = svc2.find_by_document("DOC-RENAMED")
    assert again is not None
    assert again.excel_row == stale_row + 1     # 寫入位移後的正確列
    assert svc2.find_by_document("DOC-B") is None
    svc2.close()


def test_update_expected_doc_defaults_to_record_doc(book):
    """未帶 expected_doc 時，沿用舊行為（用 record 的單號驗證身分）。"""
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    rec = svc.find_by_document("DOC-C")
    rec.customer = "預設參數"
    svc.update_record(rec.excel_row, rec)       # 不帶 expected_doc
    svc.close()

    svc2 = ExcelService(path, "NEW")
    svc2.load()
    assert svc2.find_by_document("DOC-C").customer == "預設參數"
    svc2.close()


# --------------------------------------------------------------------- #
# R3：Excel 外部修改保護（mtime guard）
# --------------------------------------------------------------------- #
def test_write_mtime_guard(book):
    """R3：載入後檔案被外部修改 → 寫入被拒絕，且原檔未被覆蓋。"""
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    rec = svc.find_by_document("DOC-B")

    # 模擬外部程式存檔（明確拉開 mtime，不依賴 sleep）
    stat = os.stat(path)
    os.utime(path, (stat.st_atime, stat.st_mtime + 10))

    before = _rows(path)
    with pytest.raises(ExcelSourceChangedError):
        svc.update_record(rec.excel_row, rec)
    svc.close()
    assert _rows(path) == before                # 外部修改未被覆蓋


def _utime_offset(path: str, offset: float):
    """以明確時間位移改寫 mtime（避免 sleep 造成脆弱測試）。"""
    stat = os.stat(path)
    os.utime(path, (stat.st_atime, stat.st_mtime + offset))


def test_add_record_blocked_when_file_changed(book):
    """R3 覆蓋新增路徑：外部修改後不得新增列。"""
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    _utime_offset(path, 10)

    before = _rows(path)
    with pytest.raises(ExcelSourceChangedError):
        svc.add_record(_record("DOC-NEW"))
    svc.close()
    assert _rows(path) == before


def test_soft_delete_blocked_when_file_changed(book):
    """R3 覆蓋軟刪除路徑：外部修改後不得標記 DEL。"""
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    rec = svc.find_by_document("DOC-B")
    _utime_offset(path, 10)

    with pytest.raises(ExcelSourceChangedError):
        svc.soft_delete_record(rec.excel_row, rec.document_number)
    svc.close()

    wb = openpyxl.load_workbook(path)
    header = [c.value for c in wb["NEW"][1]]
    wb.close()
    assert "刪除註記" not in header             # 完全未動到檔案


def test_write_allowed_after_reload(book):
    """R3：外部修改後只要重新載入，即可正常寫入。"""
    path, _ = book
    svc = ExcelService(path, "NEW")
    svc.load()
    _utime_offset(path, 10)
    svc.load()                                  # 重新載入 → 取用最新 mtime

    rec = svc.find_by_document("DOC-B")
    rec.customer = "重新載入後可寫"
    svc.update_record(rec.excel_row, rec)       # 不應拋出
    svc.close()

    svc2 = ExcelService(path, "NEW")
    svc2.load()
    assert svc2.find_by_document("DOC-B").customer == "重新載入後可寫"
    svc2.close()
