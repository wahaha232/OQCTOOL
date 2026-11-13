"""
save_confirm
============
存檔前的彙整確認視窗(2026/11 介面最佳化)。

以前存檔可能依序跳出：關鍵字警告(繼續／取消) → 併箱代號提醒(是／否)
→ 重複單號(是／否)。現在改成先收集全部項目，彙整在**同一個視窗**分段列出，
只問一次「仍要儲存」或「取消」(預設按鈕＝取消)。

- 各項的判斷邏輯與觸發條件不在這裡，由呼叫端照原本規則產生項目。
- 沒有任何項目 → 不跳視窗，直接回 True。
- 新增(快速登打)與編輯紀錄共用。
"""
from __future__ import annotations

from dataclasses import dataclass, field

from PySide6.QtWidgets import QMessageBox

from src.services.record_repository import duplicate_message


@dataclass
class ConfirmItem:
    """彙整視窗中的一段：標題＋說明行。"""
    kind: str                      # keyword / merged_box / duplicate
    title: str
    lines: list[str] = field(default_factory=list)
    payload: list = field(default_factory=list)   # 原始資料(例：關鍵字命中清單)


def keyword_item(hits) -> ConfirmItem | None:
    """關鍵字警告(命中清單) → 一段；沒有命中回 None。"""
    if not hits:
        return None
    lines = []
    for i, h in enumerate(hits, start=1):
        lines.append(f"{i}. [{h.scope}] 命中「{h.keyword}」")
        if h.reason:
            lines.append(f"　　原因：{h.reason}")
    return ConfirmItem("keyword", f"關鍵字警告（{len(hits)} 項）", lines,
                       list(hits))


def merged_box_item(conflict: str | None) -> ConfirmItem | None:
    """併箱代號衝突說明 → 一段；沒有衝突回 None。"""
    if not conflict:
        return None
    return ConfirmItem("merged_box", "併箱代號提醒",
                       [line for line in conflict.splitlines() if line.strip()])


def duplicate_item(document_number: str, existing=None) -> ConfirmItem:
    """重複單號 → 一段。existing 為已存在的那一筆(可為 None)，用來顯示日期。"""
    text = duplicate_message((document_number or "").strip().upper())
    lines = [text]
    if existing is not None:
        date_text = getattr(existing, "display_date", "") or "未填"
        cust = (getattr(existing, "customer", "") or "").strip()
        detail = f"已登打的那筆：日期 {date_text}"
        if cust:
            detail += f"，客戶 {cust}"
        lines.append(detail)
    return ConfirmItem("duplicate", "重複單號", lines)


def format_items(items: list[ConfirmItem], operation: str) -> str:
    """把項目轉成使用者可讀文字(純函式，方便測試)。"""
    out = [f"儲存前請確認以下 {len(items)} 項（操作：{operation}）：", ""]
    for i, item in enumerate(items, start=1):
        out.append(f"【{i}】{item.title}")
        out.extend(f"　{line}" for line in item.lines)
        out.append("")
    out.append("確定仍要儲存嗎？")
    return "\n".join(out)


def confirm_before_save(parent, items, operation: str) -> bool:
    """顯示彙整確認視窗；回傳 True=仍要儲存，False=取消。

    items 中的 None 會被略過；沒有任何項目時不跳視窗、直接回 True。
    """
    items = [i for i in (items or []) if i is not None]
    if not items:
        return True
    box = QMessageBox(parent)
    box.setIcon(QMessageBox.Warning)
    box.setWindowTitle("儲存前確認")
    box.setText(f"有 {len(items)} 項需要確認")
    box.setInformativeText(format_items(items, operation))
    save_btn = box.addButton("仍要儲存", QMessageBox.AcceptRole)
    cancel_btn = box.addButton("取消", QMessageBox.RejectRole)
    box.setDefaultButton(cancel_btn)
    box.setEscapeButton(cancel_btn)
    box.exec()
    return box.clickedButton() is save_btn
