"""
keyword_warning
===============
關鍵字警告的共用提示視窗（供登打即時提醒與新增／編輯存檔檢查共用）。

設計：
    - 一次操作若命中多個規則，**彙整成單一視窗**（列出每個命中與原因），
      避免連續彈窗與重複確認。
    - 提供「繼續」與「取消」；預設鈕為「取消」（較安全）。
    - 只負責呈現與取得同意；是否繼續的決定由呼叫端（業務操作流程）依回傳值處理。
"""
from __future__ import annotations

from PySide6.QtWidgets import QMessageBox

from src.services.keyword_service import KeywordHit


def format_hits(hits: list[KeywordHit], operation: str) -> str:
    """把命中清單轉成使用者可讀文字（純函式，方便測試）。"""
    lines = [f"以下內容觸發關鍵字警告（受影響操作：{operation}）：", ""]
    for i, h in enumerate(hits, start=1):
        lines.append(f"{i}. [{h.scope}] 命中「{h.keyword}」")
        if h.reason:
            lines.append(f"　　原因：{h.reason}")
    lines.append("")
    lines.append("是否仍要繼續？")
    return "\n".join(lines)


def format_reminder(hits: list[KeywordHit]) -> str:
    """把即時提醒的命中清單轉成使用者可讀文字（只有告知、不詢問）。"""
    lines = ["以下內容觸發關鍵字提醒：", ""]
    for i, h in enumerate(hits, start=1):
        lines.append(f"{i}. [{h.scope}] 命中「{h.keyword}」")
        if h.reason:
            lines.append(f"　　原因：{h.reason}")
    return "\n".join(lines)


def show_keyword_reminder(parent, hits) -> None:
    """顯示即時關鍵字提醒；只有「知道了」一個按鈕，不阻擋後續登打。

    用於客戶名稱輸入完成當下提示（命中才呼叫）。沒有命中時直接返回。
    """
    if not hits:
        return

    box = QMessageBox(parent)
    box.setIcon(QMessageBox.Warning)
    box.setWindowTitle("關鍵字提醒")
    box.setText(f"偵測到 {len(hits)} 項關鍵字提醒")
    box.setInformativeText(format_reminder(hits))
    box.addButton("知道了", QMessageBox.AcceptRole)
    box.exec()


def confirm_keyword_warnings(parent, hits, operation: str) -> bool:
    """顯示彙整後的關鍵字警告；回傳 True=繼續，False=取消。

    沒有命中時直接回 True（維持原有流程，不彈窗）。
    """
    if not hits:
        return True

    box = QMessageBox(parent)
    box.setIcon(QMessageBox.Warning)
    box.setWindowTitle("關鍵字警告")
    box.setText(f"偵測到 {len(hits)} 項關鍵字警告")
    box.setInformativeText(format_hits(hits, operation))
    continue_btn = box.addButton("繼續", QMessageBox.AcceptRole)
    cancel_btn = box.addButton("取消", QMessageBox.RejectRole)
    box.setDefaultButton(cancel_btn)
    box.exec()
    return box.clickedButton() is continue_btn
