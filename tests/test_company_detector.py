"""
CompanyDetector 單元測試(提示詞 §47, Test1~7)。
純邏輯測試，不依賴 Excel / GUI。
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from src.services import company_detector as cd


def test_rules_table():
    # §47 表格→對應規則
    assert cd.get_detect_company("SCO-001") == "力禾"
    assert cd.get_detect_company("SCO-ABC") == "力禾"
    assert cd.get_detect_company("LIP-001") == "力垣"
    assert cd.get_detect_company("KOH-001") == "交邦"
    assert cd.get_detect_company("NDB-001") == "日電貿"
    assert cd.get_detect_company("TON-001") == "通盛"
    assert cd.get_detect_company("220-001") == "健略"     # 無英文字前綴
    assert cd.get_detect_company("123-456") == "健略"     # 開頭數字
    assert cd.get_detect_company("ABC-001") is None       # 未知英文字前綴


def test_case_insensitive():
    # 大小寫不影響：已知代碼之小寫/混寫同樣判別
    assert cd.get_detect_company("sco-001") == "力禾"
    assert cd.get_detect_company("LiP-001") == "力垣"
    # 若為未知代碼(小寫 abc)，轉大寫 ABC 後仍為未知
    # 註：提示詞 §47 中 "abc-001 → 力禾" 與「ABC-001→Unknown」、
    #     以及「大小寫不影響」三者在字面上矛盾；
    #     因 abc(小寫) 正規化為 ABC(大寫) 為「未知」，故判定為 Unknown，
    #     以維持「大小寫不影響判別結果」之主要原則。
    assert cd.get_detect_company("abc-001") is None



def test_whitespace_stripped():
    assert cd.get_detect_company("  SCO-221  ") == "力禾"


def test_example_numbers():
    # §七範例出通單號
    assert cd.get_detect_company("SCO-221-26A001") == "力禾"
    assert cd.get_detect_company("LIP-221-26N6A0622") == "力垣"
    assert cd.get_detect_company("KOH-221-26A0001") == "交邦"
    assert cd.get_detect_company("NDB-221-26A0001") == "日電貿"
    assert cd.get_detect_company("TON-221-26F8A0030") == "通盛"
    assert cd.get_detect_company("220-26N4A0260") == "健略"


def test_email_like_rejected():
    # 空 / 無前綴
    assert cd.get_detect_company("") is None
    assert cd.get_detect_company(None) is None


def test_status_flags():
    assert cd.analyze("SCO-1").status == "known"
    assert cd.analyze("220-1").status == "no_prefix"
    assert cd.analyze("ABC-1").status == "unknown"
    assert cd.analyze("").status == "empty"
    assert cd.analyze("SCO-1").is_known is True
    assert cd.analyze("220-1").is_known is True
    assert cd.analyze("ABC-1").is_known is False
    assert cd.analyze("ABC-1").is_unknown is True
