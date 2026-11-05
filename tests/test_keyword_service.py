"""keyword_service 單元／持久化測試（純邏輯，無 GUI、不碰正式資料）。

涵蓋：
  - 四種比對方式（exact / exact_ci / contains / contains_ci）與大小寫語意
  - 四個範圍（客戶名稱／報告類型／出通單號／公司）
  - 報告類型 exact 不誤命中「紙本＋電子」
  - 個別啟用/停用、功能總開關、空清單、未命中
  - 空白／重複／無效規則的清理
  - 設定持久化、舊版設定相容（缺鍵）、其他設定不被覆蓋
  - 儲存失敗可被偵測（回 False）
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from src.models.oqc_record import OQCRecord            # noqa: E402
from src.services import keyword_service as kws        # noqa: E402
from src.utils.settings_manager import SettingsManager  # noqa: E402


def _record(**kw) -> OQCRecord:
    base = dict(customer="Cal-Comp Ltd", report_type="紙本",
                document_number="SCO-221-26A0001", company="力禾")
    base.update(kw)
    return OQCRecord(**base)


def _sm(tmp_path) -> SettingsManager:
    return SettingsManager(str(tmp_path / "config" / "settings.json"))


def _rule(scope, keyword, match, reason="原因", enabled=True):
    return {"id": keyword + scope, "enabled": enabled, "scope": scope,
            "keyword": keyword, "match": match, "reason": reason}


# ---------------------------------------------------------------- matching
def test_exact_is_case_sensitive_no_hit():
    r = _rule("客戶名稱", "cal-comp ltd", "exact")
    assert kws.match_rule(r, _record(customer="Cal-Comp Ltd")) is None


def test_exact_ci_matches_ignoring_case():
    r = _rule("客戶名稱", "cal-comp ltd", "exact_ci")
    assert kws.match_rule(r, _record(customer="Cal-Comp Ltd")) is not None


def test_contains_case_sensitive():
    r = _rule("客戶名稱", "Comp", "contains")
    assert kws.match_rule(r, _record(customer="Cal-Comp Ltd")) is not None
    r2 = _rule("客戶名稱", "comp", "contains")
    assert kws.match_rule(r2, _record(customer="Cal-Comp Ltd")) is None


def test_contains_ci():
    r = _rule("客戶名稱", "cal-comp", "contains_ci")
    assert kws.match_rule(r, _record(customer="XX Cal-Comp Ltd")) is not None


def test_report_type_exact_does_not_hit_combined():
    r = _rule("報告類型", "紙本", "exact")
    assert kws.match_rule(r, _record(report_type="紙本＋電子")) is None
    assert kws.match_rule(r, _record(report_type="紙本")) is not None


def test_all_four_scopes():
    for scope, attr, value in [
        ("客戶名稱", "customer", "X"),
        ("報告類型", "report_type", "X"),
        ("出通單號", "document_number", "X"),
        ("公司", "company", "X"),
    ]:
        r = _rule(scope, value, "contains")
        assert kws.match_rule(r, _record(**{attr: "aXb"})) is not None, scope


def test_disabled_rule_skipped():
    r = _rule("客戶名稱", "Cal", "contains", enabled=False)
    assert kws.match_rule(r, _record()) is None


# ---------------------------------------------------------------- check_record
def test_check_record_multiple_hits_order(tmp_path):
    sm = _sm(tmp_path)
    rules = [_rule("客戶名稱", "Cal", "contains", reason="A"),
             _rule("報告類型", "紙本", "exact", reason="B")]
    kws.save_rules(sm, rules)
    hits = kws.check_record(_record(), sm)
    assert [h.keyword for h in hits] == ["Cal", "紙本"]
    assert [h.reason for h in hits] == ["A", "B"]


def test_feature_disabled_returns_empty(tmp_path):
    sm = _sm(tmp_path)
    kws.save_rules(sm, [_rule("客戶名稱", "Cal", "contains")])
    kws.set_enabled(sm, False)
    assert kws.check_record(_record(), sm) == []


def test_empty_rules_no_hit(tmp_path):
    sm = _sm(tmp_path)
    assert kws.check_record(_record(), sm) == []


# ---------------------------------------------------------------- check_value
def test_check_value_hits_only_requested_scope(tmp_path):
    sm = _sm(tmp_path)
    kws.save_rules(sm, [
        _rule("客戶名稱", "測試客戶A", "exact_ci", reason="客戶提醒"),
        _rule("公司", "測試客戶A", "exact_ci", reason="公司提醒"),
    ])
    hits = kws.check_value("客戶名稱", "測試客戶A", sm)
    assert len(hits) == 1
    assert hits[0].scope == "客戶名稱"
    assert hits[0].reason == "客戶提醒"


def test_check_value_no_hit(tmp_path):
    sm = _sm(tmp_path)
    kws.save_rules(sm, [_rule("客戶名稱", "測試客戶A", "exact_ci")])
    assert kws.check_value("客戶名稱", "測試客戶B", sm) == []


def test_check_value_disabled_rule_skipped(tmp_path):
    sm = _sm(tmp_path)
    kws.save_rules(sm, [_rule("客戶名稱", "測試客戶A", "exact_ci",
                              enabled=False)])
    assert kws.check_value("客戶名稱", "測試客戶A", sm) == []


def test_check_value_feature_disabled(tmp_path):
    sm = _sm(tmp_path)
    kws.save_rules(sm, [_rule("客戶名稱", "測試客戶A", "exact_ci")])
    kws.set_enabled(sm, False)
    assert kws.check_value("客戶名稱", "測試客戶A", sm) == []


def test_check_value_invalid_scope(tmp_path):
    sm = _sm(tmp_path)
    kws.save_rules(sm, [_rule("客戶名稱", "測試客戶A", "exact_ci")])
    assert kws.check_value("不存在的範圍", "測試客戶A", sm) == []


def test_new_customer_rule_defaults_to_exact_ci():
    rule = kws.new_rule(keyword="測試客戶A")
    assert rule["scope"] == "客戶名稱"
    assert rule["match"] == "exact_ci"


# ---------------------------------------------------------------- sanitize
def test_sanitize_skips_blank_and_non_dict():
    out = kws.sanitize_rules([
        {"scope": "客戶名稱", "keyword": "  ", "match": "contains"},   # 空白
        "not-a-dict",                                                   # 非法
        {"scope": "X", "keyword": "ok", "match": "bogus"},             # 範圍/比對錯
    ])
    assert len(out) == 1
    assert out[0]["scope"] == kws.DEFAULT_SCOPE
    assert out[0]["match"] == kws.DEFAULT_MATCH


def test_sanitize_dedupes():
    out = kws.sanitize_rules([
        _rule("客戶名稱", "Cal", "contains"),
        _rule("客戶名稱", "Cal", "contains"),   # 重複
        _rule("客戶名稱", "cal", "contains"),   # 大小寫不同 → 視為重複
    ])
    assert len(out) == 1


def test_sanitize_non_list_is_empty():
    assert kws.sanitize_rules({"a": 1}) == []
    assert kws.sanitize_rules(None) == []


def test_count_enabled():
    rules = [_rule("客戶名稱", "a", "contains", enabled=True),
             _rule("公司", "b", "contains", enabled=False)]
    assert kws.count_enabled(rules) == 1


# ---------------------------------------------------------------- persistence
def test_persistence_roundtrip(tmp_path):
    cfg = str(tmp_path / "config" / "settings.json")
    sm = SettingsManager(cfg)
    assert kws.save_rules(sm, [_rule("客戶名稱", "Cal-Comp", "contains_ci",
                                     reason="請先提供檢驗報告")]) is True
    sm2 = SettingsManager(cfg)
    rules = kws.load_rules(sm2)
    assert len(rules) == 1
    assert rules[0]["keyword"] == "Cal-Comp"
    assert rules[0]["reason"] == "請先提供檢驗報告"
    assert kws.is_enabled(sm2) is True


def test_old_settings_without_keys_defaults_and_preserves(tmp_path):
    cfg = tmp_path / "config" / "settings.json"
    cfg.parent.mkdir(parents=True, exist_ok=True)
    cfg.write_text('{"excel_file": "D:/x.xlsx", "theme": "dark"}',
                   encoding="utf-8")
    sm = SettingsManager(str(cfg))
    assert kws.is_enabled(sm) is True          # 缺鍵 → 預設 True
    assert kws.load_rules(sm) == []            # 缺鍵 → 空清單
    # 寫入關鍵字規則後，其他設定不得遺失
    kws.save_rules(sm, [_rule("客戶名稱", "Cal", "contains")])
    sm2 = SettingsManager(str(cfg))
    assert sm2.get("excel_file") == "D:/x.xlsx"
    assert sm2.get("theme") == "dark"
    assert len(kws.load_rules(sm2)) == 1


def test_save_failure_is_reported(tmp_path, monkeypatch):
    cfg = str(tmp_path / "config" / "settings.json")
    sm = SettingsManager(cfg)

    def _boom(*_a, **_k):
        raise OSError("simulated disk failure")

    monkeypatch.setattr("src.utils.settings_manager.os.replace", _boom)
    assert kws.save_rules(sm, [_rule("客戶名稱", "Cal", "contains")]) is False


def test_old_rule_with_blank_reason_still_loads(tmp_path):
    """向後相容：既有 settings.json 的規則 reason 空白仍可讀取，不被刪除。"""
    cfg = tmp_path / "config" / "settings.json"
    cfg.parent.mkdir(parents=True, exist_ok=True)
    cfg.write_text(
        '{"keyword_warnings": [{"id": "old", "enabled": true, '
        '"scope": "客戶名稱", "keyword": "測試客戶A", '
        '"match": "exact_ci", "reason": ""}]}',
        encoding="utf-8")
    sm = SettingsManager(str(cfg))
    rules = kws.load_rules(sm)
    assert len(rules) == 1
    assert rules[0]["keyword"] == "測試客戶A"
    assert rules[0]["reason"] == ""
    # 空 reason 的舊規則仍可正常比對
    hits = kws.check_value("客戶名稱", "測試客戶A", sm)
    assert len(hits) == 1
    assert hits[0].reason == ""


def test_no_cross_corruption_of_other_keys(tmp_path):
    cfg = str(tmp_path / "config" / "settings.json")
    sm = SettingsManager(cfg)
    sm.set("keep_backups", 7)
    sm.save()
    kws.set_enabled(sm, False)
    kws.save_rules(sm, [])
    sm2 = SettingsManager(cfg)
    assert sm2.get_int("keep_backups") == 7
    assert kws.is_enabled(sm2) is False


# ------------------------------------------------- legacy report-type rules
def _legacy_rule(keyword: str) -> dict:
    return {"id": "legacy-" + keyword, "enabled": True,
            "scope": "報告類型", "keyword": keyword, "match": "exact",
            "reason": kws.LEGACY_REPORT_TYPE_REASONS[keyword]}


def test_find_legacy_report_rules_only_exact_auto_rules(tmp_path):
    sm = _sm(tmp_path)
    kws.save_rules(sm, [
        _legacy_rule("紙本"),
        _legacy_rule("電子"),
        # 同關鍵字但 reason 不同 → 不是舊自動規則，不可被偵測到
        _rule("報告類型", "紙本", "contains_ci", reason="我自己寫的原因"),
        _rule("客戶名稱", "測試客戶A", "exact_ci"),
    ])
    found = kws.find_legacy_report_rules(sm)
    assert sorted(r["keyword"] for r in found) == ["紙本", "電子"]


def test_manual_report_rule_with_different_reason_not_legacy(tmp_path):
    sm = _sm(tmp_path)
    kws.save_rules(sm, [_rule("報告類型", "電子", "exact", reason="手動建立")])
    assert kws.find_legacy_report_rules(sm) == []


def test_remove_legacy_report_rules_keeps_manual_rules(tmp_path):
    cfg = str(tmp_path / "config" / "settings.json")
    sm = SettingsManager(cfg)
    kws.save_rules(sm, [
        _legacy_rule("紙本"),
        _legacy_rule("紙本＋電子"),
        _rule("報告類型", "電子", "contains_ci", reason="手動建立"),
        _rule("客戶名稱", "測試客戶A", "exact_ci"),
    ])
    assert kws.remove_legacy_report_rules(sm) is True
    remaining = kws.load_rules(SettingsManager(cfg))
    assert sorted(r["keyword"] for r in remaining) == ["測試客戶A", "電子"]
    # 移除規則不等於已詢問；旗標由 mark_legacy_report_checked 負責
    assert kws.legacy_report_check_done(sm) is False


def test_legacy_report_check_flag(tmp_path):
    cfg = str(tmp_path / "config" / "settings.json")
    sm = SettingsManager(cfg)
    assert kws.legacy_report_check_done(sm) is False
    assert kws.mark_legacy_report_checked(sm) is True
    assert kws.legacy_report_check_done(SettingsManager(cfg)) is True


def test_rule_exists(tmp_path):
    sm = _sm(tmp_path)
    kws.save_rules(sm, [_rule("客戶名稱", "Cal-Comp", "contains_ci")])
    assert kws.rule_exists(sm, "客戶名稱", "Cal-Comp") is True
    assert kws.rule_exists(sm, "客戶名稱", "cal-comp") is True     # 不分大小寫
    assert kws.rule_exists(sm, "報告類型", "Cal-Comp") is False     # 範圍不同
    assert kws.rule_exists(sm, "客戶名稱", "其他") is False
    assert kws.rule_exists(sm, "客戶名稱", "   ") is False          # 空值


def test_report_type_exact_rule_hits(tmp_path):
    """報告類型 exact 規則：命中同值，不誤命中「紙本＋電子」。"""
    sm = _sm(tmp_path)
    kws.save_rules(sm, [_rule("報告類型", "紙本", "exact")])
    assert kws.check_record(_record(report_type="紙本"), sm) != []
    assert kws.check_record(_record(report_type="紙本＋電子"), sm) == []
