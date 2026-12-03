"""
KeywordService
==============
關鍵字警告：集中管理規則與比對邏輯（供 UI 與寫入流程共用）。

為什麼獨立成 service：
    比照 `company_detector`，把「規則」與「比對」集中在一個地方，UI 只負責
    呈現與取得同意；寫入流程則在**任何 Excel 讀寫前**呼叫本模組。如此即使
    日後新增範圍／比對方式，也不必動到各頁面。

規則儲存：
    沿用 `SettingsManager`（settings.json），不新增 DB／檔案。
    每個規則為 dict：
        {
          "id": str,        # 穩定識別碼（刪改比對用）
          "enabled": bool,  # 個別啟用狀態
          "scope": str,     # SCOPES 之一：客戶名稱/報告類型/出通單號/公司
          "keyword": str,
          "match": str,     # MATCH_MODES 之一
          "reason": str,    # 警告原因（顯示給使用者）
        }

比對方式（大小寫處理為明確定義、全域一致）：
    exact        完全符合（大小寫敏感）
    exact_ci     完全符合（大小寫不敏感）
    contains     包含關鍵字（大小寫敏感）
    contains_ci  包含關鍵字（大小寫不敏感）

設計原則：
    - 本模組只做規則判斷，**不觸發任何 Excel I/O 或 UI**。
    - 讀取設定一律容錯：格式壞損／單筆規則非法 → 略過，絕不讓呼叫端崩潰。
    - 空白關鍵字視為無效；重複（範圍＋關鍵字＋比對）自動去重。
"""
from __future__ import annotations

import uuid
from types import SimpleNamespace

# settings.json 的鍵（沿用既有機制，向後相容：舊檔缺鍵 → 用預設）
SETTINGS_KEY_ENABLED = "keyword_warning_enabled"
SETTINGS_KEY_RULES = "keyword_warnings"

# 功能總開關預設值（規則清單為空時，即使啟用也不影響原有操作）
DEFAULT_ENABLED = True

# 範圍（scope）→ OQCRecord 的屬性名稱
SCOPE_ATTRS: dict[str, str] = {
    "客戶名稱": "customer",
    "報告類型": "report_type",
    "出通單號": "document_number",
    "公司": "company",
}
SCOPES: list[str] = list(SCOPE_ATTRS.keys())

# 報告類型專屬的合法值（供 UI 下拉使用；比對仍走一般文字）
REPORT_TYPE_VALUES = ["紙本", "電子", "紙本＋電子"]

# v1.7.2 會在勾選報告類型時自動建立規則；這些舊規則的辨識條件。
# 保留為偵測用常數（不提供自動建立功能），供啟動時一次性詢問是否刪除。
SETTINGS_KEY_LEGACY_CHECKED = "keyword_legacy_report_rules_checked"
LEGACY_REPORT_TYPE_SCOPE = "報告類型"
LEGACY_REPORT_TYPE_REASONS: dict[str, str] = {
    "紙本": "請確認報告類型為紙本",
    "電子": "請確認報告類型為電子",
    "紙本＋電子": "請確認報告類型為紙本＋電子",
}

DEFAULT_SCOPE = "客戶名稱"
DEFAULT_MATCH = "exact"
# 新增「客戶名稱」規則的預設比對：短名稱用包含比對容易誤判，改為完全符合。
DEFAULT_CUSTOMER_MATCH = "exact_ci"
MATCH_MODES = ["exact", "exact_ci", "contains", "contains_ci"]

# 比對方式的中文標示（UI 用；集中在此避免各處硬寫）
MATCH_LABELS: dict[str, str] = {
    "exact": "完全符合",
    "exact_ci": "完全符合（不分大小寫）",
    "contains": "包含關鍵字",
    "contains_ci": "包含關鍵字（不分大小寫）",
}


class KeywordHit:
    """一次命中結果（不可變，便於顯示與測試）。"""

    __slots__ = ("scope", "keyword", "reason", "value", "match")

    def __init__(self, scope: str, keyword: str, reason: str,
                 value: str, match: str):
        self.scope = scope
        self.keyword = keyword
        self.reason = reason
        self.value = value
        self.match = match

    def __repr__(self) -> str:                      # pragma: no cover - 便於除錯
        return (f"KeywordHit(scope={self.scope!r}, keyword={self.keyword!r}, "
                f"value={self.value!r}, match={self.match!r}, "
                f"reason={self.reason!r})")


# ---------------------------------------------------------------------- #
# 規則清理 / 存取
# ---------------------------------------------------------------------- #
def _as_bool(value, default: bool = True) -> bool:
    """寬容地把設定值轉為 bool（容忍 "false"/"0"/"否" 等字串）。"""
    if isinstance(value, bool):
        return value
    if value is None:
        return default
    if isinstance(value, str):
        return value.strip().lower() not in ("0", "false", "no", "off", "否", "")
    try:
        return bool(int(value))
    except (TypeError, ValueError):
        return default


def default_match_for(scope: str) -> str:
    """新規則的預設比對方式（客戶名稱＝完全符合不分大小寫，其餘沿用 exact）。"""
    return DEFAULT_CUSTOMER_MATCH if scope == DEFAULT_SCOPE else DEFAULT_MATCH


def new_rule(scope: str = DEFAULT_SCOPE, keyword: str = "",
             match: str | None = None, reason: str = "",
             enabled: bool = True) -> dict:
    """建立一筆新規則（含產生的 id）。"""
    if scope not in SCOPE_ATTRS:
        scope = DEFAULT_SCOPE
    if match is None:
        match = default_match_for(scope)
    if match not in MATCH_MODES:
        match = DEFAULT_MATCH
    return {
        "id": uuid.uuid4().hex[:8],
        "enabled": bool(enabled),
        "scope": scope,
        "keyword": str(keyword or ""),
        "match": match,
        "reason": str(reason or ""),
    }


def normalize_rule(rule) -> dict | None:
    """清理單一規則；無效（空白關鍵字／非 dict）回 None。"""
    if not isinstance(rule, dict):
        return None
    keyword = str(rule.get("keyword", "") or "").strip()
    if not keyword:
        return None                       # 空白關鍵字 → 略過
    scope = rule.get("scope")
    if scope not in SCOPE_ATTRS:
        scope = DEFAULT_SCOPE
    match = rule.get("match")
    if match not in MATCH_MODES:
        match = DEFAULT_MATCH
    rid = str(rule.get("id") or "").strip() or uuid.uuid4().hex[:8]
    return {
        "id": rid,
        "enabled": _as_bool(rule.get("enabled", True), True),
        "scope": scope,
        "keyword": keyword,
        "match": match,
        "reason": str(rule.get("reason", "") or "").strip(),
    }


def sanitize_rules(rules) -> list[dict]:
    """清理整份規則清單：略過無效、去除重複（範圍＋關鍵字＋比對）。"""
    if not isinstance(rules, list):
        return []
    out: list[dict] = []
    seen: set[tuple] = set()
    for raw in rules:
        rule = normalize_rule(raw)
        if rule is None:
            continue
        key = (rule["scope"], rule["keyword"].casefold(), rule["match"])
        if key in seen:
            continue                       # 重複 → 只留第一筆
        seen.add(key)
        out.append(rule)
    return out


def load_rules(settings) -> list[dict]:
    """由設定讀出（已清理的）規則清單；格式壞損一律回空清單。"""
    try:
        raw = settings.get(SETTINGS_KEY_RULES, [])
    except Exception:                                # pragma: no cover - 防禦性
        return []
    return sanitize_rules(raw)


def is_enabled(settings) -> bool:
    """功能總開關（預設 True；舊檔缺鍵時亦為 True）。"""
    try:
        return settings.get_bool(SETTINGS_KEY_ENABLED, DEFAULT_ENABLED)
    except Exception:                                # pragma: no cover - 防禦性
        return DEFAULT_ENABLED


def count_enabled(rules) -> int:
    """啟用中的規則數（供設定頁狀態顯示）。"""
    return sum(1 for r in sanitize_rules(rules) if r.get("enabled"))


def _set_and_save_rollback(settings, key: str, value) -> bool:
    """設定並強制存檔；存檔失敗時還原記憶體舊值。"""
    old = settings.get(key)
    settings.set(key, value)
    if _safe_save(settings):
        return True
    settings.set(key, old)
    return False


def save_rules(settings, rules) -> bool:
    """把規則清單寫回設定檔（原子寫入）。回傳是否真的寫入成功。

    使用 save(force=True) 以跳過「內容未變」的短路：呼叫端需要能區分
    「成功寫入」與「寫入失敗」，force=True 時成功回 True、失敗回 False。
    """
    return _set_and_save_rollback(settings, SETTINGS_KEY_RULES, sanitize_rules(rules))


def _is_legacy_report_rule(rule: dict) -> bool:
    """是否為 v1.7.2 自動建立的報告類型規則（三個條件須完全符合）。"""
    keyword = str(rule.get("keyword", "") or "")
    if rule.get("scope") != LEGACY_REPORT_TYPE_SCOPE:
        return False
    if keyword not in LEGACY_REPORT_TYPE_REASONS:
        return False
    return str(rule.get("reason", "") or "").strip() == \
        LEGACY_REPORT_TYPE_REASONS[keyword]


def find_legacy_report_rules(settings) -> list[dict]:
    """找出舊版自動建立的報告類型規則（不修改設定檔）。"""
    return [r for r in load_rules(settings) if _is_legacy_report_rule(r)]


def remove_legacy_report_rules(settings) -> bool:
    """移除舊版自動建立的報告類型規則；其他規則一律保留。

    回傳是否成功寫入設定檔。
    """
    remaining = [r for r in load_rules(settings)
                 if not _is_legacy_report_rule(r)]
    return save_rules(settings, remaining)


def legacy_report_check_done(settings) -> bool:
    """是否已詢問過舊版報告類型規則（避免每次啟動重複詢問）。"""
    try:
        return _as_bool(settings.get(SETTINGS_KEY_LEGACY_CHECKED, False), False)
    except Exception:                                # pragma: no cover - 防禦性
        return False


def mark_legacy_report_checked(settings) -> bool:
    """記錄已詢問過舊版報告類型規則；回傳是否寫入成功。"""
    return _set_and_save_rollback(settings, SETTINGS_KEY_LEGACY_CHECKED, True)


def rule_exists(settings, scope: str, keyword: str) -> bool:
    """清單是否已存在「同範圍＋同關鍵字」的規則（不分大小寫）。

    用於避免「輸入／勾選當下」重複跳出編輯對話框。
    """
    kk = str(keyword or "").strip().casefold()
    if not kk:
        return False
    for r in load_rules(settings):
        if (r.get("scope") == scope
                and r.get("keyword", "").casefold() == kk):
            return True
    return False


def set_enabled(settings, enabled: bool) -> bool:
    """設定功能總開關並寫回（回傳是否寫入成功）。"""
    return _set_and_save_rollback(settings, SETTINGS_KEY_ENABLED, bool(enabled))


def _safe_save(settings) -> bool:
    """呼叫 SettingsManager.save(force=True)；任何例外都視為失敗。"""
    try:
        return bool(settings.save(force=True))
    except Exception:                                # pragma: no cover - 防禦性
        return False


# ---------------------------------------------------------------------- #
# 比對
# ---------------------------------------------------------------------- #
def _match_one(value, keyword: str, match: str) -> bool:
    import unicodedata
    v = str(value if value is not None else "").strip()
    k = str(keyword or "").strip()
    if match not in MATCH_MODES:
        match = DEFAULT_MATCH
    # 全形/半形統一（例：「紙本＋電子」與「紙本+電子」視為一致）
    v_norm = unicodedata.normalize("NFKC", v)
    k_norm = unicodedata.normalize("NFKC", k)
    if match in ("exact_ci", "contains_ci"):
        v_norm = v_norm.casefold()
        k_norm = k_norm.casefold()
    if match in ("exact", "exact_ci"):
        return v_norm == k_norm
    return k_norm in v_norm                          # contains / contains_ci


def _value_of(record, scope: str) -> str:
    attr = SCOPE_ATTRS.get(scope)
    if not attr:
        return ""
    return str(getattr(record, attr, "") or "")


def match_rule(rule: dict, record) -> KeywordHit | None:
    """單一規則是否命中指定紀錄；命中回 KeywordHit，否則 None。"""
    if not _as_bool(rule.get("enabled", True), True):
        return None
    scope = rule.get("scope")
    keyword = str(rule.get("keyword", "") or "").strip()
    if not keyword:
        return None
    match_mode = rule.get("match", DEFAULT_MATCH)
    if match_mode not in MATCH_MODES:
        match_mode = DEFAULT_MATCH
    value = _value_of(record, scope)
    if not _match_one(value, keyword, match_mode):
        return None
    return KeywordHit(scope=scope, keyword=keyword,
                      reason=rule.get("reason", ""), value=value,
                      match=match_mode)


def check_record(record, settings) -> list[KeywordHit]:
    """比對一筆紀錄（OQCRecord）並回傳所有命中（可能空）。

    - 功能停用（keyword_warning_enabled=False）→ 直接回空。
    - 規則清單為空／皆未命中 → 回空（呼叫端據此維持原有行為）。
    """
    if record is None or not is_enabled(settings):
        return []
    hits: list[KeywordHit] = []
    for rule in load_rules(settings):
        hit = match_rule(rule, record)
        if hit is not None:
            hits.append(hit)
    return hits


def check_value(scope: str, value, settings) -> list[KeywordHit]:
    """只比對指定範圍的單一欄位值（供登打頁「輸入完成即提醒」使用）。

    與 check_record 共用 match_rule／_match_one，不另寫一套比對邏輯：
    僅建立一個帶有對應屬性的輕量物件，讓規則照原本方式比對。
    功能停用、範圍無效或未命中 → 回空清單。
    """
    if not is_enabled(settings):
        return []
    attr = SCOPE_ATTRS.get(scope)
    if not attr:
        return []
    proxy = SimpleNamespace(**{attr: value})
    hits: list[KeywordHit] = []
    for rule in load_rules(settings):
        if rule.get("scope") != scope:
            continue
        hit = match_rule(rule, proxy)
        if hit is not None:
            hits.append(hit)
    return hits
