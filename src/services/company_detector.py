"""
CompanyDetector
================
依「出通單號」自動判別公司別（提示詞 §六、§十一、§十二、§十三、§46、§53）。

規則集中於本檔，避免散落各 UI 檔。未來新增公司代碼時，
只需修改本檔之 COMPANY_RULES / COMPANY_FALLBACK，不需動 UI / Excel Services。

規則總表：
    SCO → 力禾
    LIP → 力垣
    KOH → 交邦
    NDB → 日電貿
    TON → 通盛
    無英文字前綴 → 健略
    未知英文字前綴 → 無法判別 (return None)
"""


# ============================ 集中管理之公司規則 ============================
# 出通單號「英文字前綴」對應之公司。
COMPANY_RULES: dict[str, str] = {
    "SCO": "力禾",
    "LIP": "力垣",
    "KOH": "交邦",
    "NDB": "日電貿",
    "TON": "通盛",
}

# 出通單號「沒有英文字前綴」時對應之公司(健略)。
COMPANY_FALLBACK: str = "健略"

# 所有已知公司清單(排序)，供 UI 下拉 / 統計分群使用。
ALL_COMPANIES: list[str] = sorted(set(COMPANY_RULES.values()) | {COMPANY_FALLBACK})

# 畫面上的顯示順序(紀錄管理篩選等)。新增公司只要改上面的 COMPANY_RULES，
# 沒列在這裡的公司會自動排在最後，不會漏掉(v1.10.4)。
_DISPLAY_ORDER = ["力禾", "力垣", "健略", "交邦", "日電貿", "通盛"]
COMPANIES_DISPLAY: list[str] = (
    [c for c in _DISPLAY_ORDER if c in ALL_COMPANIES]
    + [c for c in ALL_COMPANIES if c not in _DISPLAY_ORDER])


class CompanyDetectionResult:
    """封裝一次判別結果，便於 UI 顯示與測試。

    status 可能值:
        'known'      -> 判別成功，回前綴對應之公司
        'no_prefix'  -> 無英文字前綴，回 COMPANY_FALLBACK(健略)
        'unknown'    -> 有英文字前綴，但不在 COMPANY_RULES
        'empty'      -> 尚未輸入(空字串)
    """

    __slots__ = ("prefix", "company", "status")

    def __init__(self, prefix: str | None, company: str | None, status: str):
        self.prefix = prefix
        self.company = company
        self.status = status

    @property
    def is_known(self) -> bool:
        return self.status in ("known", "no_prefix")

    @property
    def is_unknown(self) -> bool:
        return self.status == "unknown"


def analyze(document_number: str | None) -> CompanyDetectionResult:
    """判斷出通單號之公司，回 CompanyDetectionResult（依 §十三 流程圖）。

    流程：去除空白 → 英文字轉大寫 → 取開頭英文字前綴 →
          + 有前綴且命中 COMPANY_RULES          → known
          + 無英文字前綴                       → no_prefix(健略)
          + 有前綴但不在 COMPANY_RULES 中       → unknown(None)
          + 空白                              → empty
    """
    raw = (document_number or "").strip()
    if not raw:
        return CompanyDetectionResult(None, None, "empty")

    text = raw.upper()

    # 取開頭連續英文字作為「前綴候選」
    idx = 0
    while idx < len(text) and ("A" <= text[idx] <= "Z"):
        idx += 1
    leading = text[:idx]          # 'SCO-..'→'SCO'、'220-..'→''

    if not leading:
        # 開頭非英文字 → 無英文字前綴 → 健略(§六 最後一列)
        return CompanyDetectionResult(None, COMPANY_FALLBACK, "no_prefix")

    # #22(2026/10)：先前只取「前三碼」比對，會把 4 字母前綴(例 TONY)誤判成
    # TON(通盛)。改為「完整的英文字前綴」與規則完全相符才視為已知。
    if leading in COMPANY_RULES:
        return CompanyDetectionResult(leading, COMPANY_RULES[leading], "known")

    # 未知英文字前綴：不可亂猜，回 None
    return CompanyDetectionResult(leading, None, "unknown")


def get_detect_company(document_number: str | None) -> str | None:
    """回傳已知公司名；無法判別時(未知前綴 / 空白)回 None。"""
    if not (document_number or "").strip():
        return None
    return analyze(document_number).company
