"""
共用工具／常數
============
放置報告類型轉換、文字清理、日期/月份向前沿用等與業務相關但共用的純函式。
"""
from __future__ import annotations

from datetime import date, datetime, timedelta

# ------------------------------------------------------------------ #
# 報告類型：(UI/Model 顯示文字)   <->   (Excel 儲存值)
#   紙本 = 1 ; 電子 = 2 ; 紙本＋電子 = 1+2      (提示詞 §23, §10)
# ------------------------------------------------------------------ #
REPORT_TYPE_MAP: dict[str, str] = {
    "紙本": "1",
    "電子": "2",
    "紙本+電子": "1+2",
}
# 反向：Excel 值 -> 顯示文字
REPORT_VALUE_TO_TEXT: dict[str, str] = {v: k for k, v in REPORT_TYPE_MAP.items()}
# 補上 "紙本＋電子"(全形加號) 亦對應至 1+2
REPORT_TYPE_MAP["紙本＋電子"] = "1+2"
REPORT_VALUE_TO_TEXT["1+2"] = "紙本＋電子"

# 出口／國內
SHIPMENT_TYPES: list[str] = ["出口", "國內"]


def clean_text(value, upper: bool = False) -> str:
    """移除首尾空白；視需要轉為大寫。"""
    if value is None:
        return ""
    text = str(value).strip()
    return text.upper() if upper else text


def to_int_number(value, default: int = 0) -> int:
    """把數量／箱數等輸入轉為整數；空值或非數字回 default。

    容錯處理：'1,200'、'1200 箱'、'12.0'、全形空白等常見誤輸入。
    """
    if value is None:
        return default
    if isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        try:
            return int(value)
        except (TypeError, ValueError, OverflowError):
            return default
    text = str(value).strip().replace(",", "").replace("，", "")
    if not text:
        return default
    try:
        return int(float(text))
    except (TypeError, ValueError):
        return default


def format_qty(value, blank_zero: bool = False) -> str:
    """把數量轉成 OQC 業界慣用的 K / KK 縮寫顯示；僅供「畫面呈現」。

    規則
    ----
    ============  ==========
    原始值         顯示
    ============  ==========
    2000          ``2K``
    4500          ``4.5K``
    3000000       ``3KK``
    1200          ``1.2K``
    250           ``250``
    0             ``0`` (blank_zero=True 時為 ``""``)
    ============  ==========

    - 未達 1,000 不加綴字，直接顯示原數字（不插千分位，方便與 K 並讀）。
    - 1,000 ~ 999,999 以 ``K`` 表示(1000 為一單位)；1,000,000 以上以 ``KK``
      表示(1,000,000 為一單位)。
    - **不做四捨五入、不限制小數位數**：縮寫後的小數全部完整保留，
      只去掉尾端多餘的 0(例 1777 → ``1.777K``、1234567 → ``1.234567KK``)。
    - 負值保留負號；非數字／空值視為 0。
    - 字串容錯：``"2,000"``(千分位)、``"2000 箱"`` 等常見誤輸入。
    - **只影響顯示**：Excel 與統計一律使用原始整數，切勿把本函式結果寫回資料。
    """
    try:
        n = int(value or 0)
    except (TypeError, ValueError):
        n = to_int_number(value, 0)
    if n == 0 and blank_zero:
        return ""
    sign = "-" if n < 0 else ""
    a = abs(n)

    def _trim(x) -> str:
        """原樣輸出數值，只去掉小數尾端多餘的 0；**絕不四捨五入**。

        整數一律走整數除法(不經過 float，不會有浮點誤差)，
        整數位以下的餘數直接以字串接上，位數完整保留：
        1777/1000 → ``1.777``、2000/1000 → ``2``、1234567/1e6 → ``1.234567``。
        """
        if isinstance(x, int):
            return str(x)
        text = repr(float(x))
        if "e" in text or "E" in text:      # 超大數值的科學記號 → 改回普通小數
            text = f"{x:f}".rstrip("0").rstrip(".")
        elif "." in text:
            text = text.rstrip("0").rstrip(".")
        return text or "0"

    def _scaled(a: int, unit: int) -> str:
        """整數倍時走整數除法(精確)，否則才用浮點除法；兩者皆不進位。"""
        return _trim(a // unit) if a % unit == 0 else _trim(a / unit)

    if a >= 1_000_000:
        return f"{sign}{_scaled(a, 1_000_000)}KK"
    if a >= 1_000:
        return f"{sign}{_scaled(a, 1_000)}K"
    return f"{sign}{_trim(a)}"


def report_text_to_value(report_text: str | None) -> str:
    """'紙本'/'電子'/'紙本+電子'(或全形加號) -> Excel 值 '1'/'2'/'1+2'。"""
    t = clean_text(report_text)
    return REPORT_TYPE_MAP.get(t, "")


def report_value_to_text(excel_value) -> str:
    """Excel 值 '1'/'2'/'1+2'(或數字 1) -> 顯示文字。"""
    if excel_value is None:
        return ""
    v = str(excel_value).strip()
    # 容錯：'1' / '2' / '1+2'
    return REPORT_VALUE_TO_TEXT.get(v, str(excel_value))


def excel_date_to_datetime(value):
    """把 openpyxl 常見型式轉為 datetime；字串在此統一交由 parse_ymd。"""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    if isinstance(value, (int, float)):
        # Excel 序列日期(欄若為日期格式會載入為 datetime，此為備援)
        try:
            return datetime(1899, 12, 30) + _timedelta_days(value)
        except (OverflowError, ValueError):
            return None
    if isinstance(value, str):
        return parse_date_string(value)
    return None


def _timedelta_days(days):
    from datetime import timedelta
    return timedelta(days=days)


def parse_datetime_string(text: str) -> datetime | None:
    """支援 '2026/10/06 09:41:23'、'2026-10-06 09:41'、'2026/10/06' 等。

    與 parse_date_string 不同：**保留時分秒**(登錄時間需要精確到秒)。
    無法解析回 None。
    """
    s = (text or "").strip()
    if not s:
        return None
    normalized = (s.replace("／", "/").replace(".", "/")
                  .replace("-", "/").replace("T", " "))
    parts = [p for p in normalized.split() if p]
    date_part = parts[0] if parts else ""
    time_part = ""
    if len(parts) > 1:
        time_part = parts[-1]
        # 去掉時區尾碼 / 毫秒
        time_part = time_part.split("+")[0].split("Z")[0]
        if "." in time_part:
            time_part = time_part.split(".")[0]
    if not date_part:
        return None
    parsed = parse_date_string(date_part)
    if parsed is None:
        return None
    if not time_part:
        return parsed
    for fmt in ("%H:%M:%S", "%H:%M"):
        try:
            t = datetime.strptime(time_part, fmt)
        except ValueError:
            continue
        return parsed.replace(hour=t.hour, minute=t.minute, second=t.second)
    return parsed


def format_created_at(value, blank: str = "") -> str:
    """登錄時間顯示文字；空白回 blank(通常由 UI 顯示「—」)。"""
    if value is None or value == "":
        return blank
    if isinstance(value, datetime):
        if value.hour or value.minute or value.second:
            return value.strftime("%Y/%m/%d %H:%M:%S")
        return value.strftime("%Y/%m/%d")
    if isinstance(value, date):
        return value.strftime("%Y/%m/%d")
    return str(value).strip()


def parse_date_string(text: str) -> datetime | None:
    """支援常見格式：'2026/09/08'、'2026-09-08'、'2026/9/8'、'20260908' 等。"""
    s = ((text or "").strip().replace("/", "-")
         .replace("／", "-").replace(".", "-"))
    if not s:
        return None
    digits = "".join(ch for ch in s if ch.isdigit())
    # 先取開頭日期部分(去掉時間)
    head = s.split(" ")[0]
    candidates = [
        "%Y-%m-%d", "%Y-%m", "%Y%m%d",
        "%d-%m-%Y",          # 少數地區日/月/年，非預設，僅備援
    ]
    for fmt in candidates:
        try:
            parsed = datetime.strptime(head[:10], fmt)
            return parsed
        except ValueError:
            continue
    # 最後嘗試純數字 8 碼
    if len(digits) == 8:
        try:
            return datetime.strptime(digits, "%Y%m%d")
        except ValueError:
            return None
    return None


def date_window(anchor: date | datetime, days: int = 7) -> tuple[date, date]:
    """回傳以 anchor 為「結束日」、往前推算的日期區間 (start_date, end_date)。

    例：anchor=2026/09/10、days=7 → (2026/09/04, 2026/09/10)，含頭含尾共 7 天。
    days < 1 時視為 1(僅當天)。
    """
    end = anchor.date() if isinstance(anchor, datetime) else anchor
    span = max(int(days or 1), 1) - 1
    return end - timedelta(days=span), end


def record_date(record) -> date | None:
    """取出紀錄的純日期(不含時分秒)；無日期回 None。

    容錯：可接受
      - ``OQCRecord`` 物件（取其 ``.date``）
      - ``datetime`` / ``date``
      - ``QDate``（Qt 日期，避免呼叫端誤傳型別時靜默回 None）

    曾因只認得 OQCRecord 而讓「顯示原值」的保護靜默失效，故放寬型別。
    """
    if isinstance(record, (date, datetime)):
        value = record
    elif hasattr(record, "toPython"):          # PySide6 QDate
        py = record.toPython()
        value = py if isinstance(py, date) else None
    else:
        value = getattr(record, "date", None)
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def filter_by_date_window(records, end_date: date, days: int = 7):
    """篩選「日期落在指定區間」的紀錄，用於首頁日期區間統計。

    區間為 [end_date-(days-1), end_date]，含頭含尾。
    日期為空的紀錄不列入區間(與統計服務以 date 為準的定義一致)。
    回傳 list，維持原順序。
    """
    start, end = date_window(end_date, days)
    out = []
    for r in records or []:
        d = record_date(r)
        if d is not None and start <= d <= end:
            out.append(r)
    return out


def date_to_month_int(value) -> int:
    """由日期得出月份數字(1-12)。"""
    if isinstance(value, datetime):
        return value.month
    if isinstance(value, date):
        return value.month
    return 0


# ------------------------------------------------------------------ #
# 日期合理性(2026/09 修正：首頁與紀錄管理不同步)
# ------------------------------------------------------------------ #
# 允許的「相對今日」偏移：往前 3 年、往後 7 天。
# 理由：
#   1. OQC 紀錄表是「已發生」的登打紀錄，未來日期沒有意義（最多容忍跨日/
#      時區誤差，故保留 7 天緩衝）。
#   2. 實務上最常見的登打錯誤就是年份多打一位（例 2026 → 2027），
#      若往後容忍一整年就完全抓不到這個錯誤(修正前的實際案例)。
PAST_DAYS_LIMIT = 1095
FUTURE_DAYS_LIMIT = 7


def plausible_date_window(today: date | datetime | None = None) -> tuple[date, date]:
    """回傳「合理日期」區間 (earliest, latest)。

    以 ref(today) 為基準：往前 PAST_DAYS_LIMIT 天 ~ 往後 FUTURE_DAYS_LIMIT 天。
    供 UI 限制日期輸入與偵測異常日期使用；**不改動任何統計公式**。
    """
    ref = today or date.today()
    ref = ref.date() if isinstance(ref, datetime) else ref
    return (ref - timedelta(days=PAST_DAYS_LIMIT),
            ref + timedelta(days=FUTURE_DAYS_LIMIT))


def is_plausible_date(value, today: date | datetime | None = None) -> bool:
    """日期是否落在合理區間內；無日期(None)視為合理(代表「未填」非「填錯」)。"""
    d = value if isinstance(value, date) and not isinstance(value, datetime) else None
    if isinstance(value, datetime):
        d = value.date()
    if d is None:
        return True
    earliest, latest = plausible_date_window(today)
    return earliest <= d <= latest


def find_out_of_window_dates(records, today: date | datetime | None = None):
    """挑出「日期年份明顯異常」的紀錄，供首頁狀態列提示不同步原因。

    回傳 (records_out_of_range, sorted_unique_dates)：
      - 第一項為異常紀錄 list(維持原順序)
      - 第二項為去重後、由小到大的日期 list(供顯示，如 [2027/09/23])

    注意：本函式只「找出並回報」，不會修改、移動或刪除 Excel 內任何資料。
    """
    out, dates = [], []
    for r in records or []:
        d = record_date(r)
        if d is None or is_plausible_date(d, today):
            continue
        out.append(r)
        if d not in dates:
            dates.append(d)
    return out, sorted(dates)
