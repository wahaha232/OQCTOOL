"""
共用工具／常數
============
放置報告類型轉換、文字清理、日期/月份向前沿用等與業務相關但共用的純函式。
"""
from __future__ import annotations

import re
import unicodedata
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


def is_formula_text(value) -> bool:
    """是否為 Excel 公式文字(以「=」開頭；openpyxl 未計算時讀到的就是公式本身)。"""
    return isinstance(value, str) and value.strip().startswith("=")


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
    # 修正(2026/10)：像「1200 箱」這種「數字+單位」先前直接 int(float()) 失敗
    # 而回 0，編輯後該欄會被清空。改為擷取字串中第一段數字。
    # 另支援 K/KK 單位：'2K'→2000、'1.5K'→1500、'3KK'→3000000、'２Ｋ'→2000、'2K 箱'→2000；
    # 並避免把 '100 PACK'、'1200 OK' 尾端的 K 誤乘 1000，或把 'BOX-10' 誤讀為 -10。
    norm = unicodedata.normalize("NFKC", text)
    m = re.search(
        r"(?:(?<=^)|(?<=[\s:：,，(（]))([-+]?\d+(?:\.\d+)?)\s*(KK|K)?(?![A-Za-z])",
        norm, re.IGNORECASE)
    if not m:
        m = re.search(
            r"(\d+(?:\.\d+)?)\s*(KK|K)?(?![A-Za-z])", norm, re.IGNORECASE)
    if not m:
        return default
    unit = (m.group(2) or "").upper()
    mult = 1_000_000 if unit == "KK" else (1_000 if unit == "K" else 1)
    try:
        return int(round(float(m.group(1)) * mult))
    except (TypeError, ValueError, OverflowError):
        return default


def neutralize_excel_formulas(workbook) -> int:
    """匯出前把「看起來像公式」的文字一律存成純文字(防公式注入)。

    本程式的匯出不寫任何公式；凡公式型儲存格，或以 = / + / - / @ 開頭的字串儲存格，
    一律改為純文字並加上 quotePrefix=True（Excel 顯示無單引號，雙擊編輯也不會變公式）。
    回傳改了幾格。
    """
    changed = 0
    for ws in workbook.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                val = cell.value
                is_formula_cell = cell.data_type == "f"
                is_risky_text = (
                    isinstance(val, str)
                    and val.lstrip().startswith(("=", "+", "-", "@"))
                )
                if is_formula_cell:
                    cell.data_type = "s"
                    cell.quotePrefix = True
                    changed += 1
                elif is_risky_text and not cell.quotePrefix:
                    cell.quotePrefix = True
    return changed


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
    600           ``0.6K``
    450           ``0.45K``
    9             ``0.009K``
    0             ``0`` (blank_zero=True 時為 ``""``)
    ============  ==========

    - **一律以 K 為單位**：未達 1,000 者也以 ``0.xxxK`` 呈現(600→``0.6K``、
      450→``0.45K``、9→``0.009K``)；1,000 ~ 999,999 以 ``K`` 表示；
      1,000,000 以上以 ``KK`` 表示。
    - 1,000 ~ 999,999 以 ``K`` 表示(1000 為一單位)；1,000,000 以上以 ``KK``
      表示(1,000,000 為一單位)。
    - **不做四捨五入、不限制小數位數**：縮寫後的小數全部完整保留，
      只去掉尾端多餘的 0(例 1777 → ``1.777K``、1234567 → ``1.234567KK``)。
    - 負值保留負號；非數字／空值視為 0。
    - 字串容錯：``"2,000"``(千分位)、``"2000 箱"`` 等常見誤輸入。
    - **只影響顯示**：Excel 與統計一律使用原始整數，切勿把本函式結果寫回資料。
    """
    if isinstance(value, bool):
        n = 0
    else:
        try:
            n = int(value or 0)
        except (TypeError, ValueError, OverflowError):
            n = to_int_number(value, 0)
    if n == 0 and blank_zero:
        return ""
    sign = "-" if n < 0 else ""
    a = abs(n)

    def _scaled(a: int, unit: int, width: int) -> str:
        """純整數除法與字串補零去尾零，完全不經 float、絕不四捨五入。"""
        q, r = divmod(a, unit)
        if r == 0:
            return str(q)
        frac = f"{r:0{width}d}".rstrip("0")
        return f"{q}.{frac}"

    if a >= 1_000_000:
        return f"{sign}{_scaled(a, 1_000_000, 6)}KK"
    if a >= 1_000:
        return f"{sign}{_scaled(a, 1_000, 3)}K"
    if a == 0:
        return "0"
    # 不足 1,000：以 0.xxxK 呈現(600→0.6K、450→0.45K、9→0.009K)。
    # 以純字串處理(整數 ÷ 1000 的 3 位小數後去尾 0)，避免浮點誤差。
    digits = f"{a:03d}".rstrip("0")
    return f"{sign}0.{digits}K"


def report_text_to_value(report_text: str | None) -> str:
    """'紙本'/'電子'/'紙本+電子'(或全形加號) -> Excel 值 '1'/'2'/'1+2'。"""
    t = clean_text(report_text)
    return REPORT_TYPE_MAP.get(t, "")


def report_text_to_cell_value(report_text: str | None):
    """報告類型 -> 寫入 Excel 的值。

    #21(2026/10)：先前一律以字串 "1"/"2" 寫入，與既有數字欄混型。改為
    '1'/'2' 以**整數**寫入(與 Excel 既有數字一致)、'紙本＋電子' 以 '1+2'
    字串、空白寫 None(清空)。
    """
    v = report_text_to_value(report_text)
    if not v:
        return None
    return int(v) if v.isdigit() else v


# ---------------------------------------------------------------------- #
# 客戶名稱／併箱代號正規化(2026/11：統計頁客戶歸併與併箱共用同一個函式)
# ---------------------------------------------------------------------- #
_WS = re.compile(r"\s+")


def customer_group_key(name) -> str:
    """客戶分組鍵：NFKC(全形→半形)＋去頭尾空白＋連續空白合併＋casefold。

    統計頁客戶歸併、併箱去重、併箱代號衝突提醒都用這一個函式，不另寫一套。
    """
    text = unicodedata.normalize("NFKC", str(name or ""))
    return _WS.sub(" ", text).strip().casefold()


def merged_code_key(code) -> str:
    """併箱代號比對鍵：NFKC(全形→半形)＋去除所有空白＋casefold。"""
    text = unicodedata.normalize("NFKC", str(code or ""))
    return _WS.sub("", text).casefold()


# ---------------------------------------------------------------------- #
# 箱數統計(併箱去重，2026/10)
# ---------------------------------------------------------------------- #
def _merged_key(record):
    """併箱群組鍵：同 (客戶名稱, 日期, 併箱代號) 視為同一箱（不分大小寫）。

    代號空白回 None。含「日期」是為了避免同客戶、同代號跨日被誤併成 1 箱；
    2026/11：客戶名稱用 customer_group_key、代號用 merged_code_key 正規化
    (全形/半形、多餘空白、大小寫不同視為同一個)，只影響計算，不改資料。
    """
    code = merged_code_key(getattr(record, "merged_box", ""))
    if not code:
        return None
    cust = customer_group_key(getattr(record, "customer", ""))
    d = record_date(record)
    dkey = d.isoformat() if d is not None else ""
    return (cust, dkey, code)


def effective_box_count(records) -> int:
    """箱數合計(併箱去重)。

    規則：填了「併箱代號」的列，同一 (客戶名稱, 代號) 只計 1 箱；
    未填代號的列則各計其「箱數」。供首頁「箱數合計」與統計頁箱數使用。
    """
    total = 0
    seen = set()
    for r in records or []:
        key = _merged_key(r)
        if key is None:
            total += int(getattr(r, "box_count", 0) or 0)
        elif key not in seen:
            seen.add(key)
            total += 1
    return total


def effective_box_count_by_shipment(records) -> dict:
    """依「出口／國內」計算併箱去重後的箱數（各出貨別內獨立去重，不受列表順序影響）。"""
    out = {"出口": 0, "國內": 0}
    seen = set()
    for r in records or []:
        sh = clean_text(getattr(r, "shipment_type", ""))
        if sh not in out:
            continue
        key = _merged_key(r)
        if key is None:
            out[sh] += int(getattr(r, "box_count", 0) or 0)
        elif (sh, key) not in seen:
            seen.add((sh, key))
            out[sh] += 1
    return out


def merged_box_conflict(records, record) -> str:
    """檢查併箱代號是否與既有列衝突。

    規則：同一「併箱代號」若已用於**不同客戶名稱**（或不同出貨別）的列，
    會造成箱數統計誤差。回傳提示文字；無衝突或未填代號回 ""。
    - 編輯既有列時排除「修改前的自己」，避免假衝突：優先比對 record_id
      (資料庫紀錄；從程式新增的紀錄沒有 excel_row)，再以 excel_row 相容舊資料。
    - 代號以 merged_code_key、客戶名稱以 customer_group_key 比對
      (2026/11：只差全形/半形、空白、大小寫視為同一個，不再誤報)。
    """
    code = str(getattr(record, "merged_box", "") or "").strip()
    cust = str(getattr(record, "customer", "") or "").strip()
    ship = str(getattr(record, "shipment_type", "") or "").strip()
    target_row = getattr(record, "excel_row", None)
    target_id = getattr(record, "record_id", None)
    if not code or not cust:
        return ""
    code_key = merged_code_key(code)
    cust_key = customer_group_key(cust)
    rec_day = record_date(record)
    for r in records or []:
        if r is record:
            continue
        if target_id is not None and getattr(r, "record_id", None) == target_id:
            continue                          # 編輯資料庫紀錄 → 排除修改前的自己
        if target_row is not None and getattr(r, "excel_row", None) == target_row:
            continue                          # 編輯既有列 → 排除修改前的自己
        if merged_code_key(getattr(r, "merged_box", "")) != code_key:
            continue
        # 與 _merged_key 一致：不同日期的併箱代號不算同一箱，不誤報衝突
        r_day = record_date(r)
        if rec_day is not None and r_day is not None and r_day != rec_day:
            continue
        rc = str(getattr(r, "customer", "") or "").strip()
        if rc and customer_group_key(rc) != cust_key:
            return (f"併箱代號「{code}」已用於不同客戶（{rc}），\n"
                    f"此筆客戶為「{cust}」。不同客戶不會被算成同一箱。")
        rs = str(getattr(r, "shipment_type", "") or "").strip()
        if ship and rs and rs != ship:
            return (f"併箱代號「{code}」已用於不同出貨別（{rs} vs {ship}），\n"
                    "不同出貨別建議分開併箱，避免箱數統計誤差。")
    return ""


def box_display(box_count, merged_code) -> str:
    """箱數顯示：有併箱代號時加註「[併:代號]」，方便與去重後箱數核對。"""
    n = int(box_count or 0)
    base = f"{n:,}" if n else ""
    code = str(merged_code or "").strip()
    if code:
        return (f"{base} [併:{code}]" if base else f"[併:{code}]")
    return base


def report_value_to_text(excel_value) -> str:
    """Excel 值 '1'/'2'/'1+2'(或數字 1/1.0) -> 顯示文字。"""
    if excel_value is None:
        return ""
    if isinstance(excel_value, float) and excel_value.is_integer():
        excel_value = int(excel_value)
    v = str(excel_value).strip()
    # 容錯：'1' / '2' / '1+2'
    return REPORT_VALUE_TO_TEXT.get(v, v)


def excel_date_to_datetime(value):
    """把 openpyxl 常見型式轉為 datetime；字串在此統一交由 parse_date_string。"""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    if isinstance(value, (int, float)):
        if value < 1:
            return None
        # Excel 序列日期(欄若為日期格式會載入為 datetime，此為備援)
        try:
            return datetime(1899, 12, 30) + timedelta(days=value)
        except (OverflowError, ValueError):
            return None
    if isinstance(value, str):
        return parse_date_string(value)
    return None


def parse_datetime_string(text: str) -> datetime | None:
    """支援 '2026/10/06 09:41:23'、'2026-10-06T09:41:23.123-05:00'、'2026/10/06' 等。

    與 parse_date_string 不同：**保留時分秒**(登錄時間需要精確到秒)。
    無法解析回 None。
    """
    s = (text or "").strip()
    if not s:
        return None
    # 先以空白或 T/t 拆開日期與時間，僅對日期段正規化 . 與 -（避免破壞毫秒與負時區）
    split_parts = re.split(r"[\sTt]+", s, maxsplit=1)
    date_part = split_parts[0]
    time_raw = split_parts[1].strip() if len(split_parts) > 1 else ""
    if not date_part:
        return None
    parsed = parse_date_string(date_part)
    if parsed is None:
        return None
    if not time_raw:
        return parsed
    m = re.match(r"(\d{1,2}:\d{2}(?::\d{2})?)", time_raw)
    if not m:
        return parsed
    time_part = m.group(1)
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
    # 先取開頭日期部分(去掉空白或 T 之後的時間)
    head = re.split(r"[\sTt]", s, maxsplit=1)[0]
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
    # 最後嘗試純數字 8 碼（僅限日期段本身由數字與分隔符組成，避免任意字串誤判）
    if re.fullmatch(r"[\d\-]+", head):
        digits = "".join(ch for ch in head if ch.isdigit())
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


def display_month(record) -> int | None:
    """畫面與匯出使用的月份(v1.12.1)：有日期就用日期的月份，沒有日期才用月份欄。

    舊 Excel 的月份欄多半只在每月第一列填寫，匯入時沿用上一列，造成例如 5～8 月
    的紀錄月份是 4；資料庫保留原值，顯示與匯出一律依日期，兩邊才會一致。
    """
    d = record_date(record)
    if d is not None:
        return d.month
    try:
        return int(getattr(record, "month", 0) or 0) or None
    except (TypeError, ValueError):
        return None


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
