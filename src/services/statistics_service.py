"""
StatisticsService
=================
統計分析(提示詞 §31-§34)，皆由「已讀取的紀錄」即時計算(只讀，不寫回)。

計算內容：
  - 今日紀錄 / 本月紀錄 / 本月出口 / 本月國內
  - 公司別統計 / 客戶統計 / 出口與國內 / 報告類型統計
統計定義：
  - 「件數」＝紀錄筆數；「箱數」＝箱數欄加總，併箱去重沿用 helpers。
  - 已刪除的紀錄由資料庫讀取時即排除，本服務不會看到。
  - 「今日/本月」以 record.date 為準。

統計期間(2026/11 統計改善第 1 天)：
  - ``set_period(start, end)`` 設定期間後，self.records 只保留日期落在
    [start, end](含頭含尾)的紀錄；所有「非 this_month_*」的統計方法
    (公司、客戶、出貨別、報告類型、數量、箱數、運送方式、完整度)都依同一期間
    計算。``set_period(None, None)`` ＝全部期間(含無日期的紀錄)。
  - 既有 this_month_* / today_records 方法維持原語意(以 today 所在月份/當日
    計算)，供相容舊呼叫端。
  - 期間解析(本月／上月／本季／今年／全部／自訂)見 ``resolve_period``。

客戶名稱歸併(只影響統計分組，不修改資料)：
  - 分組鍵＝NFKC 正規化(全形轉半形)＋去頭尾空白＋連續空白合併＋casefold。
  - 顯示名稱取該組內出現次數最多的原始寫法；同次數取最早出現(資料順序在前)者。
  - 次數以「全部紀錄」計算，讓切換期間時同一客戶的顯示名稱保持一致。
"""
from __future__ import annotations

import calendar
import re
import unicodedata
from collections import Counter
from datetime import date, datetime
from typing import Iterable

from src.models.oqc_record import OQCRecord
from src.utils import helpers

# 統計期間快捷(按鈕文字即設定值)
PERIOD_KEYS = ("本月", "上月", "本季", "今年", "全部")
PERIOD_CUSTOM = "自訂"
DEFAULT_PERIOD = "本月"

_WS = re.compile(r"\s+")


# ---------------------------------------------------------------------- #
# 期間工具(純函式，方便測試)
# ---------------------------------------------------------------------- #
def _as_date(value) -> date | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        try:
            return date.fromisoformat(value.strip()[:10])
        except ValueError:
            return None
    return None


def month_end(year: int, month: int) -> date:
    return date(year, month, calendar.monthrange(year, month)[1])


def resolve_period(key: str, today: date | datetime | None = None,
                   custom_start=None, custom_end=None
                   ) -> tuple[date | None, date | None]:
    """把期間選項換算成 (起日, 迄日)，含頭含尾；「全部」回 (None, None)。

    - 本月：本月 1 日～今天
    - 上月：上個月 1 日～上個月底
    - 本季：本季第 1 天～今天
    - 今年：1/1～今天
    - 自訂：custom_start～custom_end(起訖顛倒時自動對調；缺任一則視為本月)
    無法辨識的 key 一律當「本月」。
    """
    t = _as_date(today) or date.today()
    if key == "全部":
        return None, None
    if key == "上月":
        y, m = (t.year - 1, 12) if t.month == 1 else (t.year, t.month - 1)
        return date(y, m, 1), month_end(y, m)
    if key == "本季":
        qm = (t.month - 1) // 3 * 3 + 1
        return date(t.year, qm, 1), t
    if key == "今年":
        return date(t.year, 1, 1), t
    if key == PERIOD_CUSTOM:
        s, e = _as_date(custom_start), _as_date(custom_end)
        if s is not None and e is not None:
            return (s, e) if s <= e else (e, s)
    return date(t.year, t.month, 1), t


def format_period(start: date | None, end: date | None) -> str:
    """期間顯示文字，例「2026/11/01～2026/11/16」；全部期間回「全部期間」。"""
    if start is None and end is None:
        return "全部期間"
    s = f"{start:%Y/%m/%d}" if start else "…"
    e = f"{end:%Y/%m/%d}" if end else "…"
    return f"{s}～{e}"


# ---------------------------------------------------------------------- #
# 客戶名稱歸併(純函式)
# ---------------------------------------------------------------------- #
def customer_group_key(name) -> str:
    """客戶分組鍵：NFKC(全形→半形)＋去頭尾空白＋連續空白合併＋casefold。"""
    text = unicodedata.normalize("NFKC", str(name or ""))
    return _WS.sub(" ", text).strip().casefold()


def build_customer_aliases(records) -> dict[str, dict]:
    """建立 {分組鍵: {"display": 顯示名, "variants": [原始寫法…]}}。

    顯示名＝出現次數最多的原始寫法(去頭尾空白後)；同次數取最早出現者。
    variants 依首次出現順序列出不同寫法。
    """
    counts: dict[str, Counter] = {}
    first_seen: dict[str, dict[str, int]] = {}
    for idx, r in enumerate(records or []):
        raw = str(getattr(r, "customer", "") or "").strip()
        if not raw:
            continue
        key = customer_group_key(raw)
        if not key:
            continue
        counts.setdefault(key, Counter())[raw] += 1
        first_seen.setdefault(key, {}).setdefault(raw, idx)
    out = {}
    for key, cnt in counts.items():
        order = first_seen[key]
        variants = sorted(cnt, key=lambda v: order[v])
        display = min(variants, key=lambda v: (-cnt[v], order[v]))
        out[key] = {"display": display, "variants": variants}
    return out


class StatisticsService:
    def __init__(self, records: Iterable[OQCRecord], today: date | None = None):
        self.all_records = list(records)
        self.records = self.all_records          # 依期間篩選後的紀錄
        self.today = today or date.today()
        self.period_start: date | None = None
        self.period_end: date | None = None
        self._aliases: dict | None = None

    # ------------------------------------------------------------------ #
    # 統計期間
    # ------------------------------------------------------------------ #
    def set_period(self, start=None, end=None) -> "StatisticsService":
        """設定統計期間(含頭含尾)；兩者皆 None ＝全部期間(含無日期紀錄)。

        只給其中一端時視為單邊開放區間。期間內統計不含無日期的紀錄。
        """
        self.period_start = _as_date(start)
        self.period_end = _as_date(end)
        self.records = self.filter_period(self.all_records,
                                          self.period_start, self.period_end)
        return self

    @staticmethod
    def filter_period(records, start: date | None, end: date | None) -> list:
        if start is None and end is None:
            return list(records)
        out = []
        for r in records:
            d = helpers.record_date(r)
            if d is None:
                continue
            if start is not None and d < start:
                continue
            if end is not None and d > end:
                continue
            out.append(r)
        return out

    @property
    def period_text(self) -> str:
        return format_period(self.period_start, self.period_end)

    # ------------------------------------------------------------------ #
    # 卡片(期間)
    # ------------------------------------------------------------------ #
    def period_count(self) -> int:
        """期間內件數(紀錄筆數)。"""
        return len(self.records)

    # ------------------------------------------------------------------ #
    # 卡片(相容舊呼叫端：today / 本月)
    # ------------------------------------------------------------------ #
    def today_records(self) -> int:
        td = self.today
        return sum(1 for r in self.all_records
                   if r.date is not None and r.date.date() == td)

    def month_key(self, r: OQCRecord):
        return (r.date.year, r.date.month) if r.date is not None else None

    def this_month_records(self) -> int:
        t = self.today
        return sum(1 for r in self.all_records
                   if self.month_key(r) == (t.year, t.month))

    def this_month_export(self) -> int:
        t = self.today
        return sum(1 for r in self.all_records
                   if r.shipment_type == "出口"
                   and self.month_key(r) == (t.year, t.month))

    def this_month_domestic(self) -> int:
        t = self.today
        return sum(1 for r in self.all_records
                   if r.shipment_type == "國內"
                   and self.month_key(r) == (t.year, t.month))

    # ------------------------------------------------------------------ #
    # 客戶名稱歸併
    # ------------------------------------------------------------------ #
    @property
    def customer_aliases(self) -> dict:
        if self._aliases is None:
            self._aliases = build_customer_aliases(self.all_records)
        return self._aliases

    def customer_display(self, r) -> str:
        """紀錄所屬客戶組的顯示名稱；客戶空白回空字串。"""
        key = customer_group_key(getattr(r, "customer", ""))
        if not key:
            return ""
        info = self.customer_aliases.get(key)
        return info["display"] if info else str(r.customer).strip()

    def merged_customer_groups(self) -> list[tuple[str, list[str]]]:
        """期間內「寫法不同、已合併」的客戶組：[(顯示名, [寫法…]), …]。"""
        keys = []
        seen = set()
        for r in self.records:
            k = customer_group_key(getattr(r, "customer", ""))
            if k and k not in seen:
                seen.add(k)
                keys.append(k)
        out = []
        for k in keys:
            info = self.customer_aliases.get(k)
            if info and len(info["variants"]) > 1:
                out.append((info["display"], list(info["variants"])))
        out.sort(key=lambda kv: kv[0])
        return out

    # ------------------------------------------------------------------ #
    # 詳細統計(期間)
    # ------------------------------------------------------------------ #
    def company_stats(self) -> list[tuple[str, int]]:
        """公司別統計，例 [(公司A,85),(公司B,42)…]，依筆數降冪。"""
        c = Counter(r.company for r in self.records if r.company)
        return _sorted_desc(c)

    def customer_stats(self, top: int = 15) -> list[tuple[str, int]]:
        """客戶件數(已依名稱歸併)，取前 top 名。"""
        c = Counter(name for name in map(self.customer_display, self.records)
                    if name)
        items = _sorted_desc(c)
        return items[:top]

    # ------------------------------------------------------------------ #
    # 公司 / 客戶 × 出貨別筆數(2026/10 新增)
    #   「總數」＝登打筆數；「出口/國內」＝該名稱下 shipment_type 為
    #   『出口』/『國內』的筆數。shipment_type 空白者只計入總數。
    # ------------------------------------------------------------------ #
    def _name_by_shipment(self, key_func, top: int | None = None
                          ) -> list[tuple[str, int, int, int]]:
        """依名稱彙總 (總數, 出口, 國內)。

        回傳 [(名稱, 總數, 出口, 國內), …]，排序：總數降冪、同總數名稱升冪。
        名稱空白者不列入。top 不為 None 時只取前 N 名。
        """
        total: Counter = Counter()
        export: Counter = Counter()
        domestic: Counter = Counter()
        for r in self.records:
            name = key_func(r)
            if not name:
                continue
            total[name] += 1
            if r.shipment_type == "出口":
                export[name] += 1
            elif r.shipment_type == "國內":
                domestic[name] += 1
        rows = [(name, cnt, export.get(name, 0), domestic.get(name, 0))
                for name, cnt in _sorted_desc(total)]
        return rows if top is None else rows[:top]

    def company_stats_by_shipment(self) -> list[tuple[str, int, int, int]]:
        """公司別統計(總數／出口／國內)；不截斷。"""
        return self._name_by_shipment(lambda r: r.company)

    def customer_stats_by_shipment(self, top: int | None = 15
                                   ) -> list[tuple[str, int, int, int]]:
        """客戶統計(總數／出口／國內，已名稱歸併)，取前 top 名。"""
        return self._name_by_shipment(self.customer_display, top=top)

    def shipment_stats(self) -> dict[str, int]:
        c = Counter(r.shipment_type for r in self.records if r.shipment_type)
        return {"出口": c.get("出口", 0), "國內": c.get("國內", 0)}

    def report_stats(self) -> dict[str, int]:
        """報告類型統計：紙本 / 電子 / 紙本＋電子(半形「+」併入全形)。"""
        c = Counter(r.report_type for r in self.records if r.report_type)
        return {
            "紙本": c.get("紙本", 0),
            "電子": c.get("電子", 0),
            "紙本＋電子": c.get("紙本＋電子", 0) + c.get("紙本+電子", 0),
        }

    # ------------------------------------------------------------------ #
    # 資料完整度(期間)
    # ------------------------------------------------------------------ #
    def completeness(self) -> dict[str, int]:
        """期間內未填筆數。

        - box：箱數未填(箱數 0 且未填併箱代號；併箱列本身算 1 箱，不算未填)
        - qty：數量未填(0)
        - ship：出口/國內未填
        - transport：出口但運送方式不是 AIR/BOAT
        """
        out = {"box": 0, "qty": 0, "ship": 0, "transport": 0}
        for r in self.records:
            merged = str(getattr(r, "merged_box", "") or "").strip()
            if not int(r.box_count or 0) and not merged:
                out["box"] += 1
            if not int(r.quantity or 0):
                out["qty"] += 1
            if r.shipment_type not in ("出口", "國內"):
                out["ship"] += 1
            elif r.shipment_type == "出口":
                t = str(getattr(r, "transport", "") or "").strip().upper()
                if t not in ("AIR", "BOAT"):
                    out["transport"] += 1
        return out

    # ------------------------------------------------------------------ #
    # 數量 / 箱數
    # ------------------------------------------------------------------ #
    def total_quantity(self, month_year=None) -> int:
        """數量合計(期間)；給 (year, month) 時只算該月(不受期間影響)。"""
        return sum(int(r.quantity or 0) for r in self._month_filtered(month_year))

    def total_box_count(self, month_year=None) -> int:
        """箱數合計(併箱去重，期間)；給 (year, month) 時只算該月。"""
        return helpers.effective_box_count(self._month_filtered(month_year))

    def this_month_quantity(self) -> int:
        t = self.today
        return self.total_quantity((t.year, t.month))

    def this_month_box_count(self) -> int:
        t = self.today
        return self.total_box_count((t.year, t.month))

    def quantity_by_shipment(self) -> dict[str, int]:
        """依「出口／國內」加總數量(期間)。"""
        out = {"出口": 0, "國內": 0}
        for r in self.records:
            if r.shipment_type in out:
                out[r.shipment_type] += int(r.quantity or 0)
        return out

    def _month_filtered(self, month_year):
        """None → 期間內紀錄；(year, month) → 全部紀錄中該月份的紀錄。"""
        if month_year is None:
            return self.records
        return [r for r in self.all_records if self.month_key(r) == month_year]

    def box_count_by_shipment(self, month_year=None) -> dict[str, int]:
        """依「出口／國內」加總箱數(併箱去重)；None ＝期間。"""
        return helpers.effective_box_count_by_shipment(
            self._month_filtered(month_year))

    def this_month_box_export(self) -> int:
        t = self.today
        return self.box_count_by_shipment((t.year, t.month))["出口"]

    def this_month_box_domestic(self) -> int:
        t = self.today
        return self.box_count_by_shipment((t.year, t.month))["國內"]

    # ------------------------------------------------------------------ #
    # 出口運送方式：AIR / BOAT 件數
    # ------------------------------------------------------------------ #
    def transport_counts(self, month_year=None) -> dict:
        """依「運送方式」統計**出口件數(筆數)**；回傳 {"AIR":0,"BOAT":0}。"""
        out = {"AIR": 0, "BOAT": 0}
        for r in self._month_filtered(month_year):
            if r.shipment_type != "出口":
                continue
            t = str(getattr(r, "transport", "") or "").strip().upper()
            if t in out:
                out[t] += 1
        return out

    def this_month_transport(self) -> dict:
        t = self.today
        return self.transport_counts((t.year, t.month))


def _sorted_desc(counter: Counter):
    return sorted(counter.items(), key=lambda kv: (-kv[1], kv[0]))
