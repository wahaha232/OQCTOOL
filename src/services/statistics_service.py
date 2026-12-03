"""
StatisticsService
=================
統計分析頁的計算核心；由「已讀取的紀錄」即時計算(只讀，不寫回任何紀錄)。
統計分析頁畫面與「匯出統計 Excel」都經由 statistics_exporter.build_snapshot
呼叫本服務，兩者數字來自同一次計算。

數字定義(全頁一致)：
  - 件數：紀錄筆數(1 筆＝1 件)。出口／國內件數依「出口/國內」欄；未填者只算進件數。
  - 箱數：箱數欄加總；填了併箱代號的列，同(客戶名稱, 併箱代號, 日期)只算 1 箱
    (沿用 helpers.effective_box_count，不另寫一套)。
  - 數量：數量欄加總(完整整數；畫面以 K/KK 顯示)。
  - 已刪除的紀錄由資料庫讀取時即排除，本服務不會看到。
  - 客戶分組：名稱歸併後的顯示名稱(見下)；公司分組：公司欄原值。
  - 報告類型：紙本／電子／紙本＋電子(半形「+」併入)／未填(空白或其他文字)，
    四項加總＝期間件數。
  - 運送方式：只看出口紀錄；AIR／BOAT 件數與箱數，其餘算「未填」。
  - 資料完整度：期間內未填出口/國內、數量(0)、箱數(0 且無併箱代號)、
    出口未填運送方式的筆數。

期間規則(``resolve_period``，含頭含尾，以紀錄的「日期」欄為準)：
  - 本月＝本月 1 日～今天；上月＝上個月整月；本季＝季初～今天；
    今年＝1/1～今天；自訂＝起訖日(顛倒自動對調)；全部＝不篩選(含無日期紀錄)。
  - ``set_period(start, end)`` 後 self.records 只保留期間內的紀錄(無日期者不列入)，
    所有非 this_month_* 的方法都依此期間計算。
  - 上一期(``previous_period``)：本月→上月同期、上月→再上一個月整月、
    本季→上季同期、今年→去年同期、自訂→等長緊接在前；全部期間不比較。
  - 月趨勢(``trend_months``)：期間涵蓋 ≥2 個月→期間內每月一列；
    少於 2 個月→最近 12 個月整月；全部→資料最早～最晚月份(年份異常不延伸)。
  - this_month_* 方法以「今天所在月份」計算，僅供舊呼叫端與測試相容。

客戶名稱歸併(只影響統計分組，不修改資料)：
  - 分組鍵＝NFKC 正規化(全形轉半形)＋去頭尾空白＋連續空白合併＋casefold。
  - 顯示名稱取該組內出現次數最多的原始寫法；同次數取最早出現(資料順序在前)者。
  - 次數以「全部紀錄」計算，讓切換期間時同一客戶的顯示名稱保持一致。
"""
from __future__ import annotations

import calendar
from collections import Counter
from datetime import date, datetime, timedelta
from typing import Iterable

from src.models.oqc_record import OQCRecord
from src.utils import helpers

# 統計期間快捷(按鈕文字即設定值)
PERIOD_KEYS = ("本月", "上月", "本季", "今年", "全部")
PERIOD_CUSTOM = "自訂"
DEFAULT_PERIOD = "本月"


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


def shift_months(d: date, months: int) -> date:
    """日期往前/後移 months 個月；日超過該月天數時取月底(例 3/31 → 2/28)。"""
    idx = d.year * 12 + (d.month - 1) + months
    y, m = divmod(idx, 12)
    m += 1
    return date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def previous_period(key: str, start: date | None, end: date | None
                    ) -> tuple[date | None, date | None]:
    """「上一期」(第 2 天)：與所選期間對照的前一段期間；全部期間回 (None, None)。

    - 本月(1 日～今天) → 上月同期(上月 1 日～上月同一天，超過月底取月底)
    - 上月(整月)      → 再上一個月整月
    - 本季(季初～今天) → 上一季同期
    - 今年(1/1～今天) → 去年同期(2/29 → 2/28)
    - 自訂及其他      → 與所選期間等長、緊接在前的期間
    """
    if start is None or end is None:
        return None, None
    if key == "本月":
        return shift_months(start, -1), shift_months(end, -1)
    if key == "上月":
        ps = shift_months(start, -1)
        return ps, month_end(ps.year, ps.month)
    if key == "本季":
        return shift_months(start, -3), shift_months(end, -3)
    if key == "今年":
        return shift_months(start, -12), shift_months(end, -12)
    days = (end - start).days + 1
    pe = start - timedelta(days=1)
    return pe - timedelta(days=days - 1), pe


def compare_values(cur: int, prev: int) -> dict:
    """本期 vs 上一期：{"cur","prev","diff","pct"}；上一期為 0 時 pct=None(顯示「—」)。"""
    diff = int(cur) - int(prev)
    pct = None if not prev else diff * 100.0 / abs(prev)
    return {"cur": int(cur), "prev": int(prev), "diff": diff, "pct": pct}


def format_change(cmp: dict) -> str:
    """增減文字，例「+3（+25.0%）」；上一期為 0 時「+3（—）」。"""
    pct = "—" if cmp["pct"] is None else f"{cmp['pct']:+.1f}%"
    return f"{cmp['diff']:+,}（{pct}）"


def months_between(start: date, end: date) -> list[tuple[int, int]]:
    """start～end 涵蓋的 (年, 月) 清單(含頭含尾)。"""
    out = []
    y, m = start.year, start.month
    while (y, m) <= (end.year, end.month):
        out.append((y, m))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return out


def format_period(start: date | None, end: date | None) -> str:
    """期間顯示文字，例「2026/11/01～2026/11/16」；全部期間回「全部期間」。"""
    start, end = _as_date(start), _as_date(end)
    if start is None and end is None:
        return "全部期間"
    s = f"{start:%Y/%m/%d}" if start else "…"
    e = f"{end:%Y/%m/%d}" if end else "…"
    return f"{s}～{e}"


# ---------------------------------------------------------------------- #
# 客戶名稱歸併(純函式)
# ---------------------------------------------------------------------- #
# 2026/11：搬到 helpers 與併箱共用；此處保留同名以相容既有呼叫。
customer_group_key = helpers.customer_group_key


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
        self.today = _as_date(today) or date.today()
        self.period_start: date | None = None
        self.period_end: date | None = None
        self._aliases: dict | None = None

    # ------------------------------------------------------------------ #
    # 統計期間
    # ------------------------------------------------------------------ #
    def set_period(self, start=None, end=None) -> "StatisticsService":
        """設定統計期間(含頭含尾)；兩者皆 None ＝全部期間(含無日期紀錄)。

        只給其中一端時視為單邊開放區間。期間內統計不含無日期的紀錄。
        起訖顛倒時自動對調。
        """
        s, e = _as_date(start), _as_date(end)
        if s is not None and e is not None and s > e:
            s, e = e, s
        self.period_start = s
        self.period_end = e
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
    # 相容舊呼叫端：以「今天所在月份」計算(不受期間影響)
    # ------------------------------------------------------------------ #
    def month_key(self, r: OQCRecord):
        d = helpers.record_date(r)
        return (d.year, d.month) if d is not None else None

    def this_month_records(self) -> int:
        t = self.today
        return sum(1 for r in self.all_records
                   if self.month_key(r) == (t.year, t.month))

    def this_month_export(self) -> int:
        t = self.today
        return sum(1 for r in self.all_records
                   if helpers.clean_text(r.shipment_type) == "出口"
                   and self.month_key(r) == (t.year, t.month))

    def this_month_domestic(self) -> int:
        t = self.today
        return sum(1 for r in self.all_records
                   if helpers.clean_text(r.shipment_type) == "國內"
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
        """期間內「寫法不同、已合併」的客戶組：[(顯示名, [期間內實際寫法…]), …]。"""
        period_variants: dict[str, list[str]] = {}
        period_seen: dict[str, set[str]] = {}
        for r in self.records:
            raw = str(getattr(r, "customer", "") or "").strip()
            if not raw:
                continue
            k = customer_group_key(raw)
            if not k:
                continue
            seen_set = period_seen.setdefault(k, set())
            if raw not in seen_set:
                seen_set.add(raw)
                period_variants.setdefault(k, []).append(raw)
        out = []
        for k, variants in period_variants.items():
            if len(variants) > 1:
                info = self.customer_aliases.get(k)
                display = info["display"] if info else variants[0]
                out.append((display, variants))
        out.sort(key=lambda kv: kv[0])
        return out

    # ------------------------------------------------------------------ #
    # 詳細統計(期間)
    # ------------------------------------------------------------------ #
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
            sh = helpers.clean_text(r.shipment_type)
            if sh == "出口":
                export[name] += 1
            elif sh == "國內":
                domestic[name] += 1
        rows = [(name, cnt, export.get(name, 0), domestic.get(name, 0))
                for name, cnt in _sorted_desc(total)]
        return rows if top is None else rows[:top]

    def company_stats_by_shipment(self) -> list[tuple[str, int, int, int]]:
        """公司別統計(總數／出口／國內)；不截斷。"""
        return self._name_by_shipment(lambda r: helpers.clean_text(r.company))

    def customer_stats_by_shipment(self, top: int | None = 15
                                   ) -> list[tuple[str, int, int, int]]:
        """客戶統計(總數／出口／國內，已名稱歸併)，取前 top 名。"""
        return self._name_by_shipment(self.customer_display, top=top)

    def shipment_stats(self) -> dict[str, int]:
        c = Counter(helpers.clean_text(r.shipment_type) for r in self.records
                    if helpers.clean_text(r.shipment_type))
        return {"出口": c.get("出口", 0), "國內": c.get("國內", 0)}

    def report_stats(self) -> dict[str, int]:
        """報告類型統計：紙本 / 電子 / 紙本＋電子(半形「+」併入全形)。"""
        c = Counter(helpers.clean_text(r.report_type) for r in self.records
                    if helpers.clean_text(r.report_type))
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

    # ------------------------------------------------------------------ #
    # 第 2 天：上一期比較
    # ------------------------------------------------------------------ #
    @staticmethod
    def _totals(records) -> dict[str, int]:
        return {"count": len(records),
                "box": helpers.effective_box_count(records),
                "qty": sum(int(r.quantity or 0) for r in records)}

    def compare_previous(self, prev_start, prev_end) -> dict | None:
        """本期與上一期的件數／箱數／數量比較；上一期為 None(全部期間)回 None。

        回傳 {"count": cmp, "box": cmp, "qty": cmp}，cmp 見 compare_values。
        """
        ps, pe = _as_date(prev_start), _as_date(prev_end)
        if ps is None or pe is None:
            return None
        cur = self._totals(self.records)
        prev = self._totals(self.filter_period(self.all_records, ps, pe))
        return {k: compare_values(cur[k], prev[k]) for k in cur}

    # ------------------------------------------------------------------ #
    # 第 2 天：月趨勢
    # ------------------------------------------------------------------ #
    def trend_months(self) -> tuple[list[tuple[int, int]], bool]:
        """月趨勢要顯示的月份與是否限制在期間內。

        - 期間涵蓋 ≥ 2 個月：期間內每月一列(各月只算期間內的日子)。
        - 期間少於 2 個月：改顯示最近 12 個月(以今天所在月份為最後一月，整月計算)。
        - 全部期間：資料中最早～最晚月份(只看合理日期，年份異常的不延伸範圍)。
        回傳 (月份清單, in_period)。
        """
        start, end = self.period_start, self.period_end
        if start is None and end is None:
            ds = [d for d in (helpers.record_date(r) for r in self.records)
                  if d is not None and helpers.is_plausible_date(d, self.today)]
            if not ds:
                return [], True
            return months_between(min(ds), max(ds)), True
        if start is not None and end is not None:
            months = months_between(start, end)
            if len(months) >= 2:
                return months, True
        t = _as_date(self.today)
        first = shift_months(date(t.year, t.month, 1), -11)
        return months_between(first, t), False

    def month_trend(self) -> list[tuple[str, int, int, int, int, int]]:
        """[(月份 'YYYY/MM', 件數, 出口件數, 國內件數, 箱數, 數量), …]，依月份升冪。"""
        months, in_period = self.trend_months()
        source = self.records if in_period else self.all_records
        buckets: dict[tuple[int, int], list] = {m: [] for m in months}
        for r in source:
            d = helpers.record_date(r)
            if d is None:
                continue
            key = (d.year, d.month)
            if key in buckets:
                buckets[key].append(r)
        rows = []
        for (y, m) in months:
            rs = buckets[(y, m)]
            rows.append((f"{y}/{m:02d}", len(rs),
                         sum(1 for r in rs if helpers.clean_text(r.shipment_type) == "出口"),
                         sum(1 for r in rs if helpers.clean_text(r.shipment_type) == "國內"),
                         helpers.effective_box_count(rs),
                         sum(int(r.quantity or 0) for r in rs)))
        return rows

    # ------------------------------------------------------------------ #
    # 第 2 天：客戶 / 公司彙總(件數、出口、國內、箱數、數量)
    # ------------------------------------------------------------------ #
    def _name_summary(self, key_func, top: int | None = None
                      ) -> list[tuple[str, int, int, int, int, int]]:
        """[(名稱, 件數, 出口, 國內, 箱數, 數量), …]；依件數降冪、同件數名稱升冪。

        箱數沿用 helpers.effective_box_count(同組內併箱去重)。名稱空白不列入。
        """
        groups: dict[str, list] = {}
        for r in self.records:
            name = key_func(r)
            if name:
                groups.setdefault(name, []).append(r)
        rows = [(name, len(rs),
                 sum(1 for r in rs if helpers.clean_text(r.shipment_type) == "出口"),
                 sum(1 for r in rs if helpers.clean_text(r.shipment_type) == "國內"),
                 helpers.effective_box_count(rs),
                 sum(int(r.quantity or 0) for r in rs))
                for name, rs in groups.items()]
        rows.sort(key=lambda x: (-x[1], x[0]))
        return rows if top is None else rows[:top]

    def customer_summary(self, top: int | None = None):
        """客戶彙總(已名稱歸併)；top=None 為全部。"""
        return self._name_summary(self.customer_display, top=top)

    def company_summary(self):
        """公司別彙總(不截斷)。"""
        return self._name_summary(lambda r: helpers.clean_text(r.company))

    # ------------------------------------------------------------------ #
    # 第 2 天：報告類型四項、運送方式
    # ------------------------------------------------------------------ #
    def report_type_counts(self) -> dict[str, int]:
        """紙本／電子／紙本＋電子／未填 件數；半形「紙本+電子」併入全形。

        報告類型空白或非這三種文字的紀錄都算「未填」，四項加總＝期間件數。
        """
        base = self.report_stats()
        base["未填"] = len(self.records) - sum(base.values())
        return base

    def transport_summary(self) -> dict:
        """出口運送方式：{"AIR": {"count","box"}, "BOAT": {...}, "未填": 件數}。

        只看出口紀錄；箱數沿用併箱去重(helpers.effective_box_count)。
        """
        groups = {"AIR": [], "BOAT": []}
        missing = 0
        for r in self.records:
            if helpers.clean_text(r.shipment_type) != "出口":
                continue
            t = str(getattr(r, "transport", "") or "").strip().upper()
            if t in groups:
                groups[t].append(r)
            else:
                missing += 1
        out = {k: {"count": len(v), "box": helpers.effective_box_count(v)}
               for k, v in groups.items()}
        out["未填"] = missing
        return out


def _sorted_desc(counter: Counter):
    return sorted(counter.items(), key=lambda kv: (-kv[1], kv[0]))
