"""
StatisticsService
=================
統計分析(提示詞 §31-§34)，皆由「已讀取的 Excel 紀錄」即時計算。
為避免每次都要重算全部，計數基於 read_all() 回傳之 OQCRecord list。

計算內容：
  - 今日紀錄 / 本月紀錄 / 本月出口 / 本月國內
  - 公司別統計 / 客戶統計 / 出口與國內 / 報告類型統計
統計定義：
  - 「今日/本月」以 record.date 為準(記憶體內已向前沿用空白日期)。
    - 當「本月」空白日沿用到期跨月仍以前一有效月份為主，reader 已處理。
"""
from __future__ import annotations

from collections import Counter
from datetime import date
from typing import Iterable

from src.models.oqc_record import OQCRecord
from src.utils import helpers


class StatisticsService:
    def __init__(self, records: Iterable[OQCRecord], today: date | None = None):
        self.records = list(records)
        self.today = today or date.today()

    # ------------------------------------------------------------------ #
    # 卡片
    # ------------------------------------------------------------------ #
    def today_records(self) -> int:
        td = self.today
        return sum(1 for r in self.records
                   if r.date is not None and r.date.date() == td)

    def month_key(self, r: OQCRecord):
        return (r.date.year, r.date.month) if r.date is not None else None

    def this_month_records(self) -> int:
        t = self.today
        return sum(1 for r in self.records if self.month_key(r) == (t.year, t.month))

    def this_month_export(self) -> int:
        t = self.today
        return sum(1 for r in self.records
                   if r.shipment_type == "出口"
                   and self.month_key(r) == (t.year, t.month))

    def this_month_domestic(self) -> int:
        t = self.today
        return sum(1 for r in self.records
                   if r.shipment_type == "國內"
                   and self.month_key(r) == (t.year, t.month))

    # ------------------------------------------------------------------ #
    # 詳細統計
    # ------------------------------------------------------------------ #
    def company_stats(self) -> list[tuple[str, int]]:
        """公司別統計，例 [(力禾,85),(力垣,42)…]，依筆數降冪。"""
        c = Counter(r.company for r in self.records if r.company)
        return _sorted_desc(c)

    def customer_stats(self, top: int = 15) -> list[tuple[str, int]]:
        c = Counter(r.customer for r in self.records if r.customer)
        items = _sorted_desc(c)
        return items[:top]

    # ------------------------------------------------------------------ #
    # 公司 / 客戶 × 出貨別筆數(2026/10 新增)
    #   「總數」＝登打筆數；「出口/國內」＝該名稱下 shipment_type 為
    #   『出口』/『國內』的筆數。shipment_type 空白者只計入總數。
    #   因此：總數 = 出口 + 國內 + 未標示。
    #   注意：這裡是**筆數**語意，不是箱數(箱數見 box_count_by_shipment)。
    # ------------------------------------------------------------------ #
    def _name_by_shipment(self, key_func, top: int | None = None
                          ) -> list[tuple[str, int, int, int]]:
        """依名稱彙總 (總數, 出口, 國內)。

        回傳 [(名稱, 總數, 出口, 國內), …]，排序：總數降冪、同總數名稱升冪
        （與 _sorted_desc 同一套規則）。名稱空白者不列入(與既有統計一致)。
        top 不為 None 時只取前 N 名(客戶統計用)。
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
        """公司別統計(總數／出口／國內)；不截斷，維持完整列表語意。"""
        return self._name_by_shipment(lambda r: r.company)

    def customer_stats_by_shipment(self, top: int = 15
                                   ) -> list[tuple[str, int, int, int]]:
        """客戶統計(總數／出口／國內)，取前 top 名(統計頁用 12)。"""
        return self._name_by_shipment(lambda r: r.customer, top=top)

    def shipment_stats(self) -> dict[str, int]:
        c = Counter(r.shipment_type for r in self.records if r.shipment_type)
        return {"出口": c.get("出口", 0), "國內": c.get("國內", 0)}

    def report_stats(self) -> dict[str, int]:
        """報告類型統計：紙本 / 電子 / 紙本+電子(依 model 文字)。"""
        c = Counter(r.report_type for r in self.records if r.report_type)
        return {
            "紙本": c.get("紙本", 0),
            "電子": c.get("電子", 0),
            "紙本＋電子": c.get("紙本＋電子", 0) + c.get("紙本+電子", 0),
        }

    # ------------------------------------------------------------------ #
    # 數量 / 箱數(新增 2026/09；由 OQCRecord.quantity / box_count 加總)
    # ------------------------------------------------------------------ #
    def total_quantity(self, month_year=None) -> int:
        """數量合計；給 (year, month) 時只算該月。"""
        return sum(int(r.quantity or 0) for r in self.records
                   if month_year is None or self.month_key(r) == month_year)

    def total_box_count(self, month_year=None) -> int:
        """箱數合計(併箱去重)；給 (year, month) 時只算該月。

        併箱(2026/10)：同 (客戶名稱, 併箱代號) 的列只計 1 箱(見 helpers)。
        """
        return helpers.effective_box_count(self._month_filtered(month_year))

    def this_month_quantity(self) -> int:
        t = self.today
        return self.total_quantity((t.year, t.month))

    def this_month_box_count(self) -> int:
        t = self.today
        return self.total_box_count((t.year, t.month))

    # ------------------------------------------------------------------ #
    # 出貨別 × 數量(2026/10 新增)
    # ------------------------------------------------------------------ #
    def quantity_by_shipment(self) -> dict[str, int]:
        """依「出口／國內」加總數量(與 box_count_by_shipment 對稱)。"""
        out = {"出口": 0, "國內": 0}
        for r in self.records:
            if r.shipment_type in out:
                out[r.shipment_type] += int(r.quantity or 0)
        return out

    # ------------------------------------------------------------------ #
    # 本月 × 出貨別 × 箱數/數量(2026/10 新增)
    # ------------------------------------------------------------------ #
    def _month_filtered(self, month_year):
        """回傳僅含指定 (year, month) 的 records；None 代表不篩選。

        抽出這個私有輔助是為了讓「全部」與「本月」共用同一段加總邏輯，
        避免兩邊各寫一份 for 迴圈而日後改一邊忘一邊。
        """
        if month_year is None:
            return self.records
        return [r for r in self.records if self.month_key(r) == month_year]

    def box_count_by_shipment(self, month_year=None) -> dict[str, int]:
        """依「出口／國內」加總箱數；給 (year, month) 時只算該月。

        為什麼需要獨立一支：
        「出口件數(全部)」卡片統計的是**筆數**(幾件)，但 OQC 現場更常要看
        「這個月出口總共出了幾箱」。兩者語意不同、數字也幾乎不會相同
        (1 筆紀錄可能等於 5 箱)，故不可共用同一個計數來源。

        回傳 {"出口": 0, "國內": 0}；箱數為 0(未填)的紀錄不影響加總。
        併箱(2026/10)：同 (客戶名稱, 併箱代號) 只計 1 箱。
        """
        return helpers.effective_box_count_by_shipment(
            self._month_filtered(month_year))

    def this_month_box_export(self) -> int:
        """本月出口箱數(供「本月出口箱數」卡片使用)。"""
        t = self.today
        return self.box_count_by_shipment((t.year, t.month))["出口"]

    def this_month_box_domestic(self) -> int:
        """本月國內箱數(供「本月國內箱數」卡片使用)。"""
        t = self.today
        return self.box_count_by_shipment((t.year, t.month))["國內"]

    # ------------------------------------------------------------------ #
    # 出口運送方式(2026/10 新增)：AIR / BOAT 件數
    # ------------------------------------------------------------------ #
    def transport_counts(self, month_year=None) -> dict:
        """依「運送方式」統計**出口件數(筆數)**；回傳 {"AIR":0,"BOAT":0}。

        僅計 shipment_type == '出口' 且 transport 為 AIR/BOAT 的紀錄。
        """
        out = {"AIR": 0, "BOAT": 0}
        for r in self._month_filtered(month_year):
            if r.shipment_type != "出口":
                continue
            t = str(getattr(r, "transport", "") or "").strip().upper()
            if t in out:
                out[t] += 1
        return out

    def this_month_transport(self) -> dict:
        """本月出口運送方式件數。"""
        t = self.today
        return self.transport_counts((t.year, t.month))


def _sorted_desc(counter: Counter):
    return sorted(counter.items(), key=lambda kv: (-kv[1], kv[0]))
