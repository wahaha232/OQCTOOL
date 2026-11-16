"""
charts
======
統計頁「圖表」分頁用的自繪圖表(v1.11.0)。

為什麼自己用 QPainter 畫，不用 QtCharts / matplotlib：
    - QtCharts 在 PySide6-Addons，matplotlib 更大；打包後 exe 會多出數十 MB。
    - 只需要長條、橫條、圓環三種簡單圖，自繪約數百行，跟著淺色／深色主題換色。

三種元件都只吃「已經算好的數字」(StatsSnapshot)，不自己做統計，
確保圖、表格、匯出 Excel 的數字完全相同。
"""
from __future__ import annotations

import math

from PySide6.QtCore import QPointF, QRectF, QSize, Qt
from PySide6.QtGui import QColor, QFont, QFontMetrics, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import QSizePolicy, QToolTip, QWidget

from src.ui import icons, theme

# 系列顏色：(淺色, 深色)。出口用主色藍、國內用橘，色盲也分得出。
SERIES_COLORS = {
    "export": ("#1F6FB2", "#4C9CDD"),
    "domestic": ("#E08A2E", "#F0A65A"),
    "single": ("#1F6FB2", "#4C9CDD"),
    "paper": ("#1F6FB2", "#4C9CDD"),
    "electronic": ("#2E9E6A", "#4CC08A"),
    "both": ("#8A5CC2", "#A884DA"),
    "air": ("#2E9E6A", "#4CC08A"),
    "boat": ("#1F6FB2", "#4C9CDD"),
    "none": ("#B4BDC7", "#5A6573"),
}


def series_color(key: str) -> QColor:
    light, dark = SERIES_COLORS.get(key, SERIES_COLORS["single"])
    return QColor(dark if icons.is_dark() else light)


def _pal() -> dict:
    return theme.palette(icons.is_dark())


def nice_max(value: float) -> tuple[float, float]:
    """座標軸最大值與刻度間距(1、2、5 × 10^n)，至少 1。"""
    if value <= 0:
        return 1.0, 1.0
    raw = value / 4
    mag = 10 ** math.floor(math.log10(raw))
    for m in (1, 2, 5, 10):
        step = m * mag
        if step >= raw:
            break
    step = max(1.0, step)
    return math.ceil(value / step) * step, step


def fmt_value(value: float, metric: str) -> str:
    """數字標籤：數量用 K／KK(圖上只留 1 位小數，完整數字看滑鼠提示)，其他加千分位。"""
    v = int(round(value))
    if metric == "qty":
        for unit, div in (("KK", 1_000_000), ("K", 1_000)):
            if abs(v) >= div:
                return f"{v / div:.1f}".rstrip("0").rstrip(".") + unit
    return f"{v:,}"


def fmt_full(value: float) -> str:
    """滑鼠提示用的完整數字(千分位)。"""
    return f"{int(round(value)):,}"


class _Chart(QWidget):
    """共用：標題、空資料提示、hover 提示。"""

    def __init__(self, title: str = "", parent=None):
        super().__init__(parent)
        self.title = title
        self.empty_text = "此期間沒有資料"
        self.setMouseTracking(True)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self._hit: list[tuple[QRectF, str]] = []   # 滑鼠提示區塊

    def set_title(self, title: str) -> None:
        self.title = title
        self.update()

    def sizeHint(self) -> QSize:                      # noqa: N802
        return QSize(420, 260)

    def _begin(self) -> tuple[QPainter, QRectF]:
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        pal = _pal()
        rect = QRectF(self.rect()).adjusted(1, 1, -1, -1)
        p.setPen(QPen(QColor(pal["border"]), 1))
        p.setBrush(QColor(pal["card"]))
        p.drawRoundedRect(rect, 10, 10)
        f = QFont(self.font())
        f.setBold(True)
        p.setFont(f)
        p.setPen(QColor(pal["text"]))
        p.drawText(rect.adjusted(14, 10, -14, 0), Qt.AlignLeft | Qt.AlignTop, self.title)
        p.setFont(self.font())
        self._hit = []
        return p, rect.adjusted(14, 38, -14, -12)

    def _empty(self, p: QPainter, area: QRectF) -> None:
        p.setPen(QColor(_pal()["secondary"]))
        p.drawText(area, Qt.AlignCenter, self.empty_text)

    def mouseMoveEvent(self, event):                  # noqa: N802
        pos = event.position()
        for rect, tip in self._hit:
            if rect.contains(pos):
                QToolTip.showText(event.globalPosition().toPoint(), tip, self)
                return
        QToolTip.hideText()

    def _legend(self, p: QPainter, area: QRectF, items) -> float:
        """在 area 上方畫圖例，回傳佔用高度。items：[(名稱, QColor)]。"""
        if len(items) < 2:
            return 0.0
        fm = QFontMetrics(self.font())
        x = area.right()
        for name, color in reversed(items):
            w = fm.horizontalAdvance(name)
            x -= w
            p.setPen(QColor(_pal()["secondary"]))
            p.drawText(QRectF(x, area.top(), w + 2, fm.height()), Qt.AlignLeft, name)
            x -= 16
            p.setPen(Qt.NoPen)
            p.setBrush(color)
            p.drawRoundedRect(QRectF(x, area.top() + fm.height() / 2 - 5, 10, 10), 2, 2)
            x -= 14
        return fm.height() + 8


class StackedBarChart(_Chart):
    """直條圖(可堆疊)：月趨勢、公司別。

    set_data(categories, series, metric)
        categories：X 軸文字
        series：[(名稱, 顏色鍵, [數值…])]；兩組以上時堆疊並顯示圖例
    """

    def __init__(self, title: str = "", parent=None):
        super().__init__(title, parent)
        self.categories: list[str] = []
        self.series: list[tuple[str, str, list[float]]] = []
        self._metric = "count"
        self.setMinimumHeight(240)

    def set_data(self, categories, series, metric: str = "count") -> None:
        self.categories = list(categories)
        self.series = [(n, k, list(v)) for n, k, v in series]
        self._metric = metric
        self.update()

    def totals(self) -> list[float]:
        return [sum(s[2][i] for s in self.series) for i in range(len(self.categories))]

    def paintEvent(self, _event):                     # noqa: N802
        p, area = self._begin()
        pal = _pal()
        totals = self.totals()
        if not self.categories or not any(totals):
            self._empty(p, area)
            p.end()
            return
        area.setTop(area.top() + self._legend(
            p, area, [(n, series_color(k)) for n, k, _v in self.series]))
        fm = QFontMetrics(self.font())
        top, step = nice_max(max(totals))
        label_w = max(fm.horizontalAdvance(fmt_value(top, self._metric)), 24) + 8
        plot = QRectF(area.left() + label_w, area.top() + fm.height(),
                      area.width() - label_w, area.height() - fm.height() * 2 - 6)
        # 格線與 Y 軸刻度
        n_ticks = int(round(top / step))
        for i in range(n_ticks + 1):
            y = plot.bottom() - plot.height() * i / max(n_ticks, 1)
            p.setPen(QPen(QColor(pal["grid"]), 1))
            p.drawLine(QPointF(plot.left(), y), QPointF(plot.right(), y))
            p.setPen(QColor(pal["secondary"]))
            p.drawText(QRectF(area.left(), y - fm.height() / 2, label_w - 6, fm.height()),
                       Qt.AlignRight | Qt.AlignVCenter, fmt_value(step * i, self._metric))
        n = len(self.categories)
        slot = plot.width() / n
        bar_w = max(6.0, min(46.0, slot * 0.6))
        every = max(1, math.ceil(fm.horizontalAdvance("2026/12") * 1.2 / slot))
        for i, cat in enumerate(self.categories):
            cx = plot.left() + slot * (i + 0.5)
            y = plot.bottom()
            parts = []
            for name, key, vals in self.series:
                v = vals[i]
                parts.append(f"{name}：{fmt_full(v)}")
                if v <= 0:
                    continue
                h = plot.height() * v / top
                p.setPen(Qt.NoPen)
                p.setBrush(series_color(key))
                p.drawRect(QRectF(cx - bar_w / 2, y - h, bar_w, h))
                y -= h
            total = totals[i]
            if total and slot >= fm.horizontalAdvance(fmt_value(total, self._metric)) * 0.9:
                p.setPen(QColor(pal["text"]))
                p.drawText(QRectF(cx - slot / 2, y - fm.height() - 2, slot, fm.height()),
                           Qt.AlignCenter, fmt_value(total, self._metric))
            if i % every == 0:
                p.setPen(QColor(pal["secondary"]))
                p.drawText(QRectF(cx - slot * every / 2, plot.bottom() + 4,
                                  slot * every, fm.height()),
                           Qt.AlignHCenter | Qt.AlignTop, cat)
            tip = f"{cat}\n合計：{fmt_full(total)}"
            if len(self.series) > 1:
                tip += "\n" + "\n".join(parts)
            self._hit.append((QRectF(cx - slot / 2, plot.top(), slot, plot.height()), tip))
        p.end()


class HBarChart(_Chart):
    """橫條圖(可堆疊)：客戶前 N 名。名稱太長自動省略，滑鼠移上去看全名。"""

    def __init__(self, title: str = "", parent=None):
        super().__init__(title, parent)
        self.labels: list[str] = []
        self.series: list[tuple[str, str, list[float]]] = []
        self._metric = "count"
        self.setMinimumHeight(300)

    def set_data(self, labels, series, metric: str = "count") -> None:
        self.labels = list(labels)
        self.series = [(n, k, list(v)) for n, k, v in series]
        self._metric = metric
        self.update()

    def paintEvent(self, _event):                     # noqa: N802
        p, area = self._begin()
        pal = _pal()
        totals = [sum(s[2][i] for s in self.series) for i in range(len(self.labels))]
        if not self.labels or not any(totals):
            self._empty(p, area)
            p.end()
            return
        area.setTop(area.top() + self._legend(
            p, area, [(n, series_color(k)) for n, k, _v in self.series]))
        fm = QFontMetrics(self.font())
        name_w = min(area.width() * 0.32, max(fm.horizontalAdvance(t) for t in self.labels) + 10)
        value_w = fm.horizontalAdvance(fmt_value(max(totals), self._metric)) + 10
        plot = QRectF(area.left() + name_w, area.top(),
                      area.width() - name_w - value_w, area.height())
        top = max(totals)
        row_h = plot.height() / len(self.labels)
        bar_h = max(6.0, min(22.0, row_h * 0.62))
        for i, label in enumerate(self.labels):
            cy = plot.top() + row_h * (i + 0.5)
            p.setPen(QColor(pal["text"]))
            shown = fm.elidedText(label, Qt.ElideRight, int(name_w - 10))
            p.drawText(QRectF(area.left(), cy - fm.height() / 2, name_w - 10, fm.height()),
                       Qt.AlignRight | Qt.AlignVCenter, shown)
            x = plot.left()
            parts = []
            for name, key, vals in self.series:
                v = vals[i]
                parts.append(f"{name}：{fmt_full(v)}")
                if v <= 0:
                    continue
                w = plot.width() * v / top
                p.setPen(Qt.NoPen)
                p.setBrush(series_color(key))
                p.drawRect(QRectF(x, cy - bar_h / 2, w, bar_h))
                x += w
            p.setPen(QColor(pal["secondary"]))
            p.drawText(QRectF(x + 6, cy - fm.height() / 2, value_w, fm.height()),
                       Qt.AlignLeft | Qt.AlignVCenter, fmt_value(totals[i], self._metric))
            tip = f"{label}\n合計：{fmt_full(totals[i])}"
            if len(self.series) > 1:
                tip += "\n" + "\n".join(parts)
            self._hit.append((QRectF(area.left(), cy - row_h / 2, area.width(), row_h), tip))
        p.end()


class DonutChart(_Chart):
    """圓環圖：比例(出口／國內、報告類型、運送方式)。中央顯示合計。"""

    def __init__(self, title: str = "", parent=None):
        super().__init__(title, parent)
        self.items: list[tuple[str, float, str]] = []
        self.center_caption = "件"
        self.setMinimumHeight(220)

    def set_data(self, items, center_caption: str = "件") -> None:
        """items：[(名稱, 數值, 顏色鍵)]；0 的項目不畫但保留在圖例。"""
        self.items = [(n, float(v), k) for n, v, k in items]
        self.center_caption = center_caption
        self.update()

    def sizeHint(self) -> QSize:                      # noqa: N802
        return QSize(300, 230)

    def paintEvent(self, _event):                     # noqa: N802
        p, area = self._begin()
        pal = _pal()
        total = sum(v for _n, v, _k in self.items)
        if total <= 0:
            self._empty(p, area)
            p.end()
            return
        fm = QFontMetrics(self.font())
        legend_w = max(fm.horizontalAdvance(f"{n}  {int(v):,}（100%）")
                       for n, v, _k in self.items) + 18
        size = max(60.0, min(area.height(), area.width() - legend_w - 10))
        ring = QRectF(area.left(), area.top() + (area.height() - size) / 2, size, size)
        thick = size * 0.22
        start = 90.0
        for name, v, key in self.items:
            if v <= 0:
                continue
            span = 360.0 * v / total
            path = QPainterPath()
            path.arcMoveTo(ring, start)
            path.arcTo(ring, start, -span)
            inner = ring.adjusted(thick, thick, -thick, -thick)
            path.arcTo(inner, start - span, span)
            path.closeSubpath()
            p.setPen(QPen(QColor(pal["card"]), 1.5))
            p.setBrush(series_color(key))
            p.drawPath(path)
            start -= span
        # 中央合計
        f = QFont(self.font())
        f.setBold(True)
        f.setPointSizeF(max(9.0, self.font().pointSizeF() * 1.4))
        p.setFont(f)
        p.setPen(QColor(pal["text"]))
        inner = ring.adjusted(thick, thick, -thick, -thick)
        p.drawText(inner.adjusted(0, -fm.height() * 0.4, 0, 0), Qt.AlignCenter,
                   f"{int(total):,}")
        p.setFont(self.font())
        p.setPen(QColor(pal["secondary"]))
        p.drawText(inner.adjusted(0, fm.height() * 1.3, 0, 0), Qt.AlignCenter,
                   self.center_caption)
        # 圖例(含件數與百分比)
        x = ring.right() + 16
        line_h = fm.height() + 8
        y = area.top() + (area.height() - line_h * len(self.items)) / 2
        for name, v, key in self.items:
            pct = v * 100 / total
            p.setPen(Qt.NoPen)
            p.setBrush(series_color(key))
            p.drawRoundedRect(QRectF(x, y + line_h / 2 - 5, 10, 10), 2, 2)
            p.setPen(QColor(pal["text"]))
            text = f"{name}  {int(v):,}（{pct:.0f}%）"
            p.drawText(QRectF(x + 16, y, area.right() - x - 16, line_h),
                       Qt.AlignLeft | Qt.AlignVCenter, text)
            self._hit.append((QRectF(x, y, area.right() - x, line_h),
                              f"{name}：{int(v):,}（{pct:.1f}%）"))
            y += line_h
        p.end()
