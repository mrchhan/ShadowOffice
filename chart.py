"""A small self-drawn chart (bar / line / pie) of the selected cells, so no extra Qt module is needed."""
from __future__ import annotations

import math

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (QComboBox, QDialog, QDialogButtonBox, QFileDialog, QHBoxLayout, QLabel, QPushButton,
                               QVBoxLayout, QWidget)

PALETTE = ["#2e9bff", "#ff8a1f", "#12b76a", "#7a5af8", "#f04438", "#06aed4", "#eaaa08", "#667085"]


def chart_data(model, r1, c1, r2, c2):
    """First column = labels (if it is text), other columns = series. Returns (labels, [(name, [values])])."""
    sh = model.sheet
    first_is_text = any(isinstance(sh.display_value(r, c1), str) for r in range(r1, r2 + 1))
    header = any(isinstance(sh.display_value(r1, c), str) for c in range(c1 + (1 if first_is_text else 0), c2 + 1))
    start = r1 + (1 if header else 0)
    lab_col = c1 if first_is_text else None
    series_cols = list(range(c1 + (1 if first_is_text else 0), c2 + 1)) or [c1]
    labels = [str(sh.display_value(r, lab_col) or "") if lab_col is not None else str(r - start + 1) for r in range(start, r2 + 1)]
    out = []
    for c in series_cols:
        name = str(sh.display_value(r1, c)) if header else f"Series {c - series_cols[0] + 1}"
        vals = []
        for r in range(start, r2 + 1):
            v = sh.display_value(r, c)
            vals.append(float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0)
        out.append((name, vals))
    return labels, out


def draw_chart(p: QPainter, rect: QRectF, kind: str, labels, series, dark=False) -> None:
    fg = QColor("#e6eaf2" if dark else "#1c2433")
    grid = QColor("#2e3846" if dark else "#d9dee8")
    p.fillRect(rect, QColor("#1b212b" if dark else "#ffffff"))
    left, bottom, top, right = 56, 44, 20, 20
    plot = QRectF(rect.left() + left, rect.top() + top, rect.width() - left - right - (110 if len(series) > 1 or kind == "pie" else 0),
                  rect.height() - top - bottom)
    p.setPen(fg)
    if not series or not labels:
        p.drawText(rect, Qt.AlignCenter, "Nothing to chart")
        return
    if kind == "pie":
        vals = [max(v, 0) for v in series[0][1]]
        tot = sum(vals) or 1
        d = min(plot.width(), plot.height())
        pie = QRectF(plot.center().x() - d / 2, plot.center().y() - d / 2, d, d)
        a = 90 * 16
        for i, v in enumerate(vals):
            span = int(-v / tot * 360 * 16)
            p.setBrush(QColor(PALETTE[i % len(PALETTE)]))
            p.setPen(QPen(QColor("#ffffff" if not dark else "#1b212b"), 2))
            p.drawPie(pie, a, span)
            a += span
        lx = plot.right() + 20
        for i, name in enumerate(labels[:12]):
            p.setBrush(QColor(PALETTE[i % len(PALETTE)]))
            p.setPen(Qt.NoPen)
            p.drawRect(QRectF(lx, plot.top() + i * 20, 12, 12))
            p.setPen(fg)
            p.drawText(QPointF(lx + 18, plot.top() + i * 20 + 11), f"{name} ({vals[i] / tot * 100:.0f}%)")
        return
    allv = [v for _, vs in series for v in vs]
    lo, hi = min(0.0, min(allv)), max(0.0, max(allv))
    if hi == lo:
        hi = lo + 1
    step = 10 ** math.floor(math.log10((hi - lo) / 5))
    for m in (1, 2, 2.5, 5, 10):
        if (hi - lo) / (step * m) <= 6:
            step *= m
            break
    lo, hi = math.floor(lo / step) * step, math.ceil(hi / step) * step

    def y(v):
        return plot.bottom() - (v - lo) / (hi - lo) * plot.height()
    t = lo
    while t <= hi + 1e-9:
        p.setPen(QPen(grid, 1))
        p.drawLine(QPointF(plot.left(), y(t)), QPointF(plot.right(), y(t)))
        p.setPen(fg)
        p.drawText(QRectF(rect.left(), y(t) - 9, left - 6, 18), Qt.AlignRight | Qt.AlignVCenter, f"{t:g}")
        t += step
    n = len(labels)
    slot = plot.width() / n
    ns = len(series)
    for i, lab in enumerate(labels):
        p.setPen(fg)
        p.drawText(QRectF(plot.left() + i * slot, plot.bottom() + 6, slot, 20), Qt.AlignCenter, lab[:12])
    for si, (name, vs) in enumerate(series):
        col = QColor(PALETTE[si % len(PALETTE)])
        if kind == "bar":
            bw = slot * 0.7 / ns
            for i, v in enumerate(vs):
                x = plot.left() + i * slot + slot * 0.15 + si * bw
                p.fillRect(QRectF(x, min(y(v), y(0)), bw * 0.92, abs(y(v) - y(0))), col)
        else:
            pts = [QPointF(plot.left() + (i + 0.5) * slot, y(v)) for i, v in enumerate(vs)]
            p.setPen(QPen(col, 2.5))
            for a, b in zip(pts, pts[1:]):
                p.drawLine(a, b)
            p.setBrush(col)
            for pt in pts:
                p.drawEllipse(pt, 4, 4)
        if ns > 1:
            lx = plot.right() + 16
            p.setBrush(col)
            p.setPen(Qt.NoPen)
            p.drawRect(QRectF(lx, plot.top() + si * 20, 12, 12))
            p.setPen(fg)
            p.drawText(QPointF(lx + 18, plot.top() + si * 20 + 11), name[:14])
    p.setPen(QPen(fg, 1))
    p.drawLine(QPointF(plot.left(), y(0)), QPointF(plot.right(), y(0)))


class ChartCanvas(QWidget):
    def __init__(self, labels, series, dark=False):
        super().__init__()
        self.labels, self.series, self.kind, self.dark = labels, series, "bar", dark
        self.setMinimumSize(560, 340)

    def paintEvent(self, ev):                                           # noqa: N802
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        draw_chart(p, QRectF(self.rect()), self.kind, self.labels, self.series, self.dark)

    def render_pixmap(self, w=1200, h=720) -> QPixmap:
        pm = QPixmap(w, h)
        p = QPainter(pm)
        p.setRenderHint(QPainter.Antialiasing)
        draw_chart(p, QRectF(0, 0, w, h), self.kind, self.labels, self.series, self.dark)
        p.end()
        return pm


class ChartDialog(QDialog):
    def __init__(self, parent, labels, series, dark=False):
        super().__init__(parent)
        self.setWindowTitle("Chart")
        self.canvas = ChartCanvas(labels, series, dark)
        self.kind = QComboBox()
        self.kind.addItems(["Bar", "Line", "Pie"])
        self.kind.currentTextChanged.connect(self._kind)
        save = QPushButton("Save as image…")
        save.clicked.connect(self._save)
        top = QHBoxLayout()
        top.addWidget(QLabel("Type:"))
        top.addWidget(self.kind)
        top.addStretch()
        top.addWidget(save)
        lay = QVBoxLayout(self)
        lay.addLayout(top)
        lay.addWidget(self.canvas, 1)
        bb = QDialogButtonBox(QDialogButtonBox.Close)
        bb.rejected.connect(self.reject)
        bb.button(QDialogButtonBox.Close).clicked.connect(self.accept)
        lay.addWidget(bb)

    def _kind(self, t):
        self.canvas.kind = t.lower()
        self.canvas.update()

    def _save(self):
        path, _ = QFileDialog.getSaveFileName(self, "Save chart", "chart.png", "PNG image (*.png)")
        if path:
            self.canvas.render_pixmap().save(path)
