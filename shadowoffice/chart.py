"""Charts: a ChartSpec (what to plot and how it looks) stored with the sheet, drawn with QPainter (so no extra Qt module is
needed), shown live on the sheet in a movable / resizable frame, rendered to pictures for documents, and saved to .xlsx."""
from __future__ import annotations

import math
from dataclasses import dataclass, replace

from PySide6.QtCore import QPointF, QRect, QRectF, Qt, Signal
from PySide6.QtGui import QColor, QFont, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog, QDialogButtonBox, QFileDialog, QFormLayout, QHBoxLayout,
                               QLabel, QLineEdit, QMenu, QPushButton, QVBoxLayout, QWidget)

from .formula import cell_name, parse_ref

KINDS = {"Bar": "bar", "Stacked bar": "stacked", "Line": "line", "Area": "area", "Pie": "pie", "Doughnut": "doughnut",
         "Scatter (X-Y)": "scatter"}
PALETTES = {
    "Shadow": ["#2e9bff", "#ff8a1f", "#12b76a", "#7a5af8", "#f04438", "#06aed4", "#eaaa08", "#667085"],
    "Pastel": ["#8ecae6", "#ffb703", "#b5e48c", "#cdb4db", "#ffafcc", "#a0c4ff", "#fdffb6", "#bdb2ff"],
    "Cool": ["#0b3c5d", "#328cc1", "#1d2731", "#d9b310", "#8ab6d6", "#4f6d7a", "#c0d6df", "#dbe9ee"],
    "Warm": ["#d62828", "#f77f00", "#fcbf49", "#eae2b7", "#003049", "#a44a3f", "#6a994e", "#bc4749"],
    "Mono blue": ["#08306b", "#2171b5", "#6baed6", "#9ecae1", "#c6dbef", "#4292c6", "#084594", "#deebf7"],
}
DEFAULT_W, DEFAULT_H = 480, 300


@dataclass(frozen=True)
class ChartSpec:
    kind: str = "bar"
    sheet: str = "Sheet1"                  # sheet holding the data
    r1: int = 0
    c1: int = 0
    r2: int = 0
    c2: int = 0
    title: str = ""
    x_title: str = ""
    y_title: str = ""
    palette: str = "Shadow"
    labels: str = "auto"                   # first column holds category labels: auto / yes / no
    header: str = "auto"                   # first row holds series names: auto / yes / no
    x: int = 40                            # position on the sheet that shows it (pixels from the top-left of the grid)
    y: int = 40
    w: int = DEFAULT_W
    h: int = DEFAULT_H
    data_labels: bool = False              # print the value on every bar / point
    trend: bool = False                    # dashed linear trendline per series
    combo: bool = False                    # bar charts: the last series is drawn as a line
    secondary: bool = False                # ... on its own axis at the right

    def range_text(self, with_sheet: bool = True) -> str:
        rng = f"{cell_name(self.r1, self.c1)}:{cell_name(self.r2, self.c2)}"
        if not with_sheet:
            return rng
        q = f"'{self.sheet}'" if any(ch in self.sheet for ch in " -+()&,;") else self.sheet
        return f"{q}!{rng}"


def parse_range_text(text: str, default_sheet: str) -> tuple[str, int, int, int, int] | None:
    text = text.strip()
    sheet = default_sheet
    if "!" in text:
        sheet, _, text = text.rpartition("!")
        sheet = sheet.strip("'")
    a, _, b = text.partition(":")
    try:
        r1, c1 = parse_ref(a)
        r2, c2 = parse_ref(b or a)
    except Exception:
        return None
    return sheet, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


# ---------------------------------------------------------------------------------------------------- data
def _is_num(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def layout(model, spec: ChartSpec) -> dict:
    """Where the labels, series names and numbers of a chart are inside its range."""
    sh = model.sheet
    r1, c1, r2, c2 = spec.r1, spec.c1, spec.r2, spec.c2
    disp = lambda r, c: sh.display_value(r, c)                          # noqa: E731
    scatter = spec.kind == "scatter"
    if spec.labels == "yes" or scatter:
        lab = True
    elif spec.labels == "no":
        lab = False
    else:
        lab = any(isinstance(disp(r, c1), str) and disp(r, c1) != "" for r in range(r1 + 1, r2 + 1)) if r2 > r1 else \
            isinstance(disp(r1, c1), str)
    first_series = c1 + (1 if lab else 0)
    if spec.header == "yes":
        head = True
    elif spec.header == "no":
        head = False
    else:
        head = any(isinstance(disp(r1, c), str) and disp(r1, c) != "" for c in range(first_series, c2 + 1))
        if not head and lab and c2 == c1:
            head = False
    start = r1 + (1 if head else 0)
    cols = list(range(first_series, c2 + 1)) or [c1]
    return {"lab": lab, "head": head, "start": start, "cols": cols, "lab_col": c1 if lab else None}


def chart_values(model, spec: ChartSpec):
    """-> (labels, series) where series is [(name, [values])] or, for scatter, [(name, [(x, y), ...])]."""
    if model is None:
        return [], []
    lay = layout(model, spec)
    sh = model.sheet
    start, r2 = lay["start"], spec.r2
    if start > r2:
        return [], []
    labels = [str(sh.display_value(r, lay["lab_col"]) if sh.display_value(r, lay["lab_col"]) is not None else "")
              if lay["lab_col"] is not None else str(r - start + 1) for r in range(start, r2 + 1)]
    out = []
    for c in lay["cols"]:
        name = str(sh.display_value(spec.r1, c)) if lay["head"] else f"Series {c - lay['cols'][0] + 1}"
        if spec.kind == "scatter":
            pts = []
            for r in range(start, r2 + 1):
                x, y = sh.display_value(r, lay["lab_col"] if lay["lab_col"] is not None else spec.c1), sh.display_value(r, c)
                if _is_num(x) and _is_num(y):
                    pts.append((float(x), float(y)))
            out.append((name, pts))
        else:
            vals = []
            for r in range(start, r2 + 1):
                v = sh.display_value(r, c)
                vals.append(float(v) if _is_num(v) else 0.0)
            out.append((name, vals))
    return labels, out


def chart_data(model, r1, c1, r2, c2):
    """Backwards-compatible helper: labels and series of a plain bar chart over a range."""
    return chart_values(model, ChartSpec(sheet=model.name, r1=r1, c1=c1, r2=r2, c2=c2))


# ---------------------------------------------------------------------------------------------------- drawing
def _nice_axis(lo: float, hi: float):
    if hi == lo:
        hi = lo + 1
    step = 10 ** math.floor(math.log10((hi - lo) / 5))
    for m in (1, 2, 2.5, 5, 10):
        if (hi - lo) / (step * m) <= 6:
            step *= m
            break
    return math.floor(lo / step) * step, math.ceil(hi / step) * step, step


def draw_chart(p: QPainter, rect: QRectF, spec: ChartSpec, labels, series, dark: bool = False) -> None:
    pal = PALETTES.get(spec.palette, PALETTES["Shadow"])
    fg = QColor("#e6eaf2" if dark else "#1c2433")
    grid = QColor("#2e3846" if dark else "#d9dee8")
    bg = QColor("#1b212b" if dark else "#ffffff")
    p.save()
    p.setRenderHint(QPainter.Antialiasing)
    p.fillRect(rect, bg)
    kind = spec.kind
    top = 14.0
    if spec.title:
        f = QFont()
        f.setPointSizeF(11.5)
        f.setBold(True)
        p.setFont(f)
        p.setPen(fg)
        p.drawText(QRectF(rect.left(), rect.top() + 6, rect.width(), 24), Qt.AlignCenter, spec.title)
        top = 36.0
    base = QFont()
    base.setPointSizeF(8.5)
    p.setFont(base)
    legend = (len(series) > 1 and kind not in ("pie", "doughnut")) or kind in ("pie", "doughnut")
    left = 52.0 + (18 if spec.y_title else 0)
    bottom = 30.0 + (18 if spec.x_title else 0)
    plot = QRectF(rect.left() + left, rect.top() + top, rect.width() - left - 16 - (120 if legend else 0) - (40 if (spec.combo and spec.secondary and kind in ('bar', 'stacked')) else 0),
                  rect.height() - top - bottom)
    p.setPen(fg)
    empty = not series or (kind != "scatter" and not labels) or plot.width() < 40 or plot.height() < 40
    if empty:
        p.drawText(rect, Qt.AlignCenter, "Nothing to chart" if plot.width() >= 40 else "")
        p.restore()
        return

    leg_off = 40 if (spec.combo and spec.secondary and kind in ('bar', 'stacked')) else 0

    def legend_item(i, name):
        lx, ly = plot.right() + 14 + leg_off, plot.top() + i * 19
        p.setBrush(QColor(pal[i % len(pal)]))
        p.setPen(Qt.NoPen)
        p.drawRect(QRectF(lx, ly, 11, 11))
        p.setPen(fg)
        p.drawText(QPointF(lx + 16, ly + 10), name[:16])

    if kind in ("pie", "doughnut"):
        vals = [max(v, 0.0) for v in series[0][1]]
        tot = sum(vals) or 1.0
        d = min(plot.width(), plot.height())
        pie = QRectF(plot.center().x() - d / 2, plot.center().y() - d / 2, d, d)
        a = 90 * 16
        for i, v in enumerate(vals):
            span = int(-v / tot * 360 * 16)
            p.setBrush(QColor(pal[i % len(pal)]))
            p.setPen(QPen(bg, 2))
            p.drawPie(pie, a, span)
            a += span
        if kind == "doughnut":
            hole = d * 0.52
            p.setBrush(bg)
            p.setPen(Qt.NoPen)
            p.drawEllipse(pie.center(), hole / 2, hole / 2)
        for i, name in enumerate(labels[:12]):
            lx, ly = plot.right() + 14, plot.top() + i * 19
            p.setBrush(QColor(pal[i % len(pal)]))
            p.setPen(Qt.NoPen)
            p.drawRect(QRectF(lx, ly, 11, 11))
            p.setPen(fg)
            p.drawText(QPointF(lx + 16, ly + 10), f"{name[:11]} ({vals[i] / tot * 100:.0f}%)")
        p.restore()
        return

    if kind == "scatter":
        xs = [x for _, pts in series for x, _ in pts]
        ys = [y for _, pts in series for _, y in pts]
        if not xs:
            p.drawText(rect, Qt.AlignCenter, "Scatter needs numbers in the first column (X) and next columns (Y)")
            p.restore()
            return
        xlo, xhi, xstep = _nice_axis(min(xs), max(xs))
        ylo, yhi, ystep = _nice_axis(min(0.0, min(ys)), max(0.0, max(ys)))
        px = lambda v: plot.left() + (v - xlo) / (xhi - xlo) * plot.width()      # noqa: E731
        py = lambda v: plot.bottom() - (v - ylo) / (yhi - ylo) * plot.height()    # noqa: E731
        t = ylo
        while t <= yhi + 1e-9:
            p.setPen(QPen(grid, 1))
            p.drawLine(QPointF(plot.left(), py(t)), QPointF(plot.right(), py(t)))
            p.setPen(fg)
            p.drawText(QRectF(rect.left(), py(t) - 9, left - 6, 18), Qt.AlignRight | Qt.AlignVCenter, f"{t:g}")
            t += ystep
        t = xlo
        while t <= xhi + 1e-9:
            p.setPen(QPen(grid, 1))
            p.drawLine(QPointF(px(t), plot.top()), QPointF(px(t), plot.bottom()))
            p.setPen(fg)
            p.drawText(QRectF(px(t) - 30, plot.bottom() + 4, 60, 18), Qt.AlignCenter, f"{t:g}")
            t += xstep
        for si, (name, pts) in enumerate(series):
            p.setBrush(QColor(pal[si % len(pal)]))
            p.setPen(QPen(bg, 1))
            for x, y in pts:
                p.drawEllipse(QPointF(px(x), py(y)), 5, 5)
                if spec.data_labels:
                    p.setPen(fg)
                    p.drawText(QPointF(px(x) + 7, py(y) - 5), f"{y:g}")
                    p.setPen(QPen(bg, 1))
            if spec.trend and len(pts) >= 2:
                mx, my = sum(q[0] for q in pts) / len(pts), sum(q[1] for q in pts) / len(pts)
                den = sum((q[0] - mx) ** 2 for q in pts)
                if den:
                    sl = sum((q[0] - mx) * (q[1] - my) for q in pts) / den
                    ic = my - sl * mx
                    xa, xb = min(q[0] for q in pts), max(q[0] for q in pts)
                    p.setPen(QPen(QColor(pal[si % len(pal)]).darker(130), 1.6, Qt.DashLine))
                    p.drawLine(QPointF(px(xa), py(ic + sl * xa)), QPointF(px(xb), py(ic + sl * xb)))
            if len(series) > 1:
                legend_item(si, name)
    else:
        stacked = kind == "stacked"
        n = len(labels)
        ns = len(series)
        line_last = spec.combo and kind in ("bar", "stacked") and ns >= 2
        sec = line_last and spec.secondary
        bars = [i for i in range(ns) if not (line_last and i == ns - 1)]
        if stacked:
            sums = [sum(max(series[i][1][k], 0) for i in bars if k < len(series[i][1])) for k in range(n)]
            negs = [sum(min(series[i][1][k], 0) for i in bars if k < len(series[i][1])) for k in range(n)]
            allv = sums + negs
        else:
            allv = [v for i in (bars if sec or line_last else range(ns)) for v in series[i][1]]
            if line_last and not sec:
                allv += series[-1][1]
        lo, hi = min(0.0, min(allv)), max(0.0, max(allv))
        lo, hi, step = _nice_axis(lo, hi)
        y = lambda v: plot.bottom() - (v - lo) / (hi - lo) * plot.height()        # noqa: E731
        y2 = y
        if sec:
            lo2, hi2, step2 = _nice_axis(min(0.0, min(series[-1][1])), max(0.0, max(series[-1][1])))
            y2 = lambda v: plot.bottom() - (v - lo2) / (hi2 - lo2) * plot.height()     # noqa: E731
            t = lo2
            p.setPen(fg)
            while t <= hi2 + 1e-9:
                p.drawText(QRectF(plot.right() + 4, y2(t) - 9, 40, 18), Qt.AlignLeft | Qt.AlignVCenter, f"{t:g}")
                t += step2
        t = lo
        while t <= hi + 1e-9:
            p.setPen(QPen(grid, 1))
            p.drawLine(QPointF(plot.left(), y(t)), QPointF(plot.right(), y(t)))
            p.setPen(fg)
            p.drawText(QRectF(rect.left(), y(t) - 9, left - 6, 18), Qt.AlignRight | Qt.AlignVCenter, f"{t:g}")
            t += step
        slot = plot.width() / n
        every = max(1, int(math.ceil(n / max(1, plot.width() / 56))))
        for i, lab in enumerate(labels):
            if i % every == 0:
                p.setPen(fg)
                p.drawText(QRectF(plot.left() + i * slot - 8, plot.bottom() + 5, slot + 16, 18), Qt.AlignCenter, lab[:12])
        acc = [0.0] * n
        nb = max(len(bars), 1)

        def put_label(px_, py_, v):
            p.setPen(fg)
            p.drawText(QRectF(px_ - 30, py_ - 17, 60, 14), Qt.AlignCenter, f"{v:g}")

        for si, (name, vs) in enumerate(series):
            col = QColor(pal[si % len(pal)])
            as_line = kind in ("line", "area") or (line_last and si == ns - 1)
            fy = y2 if (sec and si == ns - 1) else y
            if not as_line:
                bi = bars.index(si)
                for i, v in enumerate(vs):
                    if stacked:
                        y0, y1 = acc[i], acc[i] + v
                        acc[i] = y1
                        p.fillRect(QRectF(plot.left() + i * slot + slot * 0.18, min(y(y0), y(y1)), slot * 0.64, abs(y(y1) - y(y0))), col)
                        if spec.data_labels and v:
                            p.setPen(QColor("#ffffff"))
                            p.drawText(QRectF(plot.left() + i * slot, (y(y0) + y(y1)) / 2 - 7, slot, 14), Qt.AlignCenter, f"{v:g}")
                    else:
                        bw = slot * 0.72 / nb
                        x0 = plot.left() + i * slot + slot * 0.14 + bi * bw
                        p.fillRect(QRectF(x0, min(y(v), y(0)), bw * 0.92, abs(y(v) - y(0))), col)
                        if spec.data_labels:
                            put_label(x0 + bw * 0.46, min(y(v), y(0)), v)
            else:
                pts = [QPointF(plot.left() + (i + 0.5) * slot, fy(v)) for i, v in enumerate(vs)]
                if kind == "area":
                    from PySide6.QtGui import QPolygonF
                    poly = QPolygonF([QPointF(pts[0].x(), y(0))] + pts + [QPointF(pts[-1].x(), y(0))])
                    c2 = QColor(col)
                    c2.setAlpha(110)
                    p.setBrush(c2)
                    p.setPen(Qt.NoPen)
                    p.drawPolygon(poly)
                p.setPen(QPen(col, 2.5))
                for a_, b_ in zip(pts, pts[1:]):
                    p.drawLine(a_, b_)
                p.setBrush(col)
                for pt, v in zip(pts, vs):
                    p.drawEllipse(pt, 3.5, 3.5)
                    if spec.data_labels:
                        put_label(pt.x(), pt.y() - 2, v)
            if spec.trend and not stacked and len(vs) >= 2:
                mx, my = (len(vs) - 1) / 2, sum(vs) / len(vs)
                den = sum((i - mx) ** 2 for i in range(len(vs))) or 1.0
                sl = sum((i - mx) * (v - my) for i, v in enumerate(vs)) / den
                ic = my - sl * mx
                p.setPen(QPen(col.darker(130), 1.6, Qt.DashLine))
                p.drawLine(QPointF(plot.left() + 0.5 * slot, fy(ic)), QPointF(plot.left() + (len(vs) - 0.5) * slot, fy(ic + sl * (len(vs) - 1))))
            if ns > 1:
                legend_item(si, name)
        p.setPen(QPen(fg, 1))
        p.drawLine(QPointF(plot.left(), y(0)), QPointF(plot.right(), y(0)))
    p.setPen(fg)
    if spec.x_title:
        p.drawText(QRectF(plot.left(), rect.bottom() - 22, plot.width(), 18), Qt.AlignCenter, spec.x_title)
    if spec.y_title:
        p.save()
        p.translate(rect.left() + 14, plot.center().y())
        p.rotate(-90)
        p.drawText(QRectF(-plot.height() / 2, -9, plot.height(), 18), Qt.AlignCenter, spec.y_title)
        p.restore()
    p.restore()


def render_pixmap(model, spec: ChartSpec, w: int = 1200, h: int = 750, dark: bool = False) -> QPixmap:
    labels, series = chart_values(model, spec)
    pm = QPixmap(w, h)
    p = QPainter(pm)
    p.scale(w / max(spec.w, 1), h / max(spec.h, 1))
    draw_chart(p, QRectF(0, 0, spec.w, spec.h), spec, labels, series, dark)
    p.end()
    return pm


# ---------------------------------------------------------------------------------------------------- on-sheet frame
class ChartFrame(QWidget):
    """A chart floating over the grid: drag to move, drag the corner to resize, right-click for edit / delete."""
    moved = Signal(object)                                # new ChartSpec after a move / resize
    edit_requested = Signal(object)
    delete_requested = Signal(object)

    def __init__(self, viewport: QWidget, spec: ChartSpec, get_model, dark_fn) -> None:
        super().__init__(viewport)
        self.spec = spec
        self.get_model = get_model
        self.dark_fn = dark_fn
        self._drag = None
        self.setMouseTracking(True)
        self.setCursor(Qt.OpenHandCursor)
        self.setToolTip("Drag to move · drag the corner to resize · right-click for options")

    def _grip(self) -> QRect:
        return QRect(self.width() - 16, self.height() - 16, 16, 16)

    def paintEvent(self, ev):                                           # noqa: N802
        p = QPainter(self)
        labels, series = chart_values(self.get_model(self.spec.sheet), self.spec)
        draw_chart(p, QRectF(0, 0, self.width(), self.height()), self.spec, labels, series, self.dark_fn())
        p.setPen(QPen(QColor("#8896ab"), 1))
        p.setBrush(Qt.NoBrush)
        p.drawRect(0, 0, self.width() - 1, self.height() - 1)
        g = self._grip()
        p.setPen(QPen(QColor("#8896ab"), 2))
        for i in (4, 8, 12):
            p.drawLine(g.right() - i, g.bottom() - 2, g.right() - 2, g.bottom() - i)

    def mousePressEvent(self, ev):                                      # noqa: N802
        if ev.button() == Qt.LeftButton:
            mode = "resize" if self._grip().contains(ev.position().toPoint()) else "move"
            self._drag = (mode, ev.globalPosition().toPoint(), self.geometry())
            self.setCursor(Qt.ClosedHandCursor if mode == "move" else Qt.SizeFDiagCursor)
            self.raise_()

    def mouseMoveEvent(self, ev):                                       # noqa: N802
        if self._drag:
            mode, start, geo = self._drag
            d = ev.globalPosition().toPoint() - start
            if mode == "move":
                self.move(max(0, geo.x() + d.x()), max(0, geo.y() + d.y()))
            else:
                self.resize(max(220, geo.width() + d.x()), max(150, geo.height() + d.y()))
        else:
            self.setCursor(Qt.SizeFDiagCursor if self._grip().contains(ev.position().toPoint()) else Qt.OpenHandCursor)

    def mouseReleaseEvent(self, ev):                                    # noqa: N802
        if self._drag:
            self._drag = None
            self.setCursor(Qt.OpenHandCursor)
            self.moved.emit(self)

    def mouseDoubleClickEvent(self, ev):                                # noqa: N802
        self.edit_requested.emit(self)

    def contextMenuEvent(self, ev):                                     # noqa: N802
        m = QMenu(self)
        m.addAction("Edit chart…", lambda: self.edit_requested.emit(self))
        m.addAction("Copy as picture", self.copy_picture)
        m.addAction("Save as picture…", self.save_picture)
        m.addSeparator()
        m.addAction("Delete chart", lambda: self.delete_requested.emit(self))
        m.exec(ev.globalPos())

    def picture(self) -> QPixmap:
        return render_pixmap(self.get_model(self.spec.sheet), self.spec, self.spec.w * 2, self.spec.h * 2, self.dark_fn())

    def copy_picture(self) -> None:
        from PySide6.QtGui import QGuiApplication
        QGuiApplication.clipboard().setPixmap(self.picture())

    def save_picture(self) -> None:
        path, _ = QFileDialog.getSaveFileName(self, "Save chart", "chart.png", "PNG image (*.png)")
        if path:
            self.picture().save(path)


# ---------------------------------------------------------------------------------------------------- dialog
class _Canvas(QWidget):
    def __init__(self, spec: ChartSpec, get_model, dark: bool) -> None:
        super().__init__()
        self.spec, self.get_model, self.dark = spec, get_model, dark
        self.setMinimumSize(520, 330)

    def paintEvent(self, ev):                                           # noqa: N802
        p = QPainter(self)
        labels, series = chart_values(self.get_model(self.spec.sheet), self.spec)
        draw_chart(p, QRectF(self.rect()), replace(self.spec, w=self.width(), h=self.height()), labels, series, self.dark)


class ChartDialog(QDialog):
    """Create or edit a chart: type, data range, titles, colours, with a live preview."""

    def __init__(self, parent, spec: ChartSpec, get_model, sheet_names: list[str], dark: bool = False, editing: bool = False) -> None:
        super().__init__(parent)
        self.setWindowTitle("Edit chart" if editing else "Insert chart")
        self._spec = spec
        self._names = sheet_names
        self.canvas = _Canvas(spec, get_model, dark)
        self.kind = QComboBox()
        self.kind.addItems(list(KINDS))
        self.kind.setCurrentText(next((k for k, v in KINDS.items() if v == spec.kind), "Bar"))
        self.rng = QLineEdit(spec.range_text())
        self.title = QLineEdit(spec.title)
        self.xt = QLineEdit(spec.x_title)
        self.yt = QLineEdit(spec.y_title)
        self.pal = QComboBox()
        self.pal.addItems(list(PALETTES))
        self.pal.setCurrentText(spec.palette if spec.palette in PALETTES else "Shadow")
        self.labels = QComboBox()
        self.labels.addItems(["Automatic", "Yes", "No"])
        self.labels.setCurrentIndex({"auto": 0, "yes": 1, "no": 2}[spec.labels])
        self.header = QComboBox()
        self.header.addItems(["Automatic", "Yes", "No"])
        self.header.setCurrentIndex({"auto": 0, "yes": 1, "no": 2}[spec.header])
        form = QFormLayout()
        form.addRow("Type:", self.kind)
        form.addRow("Data range:", self.rng)
        form.addRow("Title:", self.title)
        form.addRow("Horizontal axis title:", self.xt)
        form.addRow("Vertical axis title:", self.yt)
        form.addRow("Colours:", self.pal)
        form.addRow("First column = labels:", self.labels)
        form.addRow("First row = series names:", self.header)
        self.dl = QCheckBox("Show values on the chart")
        self.dl.setChecked(spec.data_labels)
        self.tr = QCheckBox("Trendline (linear)")
        self.tr.setChecked(spec.trend)
        self.cb = QCheckBox("Combo: draw the last series as a line")
        self.cb.setChecked(spec.combo)
        self.sc = QCheckBox("…on a secondary axis (right)")
        self.sc.setChecked(spec.secondary)
        for c in (self.dl, self.tr, self.cb, self.sc):
            form.addRow(c)
        self.msg = QLabel("")
        self.msg.setStyleSheet("color:#d92d20;")
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText("Save changes" if editing else "Insert on sheet")
        bb.accepted.connect(self._accept)
        bb.rejected.connect(self.reject)
        png = QPushButton("Save as picture…")
        png.clicked.connect(self._save_png)
        side = QVBoxLayout()
        side.addLayout(form)
        side.addWidget(self.msg)
        side.addStretch()
        side.addWidget(png)
        row = QHBoxLayout()
        row.addLayout(side)
        row.addWidget(self.canvas, 1)
        lay = QVBoxLayout(self)
        lay.addLayout(row)
        lay.addWidget(bb)
        for w in (self.kind, self.pal, self.labels, self.header):
            w.currentIndexChanged.connect(self._refresh)
        for w in (self.dl, self.tr, self.cb, self.sc):
            w.toggled.connect(self._refresh)
        for w in (self.rng, self.title, self.xt, self.yt):
            w.textChanged.connect(self._refresh)
        self._refresh()

    def _build(self) -> ChartSpec | None:
        parsed = parse_range_text(self.rng.text(), self._spec.sheet)
        if parsed is None:
            return None
        sheet, r1, c1, r2, c2 = parsed
        if not any(n.lower() == sheet.lower() for n in self._names):
            return None
        sheet = next(n for n in self._names if n.lower() == sheet.lower())
        pick = ["auto", "yes", "no"]
        return replace(self._spec, kind=KINDS[self.kind.currentText()], sheet=sheet, r1=r1, c1=c1, r2=r2, c2=c2,
                       title=self.title.text(), x_title=self.xt.text(), y_title=self.yt.text(), palette=self.pal.currentText(),
                       labels=pick[self.labels.currentIndex()], header=pick[self.header.currentIndex()],
                       data_labels=self.dl.isChecked(), trend=self.tr.isChecked(), combo=self.cb.isChecked(), secondary=self.sc.isChecked())

    def _refresh(self, *_) -> None:
        s = self._build()
        self.msg.setText("" if s else "Enter a range such as Sheet1!A1:D5.")
        if s:
            self.canvas.spec = s
            self.canvas.update()

    def _accept(self) -> None:
        if self._build() is None:
            self.msg.setText("Enter a range such as Sheet1!A1:D5.")
            return
        self.accept()

    def spec(self) -> ChartSpec:
        return self._build() or self._spec

    def _save_png(self) -> None:
        s = self._build()
        path, _ = QFileDialog.getSaveFileName(self, "Save chart", "chart.png", "PNG image (*.png)")
        if s and path:
            render_pixmap(self.canvas.get_model(s.sheet), s, 1200, 750, self.canvas.dark).save(path)
