"""Workbook + table model for the spreadsheet: raw entries, formats, merges and conditional formats on top of
formula.Sheet, one shared undo stack for the whole workbook."""
from __future__ import annotations

import datetime as _dt
from dataclasses import dataclass, replace
from typing import Any

from PySide6.QtCore import QAbstractTableModel, QModelIndex, QObject, Qt, Signal
from PySide6.QtGui import QBrush, QColor, QFont, QUndoCommand, QUndoStack

from .formula import DateValue, ErrorValue, MAX_COLS, MAX_ROWS, Sheet, index_to_col, parse_literal, shift_formula

COLS, ROWS = 26, 1000
NUMFMTS = {"General": None, "Number (1,234.56)": "number", "Integer": "integer", "Currency": "currency",
           "Percent": "percent", "Date (YYYY-MM-DD)": "date"}
COND_OPS = {"Greater than": ">", "Less than": "<", "Equal to": "=", "Between": "between", "Text contains": "contains"}
COND_COLORS = {"Light red fill, dark red text": ("#ffc7ce", "#9c0006"), "Yellow fill, dark yellow text": ("#ffeb9c", "#9c5700"),
               "Green fill, dark green text": ("#c6efce", "#006100"), "Light blue fill": ("#bdd7ee", "#1f3864"),
               "Orange fill": ("#f8cbad", "#843c0c")}


@dataclass(frozen=True)
class Fmt:
    bold: bool = False
    italic: bool = False
    underline: bool = False
    fg: str = ""
    bg: str = ""
    align: str = ""          # "", "left", "center", "right"
    numfmt: str = ""         # "", number, integer, currency, percent, date
    size: int = 0            # 0 = default
    wrap: bool = False
    border: str = ""         # any of "t", "b", "l", "r"
    decimals: int = -1       # -1 = by number format
    cur: str = ""            # currency symbol; empty = $


@dataclass(frozen=True)
class CondRule:
    r1: int
    c1: int
    r2: int
    c2: int
    op: str                  # > < = between contains
    v1: str
    v2: str = ""
    bg: str = "#ffc7ce"
    fg: str = "#9c0006"

    def covers(self, r: int, c: int) -> bool:
        return self.r1 <= r <= self.r2 and self.c1 <= c <= self.c2

    def test(self, v: Any) -> bool:
        if v is None or isinstance(v, ErrorValue):
            return False
        if self.op == "contains":
            return self.v1.lower() in str(v).lower()
        try:
            a = float(v)
            b = float(self.v1)
            if self.op == ">":
                return a > b
            if self.op == "<":
                return a < b
            if self.op == "=":
                return a == b
            if self.op == "between":
                lo, hi = sorted((b, float(self.v2)))
                return lo <= a <= hi
        except (TypeError, ValueError):
            return self.op == "=" and str(v).lower() == self.v1.lower()
        return False


def format_value(v: Any, numfmt: str = "", decimals: int = -1, cur: str = "") -> str:
    if v is None:
        return ""
    if isinstance(v, ErrorValue):
        return str(v)
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, DateValue):
        d = _dt.date(1899, 12, 30) + _dt.timedelta(days=int(v))
        frac = float(v) - int(v)
        if frac > 1e-9:
            secs = round(frac * 86400)
            return f"{d.isoformat()} {secs // 3600:02d}:{secs % 3600 // 60:02d}"
        return d.isoformat()
    if isinstance(v, (int, float)):
        dec = decimals
        if numfmt == "number":
            return f"{v:,.{2 if dec < 0 else dec}f}"
        if numfmt == "integer":
            return f"{round(v):,}"
        if numfmt == "currency":
            return f"{'-' if v < 0 else ''}{cur or '$'}{abs(v):,.{2 if dec < 0 else dec}f}"
        if numfmt == "percent":
            return f"{v * 100:.{2 if dec < 0 else dec}f}%"
        if numfmt == "date":
            try:
                return (_dt.date(1899, 12, 30) + _dt.timedelta(days=int(v))).isoformat()
            except (OverflowError, ValueError):
                return str(v)
        if dec >= 0:
            return f"{v:.{dec}f}"
        if isinstance(v, float):
            if v.is_integer() and abs(v) < 1e15:
                return str(int(v))
            return f"{v:.10g}"
        return str(v)
    return str(v)


class Book(QObject):
    """The workbook: sheets in order, one undo stack."""

    def __init__(self) -> None:
        super().__init__()
        self.engine: dict[str, Sheet] = {}
        self.models: list["SheetModel"] = []
        self.undo = QUndoStack(self)

    def unique_name(self, base: str = "Sheet") -> str:
        n = len(self.models) + 1
        while f"{base}{n}" in self.engine:
            n += 1
        return f"{base}{n}"

    def add_sheet(self, name: str | None = None) -> "SheetModel":
        m = SheetModel(self, name or self.unique_name())
        return m

    def model(self, name: str) -> "SheetModel | None":
        return next((m for m in self.models if m.name.lower() == name.lower()), None)

    def capture(self):
        return [(m, m.sheet.cells.copy(), dict(m.formats), dict(m.col_widths), list(m.cond), list(m.merges), list(m.charts), m.extra()) for m in self.models]

    def restore(self, state) -> None:
        for m, cells, fm, cw, cond, mg, ch, ex in state:
            m.beginResetModel()
            m.sheet.cells = cells.copy()
            m.formats = dict(fm)
            m.col_widths = dict(cw)
            m.cond = list(cond)
            m.merges = list(mg)
            m.charts = list(ch)
            m.set_extra(ex)
            m.endResetModel()
            m.sheet.invalidate()
            m.structure_changed.emit()

    def rename(self, model: "SheetModel", new: str) -> bool:
        new = new.strip()
        if not new or any(ch in new for ch in "[]:*?/\\!'") or (new.lower() != model.name.lower() and self.model(new)):
            return False
        old = model.name
        for m in self.models:
            for k, raw in list(m.sheet.cells.items()):
                if isinstance(raw, str) and raw.startswith("=") and old in raw:
                    import re
                    m.sheet.cells[k] = re.sub(rf"(?<![A-Za-z0-9_.]){re.escape(old)}!", f"{new}!", raw) if " " not in new else \
                        re.sub(rf"(?<![A-Za-z0-9_.']){re.escape(old)}!", f"'{new}'!", raw)
        from dataclasses import replace as _rep
        for m in self.models:
            m.charts = [_rep(c, sheet=new) if c.sheet.lower() == old.lower() else c for c in m.charts]
        self.engine[new] = self.engine.pop(old)
        model.name = new
        model.sheet.name = new
        model.sheet.invalidate()
        return True


class _Snapshot(QUndoCommand):
    """Undo step for operations that touch many cells / several sheets at once (insert / delete / merge / ...)."""

    def __init__(self, book: Book, before, after, label: str) -> None:
        super().__init__(label)
        self.book, self.before, self.after = book, before, after
        self._first = True

    def redo(self) -> None:
        if self._first:
            self._first = False
            return
        self.book.restore(self.after)

    def undo(self) -> None:
        self.book.restore(self.before)


class _SetCells(QUndoCommand):
    def __init__(self, model: "SheetModel", changes: dict, fmts: dict, label: str) -> None:
        super().__init__(label)
        self.m = model
        self.new_raw = changes
        self.new_fmt = fmts
        self.old_raw = {k: model.sheet.raw(*k) for k in changes}
        self.old_fmt = {k: model.formats.get(k) for k in fmts}

    def _apply(self, raw: dict, fmt: dict) -> None:
        for (r, c), v in raw.items():
            if v is None or v == "":
                self.m.sheet.cells.pop((r, c), None)
            else:
                self.m.sheet.cells[(r, c)] = v
        for k, f in fmt.items():
            if f is None or f == Fmt():
                self.m.formats.pop(k, None)
            else:
                self.m.formats[k] = f
        self.m.refresh()

    def redo(self) -> None:
        self._apply(self.new_raw, self.new_fmt)

    def undo(self) -> None:
        self._apply(self.old_raw, self.old_fmt)


class SheetModel(QAbstractTableModel):
    structure_changed = Signal()

    def __init__(self, book: Book | None = None, name: str = "Sheet1") -> None:
        super().__init__()
        self.book = book or Book()
        self.name = name
        self.sheet = Sheet(name, self.book.engine)
        self.book.engine[name] = self.sheet
        self.book.models.append(self)
        self.formats: dict[tuple[int, int], Fmt] = {}
        self.col_widths: dict[int, int] = {}
        self.cond: list[CondRule] = []
        self.merges: list[tuple[int, int, int, int]] = []
        self.charts: list = []                       # ChartSpec objects shown on this sheet
        self.freeze: tuple[int, int] = (0, 0)        # frozen rows, frozen columns
        self.validations: list = []
        self.filter_range: tuple[int, int, int, int] | None = None
        self.filters: dict[int, frozenset] = {}      # column -> allowed display texts
        self.pivots: list = []                       # PivotSpec objects whose result lives on this sheet
        self.validation_failed = None                # optional callable(message) set by the widget

    @property
    def undo(self) -> QUndoStack:
        return self.book.undo

    def extra(self) -> dict:
        return {"freeze": self.freeze, "validations": list(self.validations), "filter_range": self.filter_range,
                "filters": dict(self.filters), "pivots": list(self.pivots)}

    def set_extra(self, ex: dict) -> None:
        self.freeze, self.validations = ex["freeze"], list(ex["validations"])
        self.filter_range, self.filters, self.pivots = ex["filter_range"], dict(ex["filters"]), list(ex["pivots"])

    # -- validation / filters -------------------------------------------------------------------------------------
    def validation_at(self, r: int, c: int):
        for v in reversed(self.validations):
            if v.covers(r, c):
                return v
        return None

    def hidden_rows(self) -> set[int]:
        if not self.filter_range or not self.filters:
            return set()
        r1, _, r2, _ = self.filter_range
        out = set()
        for r in range(r1 + 1, r2 + 1):
            for col, allowed in self.filters.items():
                if str(self.data(self.index(r, col), Qt.DisplayRole) or "") not in allowed:
                    out.add(r)
                    break
        return out

    def filter_values(self, col: int) -> list[str]:
        if not self.filter_range:
            return []
        r1, _, r2, _ = self.filter_range
        seen = []
        for r in range(r1 + 1, r2 + 1):
            t = str(self.data(self.index(r, col), Qt.DisplayRole) or "")
            if t not in seen:
                seen.append(t)
        return sorted(seen, key=lambda t: (t == "", t.lower()))

    def set_filter(self, rng: tuple[int, int, int, int] | None, filters: dict[int, frozenset]) -> None:
        def op():
            self.filter_range, self.filters = rng, dict(filters)
        self._structural("Filter", op)

    def add_validation(self, v) -> None:
        self._structural("Data validation", lambda: self.validations.append(v))

    def clear_validation(self, bounds=None) -> None:
        def op():
            if bounds is None:
                self.validations.clear()
            else:
                r1, c1, r2, c2 = bounds
                self.validations = [v for v in self.validations if not (v.r1 >= r1 and v.r2 <= r2 and v.c1 >= c1 and v.c2 <= c2)]
        self._structural("Clear validation", op)

    def set_freeze(self, rows: int, cols: int) -> None:
        def op():
            self.freeze = (rows, cols)
        self._structural("Freeze panes", op)

    # -- model API --------------------------------------------------------------------------------------------
    def rowCount(self, parent=QModelIndex()) -> int:                  # noqa: N802
        return 0 if parent.isValid() else ROWS

    def columnCount(self, parent=QModelIndex()) -> int:               # noqa: N802
        return 0 if parent.isValid() else COLS

    def headerData(self, section, orientation, role=Qt.DisplayRole):  # noqa: N802
        if role == Qt.DisplayRole:
            return index_to_col(section) if orientation == Qt.Horizontal else str(section + 1)
        return None

    def flags(self, index):
        return Qt.ItemIsSelectable | Qt.ItemIsEnabled | Qt.ItemIsEditable

    def fmt(self, r: int, c: int) -> Fmt:
        return self.formats.get((r, c), Fmt())

    def cond_style(self, r: int, c: int):
        if not self.cond:
            return None
        v = None
        for rule in self.cond:
            if rule.covers(r, c):
                if v is None:
                    v = self.sheet.display_value(r, c)
                if rule.test(v):
                    return rule
        return None

    def data(self, index, role=Qt.DisplayRole):
        r, c = index.row(), index.column()
        if role in (Qt.DisplayRole, Qt.ToolTipRole):
            raw = self.sheet.raw(r, c)
            if raw is None:
                return None
            f = self.fmt(r, c)
            return format_value(self.sheet.display_value(r, c), f.numfmt, f.decimals, f.cur)
        if role == Qt.EditRole:
            return self.sheet.raw_text(r, c)
        f = self.fmt(r, c)
        if role == Qt.FontRole and (f.bold or f.italic or f.underline or f.size):
            font = QFont()
            font.setBold(f.bold)
            font.setItalic(f.italic)
            font.setUnderline(f.underline)
            if f.size:
                font.setPointSize(f.size)
            return font
        if role == Qt.ForegroundRole:
            rule = self.cond_style(r, c)
            if rule:
                return QBrush(QColor(rule.fg))
            if f.fg:
                return QBrush(QColor(f.fg))
            if isinstance(self.sheet.display_value(r, c), ErrorValue):
                return QBrush(QColor("#d92d20"))
        if role == Qt.BackgroundRole:
            rule = self.cond_style(r, c)
            if rule:
                return QBrush(QColor(rule.bg))
            if f.bg:
                return QBrush(QColor(f.bg))
        if role == Qt.TextAlignmentRole:
            if f.align:
                return int({"left": Qt.AlignLeft, "center": Qt.AlignHCenter, "right": Qt.AlignRight}[f.align] | Qt.AlignVCenter)
            v = self.sheet.display_value(r, c) if self.sheet.raw(r, c) is not None else None
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                return int(Qt.AlignRight | Qt.AlignVCenter)
            return int(Qt.AlignLeft | Qt.AlignVCenter)
        return None

    def setData(self, index, value, role=Qt.EditRole):
        if role != Qt.EditRole:
            return False
        val = self._coerce(value)
        v = self.validation_at(index.row(), index.column()) if self.validations else None
        if v is not None and not v.ok(val):
            if self.validation_failed:
                self.validation_failed(v.error_text())
            return False
        self.set_cells({(index.row(), index.column()): val}, "Edit cell")
        return True

    @staticmethod
    def _coerce(raw: Any) -> Any:
        if not isinstance(raw, str):
            return raw
        if raw.startswith("="):
            return raw
        lit = parse_literal(raw)
        return lit if not isinstance(lit, str) else raw

    # -- editing API (everything goes through undo) -----------------------------------------------------------
    def set_cells(self, changes: dict, label: str = "Edit", fmts: dict | None = None) -> None:
        changes = {k: (None if v in ("", None) else v) for k, v in changes.items()}
        changes = {k: v for k, v in changes.items() if 0 <= k[0] < MAX_ROWS and 0 <= k[1] < MAX_COLS}
        self.undo.push(_SetCells(self, changes, fmts or {}, label))

    def apply_format(self, cells, **kw) -> None:
        fm = {(r, c): replace(self.fmt(r, c), **kw) for r, c in cells}
        self.undo.push(_SetCells(self, {}, fm, "Format"))

    def toggle_format(self, cells, attr: str) -> None:
        cells = list(cells)
        on = not all(getattr(self.fmt(r, c), attr) for r, c in cells)
        self.apply_format(cells, **{attr: on})

    def set_border(self, bounds: tuple[int, int, int, int], mode: str) -> None:
        r1, c1, r2, c2 = bounds
        fm = {}
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cur = self.fmt(r, c).border
                if mode == "none":
                    sides = ""
                elif mode == "all":
                    sides = "tblr"
                elif mode == "outside":
                    sides = "".join(ch for ch, on in (("t", r == r1), ("b", r == r2), ("l", c == c1), ("r", c == c2)) if on)
                    sides = "".join(sorted(set(cur) | set(sides)))
                elif mode == "bottom":
                    sides = "".join(sorted(set(cur) | ({"b"} if r == r2 else set())))
                elif mode == "top":
                    sides = "".join(sorted(set(cur) | ({"t"} if r == r1 else set())))
                else:
                    sides = cur
                fm[(r, c)] = replace(self.fmt(r, c), border=sides)
        self.undo.push(_SetCells(self, {}, fm, "Borders"))

    def refresh(self) -> None:
        self.sheet.invalidate()
        for m in self.book.models:
            m.dataChanged.emit(m.index(0, 0), m.index(ROWS - 1, COLS - 1))

    def clear(self) -> None:
        self.beginResetModel()
        self.sheet.cells.clear()
        self.sheet.invalidate()
        self.formats.clear()
        self.col_widths.clear()
        self.cond.clear()
        self.merges.clear()
        self.charts.clear()
        self.endResetModel()

    # -- structure: insert / delete / merge / conditional formats ---------------------------------------------
    def _structural(self, label: str, op) -> None:
        before = self.book.capture()
        op()
        after = self.book.capture()
        for m, *_ in after:
            m.beginResetModel()
            m.endResetModel()
            m.structure_changed.emit()
        self.sheet.invalidate()
        self.undo.push(_Snapshot(self.book, before, after, label))

    def set_charts(self, charts: list, label: str = "Charts") -> None:
        self._structural(label, lambda: setattr(self, "charts", list(charts)))

    def insert_rows(self, index: int, count: int = 1) -> None:
        self._structural("Insert rows", lambda: self._shift(0, index, count))

    def delete_rows(self, index: int, count: int = 1) -> None:
        self._structural("Delete rows", lambda: self._shift(0, index, -count))

    def insert_cols(self, index: int, count: int = 1) -> None:
        self._structural("Insert columns", lambda: self._shift(1, index, count))

    def delete_cols(self, index: int, count: int = 1) -> None:
        self._structural("Delete columns", lambda: self._shift(1, index, -count))

    def _shift_charts(self, axis: int, index: int, count: int) -> None:
        from dataclasses import replace as _rep
        n = -count
        for m in self.book.models:
            out = []
            for ch in m.charts:
                if ch.sheet.lower() != self.name.lower():
                    out.append(ch)
                    continue
                a, b = (ch.r1, ch.r2) if axis == 0 else (ch.c1, ch.c2)
                if count > 0:
                    a, b = (a + count if a >= index else a), (b + count if b >= index else b)
                else:
                    a = index if index <= a < index + n else (a - n if a >= index + n else a)
                    b = index - 1 if index <= b < index + n else (b - n if b >= index + n else b)
                if b < a:
                    continue
                out.append(_rep(ch, r1=a, r2=b) if axis == 0 else _rep(ch, c1=a, c2=b))
            m.charts = out

    def _shift(self, axis: int, index: int, count: int) -> None:
        n = -count
        self._shift_charts(axis, index, count)
        self.sheet.shift_axis(axis, index, count)

        def mv(v: int):
            if count > 0:
                return v + count if v >= index else v
            if index <= v < index + n:
                return None
            return v - n if v >= index + n else v
        fm = {}
        for (r, c), f in self.formats.items():
            nv = mv((r, c)[axis])
            if nv is not None:
                fm[(nv, c) if axis == 0 else (r, nv)] = f
        self.formats = fm
        if axis == 1:
            cw = {}
            for c, w in self.col_widths.items():
                nv = mv(c)
                if nv is not None:
                    cw[nv] = w
            self.col_widths = cw
        merges = []
        for r1, c1, r2, c2 in self.merges:
            lo, hi = (r1, r2) if axis == 0 else (c1, c2)
            if count > 0:
                nlo, nhi = mv(lo), mv(hi)
            else:
                if lo >= index and hi < index + n:
                    continue
                nlo = lo if lo < index else (index if lo < index + n else lo - n)
                nhi = hi if hi < index else (index - 1 if hi < index + n else hi - n)
            merges.append((nlo, c1, nhi, c2) if axis == 0 else (r1, nlo, r2, nhi))
        self.merges = [m for m in merges if m[2] > m[0] or m[3] > m[1]]
        cond = []
        for rule in self.cond:
            lo, hi = (rule.r1, rule.r2) if axis == 0 else (rule.c1, rule.c2)
            if count > 0:
                nlo, nhi = mv(lo), mv(hi)
            else:
                if lo >= index and hi < index + n:
                    continue
                nlo = lo if lo < index else (index if lo < index + n else lo - n)
                nhi = hi if hi < index else (index - 1 if hi < index + n else hi - n)
            cond.append(replace(rule, r1=nlo, r2=nhi) if axis == 0 else replace(rule, c1=nlo, c2=nhi))
        self.cond = cond
        self.validations = [x for x in (self._shift_box(v, axis, index, count) for v in self.validations) if x is not None]
        if self.filter_range:
            fr = self._shift_box(self.filter_range, axis, index, count)
            if fr is None:
                self.filter_range, self.filters = None, {}
            elif axis == 1:
                self.filter_range = fr
                self.filters = {mv(c): a for c, a in self.filters.items() if mv(c) is not None}
            else:
                self.filter_range = fr
        fz = list(self.freeze)
        if axis == 0 and count > 0 and index < fz[0]:
            fz[0] += count
        elif axis == 1 and count > 0 and index < fz[1]:
            fz[1] += count
        self.freeze = tuple(fz)

    @staticmethod
    def _shift_box(box, axis: int, index: int, count: int):
        """Move a (r1,c1,r2,c2) tuple or an object with those fields after an insert / delete; None if it vanished."""
        is_t = isinstance(box, tuple)
        r1, c1, r2, c2 = box if is_t else (box.r1, box.c1, box.r2, box.c2)
        lo, hi = (r1, r2) if axis == 0 else (c1, c2)
        n = -count
        if count > 0:
            lo, hi = (lo + count if lo >= index else lo), (hi + count if hi >= index else hi)
        else:
            if lo >= index and hi < index + n:
                return None
            lo = lo if lo < index else (index if lo < index + n else lo - n)
            hi = hi if hi < index else (index - 1 if hi < index + n else hi - n)
        nb = (lo, c1, hi, c2) if axis == 0 else (r1, lo, r2, hi)
        if is_t:
            return nb
        return replace(box, r1=nb[0], c1=nb[1], r2=nb[2], c2=nb[3])

    def merge(self, bounds: tuple[int, int, int, int], on: bool = True) -> None:
        r1, c1, r2, c2 = bounds

        def op():
            self.merges = [m for m in self.merges if not (m[0] <= r2 and r1 <= m[2] and m[1] <= c2 and c1 <= m[3])]
            if on and (r2 > r1 or c2 > c1):
                self.merges.append((r1, c1, r2, c2))
                for r in range(r1, r2 + 1):                    # only the top-left value survives, like Excel
                    for c in range(c1, c2 + 1):
                        if (r, c) != (r1, c1):
                            self.sheet.cells.pop((r, c), None)
                self.formats[(r1, c1)] = replace(self.fmt(r1, c1), align=self.fmt(r1, c1).align or "center")
        self._structural("Merge cells" if on else "Unmerge cells", op)

    def add_cond(self, rule: CondRule) -> None:
        self._structural("Conditional format", lambda: self.cond.append(rule))

    def clear_cond(self) -> None:
        self._structural("Clear conditional formats", lambda: self.cond.clear())

    def sort_column(self, col: int, descending: bool = False, header: bool = False, bounds=None) -> None:
        rows, cols = self.sheet.extent()
        start = 1 if header else 0
        r_lo, r_hi = (start, rows) if bounds is None else (bounds[0], bounds[2] + 1)
        c_lo, c_hi = (0, cols) if bounds is None else (bounds[1], bounds[3] + 1)
        if r_hi - r_lo < 2:
            return

        def key(r: int):
            v = self.sheet.display_value(r, col)
            if v is None or v == "":
                return (2, 0, "")
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                return (0, float(v), "")
            return (1, 0, str(v).lower())
        order = sorted(range(r_lo, r_hi), key=key, reverse=descending)
        if descending:                                              # blanks stay last
            order = sorted(order, key=lambda r: key(r)[0] == 2)
        changes, fm = {}, {}
        for new_r, old_r in zip(range(r_lo, r_hi), order):
            for c in range(c_lo, c_hi):
                raw = self.sheet.raw(old_r, c)
                if isinstance(raw, str) and raw.startswith("="):       # same-row references follow their row
                    raw = shift_formula(raw, new_r - old_r, 0)
                changes[(new_r, c)] = raw
                fm[(new_r, c)] = self.formats.get((old_r, c))
        self.undo.push(_SetCells(self, changes, fm, "Sort"))

    # -- copy / paste -----------------------------------------------------------------------------------------
    def to_tsv(self, r1: int, c1: int, r2: int, c2: int) -> str:
        return "\n".join("\t".join(self.data(self.index(r, c), Qt.DisplayRole) or "" for c in range(c1, c2 + 1))
                         for r in range(r1, r2 + 1))

    def raw_block(self, r1: int, c1: int, r2: int, c2: int) -> list[list[Any]]:
        return [[self.sheet.raw(r, c) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]

    def paste_block(self, r0: int, c0: int, block: list[list[Any]], fmts: list[list[Fmt | None]] | None = None) -> None:
        ch, fm = {}, {}
        for i, row in enumerate(block):
            for j, v in enumerate(row):
                ch[(r0 + i, c0 + j)] = self._coerce(v) if isinstance(v, str) else v
                if fmts is not None:
                    fm[(r0 + i, c0 + j)] = fmts[i][j]
        self.set_cells(ch, "Paste", fm)

    def used_bounds(self) -> tuple[int, int]:
        r, c = self.sheet.extent()
        for (rr, cc) in self.formats:
            r, c = max(r, rr + 1), max(c, cc + 1)
        return r, c
