"""Table model for the spreadsheet: raw entries + formats on top of formula.Sheet, with undo."""
from __future__ import annotations

import datetime as _dt
from dataclasses import dataclass, replace
from typing import Any

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt
from PySide6.QtGui import QBrush, QColor, QFont, QUndoCommand, QUndoStack

from .formula import ErrorValue, MAX_COLS, MAX_ROWS, Sheet, index_to_col, parse_literal, shift_formula

COLS, ROWS = 26, 500
NUMFMTS = {"General": None, "Number (1,234.56)": "number", "Integer": "integer", "Currency": "currency",
           "Percent": "percent", "Date (YYYY-MM-DD)": "date"}


@dataclass(frozen=True)
class Fmt:
    bold: bool = False
    italic: bool = False
    underline: bool = False
    fg: str = ""
    bg: str = ""
    align: str = ""          # "", "left", "center", "right"
    numfmt: str = ""         # "", number, integer, currency, percent, date


def format_value(v: Any, numfmt: str = "") -> str:
    if v is None:
        return ""
    if isinstance(v, ErrorValue):
        return str(v)
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        if numfmt == "number":
            return f"{v:,.2f}"
        if numfmt == "integer":
            return f"{round(v):,}"
        if numfmt == "currency":
            return f"{'-' if v < 0 else ''}${abs(v):,.2f}"
        if numfmt == "percent":
            return f"{v * 100:.2f}%"
        if numfmt == "date":
            try:
                return (_dt.date(1899, 12, 30) + _dt.timedelta(days=int(v))).isoformat()
            except (OverflowError, ValueError):
                return str(v)
        if isinstance(v, float):
            if v.is_integer() and abs(v) < 1e15:
                return str(int(v))
            return f"{v:.10g}"
        return str(v)
    return str(v)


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
            self.m.sheet.set(r, c, v)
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
    def __init__(self) -> None:
        super().__init__()
        self.sheet = Sheet()
        self.formats: dict[tuple[int, int], Fmt] = {}
        self.col_widths: dict[int, int] = {}
        self.undo = QUndoStack(self)
        self.dark = False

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

    def data(self, index, role=Qt.DisplayRole):
        r, c = index.row(), index.column()
        if role in (Qt.DisplayRole, Qt.ToolTipRole):
            raw = self.sheet.raw(r, c)
            if raw is None:
                return None
            v = self.sheet.display_value(r, c)
            return format_value(v, self.fmt(r, c).numfmt)
        if role == Qt.EditRole:
            return self.sheet.raw_text(r, c)
        f = self.fmt(r, c)
        if role == Qt.FontRole and (f.bold or f.italic or f.underline):
            font = QFont()
            font.setBold(f.bold)
            font.setItalic(f.italic)
            font.setUnderline(f.underline)
            return font
        if role == Qt.ForegroundRole:
            if f.fg:
                return QBrush(QColor(f.fg))
            if isinstance(self.sheet.display_value(r, c), ErrorValue):
                return QBrush(QColor("#d92d20"))
        if role == Qt.BackgroundRole and f.bg:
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
        self.set_cells({(index.row(), index.column()): self._coerce(value)}, "Edit cell")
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

    def refresh(self) -> None:
        self.sheet.invalidate()
        self.dataChanged.emit(self.index(0, 0), self.index(ROWS - 1, COLS - 1))

    def clear(self) -> None:
        self.beginResetModel()
        self.sheet = Sheet()
        self.formats.clear()
        self.col_widths.clear()
        self.undo.clear()
        self.endResetModel()

    def sort_column(self, col: int, descending: bool = False, header: bool = False) -> None:
        rows, _ = self.sheet.extent()
        cols = self.sheet.extent()[1]
        start = 1 if header else 0
        if rows - start < 2:
            return

        def key(r: int):
            v = self.sheet.display_value(r, col)
            if v is None or v == "":
                return (2, 0, "")
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                return (0, float(v), "")
            return (1, 0, str(v).lower())
        order = sorted(range(start, rows), key=key, reverse=descending)
        if descending:                                              # blanks stay last
            order = sorted(order, key=lambda r: key(r)[0] == 2)
        changes, fm = {}, {}
        for new_r, old_r in zip(range(start, rows), order):
            for c in range(cols):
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
