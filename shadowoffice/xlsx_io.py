"""Open / save .xlsx (openpyxl) and .csv for the spreadsheet. Qt-free apart from the model it fills."""
from __future__ import annotations

import csv
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .formula import MAX_COLS, MAX_ROWS, Sheet, parse_literal
from .sheet_model import Fmt, SheetModel

_XL_FMT = {"number": "#,##0.00", "integer": "#,##0", "currency": "$#,##0.00", "percent": "0.00%", "date": "yyyy-mm-dd"}


def _numfmt_from_xl(code: str) -> str:
    c = (code or "General").lower()
    if "%" in c:
        return "percent"
    if "$" in c or "€" in c or "£" in c:
        return "currency"
    if "yy" in c and ("m" in c or "d" in c):
        return "date"
    if c in ("#,##0", "0"):
        return "integer"
    if "0.0" in c or "#,##0.0" in c:
        return "number"
    return ""


def _rgb(color) -> str:
    try:
        v = color.rgb
        if isinstance(v, str) and len(v) == 8 and v != "00000000":
            return "#" + v[2:]
    except Exception:
        pass
    return ""


def save_xlsx(model: SheetModel, path: str | Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for (r, c), raw in model.sheet.cells.items():
        ws.cell(row=r + 1, column=c + 1, value=raw)
    for (r, c), f in model.formats.items():
        cell = ws.cell(row=r + 1, column=c + 1)
        cell.font = Font(bold=f.bold, italic=f.italic, underline="single" if f.underline else None,
                         color=f.fg[1:] if f.fg else None)
        if f.bg:
            cell.fill = PatternFill("solid", fgColor=f.bg[1:])
        if f.align:
            cell.alignment = Alignment(horizontal=f.align)
        if f.numfmt:
            cell.number_format = _XL_FMT[f.numfmt]
    for c, w in model.col_widths.items():
        ws.column_dimensions[get_column_letter(c + 1)].width = max(4, w / 7)
    wb.save(str(path))


def load_xlsx(model: SheetModel, path: str | Path) -> None:
    wb = load_workbook(str(path), data_only=False)
    ws = wb.active
    sheet = Sheet()
    formats = {}
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, MAX_ROWS)):
        for cell in row:
            if cell.column > MAX_COLS or cell.value is None and not cell.has_style:
                continue
            r, c = cell.row - 1, cell.column - 1
            v = cell.value
            if v is not None:
                if hasattr(v, "isoformat") and not isinstance(v, str):
                    v = v.date().isoformat() if hasattr(v, "date") else v.isoformat()
                elif not isinstance(v, (int, float, bool, str)):
                    v = str(v)
                sheet.cells[(r, c)] = v
            f = Fmt(bold=bool(cell.font and cell.font.b), italic=bool(cell.font and cell.font.i),
                    underline=bool(cell.font and cell.font.u), fg=_rgb(cell.font.color) if cell.font else "",
                    bg=_rgb(cell.fill.fgColor) if cell.fill and cell.fill.fill_type == "solid" else "",
                    align=cell.alignment.horizontal if cell.alignment and cell.alignment.horizontal in ("left", "center", "right") else "",
                    numfmt=_numfmt_from_xl(cell.number_format))
            if f != Fmt():
                formats[(r, c)] = f
    model.beginResetModel()
    model.sheet = sheet
    model.formats = formats
    model.col_widths = {}
    model.undo.clear()
    model.endResetModel()


def save_csv(model: SheetModel, path: str | Path) -> None:
    rows, cols = model.sheet.extent()
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        for r in range(rows):
            line = []
            for c in range(cols):
                v = model.sheet.display_value(r, c)
                line.append("" if v is None else (int(v) if isinstance(v, float) and v.is_integer() else v))
            w.writerow(line)


def load_csv(model: SheetModel, path: str | Path) -> None:
    sheet = Sheet()
    with open(path, newline="", encoding="utf-8-sig") as fh:
        for r, row in enumerate(csv.reader(fh)):
            if r >= MAX_ROWS:
                break
            for c, val in enumerate(row[:MAX_COLS]):
                if val != "":
                    lit = parse_literal(val)
                    sheet.cells[(r, c)] = val if val.startswith("=") else lit
    model.beginResetModel()
    model.sheet = sheet
    model.formats = {}
    model.col_widths = {}
    model.undo.clear()
    model.endResetModel()
