"""Open / save .xlsx (openpyxl) and .csv for the spreadsheet: every sheet, values and formulas, formatting, borders, merged
cells, column widths and simple conditional formats. Qt-free apart from the models it fills."""
from __future__ import annotations

import csv
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule, Rule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils import get_column_letter, range_boundaries

from .formula import MAX_COLS, MAX_ROWS, cell_name, parse_literal
from .sheet_model import Book, CondRule, Fmt

_XL_FMT = {"number": "#,##0.00", "integer": "#,##0", "currency": "$#,##0.00", "percent": "0.00%", "date": "yyyy-mm-dd"}
_THIN = Side(style="thin", color="FF1C2433")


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


def save_xlsx(book: Book, path: str | Path) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    for model in book.models:
        ws = wb.create_sheet(model.name)
        for (r, c), raw in model.sheet.cells.items():
            ws.cell(row=r + 1, column=c + 1, value=raw)
        for (r, c), f in model.formats.items():
            cell = ws.cell(row=r + 1, column=c + 1)
            cell.font = Font(bold=f.bold, italic=f.italic, underline="single" if f.underline else None,
                             color=f.fg[1:] if f.fg else None, size=f.size or None)
            if f.bg:
                cell.fill = PatternFill("solid", fgColor=f.bg[1:])
            if f.align or f.wrap:
                cell.alignment = Alignment(horizontal=f.align or None, wrap_text=f.wrap or None, vertical="center" if f.wrap else None)
            if f.border:
                cell.border = Border(top=_THIN if "t" in f.border else None, bottom=_THIN if "b" in f.border else None,
                                     left=_THIN if "l" in f.border else None, right=_THIN if "r" in f.border else None)
            if f.numfmt or f.decimals >= 0:
                base = f.numfmt or "number"
                code = _XL_FMT[base]
                if f.decimals >= 0:
                    head = {"currency": "$#,##0", "percent": "0", "integer": "#,##0", "number": "#,##0", "date": ""}[base]
                    code = (head + ("." + "0" * f.decimals if f.decimals else "") + ("%" if base == "percent" else "")) if base != "date" else code
                cell.number_format = code
        for c, w in model.col_widths.items():
            ws.column_dimensions[get_column_letter(c + 1)].width = max(4, w / 7)
        for r1, c1, r2, c2 in model.merges:
            ws.merge_cells(start_row=r1 + 1, start_column=c1 + 1, end_row=r2 + 1, end_column=c2 + 1)
        for rule in model.cond:
            rng = f"{cell_name(rule.r1, rule.c1)}:{cell_name(rule.r2, rule.c2)}"
            font, fill = Font(color=rule.fg[1:]), PatternFill(start_color=rule.bg[1:], end_color=rule.bg[1:], fill_type="solid")
            if rule.op == "contains":
                first = cell_name(rule.r1, rule.c1)
                r = Rule(type="containsText", operator="containsText", text=rule.v1, dxf=DifferentialStyle(font=font, fill=fill),
                         formula=[f'NOT(ISERROR(SEARCH("{rule.v1}",{first})))'])
                ws.conditional_formatting.add(rng, r)
            else:
                op = {">": "greaterThan", "<": "lessThan", "=": "equal", "between": "between"}[rule.op]
                formula = [rule.v1, rule.v2] if rule.op == "between" else [rule.v1]
                ws.conditional_formatting.add(rng, CellIsRule(operator=op, formula=formula, font=font, fill=fill))
    wb.save(str(path))


def load_xlsx(path: str | Path) -> Book:
    wb = load_workbook(str(path), data_only=False)
    book = Book()
    for ws in wb.worksheets:
        model = book.add_sheet(ws.title)
        cells, formats = model.sheet.cells, model.formats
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
                    cells[(r, c)] = v
                fnt = cell.font
                bd = cell.border
                sides = "".join(ch for ch, s in (("t", bd.top), ("b", bd.bottom), ("l", bd.left), ("r", bd.right)) if s is not None and s.style)
                f = Fmt(bold=bool(fnt and fnt.b), italic=bool(fnt and fnt.i), underline=bool(fnt and fnt.u),
                        fg=_rgb(fnt.color) if fnt else "",
                        bg=_rgb(cell.fill.fgColor) if cell.fill and cell.fill.fill_type == "solid" else "",
                        align=cell.alignment.horizontal if cell.alignment and cell.alignment.horizontal in ("left", "center", "right") else "",
                        numfmt=_numfmt_from_xl(cell.number_format),
                        size=int(fnt.sz) if fnt and fnt.sz and int(fnt.sz) != 11 else 0,
                        wrap=bool(cell.alignment and cell.alignment.wrap_text), border=sides)
                if f != Fmt():
                    formats[(r, c)] = f
        for letter, dim in ws.column_dimensions.items():
            if dim.width and dim.min and dim.min <= MAX_COLS:
                for ci in range(dim.min, min(dim.max or dim.min, MAX_COLS) + 1):
                    model.col_widths[ci - 1] = int(dim.width * 7)
        for mr in ws.merged_cells.ranges:
            c1, r1, c2, r2 = range_boundaries(str(mr))
            if r2 <= MAX_ROWS and c2 <= MAX_COLS:
                model.merges.append((r1 - 1, c1 - 1, r2 - 1, c2 - 1))
        try:
            for cf_range, rules in ws.conditional_formatting._cf_rules.items():
                c1, r1, c2, r2 = range_boundaries(str(cf_range.sqref))
                for rule in rules:
                    dxf = rule.dxf
                    bg = _rgb(dxf.fill.bgColor) or _rgb(dxf.fill.fgColor) if dxf and dxf.fill else ""
                    fg = _rgb(dxf.font.color) if dxf and dxf.font and dxf.font.color else ""
                    bg, fg = bg or "#ffc7ce", fg or "#9c0006"
                    ops = {"greaterThan": ">", "lessThan": "<", "equal": "=", "between": "between"}
                    if rule.type == "cellIs" and rule.operator in ops and rule.formula:
                        v2 = rule.formula[1] if len(rule.formula) > 1 else ""
                        model.cond.append(CondRule(r1 - 1, c1 - 1, r2 - 1, c2 - 1, ops[rule.operator], str(rule.formula[0]), str(v2), bg, fg))
                    elif rule.type == "containsText" and rule.text:
                        model.cond.append(CondRule(r1 - 1, c1 - 1, r2 - 1, c2 - 1, "contains", str(rule.text), "", bg, fg))
        except Exception:
            pass                                                         # an unreadable rule must not stop the file opening
        model.sheet.invalidate()
    if not book.models:
        book.add_sheet("Sheet1")
    return book


def save_csv(model, path: str | Path) -> None:
    rows, cols = model.sheet.extent()
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        for r in range(rows):
            line = []
            for c in range(cols):
                v = model.sheet.display_value(r, c)
                line.append("" if v is None else (int(v) if isinstance(v, float) and v.is_integer() else v))
            w.writerow(line)


def load_csv(path: str | Path) -> Book:
    book = Book()
    model = book.add_sheet(Path(path).stem[:31] or "Sheet1")
    with open(path, newline="", encoding="utf-8-sig") as fh:
        for r, row in enumerate(csv.reader(fh)):
            if r >= MAX_ROWS:
                break
            for c, val in enumerate(row[:MAX_COLS]):
                if val != "":
                    model.sheet.cells[(r, c)] = val if val.startswith("=") else parse_literal(val)
    return book
