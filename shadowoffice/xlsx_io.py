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
    if "$" in c or "€" in c or "£" in c or "¥" in c or "₹" in c or c.startswith('"'):
        return "currency"
    if "yy" in c and ("m" in c or "d" in c):
        return "date"
    if c in ("#,##0", "0"):
        return "integer"
    if "0.0" in c or "#,##0.0" in c:
        return "number"
    return ""


def _currency_from_xl(code: str) -> str:
    import re
    m = re.search(r"\[\$([^\]-]+)", code or "") or re.match(r'"([^"]+)"', code or "")
    sym = m.group(1) if m else next((ch for ch in (code or "") if ch in "€£¥₹"), "")
    return "" if sym in ("", "$") else sym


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
                if base == "currency" and f.cur and f.cur != "$":
                    code = code.replace("$", '"' + f.cur + '"')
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
    _save_extras(book, wb)
    for model in book.models:
        ws = wb[model.name]
        for spec in model.charts:
            try:
                ch = _xl_chart(book, wb, model, spec)
                if ch is not None:
                    ws.add_chart(ch, _anchor(model, spec.x, spec.y))
            except Exception:
                continue                                                  # one odd chart must not stop the file saving
    wb.save(str(path))


def _save_extras(book, wb) -> None:
    """Freeze panes, filters (with hidden rows), data validation, pivot definitions."""
    from openpyxl.packaging.custom import StringProperty
    from openpyxl.worksheet.datavalidation import DataValidation
    n = 0
    for model in book.models:
        ws = wb[model.name]
        fr, fc = model.freeze
        if fr or fc:
            ws.freeze_panes = cell_name(fr, fc)
        if model.filter_range:
            r1, c1, r2, c2 = model.filter_range
            ws.auto_filter.ref = f"{cell_name(r1, c1)}:{cell_name(r2, c2)}"
            for col, allowed in model.filters.items():
                ws.auto_filter.add_filter_column(col - c1, sorted(allowed))
            for r in model.hidden_rows():
                ws.row_dimensions[r + 1].hidden = True
        for v in model.validations:
            rng = f"{cell_name(v.r1, v.c1)}:{cell_name(v.r2, v.c2)}"
            if v.kind == "list":
                dv = DataValidation(type="list", formula1='"' + ",".join(v.items) + '"', allow_blank=True)
            else:
                dv = DataValidation(type={"whole": "whole", "decimal": "decimal", "length": "textLength"}[v.kind], operator=v.op,
                                    formula1=v.v1, formula2=v.v2 or None, allow_blank=True)
            if v.msg:
                dv.error, dv.showErrorMessage = v.msg, True
            dv.add(rng)
            ws.add_data_validation(dv)
        for spec in model.pivots:
            wb.custom_doc_props.append(StringProperty(name=f"shadowoffice.pivot.{n}", value=spec.to_json()))
            n += 1


def _load_extras(book, wb) -> None:
    from .sheet_features import PivotSpec, Validation
    for ws in wb.worksheets:
        model = book.model(ws.title)
        if model is None:
            continue
        try:
            fp = ws.freeze_panes
            if fp:
                from .formula import parse_ref
                r, c = parse_ref(str(fp))
                model.freeze = (r, c)
        except Exception:
            pass
        try:
            if ws.auto_filter and ws.auto_filter.ref:
                c1, r1, c2, r2 = range_boundaries(ws.auto_filter.ref)
                model.filter_range = (r1 - 1, c1 - 1, r2 - 1, c2 - 1)
                for fcn in ws.auto_filter.filterColumn:
                    vals = [str(x) for x in (fcn.filters.filter if fcn.filters else [])]
                    if vals:
                        model.filters[c1 - 1 + fcn.colId] = frozenset(vals + ([""] if getattr(fcn.filters, "blank", False) else []))
        except Exception:
            model.filter_range, model.filters = None, {}
        try:
            for dv in ws.data_validations.dataValidation:
                for rng in str(dv.sqref).split():
                    c1, r1, c2, r2 = range_boundaries(rng)
                    box = (r1 - 1, c1 - 1, r2 - 1, c2 - 1)
                    if dv.type == "list" and dv.formula1 and dv.formula1.startswith('"'):
                        model.validations.append(Validation(*box, "list", items=tuple(t.strip() for t in dv.formula1.strip('"').split(",")),
                                                            msg=dv.error or ""))
                    elif dv.type in ("whole", "decimal", "textLength") and dv.formula1:
                        model.validations.append(Validation(*box, {"textLength": "length"}.get(dv.type, dv.type), dv.operator or "between",
                                                            str(dv.formula1), str(dv.formula2 or ""), msg=dv.error or ""))
        except Exception:
            pass
    try:
        for p in wb.custom_doc_props.props:
            if p.name.startswith("shadowoffice.pivot."):
                spec = PivotSpec.from_json(p.value)
                m = book.model(spec.out_sheet)
                if m is not None:
                    m.pivots.append(spec)
    except Exception:
        pass


def _col_px(model, c: int) -> int:
    return model.col_widths.get(c, 96)


def _anchor(model, x: int, y: int) -> str:
    c, acc = 0, 0
    while acc + _col_px(model, c) <= x and c < 200:
        acc += _col_px(model, c)
        c += 1
    return f"{get_column_letter(c + 1)}{max(0, int(y // 28)) + 1}"


def _pos_from_anchor(model, col: int, row: int) -> tuple[int, int]:
    return sum(_col_px(model, c) for c in range(col)), row * 28


def _xl_chart(book, wb, model, spec):
    from openpyxl.chart import AreaChart, BarChart, DoughnutChart, LineChart, PieChart, Reference, ScatterChart, Series
    from .chart import layout
    src = book.model(spec.sheet)
    if src is None:
        return None
    ws = wb[src.name]
    lay = layout(src, spec)
    start, last = lay["start"] + 1, spec.r2 + 1
    kind = spec.kind
    ch = {"bar": BarChart, "stacked": BarChart, "line": LineChart, "area": AreaChart, "pie": PieChart,
          "doughnut": DoughnutChart, "scatter": ScatterChart}[kind]()
    if kind == "bar":
        ch.type, ch.grouping = "col", "clustered"
    elif kind == "stacked":
        ch.type, ch.grouping, ch.overlap = "col", "stacked", 100
    elif kind == "area":
        ch.grouping = "standard"
    if spec.title:
        ch.title = spec.title
    if kind not in ("pie", "doughnut"):
        if spec.x_title:
            ch.x_axis.title = spec.x_title
        if spec.y_title:
            ch.y_axis.title = spec.y_title
        ch.x_axis.delete = False
        ch.y_axis.delete = False
    cats = Reference(ws, min_col=lay["lab_col"] + 1, min_row=start, max_row=last) if lay["lab_col"] is not None else None
    for c in lay["cols"]:
        if kind == "scatter":
            xs = Reference(ws, min_col=(lay["lab_col"] if lay["lab_col"] is not None else spec.c1) + 1, min_row=start, max_row=last)
            ys = Reference(ws, min_col=c + 1, min_row=start, max_row=last)
            se = Series(ys, xs, title=str(src.sheet.display_value(spec.r1, c)) if lay["head"] else None)
            se.marker.symbol = "circle"
            se.marker.size = 7
            se.marker.graphicalProperties.solidFill = ["2e9bff", "ff8a1f", "12b76a", "7a5af8", "f04438"][len(ch.series) % 5]
            se.graphicalProperties.line.noFill = True
            ch.series.append(se)
        else:
            ref = Reference(ws, min_col=c + 1, min_row=start - (1 if lay["head"] else 0), max_row=last)
            ch.add_data(ref, titles_from_data=lay["head"])
    if cats is not None and kind != "scatter":
        ch.set_categories(cats)
    if spec.data_labels:
        from openpyxl.chart.label import DataLabelList
        ch.dataLabels = DataLabelList()
        ch.dataLabels.showVal = True
    if spec.trend and kind in ("bar", "line", "scatter", "area"):
        from openpyxl.chart.trendline import Trendline
        for se in ch.series:
            se.trendline = Trendline(trendlineType="linear", dispEq=False, dispRSqr=False)
    if spec.combo and kind in ("bar", "stacked") and len(ch.series) >= 2:
        last = ch.series.pop()
        ln = LineChart()
        ln.series.append(last)
        if spec.secondary:
            ln.y_axis.axId = 200
            ln.y_axis.crosses = "max"
            ln.y_axis.delete = False
        ch = ch + ln if False else ch                                      # (merged below)
        ch += ln
    ch.width, ch.height = spec.w / 37.8, spec.h / 37.8                    # pixels -> cm
    return ch


def _text(t) -> str:
    try:
        return "".join(r.t for p in t.tx.rich.p for r in (p.r or []))
    except Exception:
        return ""


def _ref_box(f: str):
    """'Sheet1'!$B$2:$B$5 -> (sheet, r1, c1, r2, c2) zero-based."""
    sheet, _, rng = f.rpartition("!")
    c1, r1, c2, r2 = range_boundaries(rng.replace("$", ""))
    return sheet.strip("'"), r1 - 1, c1 - 1, r2 - 1, c2 - 1


def _load_charts(book, ws, model) -> None:
    from .chart import ChartSpec
    for ch in getattr(ws, "_charts", []):
        try:
            name = type(ch).__name__
            kind = {"BarChart": "bar", "LineChart": "line", "AreaChart": "area", "PieChart": "pie", "DoughnutChart": "doughnut",
                    "ScatterChart": "scatter"}.get(name)
            if kind is None:
                continue
            if kind == "bar" and getattr(ch, "grouping", "") in ("stacked", "percentStacked"):
                kind = "stacked"
            boxes, cat_box, has_head, has_cat = [], None, False, False
            for se in ch.series:
                vals = se.yVal if kind == "scatter" else se.val
                cats = se.xVal if kind == "scatter" else se.cat
                vref = (vals.numRef or vals.strRef).f if vals is not None else None
                if not vref:
                    continue
                boxes.append(_ref_box(vref))
                if se.tx is not None and se.tx.strRef is not None:
                    has_head = True
                    boxes.append(_ref_box(se.tx.strRef.f))
                if cats is not None:
                    cref = (cats.numRef or cats.strRef)
                    if cref is not None and cref.f:
                        has_cat = True
                        cat_box = _ref_box(cref.f)
                        boxes.append(cat_box)
            if not boxes:
                continue
            sheet = boxes[0][0]
            boxes = [b for b in boxes if b[0] == sheet]
            r1, c1 = min(b[1] for b in boxes), min(b[2] for b in boxes)
            r2, c2 = max(b[3] for b in boxes), max(b[4] for b in boxes)
            fr = ch.anchor._from
            x, y = _pos_from_anchor(model, fr.col, fr.row)
            w = int(ch.anchor.ext.width / 9525) if getattr(ch.anchor, "ext", None) is not None and ch.anchor.ext.width else 480
            h = int(ch.anchor.ext.height / 9525) if getattr(ch.anchor, "ext", None) is not None and ch.anchor.ext.height else 300
            model.charts.append(ChartSpec(kind=kind, sheet=sheet, r1=r1, c1=c1, r2=r2, c2=c2, title=_text(ch.title) if ch.title else "",
                                          x_title=_text(ch.x_axis.title) if kind not in ("pie", "doughnut") and ch.x_axis.title else "",
                                          y_title=_text(ch.y_axis.title) if kind not in ("pie", "doughnut") and ch.y_axis.title else "",
                                          labels="yes" if has_cat else "no", header="yes" if has_head else "no",
                                          x=x + 12, y=y, w=max(220, min(w, 1400)), h=max(150, min(h, 1000))))
        except Exception:
            continue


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
                        numfmt=_numfmt_from_xl(cell.number_format), cur=_currency_from_xl(cell.number_format),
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
        _load_charts(book, ws, model)
    _load_extras(book, wb)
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
