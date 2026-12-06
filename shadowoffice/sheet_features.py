"""Spreadsheet features that are plain data + logic (no widgets): data validation, filters, pivot tables, text to columns,
remove duplicates."""
from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field
from typing import Any

from .formula import ErrorValue

CURRENCIES = {"Dollar ($)": "$", "Euro (€)": "€", "Pound (£)": "£", "Yen (¥)": "¥", "Rupee (₹)": "₹", "Pakistani rupee (Rs)": "Rs ",
              "Australian dollar (A$)": "A$", "UAE dirham (AED)": "AED ", "Saudi riyal (SAR)": "SAR ", "Canadian dollar (C$)": "C$"}

# ------------------------------------------------------------------------------------------------ data validation
VAL_KINDS = {"List (drop-down)": "list", "Whole number": "whole", "Decimal": "decimal", "Text length": "length"}
VAL_OPS = {"between": "between", "not between": "notBetween", "equal to": "equal", "not equal to": "notEqual",
           "greater than": "greaterThan", "less than": "lessThan", "at least": "greaterThanOrEqual", "at most": "lessThanOrEqual"}


@dataclass(frozen=True)
class Validation:
    r1: int
    c1: int
    r2: int
    c2: int
    kind: str                       # list whole decimal length
    op: str = "between"
    v1: str = ""
    v2: str = ""
    items: tuple = ()               # for lists
    msg: str = ""

    def covers(self, r: int, c: int) -> bool:
        return self.r1 <= r <= self.r2 and self.c1 <= c <= self.c2

    def error_text(self) -> str:
        if self.msg:
            return self.msg
        if self.kind == "list":
            return "Choose one of: " + ", ".join(self.items)
        what = {"whole": "a whole number", "decimal": "a number", "length": "text with a length"}[self.kind]
        return f"Enter {what} {self.op_text()}."

    def op_text(self) -> str:
        names = {"between": f"between {self.v1} and {self.v2}", "notBetween": f"not between {self.v1} and {self.v2}",
                 "equal": f"equal to {self.v1}", "notEqual": f"not equal to {self.v1}", "greaterThan": f"greater than {self.v1}",
                 "lessThan": f"less than {self.v1}", "greaterThanOrEqual": f"at least {self.v1}", "lessThanOrEqual": f"at most {self.v1}"}
        return names.get(self.op, "")

    def ok(self, value: Any) -> bool:
        if value is None or value == "":
            return True
        if isinstance(value, str) and value.startswith("="):
            return True
        if self.kind == "list":
            return str(value).strip().lower() in {i.strip().lower() for i in self.items}
        if self.kind == "length":
            x = float(len(str(value)))
        else:
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                return False
            if self.kind == "whole" and float(value) != int(value):
                return False
            x = float(value)
        try:
            a = float(self.v1)
            b = float(self.v2) if self.v2 != "" else a
        except ValueError:
            return True
        lo, hi = min(a, b), max(a, b)
        return {"between": lo <= x <= hi, "notBetween": not lo <= x <= hi, "equal": x == a, "notEqual": x != a,
                "greaterThan": x > a, "lessThan": x < a, "greaterThanOrEqual": x >= a, "lessThanOrEqual": x <= a}.get(self.op, True)


# ------------------------------------------------------------------------------------------------ pivot tables
AGGS = {"Sum": "sum", "Count": "count", "Average": "avg", "Min": "min", "Max": "max"}


@dataclass(frozen=True)
class PivotSpec:
    sheet: str                      # source sheet
    r1: int
    c1: int
    r2: int
    c2: int                         # source range; first row = headers
    row_field: int                  # column offsets inside the range
    col_field: int                  # -1 = none
    val_field: int
    agg: str = "sum"
    totals: bool = True
    out_sheet: str = "Pivot"       # where the result lives
    out_r: int = 0
    out_c: int = 0

    def to_json(self) -> str:
        return json.dumps(asdict(self))

    @staticmethod
    def from_json(s: str) -> "PivotSpec":
        return PivotSpec(**json.loads(s))


def _agg(vals: list, how: str):
    nums = [float(v) for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
    if how == "count":
        return len([v for v in vals if v not in (None, "")])
    if not nums:
        return None
    return {"sum": sum(nums), "avg": sum(nums) / len(nums), "min": min(nums), "max": max(nums)}[how]


def _key(v):
    return "(blank)" if v in (None, "") else (int(v) if isinstance(v, float) and v.is_integer() else v)


def _sort_key(k):
    return (1, 0, str(k).lower()) if isinstance(k, str) else (0, float(k), "")


def compute_pivot(source_model, spec: PivotSpec) -> list[list[Any]]:
    """-> the pivot as a grid of values (first row / first column hold the labels)."""
    sh = source_model.sheet
    rows = list(range(spec.r1 + 1, spec.r2 + 1))
    get = lambda r, off: sh.display_value(r, spec.c1 + off)            # noqa: E731
    heads = [str(get(spec.r1, o) or f"Column {o + 1}") for o in range(spec.c2 - spec.c1 + 1)]
    groups: dict = {}
    for r in rows:
        rk = _key(get(r, spec.row_field))
        ck = _key(get(r, spec.col_field)) if spec.col_field >= 0 else None
        groups.setdefault((rk, ck), []).append(get(r, spec.val_field))
    rkeys = sorted({k[0] for k in groups}, key=_sort_key)
    label = f"{spec.agg.capitalize()} of {heads[spec.val_field]}" if spec.agg != "count" else f"Count of {heads[spec.val_field]}"
    if spec.col_field < 0:
        grid = [[heads[spec.row_field], label]]
        for rk in rkeys:
            grid.append([rk, _agg(groups[(rk, None)], spec.agg)])
        if spec.totals:
            grid.append(["Grand total", _agg([v for vs in groups.values() for v in vs], spec.agg)])
        return grid
    ckeys = sorted({k[1] for k in groups}, key=_sort_key)
    grid = [[f"{heads[spec.row_field]} \\ {heads[spec.col_field]}"] + ckeys + (["Grand total"] if spec.totals else [])]
    for rk in rkeys:
        line = [rk] + [_agg(groups.get((rk, ck), []), spec.agg) for ck in ckeys]
        if spec.totals:
            line.append(_agg([v for ck in ckeys for v in groups.get((rk, ck), [])], spec.agg))
        grid.append(line)
    if spec.totals:
        line = ["Grand total"] + [_agg([v for rk in rkeys for v in groups.get((rk, ck), [])], spec.agg) for ck in ckeys]
        line.append(_agg([v for vs in groups.values() for v in vs], spec.agg))
        grid.append(line)
    return grid


# ------------------------------------------------------------------------------------------------ text tools
def split_text(text: str, delim: str) -> list[str]:
    if text is None:
        return [""]
    if delim == "space":
        return str(text).split()
    d = {"comma": ",", "tab": "\t", "semicolon": ";", "pipe": "|"}.get(delim, delim)
    return [p.strip() for p in str(text).split(d)] if d else [str(text)]


def unique_rows(rows: list[list], key_cols: list[int] | None = None) -> list[list]:
    seen, out = set(), []
    for row in rows:
        key = tuple(str(row[c]).strip().lower() if row[c] is not None else "" for c in (key_cols if key_cols is not None else range(len(row))))
        if key in seen:
            continue
        seen.add(key)
        out.append(row)
    return out
