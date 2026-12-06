"""Spreadsheet formula engine. Qt-free, no eval(): a small tokenizer + recursive-descent parser + evaluator.

Supports + - * / ^ & % comparisons, A1 / $A$1 references, ranges, strings, booleans and the common functions
(SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, IF, IFERROR, AND, OR, NOT, ROUND, ABS, SQRT, POWER, MOD, INT, LEN, UPPER, LOWER,
TRIM, CONCAT, CONCATENATE, LEFT, RIGHT, MID, SUMIF, COUNTIF, VLOOKUP, MEDIAN, PI, TODAY, NOW)."""
from __future__ import annotations

import datetime as _dt
import math
import re
from typing import Any, Callable

MAX_ROWS, MAX_COLS = 1000, 52


class SheetError(Exception):
    def __init__(self, code: str) -> None:
        super().__init__(code)
        self.code = code


class ErrorValue(str):
    """A spreadsheet error such as #DIV/0! (a str subclass so it displays directly)."""


def col_to_index(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def index_to_col(i: int) -> str:
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def cell_name(row: int, col: int) -> str:
    return f"{index_to_col(col)}{row + 1}"


_REF = re.compile(r"^\$?([A-Za-z]{1,2})\$?(\d{1,4})$")


def parse_ref(text: str) -> tuple[int, int]:
    m = _REF.match(text)
    if not m:
        raise SheetError("#REF!")
    r, c = int(m.group(2)) - 1, col_to_index(m.group(1))
    if r < 0 or r >= MAX_ROWS or c >= MAX_COLS:
        raise SheetError("#REF!")
    return r, c


_TOKEN = re.compile(r"""\s*(?:
    (?P<num>\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+)|
    (?P<str>"(?:[^"]|"")*")|
    (?P<sref>(?:'[^']+'|[A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Za-z]{1,2}\$?\d{1,4}(?::\$?[A-Za-z]{1,2}\$?\d{1,4})?)|
    (?P<range>\$?[A-Za-z]{1,2}\$?\d{1,4}:\$?[A-Za-z]{1,2}\$?\d{1,4})|
    (?P<ref>\$?[A-Za-z]{1,2}\$?\d{1,4})(?![A-Za-z0-9_(])|
    (?P<name>[A-Za-z_][A-Za-z0-9_.]*)|
    (?P<op><>|<=|>=|[-+*/^&=<>%(),])
)""", re.X)


def tokenize(src: str) -> list[tuple[str, str]]:
    out, pos = [], 0
    src = src.rstrip()
    while pos < len(src):
        m = _TOKEN.match(src, pos)
        if not m or m.end() == pos:
            raise SheetError("#NAME?")
        pos = m.end()
        kind = m.lastgroup
        out.append((kind, m.group(kind)))
    return out


class Range:
    def __init__(self, r1: int, c1: int, r2: int, c2: int, sheet=None) -> None:
        self.r1, self.r2 = sorted((r1, r2))
        self.c1, self.c2 = sorted((c1, c2))
        self.sheet = sheet                      # another sheet of the workbook, or None for the formula's own sheet

    def get(self, ctx, r: int, c: int):
        return (self.sheet or ctx).value(r, c)

    @property
    def rows(self) -> int:
        return self.r2 - self.r1 + 1

    @property
    def cols(self) -> int:
        return self.c2 - self.c1 + 1

    def cells(self):
        for r in range(self.r1, self.r2 + 1):
            for c in range(self.c1, self.c2 + 1):
                yield r, c


def num(v: Any) -> float:
    if isinstance(v, ErrorValue):
        raise SheetError(str(v))
    if v is None or v == "":
        return 0.0
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        raise SheetError("#VALUE!")


def text(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def truth(v: Any) -> bool:
    if isinstance(v, str) and not isinstance(v, ErrorValue):
        if v.upper() in ("TRUE", "FALSE"):
            return v.upper() == "TRUE"
        raise SheetError("#VALUE!")
    return bool(num(v))


class Parser:
    """Parses straight into closures: parse(src) -> callable(ctx) -> value."""

    def __init__(self, src: str) -> None:
        self.toks = tokenize(src)
        self.i = 0

    def peek(self):
        return self.toks[self.i] if self.i < len(self.toks) else (None, None)

    def take(self):
        t = self.peek()
        self.i += 1
        return t

    def expect(self, op: str) -> None:
        if self.take()[1] != op:
            raise SheetError("#NAME?")

    def parse(self):
        node = self.comparison()
        if self.i != len(self.toks):
            raise SheetError("#NAME?")
        return node

    def comparison(self):
        left = self.concat()
        while self.peek()[1] in ("=", "<>", "<", ">", "<=", ">="):
            op = self.take()[1]
            right = self.concat()
            left = self._cmp(op, left, right)
        return left

    @staticmethod
    def _cmp(op, a, b):
        def run(ctx):
            x, y = a(ctx), b(ctx)
            if isinstance(x, str) or isinstance(y, str):
                x, y = text(x).lower(), text(y).lower()
            else:
                x, y = num(x), num(y)
            return {"=": x == y, "<>": x != y, "<": x < y, ">": x > y, "<=": x <= y, ">=": x >= y}[op]
        return run

    def concat(self):
        left = self.additive()
        while self.peek()[1] == "&":
            self.take()
            right = self.additive()
            left = (lambda a, b: lambda ctx: text(a(ctx)) + text(b(ctx)))(left, right)
        return left

    def additive(self):
        left = self.term()
        while self.peek()[1] in ("+", "-"):
            op = self.take()[1]
            right = self.term()
            left = (lambda a, b, o: lambda ctx: num(a(ctx)) + num(b(ctx)) if o == "+" else num(a(ctx)) - num(b(ctx)))(left, right, op)
        return left

    def term(self):
        left = self.power()
        while self.peek()[1] in ("*", "/"):
            op = self.take()[1]
            right = self.power()

            def run(ctx, a=left, b=right, o=op):
                x, y = num(a(ctx)), num(b(ctx))
                if o == "*":
                    return x * y
                if y == 0:
                    raise SheetError("#DIV/0!")
                return x / y
            left = run
        return left

    def power(self):
        base = self.unary()
        while self.peek()[1] == "^":
            self.take()
            exp = self.unary()
            base = (lambda a, b: lambda ctx: _pow(num(a(ctx)), num(b(ctx))))(base, exp)
        return base

    def unary(self):
        if self.peek()[1] == "-":
            self.take()
            inner = self.unary()
            return lambda ctx: -num(inner(ctx))
        if self.peek()[1] == "+":
            self.take()
            return self.unary()
        return self.postfix()

    def postfix(self):
        node = self.primary()
        while self.peek()[1] == "%":
            self.take()
            node = (lambda a: lambda ctx: num(a(ctx)) / 100)(node)
        return node

    def primary(self):
        kind, val = self.take()
        if kind == "num":
            v = float(val)
            return lambda ctx: v
        if kind == "str":
            s = val[1:-1].replace('""', '"')
            return lambda ctx: s
        if kind == "ref":
            r, c = parse_ref(val)
            return lambda ctx: ctx.value(r, c)
        if kind == "sref":
            name, _, rest = val.rpartition("!")
            name = name[1:-1] if name.startswith("'") else name
            if ":" in rest:
                a, b = rest.split(":")
                (r1, c1), (r2, c2) = parse_ref(a), parse_ref(b)
                return lambda ctx: Range(r1, c1, r2, c2, ctx.lookup(name))
            r, c = parse_ref(rest)
            return lambda ctx: ctx.lookup(name).value(r, c)
        if kind == "range":
            a, b = val.split(":")
            (r1, c1), (r2, c2) = parse_ref(a), parse_ref(b)
            rng = Range(r1, c1, r2, c2)
            return lambda ctx: rng
        if kind == "name":
            up = val.upper()
            if self.peek()[1] == "(":
                self.take()
                args = []
                if self.peek()[1] != ")":
                    args.append(self.comparison())
                    while self.peek()[1] == ",":
                        self.take()
                        args.append(self.comparison())
                self.expect(")")
                if up not in FUNCS and up not in LAZY:
                    raise SheetError("#NAME?")
                return lambda ctx: _call(up, args, ctx)
            if up in ("TRUE", "FALSE"):
                return lambda ctx: up == "TRUE"
            raise SheetError("#NAME?")
        if val == "(":
            node = self.comparison()
            self.expect(")")
            return node
        raise SheetError("#NAME?")


def _pow(a: float, b: float) -> float:
    try:
        r = a ** b
    except ZeroDivisionError:
        raise SheetError("#DIV/0!")
    except OverflowError:
        raise SheetError("#NUM!")
    if isinstance(r, complex):
        raise SheetError("#NUM!")
    return r


def _flat(ctx, v) -> list:
    if isinstance(v, Range):
        return [v.get(ctx, r, c) for r, c in v.cells()]
    return [v]


def _pmt(rate: float, nper: float, pv: float, fv: float = 0.0, when: int = 0) -> float:
    if nper == 0:
        raise ZeroDivisionError
    if rate == 0:
        return -(pv + fv) / nper
    g = (1 + rate) ** nper
    return -(rate * (pv * g + fv)) / ((1 + rate * when) * (g - 1))


def _fv(rate: float, nper: float, pmt: float, pv: float = 0.0, when: int = 0) -> float:
    if rate == 0:
        return -(pv + pmt * nper)
    g = (1 + rate) ** nper
    return -(pv * g + pmt * (1 + rate * when) * (g - 1) / rate)


def _pv(rate: float, nper: float, pmt: float, fv: float = 0.0, when: int = 0) -> float:
    if rate == 0:
        return -(fv + pmt * nper)
    g = (1 + rate) ** nper
    return -(fv + pmt * (1 + rate * when) * (g - 1) / rate) / g


def _numbers(ctx, args) -> list[float]:
    out = []
    for a in args:
        v = a(ctx)
        if isinstance(v, Range):                       # cells in ranges: ignore text and blanks, like Excel
            for x in _flat(ctx, v):
                if isinstance(x, ErrorValue):
                    raise SheetError(str(x))
                if isinstance(x, bool) or x is None or x == "":
                    continue
                if isinstance(x, (int, float)):
                    out.append(float(x))
        else:
            out.append(num(v))
    return out


def _matches(cell, crit) -> bool:
    if isinstance(crit, str):
        m = re.match(r"^(<=|>=|<>|<|>|=)?(.*)$", crit)
        op, rhs = m.group(1) or "=", m.group(2)
        try:
            r = float(rhs)
            try:
                c = float(cell) if cell not in (None, "") else None
            except (TypeError, ValueError):
                c = None
            if c is None:
                return op == "<>"
            return {"=": c == r, "<>": c != r, "<": c < r, ">": c > r, "<=": c <= r, ">=": c >= r}[op]
        except ValueError:
            a, b = text(cell).lower(), rhs.lower()
            if "*" in b or "?" in b:
                hit = re.fullmatch(re.escape(b).replace(r"\*", ".*").replace(r"\?", "."), a) is not None
                return not hit if op == "<>" else hit
            return a != b if op == "<>" else a == b
    try:
        return float(cell) == float(crit)
    except (TypeError, ValueError):
        return False


def _round(x: float, d: int, mode: str = "half") -> float:
    f = 10 ** d
    if mode == "up":
        return math.ceil(abs(x) * f - 1e-12) / f * (1 if x >= 0 else -1)
    if mode == "down":
        return math.floor(abs(x) * f + 1e-12) / f * (1 if x >= 0 else -1)
    return math.floor(abs(x) * f + 0.5) / f * (1 if x >= 0 else -1)


def _rng(v) -> Range:
    if not isinstance(v, Range):
        raise SheetError("#VALUE!")
    return v


def _crit_pairs(ctx, a, first: int):
    pairs = []
    for i in range(first, len(a), 2):
        pairs.append((_rng(a[i](ctx)), a[i + 1](ctx)))
    return pairs


def _rows_matching(ctx, pairs):
    base = pairs[0][0]
    for i in range(base.rows * base.cols):
        ok = True
        for rg, crit in pairs:
            if rg.rows * rg.cols != base.rows * base.cols:
                raise SheetError("#VALUE!")
            r, c = divmod(i, rg.cols)
            if not _matches(rg.get(ctx, rg.r1 + r, rg.c1 + c), crit):
                ok = False
                break
        if ok:
            yield i


def _nth(ctx, rg: Range, i: int):
    r, c = divmod(i, rg.cols)
    return rg.get(ctx, rg.r1 + r, rg.c1 + c)


def _is_num(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _sumifs(ctx, a):
    sr = _rng(a[0](ctx))
    pairs = _crit_pairs(ctx, a, 1)
    if sr.rows * sr.cols != pairs[0][0].rows * pairs[0][0].cols:
        raise SheetError("#VALUE!")
    return sum(float(v) for i in _rows_matching(ctx, pairs) if _is_num(v := _nth(ctx, sr, i)))


def _sumif(ctx, a):
    rg = _rng(a[0](ctx))
    sr = _rng(a[2](ctx)) if len(a) > 2 else rg
    return sum(float(v) for i in _rows_matching(ctx, [(rg, a[1](ctx))]) if _is_num(v := _nth(ctx, sr, i)))


def _averageif(ctx, a):
    rg = _rng(a[0](ctx))
    sr = _rng(a[2](ctx)) if len(a) > 2 else rg
    vals = [float(v) for i in _rows_matching(ctx, [(rg, a[1](ctx))]) if _is_num(v := _nth(ctx, sr, i))]
    if not vals:
        raise SheetError("#DIV/0!")
    return sum(vals) / len(vals)


def _countifs(ctx, a):
    return float(sum(1 for _ in _rows_matching(ctx, _crit_pairs(ctx, a, 0))))


def _vlookup(ctx, a):
    key, rng, idx = a[0](ctx), _rng(a[1](ctx)), int(num(a[2](ctx)))
    approx = len(a) < 4 or truth(a[3](ctx))
    if idx < 1 or idx > rng.cols:
        raise SheetError("#REF!")
    best = None
    for r in range(rng.r1, rng.r2 + 1):
        v = rng.get(ctx, r, rng.c1)
        if not approx:
            if _eq(v, key):
                return rng.get(ctx, r, rng.c1 + idx - 1)
        else:
            try:
                if num(v) <= num(key):
                    best = r
            except SheetError:
                if _eq(v, key):
                    return rng.get(ctx, r, rng.c1 + idx - 1)
    if best is not None:
        return rng.get(ctx, best, rng.c1 + idx - 1)
    raise SheetError("#N/A")


def _eq(x, y) -> bool:
    if isinstance(x, str) or isinstance(y, str):
        return text(x).lower() == text(y).lower()
    try:
        return num(x) == num(y)
    except SheetError:
        return False


def _match(ctx, a):
    key, rng = a[0](ctx), _rng(a[1](ctx))
    mode = int(num(a[2](ctx))) if len(a) > 2 else 1
    n = rng.rows * rng.cols
    vals = [_nth(ctx, rng, i) for i in range(n)]
    if mode == 0:
        for i, v in enumerate(vals):
            if _eq(v, key):
                return float(i + 1)
        raise SheetError("#N/A")
    best = None
    for i, v in enumerate(vals):
        try:
            ok = num(v) <= num(key) if mode == 1 else num(v) >= num(key)
        except SheetError:
            ok = False
        if ok:
            best = i
    if best is None:
        raise SheetError("#N/A")
    return float(best + 1)


def _index(ctx, a):
    rng = _rng(a[0](ctx))
    r = int(num(a[1](ctx))) if len(a) > 1 else 1
    c = int(num(a[2](ctx))) if len(a) > 2 else 1
    if rng.rows == 1 and len(a) == 2:
        r, c = 1, r
    if r < 1 or c < 1 or r > rng.rows or c > rng.cols:
        raise SheetError("#REF!")
    return rng.get(ctx, rng.r1 + r - 1, rng.c1 + c - 1)


def _xlookup(ctx, a):
    key, look, ret = a[0](ctx), _rng(a[1](ctx)), _rng(a[2](ctx))
    n = look.rows * look.cols
    if n != ret.rows * ret.cols:
        raise SheetError("#VALUE!")
    for i in range(n):
        if _eq(_nth(ctx, look, i), key):
            return _nth(ctx, ret, i)
    if len(a) > 3:
        return a[3](ctx)
    raise SheetError("#N/A")


def _large_small(ctx, a, largest: bool):
    vals = sorted(_numbers(ctx, [a[0]]), reverse=largest)
    k = int(num(a[1](ctx)))
    if k < 1 or k > len(vals):
        raise SheetError("#NUM!")
    return vals[k - 1]


def _rank(ctx, a):
    x = num(a[0](ctx))
    vals = _numbers(ctx, [a[1]])
    asc = len(a) > 2 and num(a[2](ctx)) != 0
    if x not in vals:
        raise SheetError("#N/A")
    return float(1 + sum(1 for v in vals if (v < x if asc else v > x)))


def _var(ctx, a, sample=True, root=False):
    n = _numbers(ctx, a)
    if len(n) < (2 if sample else 1):
        raise SheetError("#DIV/0!")
    m = sum(n) / len(n)
    v = sum((x - m) ** 2 for x in n) / (len(n) - (1 if sample else 0))
    return math.sqrt(v) if root else v


def _sumproduct(ctx, a):
    rs = [_rng(x(ctx)) for x in a]
    n = rs[0].rows * rs[0].cols
    if any(r.rows * r.cols != n for r in rs):
        raise SheetError("#VALUE!")
    tot = 0.0
    for i in range(n):
        p = 1.0
        for r in rs:
            v = _nth(ctx, r, i)
            p *= float(v) if _is_num(v) else 0.0
        tot += p
    return tot


_EPOCH = _dt.date(1899, 12, 30)


class DateValue(float):
    """A date / date-time result (Excel serial number) that displays as a date."""


def _to_date(v) -> _dt.date:
    if isinstance(v, str) and not isinstance(v, ErrorValue):
        try:
            return _dt.date.fromisoformat(v.strip()[:10])
        except ValueError:
            raise SheetError("#VALUE!")
    try:
        return _EPOCH + _dt.timedelta(days=int(math.floor(num(v))))
    except OverflowError:
        raise SheetError("#NUM!")


def _date(y, m, d) -> DateValue:
    y, m, d = int(y), int(m), int(d)
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    try:
        base = _dt.date(y, m, 1)
    except ValueError:
        raise SheetError("#NUM!")
    return DateValue((base - _EPOCH).days + d - 1)


def _text_fmt(v, fmt: str) -> str:
    f = fmt.strip()
    low = f.lower()
    if re.search(r"[ymd]", low) and not re.search(r"[#0]", f):
        d = _to_date(v)
        out = low.replace("yyyy", "%Y").replace("yy", "%y").replace("mmmm", "%B").replace("mmm", "%b").replace("mm", "%m").replace("dd", "%d")
        out = re.sub(r"(?<!%)\bm\b", str(d.month), out)
        out = re.sub(r"(?<!%)\bd\b", str(d.day), out)
        return d.strftime(out)
    x = num(v)
    pct = f.endswith("%")
    if pct:
        x *= 100
        f = f[:-1]
    dec = len(f.split(".")[1].replace("%", "")) if "." in f else 0
    body = f"{x:,.{dec}f}" if "," in f else f"{x:.{dec}f}"
    pre = re.match(r"^[^#0,.]*", f).group(0)
    return pre + body + ("%" if pct else "")


def _find(ctx, a, ci: bool):
    needle, hay = text(a[0](ctx)), text(a[1](ctx))
    start = int(num(a[2](ctx))) - 1 if len(a) > 2 else 0
    if ci:
        needle, hay = needle.lower(), hay.lower()
    i = hay.find(needle, max(start, 0))
    if i < 0:
        raise SheetError("#VALUE!")
    return float(i + 1)


def _subst(ctx, a):
    s, old, new = text(a[0](ctx)), text(a[1](ctx)), text(a[2](ctx))
    if len(a) > 3:
        n, pos, out = int(num(a[3](ctx))), -1, s
        for _ in range(n):
            pos = s.find(old, pos + 1)
            if pos < 0 or not old:
                return s
        return s[:pos] + new + s[pos + len(old):]
    return s.replace(old, new) if old else s


def _textjoin(ctx, a):
    delim, skip = text(a[0](ctx)), truth(a[1](ctx))
    parts = [text(v) for x in a[2:] for v in _flat(ctx, x(ctx))]
    return delim.join(p for p in parts if not (skip and p == ""))


def _iserror(ctx, a):
    try:
        return isinstance(a[0](ctx), ErrorValue)
    except SheetError:
        return True


def _ifna(ctx, a):
    try:
        v = a[0](ctx)
        return a[1](ctx) if isinstance(v, ErrorValue) and str(v) == "#N/A" else v
    except SheetError as e:
        if e.code == "#N/A":
            return a[1](ctx)
        raise


def _t(ctx, a, i=0):
    return text(a[i](ctx))


def _n(ctx, a, i=0):
    return num(a[i](ctx))


def _ceil(x, s):
    return math.ceil(x / s - 1e-12) * s if s else 0.0


def _floor(x, s):
    return math.floor(x / s + 1e-12) * s if s else 0.0


def _mod(x, y):
    if not y:
        raise SheetError("#DIV/0!")
    return x - y * math.floor(x / y)


def _sqrt(x):
    if x < 0:
        raise SheetError("#NUM!")
    return math.sqrt(x)


def _ln(x):
    if x <= 0:
        raise SheetError("#NUM!")
    return math.log(x)


def _avg(ctx, a):
    n = _numbers(ctx, a)
    if not n:
        raise SheetError("#DIV/0!")
    return sum(n) / len(n)


def _median(ctx, a):
    n = sorted(_numbers(ctx, a))
    if not n:
        raise SheetError("#NUM!")
    m = len(n) // 2
    return n[m] if len(n) % 2 else (n[m - 1] + n[m]) / 2


FUNCS: dict[str, Callable] = {
    # math & statistics
    "SUM": lambda ctx, a: sum(_numbers(ctx, a)),
    "PRODUCT": lambda ctx, a: math.prod(_numbers(ctx, a)),
    "SUMPRODUCT": _sumproduct,
    "AVERAGE": _avg,
    "MIN": lambda ctx, a: min(_numbers(ctx, a) or [0.0]),
    "MAX": lambda ctx, a: max(_numbers(ctx, a) or [0.0]),
    "COUNT": lambda ctx, a: float(len(_numbers(ctx, a))),
    "COUNTA": lambda ctx, a: float(sum(1 for x in a for v in _flat(ctx, x(ctx)) if v not in (None, ""))),
    "COUNTBLANK": lambda ctx, a: float(sum(1 for x in a for v in _flat(ctx, x(ctx)) if v in (None, ""))),
    "MEDIAN": _median,
    "LARGE": lambda ctx, a: _large_small(ctx, a, True),
    "SMALL": lambda ctx, a: _large_small(ctx, a, False),
    "RANK": _rank,
    "STDEV": lambda ctx, a: _var(ctx, a, True, True),
    "STDEVP": lambda ctx, a: _var(ctx, a, False, True),
    "VAR": lambda ctx, a: _var(ctx, a, True),
    "VARP": lambda ctx, a: _var(ctx, a, False),
    "ABS": lambda ctx, a: abs(_n(ctx, a)),
    "SIGN": lambda ctx, a: float((_n(ctx, a) > 0) - (_n(ctx, a) < 0)),
    "SQRT": lambda ctx, a: _sqrt(_n(ctx, a)),
    "POWER": lambda ctx, a: _pow(_n(ctx, a), _n(ctx, a, 1)),
    "EXP": lambda ctx, a: math.exp(_n(ctx, a)),
    "LN": lambda ctx, a: _ln(_n(ctx, a)),
    "LOG10": lambda ctx, a: _ln(_n(ctx, a)) / math.log(10),
    "LOG": lambda ctx, a: _ln(_n(ctx, a)) / (_ln(_n(ctx, a, 1)) if len(a) > 1 else math.log(10)),
    "MOD": lambda ctx, a: _mod(_n(ctx, a), _n(ctx, a, 1)),
    "INT": lambda ctx, a: float(math.floor(_n(ctx, a))),
    "TRUNC": lambda ctx, a: _round(_n(ctx, a), int(_n(ctx, a, 1)) if len(a) > 1 else 0, "down"),
    "ROUND": lambda ctx, a: _round(_n(ctx, a), int(_n(ctx, a, 1)) if len(a) > 1 else 0),
    "ROUNDUP": lambda ctx, a: _round(_n(ctx, a), int(_n(ctx, a, 1)) if len(a) > 1 else 0, "up"),
    "ROUNDDOWN": lambda ctx, a: _round(_n(ctx, a), int(_n(ctx, a, 1)) if len(a) > 1 else 0, "down"),
    "CEILING": lambda ctx, a: _ceil(_n(ctx, a), _n(ctx, a, 1) if len(a) > 1 else 1),
    "FLOOR": lambda ctx, a: _floor(_n(ctx, a), _n(ctx, a, 1) if len(a) > 1 else 1),
    "PI": lambda ctx, a: math.pi,
    # finance
    "PMT": lambda ctx, a: _pmt(_n(ctx, a), _n(ctx, a, 1), _n(ctx, a, 2), _n(ctx, a, 3) if len(a) > 3 else 0.0, int(_n(ctx, a, 4)) if len(a) > 4 else 0),
    "FV": lambda ctx, a: _fv(_n(ctx, a), _n(ctx, a, 1), _n(ctx, a, 2), _n(ctx, a, 3) if len(a) > 3 else 0.0, int(_n(ctx, a, 4)) if len(a) > 4 else 0),
    "PV": lambda ctx, a: _pv(_n(ctx, a), _n(ctx, a, 1), _n(ctx, a, 2), _n(ctx, a, 3) if len(a) > 3 else 0.0, int(_n(ctx, a, 4)) if len(a) > 4 else 0),
    "NPV": lambda ctx, a: sum(v / (1 + _n(ctx, a)) ** (i + 1) for i, v in enumerate(_numbers(ctx, a[1:]))),
    # conditional aggregates
    "SUMIF": _sumif, "SUMIFS": _sumifs, "COUNTIF": lambda ctx, a: float(sum(1 for _ in _rows_matching(ctx, [(_rng(a[0](ctx)), a[1](ctx))]))),
    "COUNTIFS": _countifs, "AVERAGEIF": _averageif,
    # lookup
    "VLOOKUP": _vlookup, "XLOOKUP": _xlookup, "INDEX": _index, "MATCH": _match,
    "CHOOSE": lambda ctx, a: a[int(_n(ctx, a)) ](ctx) if 1 <= int(_n(ctx, a)) < len(a) else (_ for _ in ()).throw(SheetError("#VALUE!")),
    "ROWS": lambda ctx, a: float(_rng(a[0](ctx)).rows),
    "COLUMNS": lambda ctx, a: float(_rng(a[0](ctx)).cols),
    # text
    "LEN": lambda ctx, a: float(len(_t(ctx, a))),
    "UPPER": lambda ctx, a: _t(ctx, a).upper(),
    "LOWER": lambda ctx, a: _t(ctx, a).lower(),
    "PROPER": lambda ctx, a: _t(ctx, a).title(),
    "TRIM": lambda ctx, a: " ".join(_t(ctx, a).split()),
    "CONCAT": lambda ctx, a: "".join(text(v) for x in a for v in _flat(ctx, x(ctx))),
    "CONCATENATE": lambda ctx, a: "".join(text(v) for x in a for v in _flat(ctx, x(ctx))),
    "TEXTJOIN": _textjoin,
    "LEFT": lambda ctx, a: _t(ctx, a)[: int(_n(ctx, a, 1)) if len(a) > 1 else 1],
    "RIGHT": lambda ctx, a: (lambda s, n: s[-n:] if n else "")(_t(ctx, a), int(_n(ctx, a, 1)) if len(a) > 1 else 1),
    "MID": lambda ctx, a: _t(ctx, a)[int(_n(ctx, a, 1)) - 1: int(_n(ctx, a, 1)) - 1 + int(_n(ctx, a, 2))],
    "FIND": lambda ctx, a: _find(ctx, a, False),
    "SEARCH": lambda ctx, a: _find(ctx, a, True),
    "SUBSTITUTE": _subst,
    "REPT": lambda ctx, a: _t(ctx, a) * max(0, int(_n(ctx, a, 1))),
    "EXACT": lambda ctx, a: _t(ctx, a) == _t(ctx, a, 1),
    "VALUE": lambda ctx, a: num(a[0](ctx)),
    "TEXT": lambda ctx, a: _text_fmt(a[0](ctx), _t(ctx, a, 1)),
    # logic & information
    "AND": lambda ctx, a: all(truth(v) for x in a for v in _flat(ctx, x(ctx))),
    "OR": lambda ctx, a: any(truth(v) for x in a for v in _flat(ctx, x(ctx))),
    "NOT": lambda ctx, a: not truth(a[0](ctx)),
    "ISBLANK": lambda ctx, a: a[0](ctx) in (None, ""),
    "ISNUMBER": lambda ctx, a: _is_num(a[0](ctx)),
    "ISTEXT": lambda ctx, a: isinstance(a[0](ctx), str) and not isinstance(a[0](ctx), ErrorValue) and a[0](ctx) != "",
    "ISERROR": _iserror, "IFNA": _ifna,
    # dates
    "TODAY": lambda ctx, a: DateValue((_dt.date.today() - _EPOCH).days),
    "NOW": lambda ctx, a: DateValue((_dt.datetime.now() - _dt.datetime(1899, 12, 30)).total_seconds() / 86400),
    "DATE": lambda ctx, a: _date(_n(ctx, a), _n(ctx, a, 1), _n(ctx, a, 2)),
    "YEAR": lambda ctx, a: float(_to_date(a[0](ctx)).year),
    "MONTH": lambda ctx, a: float(_to_date(a[0](ctx)).month),
    "DAY": lambda ctx, a: float(_to_date(a[0](ctx)).day),
    "WEEKDAY": lambda ctx, a: float(_to_date(a[0](ctx)).isoweekday() % 7 + 1),
}
LAZY = {"IF", "IFERROR"}


def _call(name: str, args, ctx):
    if name == "IF":
        if len(args) < 2:
            raise SheetError("#VALUE!")
        if truth(args[0](ctx)):
            return args[1](ctx)
        return args[2](ctx) if len(args) > 2 else False
    if name == "IFERROR":
        try:
            v = args[0](ctx)
            return args[1](ctx) if isinstance(v, ErrorValue) else v
        except SheetError:
            return args[1](ctx)
    try:
        return FUNCS[name](ctx, args)
    except (IndexError, TypeError, AttributeError, ValueError):
        raise SheetError("#VALUE!")
    except OverflowError:
        raise SheetError("#NUM!")


def refs_in(src: str) -> list[tuple[int, int]]:
    """Single-cell references and range corners (used only for tests / dependency hints)."""
    out = []
    for kind, val in tokenize(src):
        if kind == "ref":
            out.append(parse_ref(val))
    return out


def parse_literal(raw: str) -> Any:
    """What a typed (non-formula) entry means: number, bool or text."""
    s = raw.strip()
    if s == "":
        return None
    if s.upper() in ("TRUE", "FALSE"):
        return s.upper() == "TRUE"
    try:
        if re.fullmatch(r"[-+]?(\d[\d,]*\.?\d*|\.\d+)([eE][-+]?\d+)?", s):
            v = float(s.replace(",", ""))
            return int(v) if v.is_integer() and "." not in s and "e" not in s.lower() else v
    except ValueError:
        pass
    if s.endswith("%"):
        try:
            return float(s[:-1].replace(",", "")) / 100
        except ValueError:
            pass
    return raw


class Sheet:
    """Cell store + evaluator. cells maps (row, col) -> raw entry (str starting with '=' for formulas, else a literal)."""

    def __init__(self, name: str = "Sheet1", book: dict | None = None) -> None:
        self.name = name
        self.book = book                      # shared {name: Sheet} of the workbook (for Sheet2!A1 references)
        self.cells: dict[tuple[int, int], Any] = {}
        self._cache: dict[tuple[int, int], Any] = {}
        self._stack: list[tuple[int, int]] = []
        self._compiled: dict[str, Any] = {}

    def lookup(self, name: str) -> "Sheet":
        if name.lower() == self.name.lower():
            return self
        for n, sh in (self.book or {}).items():
            if n.lower() == name.lower():
                return sh
        raise SheetError("#REF!")

    def set(self, row: int, col: int, raw: Any) -> None:
        if raw is None or raw == "":
            self.cells.pop((row, col), None)
        else:
            self.cells[(row, col)] = raw
        self.invalidate()

    def shift_axis(self, axis: int, index: int, count: int) -> None:
        """Insert (count > 0) or delete (count < 0) rows (axis 0) / columns (axis 1) and fix every formula that points here."""
        n = -count
        new: dict[tuple[int, int], Any] = {}
        for key, raw in self.cells.items():
            v = key[axis]
            if count < 0 and index <= v < index + n:
                continue
            nv = v + count if v >= index + (n if count < 0 else 0) else v
            new[(nv, key[1]) if axis == 0 else (key[0], nv)] = raw
        self.cells = new
        for sh in (self.book or {self.name: self}).values():
            for key, raw in list(sh.cells.items()):
                if isinstance(raw, str) and raw.startswith("="):
                    sh.cells[key] = adjust_formula(raw, sh.name, self.name, axis, index, count)
        self.invalidate()

    def raw(self, row: int, col: int) -> Any:
        return self.cells.get((row, col))

    def raw_text(self, row: int, col: int) -> str:
        v = self.raw(row, col)
        return "" if v is None else (text(v) if not isinstance(v, str) else v)

    def invalidate(self) -> None:
        self._cache.clear()
        for sh in (self.book or {}).values():
            sh._cache.clear()

    # context protocol used by compiled formulas
    def value(self, row: int, col: int) -> Any:
        key = (row, col)
        if key in self._cache:
            v = self._cache[key]
            if isinstance(v, ErrorValue):
                raise SheetError(str(v))
            return v
        raw = self.cells.get(key)
        if not (isinstance(raw, str) and raw.startswith("=")):
            v = parse_literal(raw) if isinstance(raw, str) else raw
            self._cache[key] = v
            return v
        if key in self._stack:
            raise SheetError("#CIRC!")
        self._stack.append(key)
        try:
            try:
                fn = self._compiled.get(raw)
                if fn is None:
                    fn = Parser(raw[1:]).parse()
                    self._compiled[raw] = fn
                v = fn(self)
                if isinstance(v, Range):
                    raise SheetError("#VALUE!")
            except SheetError as e:
                self._cache[key] = ErrorValue(e.code)
                raise
            except RecursionError:
                self._cache[key] = ErrorValue("#CIRC!")
                raise SheetError("#CIRC!")
            if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
                self._cache[key] = ErrorValue("#NUM!")
                raise SheetError("#NUM!")
            self._cache[key] = v
            return v
        finally:
            self._stack.pop()

    def display_value(self, row: int, col: int) -> Any:
        try:
            return self.value(row, col)
        except SheetError as e:
            return ErrorValue(e.code)

    def extent(self) -> tuple[int, int]:
        if not self.cells:
            return 0, 0
        return max(r for r, _ in self.cells) + 1, max(c for _, c in self.cells) + 1


def shift_formula(f: str, dr: int, dc: int) -> str:
    """Move relative references when a formula is copied (A1 -> B2 style); $-anchored parts stay."""
    def sub(m):
        cd, col, rd, row = m.group(1), m.group(2), m.group(3), m.group(4)
        c = col_to_index(col) + (0 if cd else dc)
        r = int(row) - 1 + (0 if rd else dr)
        if c < 0 or r < 0 or c >= MAX_COLS or r >= MAX_ROWS:
            return "#REF!"
        return f"{cd}{index_to_col(c)}{rd}{r + 1}"
    parts = re.split(r'("(?:[^"]|"")*"|\'[^\']*\')', f)                # leave string literals and quoted sheet names alone
    return "".join(p if p[:1] in ('"', "'") else re.sub(r"(?<![A-Za-z0-9_])(\$?)([A-Za-z]{1,2})(\$?)(\d{1,4})(?![A-Za-z0-9_(!])", sub, p)
                   for p in parts)


_ADJ = re.compile(r"(?<![A-Za-z0-9_.!'])((?:'[^']+'|[A-Za-z_][A-Za-z0-9_.]*)!)?(\$?)([A-Za-z]{1,2})(\$?)(\d{1,4})"
                  r"(?::(\$?)([A-Za-z]{1,2})(\$?)(\d{1,4}))?(?![A-Za-z0-9_(!])")


def adjust_formula(f: str, owner: str, target: str, axis: int, index: int, count: int) -> str:
    """Rewrite references to `target` sheet after rows (axis 0) / columns (axis 1) were inserted (count > 0) or deleted."""
    n = -count

    def one(v: int):
        if count > 0:
            return v + count if v >= index else v
        if v < index:
            return v
        return None if v < index + n else v - n

    def rng(lo: int, hi: int):
        if count > 0:
            return one(lo), one(hi)
        nlo = lo if lo < index else (index if lo < index + n else lo - n)
        nhi = hi if hi < index else (index - 1 if hi < index + n else hi - n)
        return (None, None) if nlo > nhi else (nlo, nhi)

    def sub(m):
        pre = m.group(1) or ""
        name = pre[:-1].strip("'") if pre else owner
        if name.lower() != target.lower():
            return m.group(0)
        c1d, c1, r1d, r1 = m.group(2), col_to_index(m.group(3)), m.group(4), int(m.group(5)) - 1
        two = m.group(7) is not None
        if two:
            c2d, c2, r2d, r2 = m.group(6), col_to_index(m.group(7)), m.group(8), int(m.group(9)) - 1
        else:
            c2, r2 = c1, r1
        if axis == 0:
            nr1, nr2 = rng(min(r1, r2), max(r1, r2)) if two else (one(r1), one(r1))
            nc1, nc2 = c1, c2
            bad = nr1 is None
        else:
            nc1, nc2 = rng(min(c1, c2), max(c1, c2)) if two else (one(c1), one(c1))
            nr1, nr2 = r1, r2
            bad = nc1 is None
        if bad or nr1 < 0 or nc1 < 0 or nr2 >= MAX_ROWS or nc2 >= MAX_COLS:
            return pre + "#REF!"
        out = f"{c1d}{index_to_col(nc1)}{r1d}{nr1 + 1}"
        if two:
            out += f":{c2d}{index_to_col(nc2)}{r2d}{nr2 + 1}"
        return pre + out
    parts = re.split(r'("(?:[^"]|"")*")', f)
    return "".join(p if p.startswith('"') else _ADJ.sub(sub, p) for p in parts)
