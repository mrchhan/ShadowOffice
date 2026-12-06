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
    def __init__(self, r1: int, c1: int, r2: int, c2: int) -> None:
        self.r1, self.r2 = sorted((r1, r2))
        self.c1, self.c2 = sorted((c1, c2))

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
        return [ctx.value(r, c) for r, c in v.cells()]
    return [v]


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
            return a != b if op == "<>" else a == b
    try:
        return float(cell) == float(crit)
    except (TypeError, ValueError):
        return False


def _round(x: float, d: int) -> float:
    f = 10 ** d
    return math.floor(abs(x) * f + 0.5) / f * (1 if x >= 0 else -1)


def _vlookup(ctx, a):
    key, rng, idx = a[0](ctx), a[1](ctx), int(num(a[2](ctx)))
    exact = len(a) > 3 and not truth(a[3](ctx))
    if not isinstance(rng, Range):
        raise SheetError("#VALUE!")
    if idx < 1 or idx > rng.c2 - rng.c1 + 1:
        raise SheetError("#REF!")
    best = None
    for r in range(rng.r1, rng.r2 + 1):
        v = ctx.value(r, rng.c1)
        if exact or len(a) > 3:
            if text(v).lower() == text(key).lower() or (not isinstance(v, str) and not isinstance(key, str) and v == key):
                return ctx.value(r, rng.c1 + idx - 1)
        else:
            try:
                if num(v) <= num(key):
                    best = r
            except SheetError:
                if text(v).lower() == text(key).lower():
                    return ctx.value(r, rng.c1 + idx - 1)
    if best is not None:
        return ctx.value(best, rng.c1 + idx - 1)
    raise SheetError("#N/A")


def _text_arg(ctx, a, i):
    return text(a[i](ctx))


FUNCS: dict[str, Callable] = {
    "SUM": lambda ctx, a: sum(_numbers(ctx, a)),
    "AVERAGE": lambda ctx, a: (lambda n: sum(n) / len(n) if n else (_ for _ in ()).throw(SheetError("#DIV/0!")))(_numbers(ctx, a)),
    "MIN": lambda ctx, a: min(_numbers(ctx, a) or [0.0]),
    "MAX": lambda ctx, a: max(_numbers(ctx, a) or [0.0]),
    "COUNT": lambda ctx, a: float(len(_numbers(ctx, a))),
    "COUNTA": lambda ctx, a: float(sum(1 for x in a for v in _flat(ctx, x(ctx)) if v not in (None, ""))),
    "MEDIAN": lambda ctx, a: (lambda n: (sorted(n)[len(n) // 2] if len(n) % 2 else (sorted(n)[len(n) // 2 - 1] + sorted(n)[len(n) // 2]) / 2) if n else (_ for _ in ()).throw(SheetError("#NUM!")))(_numbers(ctx, a)),
    "ABS": lambda ctx, a: abs(num(a[0](ctx))),
    "SQRT": lambda ctx, a: math.sqrt(num(a[0](ctx))) if num(a[0](ctx)) >= 0 else (_ for _ in ()).throw(SheetError("#NUM!")),
    "POWER": lambda ctx, a: _pow(num(a[0](ctx)), num(a[1](ctx))),
    "MOD": lambda ctx, a: math.fmod(num(a[0](ctx)), num(a[1](ctx))) % num(a[1](ctx)) if num(a[1](ctx)) else (_ for _ in ()).throw(SheetError("#DIV/0!")),
    "INT": lambda ctx, a: float(math.floor(num(a[0](ctx)))),
    "ROUND": lambda ctx, a: _round(num(a[0](ctx)), int(num(a[1](ctx))) if len(a) > 1 else 0),
    "PI": lambda ctx, a: math.pi,
    "LEN": lambda ctx, a: float(len(_text_arg(ctx, a, 0))),
    "UPPER": lambda ctx, a: _text_arg(ctx, a, 0).upper(),
    "LOWER": lambda ctx, a: _text_arg(ctx, a, 0).lower(),
    "TRIM": lambda ctx, a: " ".join(_text_arg(ctx, a, 0).split()),
    "CONCAT": lambda ctx, a: "".join(text(v) for x in a for v in _flat(ctx, x(ctx))),
    "CONCATENATE": lambda ctx, a: "".join(text(v) for x in a for v in _flat(ctx, x(ctx))),
    "LEFT": lambda ctx, a: _text_arg(ctx, a, 0)[: int(num(a[1](ctx))) if len(a) > 1 else 1],
    "RIGHT": lambda ctx, a: (lambda s, n: s[-n:] if n else "")(_text_arg(ctx, a, 0), int(num(a[1](ctx))) if len(a) > 1 else 1),
    "MID": lambda ctx, a: _text_arg(ctx, a, 0)[int(num(a[1](ctx))) - 1: int(num(a[1](ctx))) - 1 + int(num(a[2](ctx)))],
    "AND": lambda ctx, a: all(truth(v) for x in a for v in _flat(ctx, x(ctx))),
    "OR": lambda ctx, a: any(truth(v) for x in a for v in _flat(ctx, x(ctx))),
    "NOT": lambda ctx, a: not truth(a[0](ctx)),
    "SUMIF": lambda ctx, a: sum(num(ctx.value(*sc)) for rc, sc in zip(a[0](ctx).cells(), (a[2](ctx) if len(a) > 2 else a[0](ctx)).cells()) if _matches(ctx.value(*rc), a[1](ctx)) and isinstance(ctx.value(*sc), (int, float))),
    "COUNTIF": lambda ctx, a: float(sum(1 for rc in a[0](ctx).cells() if _matches(ctx.value(*rc), a[1](ctx)))),
    "VLOOKUP": _vlookup,
    "TODAY": lambda ctx, a: _dt.date.today().isoformat(),
    "NOW": lambda ctx, a: _dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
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
    except (IndexError, TypeError, AttributeError):
        raise SheetError("#VALUE!")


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

    def __init__(self) -> None:
        self.cells: dict[tuple[int, int], Any] = {}
        self._cache: dict[tuple[int, int], Any] = {}
        self._stack: list[tuple[int, int]] = []
        self._compiled: dict[str, Any] = {}

    def set(self, row: int, col: int, raw: Any) -> None:
        if raw is None or raw == "":
            self.cells.pop((row, col), None)
        else:
            self.cells[(row, col)] = raw
        self._cache.clear()

    def raw(self, row: int, col: int) -> Any:
        return self.cells.get((row, col))

    def raw_text(self, row: int, col: int) -> str:
        v = self.raw(row, col)
        return "" if v is None else (text(v) if not isinstance(v, str) else v)

    def invalidate(self) -> None:
        self._cache.clear()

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
    parts = re.split(r'("(?:[^"]|"")*")', f)                          # leave string literals alone
    return "".join(p if p.startswith('"') else re.sub(r"(?<![A-Za-z0-9_])(\$?)([A-Za-z]{1,2})(\$?)(\d{1,4})(?![A-Za-z0-9_(])", sub, p)
                   for p in parts)
