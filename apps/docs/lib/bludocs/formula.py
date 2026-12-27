"""Excel formulas: parse, check, and compute them, in pure Python.

Blu Docs uses this three ways:
  - the sheet editor shows each formula's value as the person types;
  - a saved .xlsx carries every formula's value as Excel's cached value (so any viewer shows numbers, not blanks),
    while the file still asks Excel to calculate everything again when it opens (fullCalcOnLoad);
  - a formula that comes from Blu's work is parsed and checked first: only the classic Excel functions below, only
    references inside the workbook. Anything else is refused, never written.

Supported: numbers, strings, TRUE/FALSE, error values, cell and range references (A1, $B$2, A1:C9, A:A, 2:2,
Sheet!A1, 'Sheet name'!A1:B2), the operators + - * / ^ & = <> < > <= >= and %, unary - and +, array constants
{1,2;3,4}, and the functions in FUNCTIONS. Values: float, str, bool, None (an empty cell), Error.
"""

from __future__ import annotations

import datetime as _dt
import math
import re
from dataclasses import dataclass
from typing import Callable, Iterable, Protocol

MAX_ROW = 1_048_576
MAX_COL = 16_384


# --- values ------------------------------------------------------------------------------------------------------------

class Error:
    """An Excel error value (#DIV/0! and the rest). Compared by code."""
    CODES = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A")
    __slots__ = ("code",)

    def __init__(self, code: str):
        self.code = code

    def __eq__(self, other):
        return isinstance(other, Error) and other.code == self.code

    def __hash__(self):
        return hash(self.code)

    def __repr__(self):
        return self.code

    __str__ = __repr__


DIV0, VALUE, REF, NAME, NUM, NA, NULL = (Error(c) for c in ("#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!",
                                                              "#N/A", "#NULL!"))


class FormulaError(ValueError):
    """A formula that cannot be parsed, or is not allowed."""


class _Raise(Exception):
    """Carries an Excel error value up through Python calls."""

    def __init__(self, error: Error):
        self.error = error


@dataclass(frozen=True)
class Ref:
    sheet: str | None
    row1: int
    col1: int
    row2: int
    col2: int

    @property
    def single(self) -> bool:
        return self.row1 == self.row2 and self.col1 == self.col2


class Range:
    """The values of a rectangular range (a list of rows), and where it came from."""
    __slots__ = ("rows", "ref")

    def __init__(self, rows: list[list], ref: Ref | None = None):
        self.rows, self.ref = rows, ref

    def flat(self) -> list:
        return [v for row in self.rows for v in row]

    @property
    def height(self):
        return len(self.rows)

    @property
    def width(self):
        return len(self.rows[0]) if self.rows else 0


class Book(Protocol):
    """What the evaluator needs from a workbook."""

    def sheet_names(self) -> list[str]: ...
    def raw(self, sheet: str, row: int, col: int): ...           # value, or a formula string starting with "="
    def extent(self, sheet: str) -> tuple[int, int]: ...         # (max row, max col) in use


# --- references --------------------------------------------------------------------------------------------------------

def col_number(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def col_letters(n: int) -> str:
    out = ""
    while n:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def coordinate(row: int, col: int) -> str:
    return f"{col_letters(col)}{row}"


def quote_sheet(name: str) -> str:
    return name if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", name) and not re.fullmatch(
        r"[A-Za-z]{1,3}\d+", name) else "'" + name.replace("'", "''") + "'"


# --- tokens ------------------------------------------------------------------------------------------------------------

_SHEET = r"(?:'(?:[^']|'')+'|[A-Za-z_ঀ-৿][A-Za-z0-9_.ঀ-৿]*)!"
_CELL = r"\$?[A-Za-z]{1,3}\$?\d{1,7}"
_TOKEN = re.compile(
    r"\s*(?:"
    r"(?P<string>\"(?:[^\"]|\"\")*\")"
    rf"|(?P<ref>(?:{_SHEET})?(?:{_CELL}(?::{_CELL})?|\$?[A-Za-z]{{1,3}}:\$?[A-Za-z]{{1,3}}|\$?\d{{1,7}}:\$?\d{{1,7}}))"
    r"(?![A-Za-z0-9_(.])"
    r"|(?P<number>(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)"
    r"|(?P<error>#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|N/A))"
    r"|(?P<func>[A-Za-z_][A-Za-z0-9_.]*)(?=\s*\()"
    r"|(?P<bool>TRUE|FALSE)(?![A-Za-z0-9_(])"
    r"|(?P<name>[A-Za-z_\\][A-Za-z0-9_.]*)"
    r"|(?P<op><>|<=|>=|[-+*/^&=<>%(),:{};])"
    r")", re.IGNORECASE)


def tokenize(text: str) -> list[tuple[str, str]]:
    tokens, pos = [], 0
    text = text.rstrip()
    while pos < len(text):
        m = _TOKEN.match(text, pos)
        if not m or m.end() == pos:
            raise FormulaError(f"cannot read the formula at: {text[pos:pos + 12]!r}")
        kind = m.lastgroup
        tokens.append((kind, m.group(kind)))
        pos = m.end()
    return tokens


# --- parser (to a small tree of tuples) ----------------------------------------------------------------------------------
#   ("num", float) ("str", s) ("bool", b) ("err", Error) ("ref", Ref) ("name", s) ("array", rows)
#   ("neg", x) ("pct", x) ("bin", op, a, b) ("call", NAME, [args])

_BINARY = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}


def parse_ref(text: str) -> Ref:
    sheet = None
    if "!" in text:
        sheet, text = text.rsplit("!", 1)
        if sheet.startswith("'"):
            sheet = sheet[1:-1].replace("''", "'")
    text = text.replace("$", "").upper()
    first, _, second = text.partition(":")
    second = second or first
    if first.isdigit():                                     # whole rows 2:5
        r1, r2 = int(first), int(second)
        return Ref(sheet, min(r1, r2), 1, max(r1, r2), MAX_COL)
    if first.isalpha():                                     # whole columns A:C
        c1, c2 = col_number(first), col_number(second)
        return Ref(sheet, 1, min(c1, c2), MAX_ROW, max(c1, c2))
    m1 = re.fullmatch(r"([A-Z]+)(\d+)", first)
    m2 = re.fullmatch(r"([A-Z]+)(\d+)", second)
    if not m1 or not m2:
        raise FormulaError(f"not a reference: {text}")
    r1, c1, r2, c2 = int(m1[2]), col_number(m1[1]), int(m2[2]), col_number(m2[1])
    if not (1 <= r1 <= MAX_ROW and 1 <= r2 <= MAX_ROW and 1 <= c1 <= MAX_COL and 1 <= c2 <= MAX_COL):
        raise FormulaError(f"outside the sheet: {text}")
    return Ref(sheet, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2))


class _Parser:
    def __init__(self, tokens):
        self.tokens, self.pos = tokens, 0

    def peek(self):
        return self.tokens[self.pos] if self.pos < len(self.tokens) else (None, None)

    def take(self, value=None):
        token = self.peek()
        if token[0] is None or (value is not None and token[1] != value):
            raise FormulaError(f"expected {value or 'more'} in the formula")
        self.pos += 1
        return token

    def expression(self, least=0):
        left = self.unary()
        while True:
            kind, value = self.peek()
            if kind != "op" or value not in _BINARY or _BINARY[value] < least:
                return left
            self.pos += 1
            right = self.expression(_BINARY[value] + 1)     # every Excel operator is left-associative, ^ too
            left = ("bin", value, left, right)

    def unary(self):
        kind, value = self.peek()
        if kind == "op" and value in "-+":
            self.pos += 1
            inner = self.unary()
            return ("neg", inner) if value == "-" else inner
        return self.postfix()

    def postfix(self):
        node = self.primary()
        while self.peek() == ("op", "%"):
            self.pos += 1
            node = ("pct", node)
        return node

    def primary(self):
        kind, value = self.take()
        if kind == "number":
            return ("num", float(value))
        if kind == "string":
            return ("str", value[1:-1].replace('""', '"'))
        if kind == "bool":
            return ("bool", value.upper() == "TRUE")
        if kind == "error":
            return ("err", Error(value.upper()))
        if kind == "ref":
            return ("ref", parse_ref(value))
        if kind == "name":
            return ("name", value)
        if kind == "func":
            name = value.upper()
            self.take("(")
            args = []
            if self.peek() != ("op", ")"):
                while True:
                    if self.peek() in (("op", ","), ("op", ")")):
                        args.append(("blank",))
                    else:
                        args.append(self.expression())
                    if self.peek() == ("op", ","):
                        self.pos += 1
                        continue
                    break
            self.take(")")
            return ("call", name, args)
        if (kind, value) == ("op", "("):
            node = self.expression()
            self.take(")")
            return node
        if (kind, value) == ("op", "{"):
            rows, row = [], []
            while True:
                sign = 1
                if self.peek() == ("op", "-"):
                    self.pos += 1
                    sign = -1
                k, v = self.take()
                if k == "number":
                    row.append(sign * float(v))
                elif k == "string" and sign == 1:
                    row.append(v[1:-1].replace('""', '"'))
                elif k == "bool" and sign == 1:
                    row.append(v.upper() == "TRUE")
                else:
                    raise FormulaError("an array constant holds only numbers, text and TRUE/FALSE")
                k, v = self.take()
                if v == ",":
                    continue
                rows.append(row)
                row = []
                if v == ";":
                    continue
                if v == "}":
                    break
                raise FormulaError("a broken array constant")
            if len({len(r) for r in rows}) != 1:
                raise FormulaError("an array constant's rows differ in length")
            return ("array", rows)
        raise FormulaError(f"unexpected {value!r} in the formula")


def parse(formula: str):
    """The tree of a formula (with or without its leading '=')."""
    text = formula[1:] if formula.startswith("=") else formula
    if not text.strip():
        raise FormulaError("an empty formula")
    parser = _Parser(tokenize(text))
    node = parser.expression()
    if parser.pos != len(parser.tokens):
        raise FormulaError(f"unexpected {parser.peek()[1]!r} in the formula")
    return node


def walk(node) -> Iterable[tuple]:
    yield node
    kind = node[0]
    if kind in ("neg", "pct"):
        yield from walk(node[1])
    elif kind == "bin":
        yield from walk(node[2])
        yield from walk(node[3])
    elif kind == "call":
        for arg in node[2]:
            yield from walk(arg)


def check(formula: str, sheets: Iterable[str] | None = None) -> None:
    """Refuses (FormulaError) a formula that is not plain Excel this module computes: unknown functions, names,
    references to other workbooks or to sheets not in `sheets`. Used on every formula Blu proposes."""
    if len(formula) > 2000:
        raise FormulaError("a formula over 2000 characters")
    known = {s.lower() for s in sheets} if sheets is not None else None
    for node in walk(parse(formula)):
        if node[0] == "call" and node[1] not in FUNCTIONS:
            raise FormulaError(f"the function {node[1]} is not one Blu Docs writes")
        if node[0] == "name":
            raise FormulaError(f"the name {node[1]} is not a cell or function")
        if node[0] == "ref" and node[1].sheet is not None and known is not None and node[1].sheet.lower() not in known:
            raise FormulaError(f"no sheet called {node[1].sheet}")


# --- coercion ----------------------------------------------------------------------------------------------------------

EPOCH = _dt.datetime(1899, 12, 30)


def date_serial(value) -> float:
    if isinstance(value, _dt.datetime):
        delta = value - EPOCH
    elif isinstance(value, _dt.date):
        delta = _dt.datetime(value.year, value.month, value.day) - EPOCH
    elif isinstance(value, _dt.time):
        return (value.hour * 3600 + value.minute * 60 + value.second) / 86400
    else:
        raise TypeError(value)
    return delta.days + delta.seconds / 86400


def serial_date(serial: float) -> _dt.datetime:
    return EPOCH + _dt.timedelta(days=serial)


def cell_value(raw):
    """A stored cell's value in the evaluator's terms."""
    if isinstance(raw, bool) or raw is None or isinstance(raw, (str, Error)):
        return raw
    if isinstance(raw, (int, float)):
        return float(raw)
    if isinstance(raw, (_dt.date, _dt.datetime, _dt.time)):
        return date_serial(raw)
    if isinstance(raw, _dt.timedelta):
        return raw.total_seconds() / 86400
    return str(raw)


def to_number(value) -> float:
    if isinstance(value, Error):
        raise _Raise(value)
    if value is None:
        return 0.0
    if isinstance(value, bool):
        return 1.0 if value else 0.0
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        text = value.strip().replace(",", "")
        if text.endswith("%"):
            try:
                return float(text[:-1]) / 100
            except ValueError:
                raise _Raise(VALUE) from None
        try:
            return float(text)
        except ValueError:
            pass
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d %b %Y", "%d %B %Y"):
            try:
                return date_serial(_dt.datetime.strptime(text, fmt))
            except ValueError:
                continue
        raise _Raise(VALUE)
    raise _Raise(VALUE)


def to_text(value) -> str:
    if isinstance(value, Error):
        raise _Raise(value)
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        return number_text(value)
    return str(value)


def number_text(value: float) -> str:
    if value == int(value) and abs(value) < 1e15:
        return str(int(value))
    text = f"{value:.15g}"
    return text


def to_bool(value) -> bool:
    if isinstance(value, Error):
        raise _Raise(value)
    if value is None:
        return False
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value != 0
    if isinstance(value, str):
        if value.upper() == "TRUE":
            return True
        if value.upper() == "FALSE":
            return False
    raise _Raise(VALUE)


def scalar(value):
    """A range used where one value is wanted: its top-left (the common case in this module's use)."""
    if isinstance(value, Range):
        if value.height == 0 or value.width == 0:
            raise _Raise(VALUE)
        return value.rows[0][0]
    return value


# --- comparison --------------------------------------------------------------------------------------------------------

def _rank(value):
    # Excel orders numbers < text < logicals; empty compares as 0 or "".
    if isinstance(value, bool):
        return 2
    if isinstance(value, str):
        return 1
    return 0


def compare(a, b) -> int:
    if a is None:
        a = "" if isinstance(b, str) else (False if isinstance(b, bool) else 0.0)
    if b is None:
        b = "" if isinstance(a, str) else (False if isinstance(a, bool) else 0.0)
    ra, rb = _rank(a), _rank(b)
    if ra != rb:
        return -1 if ra < rb else 1
    if isinstance(a, str):
        a, b = a.lower(), b.lower()
    return (a > b) - (a < b)


# --- the evaluator -----------------------------------------------------------------------------------------------------

class Evaluator:
    """Computes formulas of a Book, each cell once (until `clear`), refusing loops with #REF!."""

    def __init__(self, book: Book, today: _dt.date | None = None):
        self.book = book
        self.cache: dict[tuple[str, int, int], object] = {}
        self.busy: set[tuple[str, int, int]] = set()
        self.today = today
        self._trees: dict[str, tuple] = {}

    def clear(self):
        self.cache.clear()

    def tree(self, formula: str):
        node = self._trees.get(formula)
        if node is None:
            node = parse(formula)
            self._trees[formula] = node
        return node

    def sheet_name(self, name: str | None, current: str) -> str:
        if name is None:
            return current
        for one in self.book.sheet_names():
            if one.lower() == name.lower():
                return one
        raise _Raise(REF)

    def cell(self, sheet: str, row: int, col: int):
        key = (sheet, row, col)
        if key in self.cache:
            return self.cache[key]
        raw = self.book.raw(sheet, row, col)
        if isinstance(raw, str) and raw.startswith("=") and len(raw) > 1:
            if key in self.busy:
                return REF
            self.busy.add(key)
            try:
                value = self.formula(raw, sheet)
            finally:
                self.busy.discard(key)
        else:
            value = cell_value(raw)
        self.cache[key] = value
        return value

    def formula(self, formula: str, sheet: str):
        """The value of `formula` as if it were in `sheet`."""
        try:
            node = self.tree(formula)
        except FormulaError:
            return NAME
        try:
            value = self.eval(node, sheet)
        except _Raise as raised:
            return raised.error
        except RecursionError:
            return REF
        value = scalar(value)
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
            return NUM
        return value

    def range(self, ref: Ref, sheet: str) -> Range:
        name = self.sheet_name(ref.sheet, sheet)
        max_row, max_col = self.book.extent(name)
        row2, col2 = min(ref.row2, max(max_row, ref.row1)), min(ref.col2, max(max_col, ref.col1))
        if ref.row2 == MAX_ROW:
            row2 = min(max_row, MAX_ROW)
        if ref.col2 == MAX_COL:
            col2 = min(max_col, MAX_COL)
        rows = [[self.cell(name, r, c) for c in range(ref.col1, col2 + 1)] for r in range(ref.row1, row2 + 1)]
        return Range(rows, Ref(name, ref.row1, ref.col1, row2, col2))

    def eval(self, node, sheet: str):
        kind = node[0]
        if kind == "num":
            return node[1]
        if kind in ("str", "bool"):
            return node[1]
        if kind == "err":
            return node[1]
        if kind == "blank":
            return None
        if kind == "array":
            return Range([list(row) for row in node[1]])
        if kind == "ref":
            ref = node[1]
            if ref.single:
                return self.cell(self.sheet_name(ref.sheet, sheet), ref.row1, ref.col1)
            return self.range(ref, sheet)
        if kind == "name":
            raise _Raise(NAME)
        if kind == "neg":
            return -to_number(scalar(self.eval(node[1], sheet)))
        if kind == "pct":
            return to_number(scalar(self.eval(node[1], sheet))) / 100
        if kind == "bin":
            return self.binary(node[1], scalar(self.eval(node[2], sheet)), scalar(self.eval(node[3], sheet)))
        if kind == "call":
            function = FUNCTIONS.get(node[1])
            if function is None:
                raise _Raise(NAME)
            return function(self, sheet, node[2])
        raise _Raise(VALUE)

    @staticmethod
    def binary(op, a, b):
        if isinstance(a, Error):
            raise _Raise(a)
        if isinstance(b, Error):
            raise _Raise(b)
        if op == "&":
            return to_text(a) + to_text(b)
        if op in ("=", "<>", "<", ">", "<=", ">="):
            c = compare(a, b)
            return {"=": c == 0, "<>": c != 0, "<": c < 0, ">": c > 0, "<=": c <= 0, ">=": c >= 0}[op]
        x, y = to_number(a), to_number(b)
        if op == "+":
            return x + y
        if op == "-":
            return x - y
        if op == "*":
            return x * y
        if op == "/":
            if y == 0:
                raise _Raise(DIV0)
            return x / y
        if op == "^":
            try:
                result = x ** y
            except (OverflowError, ZeroDivisionError):
                raise _Raise(NUM if x != 0 else DIV0) from None
            if isinstance(result, complex):
                raise _Raise(NUM)
            return result
        raise _Raise(VALUE)

    # helpers for functions
    def arg(self, node, sheet):
        return self.eval(node, sheet)

    def values(self, nodes, sheet, numbers_only_from_ranges=True) -> list:
        """Every value of the arguments, ranges flattened (the way SUM and friends see them)."""
        out = []
        for node in nodes:
            value = self.eval(node, sheet)
            if isinstance(value, Range):
                out.extend(("range", v) for v in value.flat())
            else:
                out.append(("direct", value))
        return out


# --- functions ---------------------------------------------------------------------------------------------------------

FUNCTIONS: dict[str, Callable] = {}


def function(*names, low=0, high=None):
    def register(fn):
        for name in names:
            def call(ev, sheet, args, fn=fn, name=name):
                if len(args) < low or (high is not None and len(args) > high):
                    raise _Raise(VALUE)
                return fn(ev, sheet, args)
            FUNCTIONS[name] = call
        return fn
    return register


def _numbers(ev, sheet, args) -> list[float]:
    """Numbers as SUM sees them: from ranges only real numbers (text, TRUE/FALSE and empty cells are skipped);
    arguments given directly are converted (text that is not a number is #VALUE!, an empty argument is 0)."""
    out = []
    for source, value in ev.values(args, sheet):
        if isinstance(value, Error):
            raise _Raise(value)
        if source == "range":
            if isinstance(value, float):
                out.append(value)
        else:
            out.append(to_number(value))
    return out


@function("SUM", low=1)
def _sum(ev, sheet, args):
    return math.fsum(_numbers(ev, sheet, args))


@function("PRODUCT", low=1)
def _product(ev, sheet, args):
    return math.prod(_numbers(ev, sheet, args))


@function("AVERAGE", low=1)
def _average(ev, sheet, args):
    numbers = _numbers(ev, sheet, args)
    if not numbers:
        raise _Raise(DIV0)
    return math.fsum(numbers) / len(numbers)


@function("MIN", low=1)
def _min(ev, sheet, args):
    numbers = _numbers(ev, sheet, args)
    return min(numbers) if numbers else 0.0


@function("MAX", low=1)
def _max(ev, sheet, args):
    numbers = _numbers(ev, sheet, args)
    return max(numbers) if numbers else 0.0


@function("MEDIAN", low=1)
def _median(ev, sheet, args):
    numbers = sorted(_numbers(ev, sheet, args))
    if not numbers:
        raise _Raise(NUM)
    mid = len(numbers) // 2
    return numbers[mid] if len(numbers) % 2 else (numbers[mid - 1] + numbers[mid]) / 2


@function("COUNT", low=1)
def _count(ev, sheet, args):
    """Numbers in ranges; given directly, also TRUE/FALSE and text that reads as a number."""
    n = 0
    for source, value in ev.values(args, sheet):
        if isinstance(value, float):
            n += 1
        elif source == "direct" and isinstance(value, (bool, str)):
            try:
                to_number(value)
                n += 1
            except _Raise:
                pass
    return float(n)


@function("COUNTA", low=1)
def _counta(ev, sheet, args):
    """Cells that are not empty (a formula's "" counts, as in Excel); every argument given directly."""
    return float(sum(1 for source, value in ev.values(args, sheet) if source == "direct" or value is not None))


@function("COUNTBLANK", low=1, high=1)
def _countblank(ev, sheet, args):
    value = ev.eval(args[0], sheet)
    cells = value.flat() if isinstance(value, Range) else [value]
    return float(sum(1 for v in cells if v is None or v == ""))


def _stdev(ev, sheet, args, sample=True, square=False):
    numbers = _numbers(ev, sheet, args)
    n = len(numbers)
    if n < (2 if sample else 1):
        raise _Raise(DIV0)
    mean = math.fsum(numbers) / n
    var = math.fsum((x - mean) ** 2 for x in numbers) / (n - 1 if sample else n)
    return var if square else math.sqrt(var)


FUNCTIONS["STDEV"] = lambda ev, sheet, args: _stdev(ev, sheet, args)
FUNCTIONS["STDEVP"] = lambda ev, sheet, args: _stdev(ev, sheet, args, sample=False)
FUNCTIONS["VAR"] = lambda ev, sheet, args: _stdev(ev, sheet, args, square=True)
FUNCTIONS["VARP"] = lambda ev, sheet, args: _stdev(ev, sheet, args, sample=False, square=True)


def _kth(ev, sheet, args, largest):
    if len(args) != 2:
        raise _Raise(VALUE)
    value = ev.eval(args[0], sheet)
    numbers = [v for v in (value.flat() if isinstance(value, Range) else [to_number(value)]) if
               isinstance(v, float) and not isinstance(v, bool)]
    k = int(to_number(scalar(ev.eval(args[1], sheet))))
    if not 1 <= k <= len(numbers):
        raise _Raise(NUM)
    return sorted(numbers, reverse=largest)[k - 1]


FUNCTIONS["LARGE"] = lambda ev, sheet, args: _kth(ev, sheet, args, True)
FUNCTIONS["SMALL"] = lambda ev, sheet, args: _kth(ev, sheet, args, False)


@function("RANK", low=2, high=3)
def _rank_fn(ev, sheet, args):
    x = to_number(scalar(ev.eval(args[0], sheet)))
    ref = ev.eval(args[1], sheet)
    if not isinstance(ref, Range):
        raise _Raise(VALUE)
    ascending = len(args) > 2 and to_bool(scalar(ev.eval(args[2], sheet)))
    numbers = [v for v in ref.flat() if isinstance(v, float) and not isinstance(v, bool)]
    if x not in numbers:
        raise _Raise(NA)
    return float(1 + sum(1 for v in numbers if (v < x if ascending else v > x)))


def _round(x, digits, mode):
    factor = 10.0 ** digits
    scaled = x * factor
    scaled = float(f"{scaled:.12g}")  # Excel rounds the decimal it shows, not the binary float
    if mode == "near":
        r = math.floor(abs(scaled) + 0.5)
    elif mode == "up":
        r = math.ceil(abs(scaled))
    else:
        r = math.floor(abs(scaled))
    return math.copysign(r, x) / factor if r else 0.0


@function("ROUND", low=2, high=2)
def _round_fn(ev, sheet, args):
    return _round(to_number(scalar(ev.eval(args[0], sheet))), int(to_number(scalar(ev.eval(args[1], sheet)))),
                  "near")


@function("ROUNDUP", low=2, high=2)
def _roundup(ev, sheet, args):
    return _round(to_number(scalar(ev.eval(args[0], sheet))), int(to_number(scalar(ev.eval(args[1], sheet)))), "up")


@function("ROUNDDOWN", low=2, high=2)
def _rounddown(ev, sheet, args):
    return _round(to_number(scalar(ev.eval(args[0], sheet))), int(to_number(scalar(ev.eval(args[1], sheet)))),
                  "down")


def _one_number(fn):
    def call(ev, sheet, args):
        if len(args) != 1:
            raise _Raise(VALUE)
        return fn(to_number(scalar(ev.eval(args[0], sheet))))
    return call


def _sqrt(x):
    if x < 0:
        raise _Raise(NUM)
    return math.sqrt(x)


def _ln(x):
    if x <= 0:
        raise _Raise(NUM)
    return math.log(x)


def _exp(x):
    try:
        return math.exp(x)
    except OverflowError:
        raise _Raise(NUM) from None


FUNCTIONS["ABS"] = _one_number(abs)
FUNCTIONS["INT"] = _one_number(lambda x: float(math.floor(x)))
FUNCTIONS["SQRT"] = _one_number(_sqrt)
FUNCTIONS["SIGN"] = _one_number(lambda x: float((x > 0) - (x < 0)))
FUNCTIONS["EXP"] = _one_number(_exp)
FUNCTIONS["LN"] = _one_number(_ln)


@function("PI", high=0)
def _pi(ev, sheet, args):
    return math.pi


@function("MOD", low=2, high=2)
def _mod(ev, sheet, args):
    x, y = to_number(scalar(ev.eval(args[0], sheet))), to_number(scalar(ev.eval(args[1], sheet)))
    if y == 0:
        raise _Raise(DIV0)
    return x - y * math.floor(x / y)


@function("POWER", low=2, high=2)
def _power(ev, sheet, args):
    return Evaluator.binary("^", scalar(ev.eval(args[0], sheet)), scalar(ev.eval(args[1], sheet)))


def _multiple(ev, sheet, args, up):
    x = to_number(scalar(ev.eval(args[0], sheet)))
    m = to_number(scalar(ev.eval(args[1], sheet))) if len(args) > 1 else 1.0
    if m == 0:
        return 0.0
    if x > 0 and m < 0:
        raise _Raise(NUM)
    q = x / m
    q = float(f"{q:.12g}")
    return (math.ceil(q) if up else math.floor(q)) * m


FUNCTIONS["CEILING"] = lambda ev, sheet, args: _multiple(ev, sheet, args, True)
FUNCTIONS["FLOOR"] = lambda ev, sheet, args: _multiple(ev, sheet, args, False)


@function("SUMPRODUCT", low=1)
def _sumproduct(ev, sheet, args):
    arrays = []
    for node in args:
        value = ev.eval(node, sheet)
        arrays.append(value.flat() if isinstance(value, Range) else [value])
    if len({len(a) for a in arrays}) != 1:
        raise _Raise(VALUE)
    total = 0.0
    for items in zip(*arrays):
        product = 1.0
        for v in items:
            if isinstance(v, Error):
                raise _Raise(v)
            product *= v if isinstance(v, float) and not isinstance(v, bool) else 0.0
        total += product
    return total


# criteria (SUMIF, COUNTIF, ...)

def _criterion(criteria) -> Callable[[object], bool]:
    if isinstance(criteria, Error):
        raise _Raise(criteria)
    if isinstance(criteria, (float, bool)) or criteria is None:
        target = criteria if criteria is not None else 0.0
        return lambda v: v is not None and not isinstance(v, str) and compare(v, target) == 0 or (
            isinstance(v, str) and _maybe_number(v) == target)
    text = str(criteria)
    op = "="
    for candidate in ("<>", "<=", ">=", "=", "<", ">"):
        if text.startswith(candidate):
            op, text = candidate, text[len(candidate):]
            break
    number = _maybe_number(text)
    if number is not None:
        def test(v, op=op, number=number):
            if isinstance(v, bool) or v is None:
                return op == "<>"
            if isinstance(v, str):
                v = _maybe_number(v)
                if v is None:
                    return op == "<>"
            c = compare(v, number)
            return {"=": c == 0, "<>": c != 0, "<": c < 0, ">": c > 0, "<=": c <= 0, ">=": c >= 0}[op]
        return test
    if op in ("=", "<>"):
        if text == "":
            return (lambda v: v is None or v == "") if op == "=" else (lambda v: not (v is None or v == ""))
        pattern = _wildcard(text)
        if op == "=":
            return lambda v: isinstance(v, str) and bool(pattern.fullmatch(v))
        return lambda v: not (isinstance(v, str) and pattern.fullmatch(v))

    def text_test(v, op=op, text=text):
        if not isinstance(v, str):
            return False
        c = compare(v, text)
        return {"<": c < 0, ">": c > 0, "<=": c <= 0, ">=": c >= 0}[op]
    return text_test


def _maybe_number(text):
    try:
        return float(str(text).strip().replace(",", ""))
    except ValueError:
        return None


def _range_arg(ev, node, sheet) -> Range:
    value = ev.eval(node, sheet)
    if not isinstance(value, Range):
        if node[0] == "ref":
            return Range([[value]], node[1])
        raise _Raise(VALUE)
    return value


def _conditional(ev, sheet, pairs, target: Range | None):
    ranges = [(_range_arg(ev, rnode, sheet), _criterion(scalar(ev.eval(cnode, sheet)))) for rnode, cnode in pairs]
    shape = (ranges[0][0].height, ranges[0][0].width)
    if any((r.height, r.width) != shape for r, _ in ranges):
        raise _Raise(VALUE)
    picked = []
    for i in range(shape[0]):
        for j in range(shape[1]):
            if all(test(r.rows[i][j]) for r, test in ranges):
                picked.append((i, j))
    return picked


def _target(ev, node, sheet, like: Range) -> Range:
    """SUMIF's sum_range: same size as the criteria range, from its top-left (as Excel does)."""
    value = _range_arg(ev, node, sheet)
    if (value.height, value.width) == (like.height, like.width) or value.ref is None:
        return value
    ref = value.ref
    return ev.range(Ref(ref.sheet, ref.row1, ref.col1, ref.row1 + like.height - 1, ref.col1 + like.width - 1), sheet)


@function("SUMIF", low=2, high=3)
def _sumif(ev, sheet, args):
    criteria_range = _range_arg(ev, args[0], sheet)
    picked = _conditional(ev, sheet, [(args[0], args[1])], None)
    values = _target(ev, args[2], sheet, criteria_range) if len(args) > 2 else criteria_range
    return math.fsum(v for i, j in picked for v in [values.rows[i][j]] if isinstance(v, float) and
                     not isinstance(v, bool))


@function("COUNTIF", low=2, high=2)
def _countif(ev, sheet, args):
    return float(len(_conditional(ev, sheet, [(args[0], args[1])], None)))


@function("AVERAGEIF", low=2, high=3)
def _averageif(ev, sheet, args):
    criteria_range = _range_arg(ev, args[0], sheet)
    picked = _conditional(ev, sheet, [(args[0], args[1])], None)
    values = _target(ev, args[2], sheet, criteria_range) if len(args) > 2 else criteria_range
    numbers = [v for i, j in picked for v in [values.rows[i][j]] if isinstance(v, float) and not isinstance(v, bool)]
    if not numbers:
        raise _Raise(DIV0)
    return math.fsum(numbers) / len(numbers)


def _pairs(args):
    if len(args) % 2:
        raise _Raise(VALUE)
    return [(args[i], args[i + 1]) for i in range(0, len(args), 2)]


@function("SUMIFS", low=3)
def _sumifs(ev, sheet, args):
    values = _range_arg(ev, args[0], sheet)
    picked = _conditional(ev, sheet, _pairs(args[1:]), values)
    if (values.height, values.width) != (_range_arg(ev, args[1], sheet).height, _range_arg(ev, args[1], sheet).width):
        raise _Raise(VALUE)
    return math.fsum(v for i, j in picked for v in [values.rows[i][j]] if isinstance(v, float) and
                     not isinstance(v, bool))


@function("COUNTIFS", low=2)
def _countifs(ev, sheet, args):
    return float(len(_conditional(ev, sheet, _pairs(args), None)))


@function("AVERAGEIFS", low=3)
def _averageifs(ev, sheet, args):
    values = _range_arg(ev, args[0], sheet)
    picked = _conditional(ev, sheet, _pairs(args[1:]), values)
    numbers = [v for i, j in picked for v in [values.rows[i][j]] if isinstance(v, float) and not isinstance(v, bool)]
    if not numbers:
        raise _Raise(DIV0)
    return math.fsum(numbers) / len(numbers)


# logic

@function("IF", low=2, high=3)
def _if(ev, sheet, args):
    """Only the branch taken is computed. An empty branch (IF(x,,1)) is 0; no third argument is FALSE."""
    branch = 1 if to_bool(scalar(ev.eval(args[0], sheet))) else 2
    if branch >= len(args):
        return False
    return 0.0 if args[branch][0] == "blank" else ev.eval(args[branch], sheet)


@function("IFERROR", low=2, high=2)
def _iferror(ev, sheet, args):
    try:
        value = scalar(ev.eval(args[0], sheet))
    except _Raise:
        return ev.eval(args[1], sheet)
    return ev.eval(args[1], sheet) if isinstance(value, Error) else value


@function("IFNA", low=2, high=2)
def _ifna(ev, sheet, args):
    try:
        value = scalar(ev.eval(args[0], sheet))
    except _Raise as raised:
        if raised.error == NA:
            return ev.eval(args[1], sheet)
        raise
    return ev.eval(args[1], sheet) if value == NA else value


def _logicals(ev, sheet, args):
    out = []
    for source, value in ev.values(args, sheet):
        if isinstance(value, Error):
            raise _Raise(value)
        if source == "range" and (value is None or isinstance(value, str)):
            continue
        out.append(to_bool(value))
    if not out:
        raise _Raise(VALUE)
    return out


FUNCTIONS["AND"] = lambda ev, sheet, args: all(_logicals(ev, sheet, args))
FUNCTIONS["OR"] = lambda ev, sheet, args: any(_logicals(ev, sheet, args))


@function("NOT", low=1, high=1)
def _not(ev, sheet, args):
    return not to_bool(scalar(ev.eval(args[0], sheet)))


@function("TRUE", high=0)
def _true(ev, sheet, args):
    return True


@function("FALSE", high=0)
def _false(ev, sheet, args):
    return False


@function("CHOOSE", low=2)
def _choose(ev, sheet, args):
    index = int(to_number(scalar(ev.eval(args[0], sheet))))
    if not 1 <= index < len(args):
        raise _Raise(VALUE)
    return ev.eval(args[index], sheet)


@function("NA", high=0)
def _na(ev, sheet, args):
    return NA


def _is(test):
    def fn(ev, sheet, args):
        if len(args) != 1:
            raise _Raise(VALUE)
        try:
            value = scalar(ev.eval(args[0], sheet))
        except _Raise as raised:
            value = raised.error
        return test(value)
    return fn


FUNCTIONS["ISBLANK"] = _is(lambda v: v is None)
FUNCTIONS["ISNUMBER"] = _is(lambda v: isinstance(v, float) and not isinstance(v, bool))
FUNCTIONS["ISTEXT"] = _is(lambda v: isinstance(v, str))
FUNCTIONS["ISERROR"] = _is(lambda v: isinstance(v, Error))
FUNCTIONS["ISNA"] = _is(lambda v: v == NA)
FUNCTIONS["ISLOGICAL"] = _is(lambda v: isinstance(v, bool))


# lookup

@function("VLOOKUP", low=3, high=4)
def _vlookup(ev, sheet, args):
    return _lookup(ev, sheet, args, vertical=True)


@function("HLOOKUP", low=3, high=4)
def _hlookup(ev, sheet, args):
    return _lookup(ev, sheet, args, vertical=False)


def _lookup(ev, sheet, args, vertical):
    key = scalar(ev.eval(args[0], sheet))
    if isinstance(key, Error):
        raise _Raise(key)
    table = _range_arg(ev, args[1], sheet)
    index = int(to_number(scalar(ev.eval(args[2], sheet))))
    approximate = len(args) < 4 or args[3][0] == "blank" or to_bool(scalar(ev.eval(args[3], sheet)))
    lines = table.rows if vertical else [list(col) for col in zip(*table.rows)]
    if not lines or not 1 <= index <= len(lines[0]):
        raise _Raise(REF if lines and index > len(lines[0]) else VALUE)
    keys = [line[0] for line in lines]
    position = _match(key, keys, 1 if approximate else 0)
    return lines[position][index - 1]


def _wildcard(text: str):
    """Excel's * and ? (with ~ to mean them literally), case-insensitive, whole text."""
    out = ""
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == "~" and i + 1 < len(text) and text[i + 1] in "*?~":
            out += re.escape(text[i + 1])
            i += 2
            continue
        out += ".*" if ch == "*" else "." if ch == "?" else re.escape(ch)
        i += 1
    return re.compile(out, re.IGNORECASE | re.DOTALL)


def _match(key, items, mode) -> int:
    if mode == 0:
        if isinstance(key, str):
            pattern = _wildcard(key)
            for i, item in enumerate(items):
                if isinstance(item, str) and pattern.fullmatch(item):
                    return i
        else:
            for i, item in enumerate(items):
                if item is not None and not isinstance(item, str) and compare(item, key) == 0:
                    return i
        raise _Raise(NA)
    best = None
    for i, item in enumerate(items):
        if item is None or _rank(item) != _rank(key):
            continue
        c = compare(item, key)
        if (mode == 1 and c <= 0) or (mode == -1 and c >= 0):
            best = i
        elif (mode == 1 and c > 0) or (mode == -1 and c < 0):
            break
    if best is None:
        raise _Raise(NA)
    return best


@function("MATCH", low=2, high=3)
def _match_fn(ev, sheet, args):
    key = scalar(ev.eval(args[0], sheet))
    area = _range_arg(ev, args[1], sheet)
    if area.height != 1 and area.width != 1:
        raise _Raise(NA)
    mode = int(to_number(scalar(ev.eval(args[2], sheet)))) if len(args) > 2 else 1
    return float(_match(key, area.flat(), max(-1, min(1, mode))) + 1)


@function("INDEX", low=2, high=3)
def _index(ev, sheet, args):
    area = _range_arg(ev, args[0], sheet)
    row = int(to_number(scalar(ev.eval(args[1], sheet))))
    col = int(to_number(scalar(ev.eval(args[2], sheet)))) if len(args) > 2 else 0
    if area.height == 1 and len(args) == 2:
        row, col = 1, row
    elif area.width == 1 and col == 0:
        col = 1
    if row < 0 or col < 0 or row > area.height or col > area.width:
        raise _Raise(REF)
    if row == 0 or col == 0:
        raise _Raise(VALUE)
    return area.rows[row - 1][col - 1]


@function("ROWS", low=1, high=1)
def _rows(ev, sheet, args):
    value = ev.eval(args[0], sheet)
    return float(value.height if isinstance(value, Range) else 1)


@function("COLUMNS", low=1, high=1)
def _columns(ev, sheet, args):
    value = ev.eval(args[0], sheet)
    return float(value.width if isinstance(value, Range) else 1)


# text

def _text_arg(ev, sheet, node):
    return to_text(scalar(ev.eval(node, sheet)))


@function("CONCATENATE", low=1)
def _concatenate(ev, sheet, args):
    return "".join(_text_arg(ev, sheet, a) for a in args)


@function("LEN", low=1, high=1)
def _len(ev, sheet, args):
    return float(len(_text_arg(ev, sheet, args[0])))


@function("LEFT", low=1, high=2)
def _left(ev, sheet, args):
    n = int(to_number(scalar(ev.eval(args[1], sheet)))) if len(args) > 1 else 1
    if n < 0:
        raise _Raise(VALUE)
    return _text_arg(ev, sheet, args[0])[:n]


@function("RIGHT", low=1, high=2)
def _right(ev, sheet, args):
    n = int(to_number(scalar(ev.eval(args[1], sheet)))) if len(args) > 1 else 1
    if n < 0:
        raise _Raise(VALUE)
    text = _text_arg(ev, sheet, args[0])
    return text[len(text) - n:] if n else ""


@function("MID", low=3, high=3)
def _mid(ev, sheet, args):
    start = int(to_number(scalar(ev.eval(args[1], sheet))))
    n = int(to_number(scalar(ev.eval(args[2], sheet))))
    if start < 1 or n < 0:
        raise _Raise(VALUE)
    return _text_arg(ev, sheet, args[0])[start - 1:start - 1 + n]


FUNCTIONS["UPPER"] = lambda ev, sheet, args: _text_arg(ev, sheet, args[0]).upper()
FUNCTIONS["LOWER"] = lambda ev, sheet, args: _text_arg(ev, sheet, args[0]).lower()
FUNCTIONS["PROPER"] = lambda ev, sheet, args: re.sub(r"[A-Za-z]+", lambda m: m[0].capitalize(),
                                                     _text_arg(ev, sheet, args[0]).lower())
FUNCTIONS["TRIM"] = lambda ev, sheet, args: re.sub(r" +", " ", _text_arg(ev, sheet, args[0]).strip(" "))


@function("REPT", low=2, high=2)
def _rept(ev, sheet, args):
    n = int(to_number(scalar(ev.eval(args[1], sheet))))
    if n < 0:
        raise _Raise(VALUE)
    return _text_arg(ev, sheet, args[0]) * n


@function("VALUE", low=1, high=1)
def _value(ev, sheet, args):
    return to_number(scalar(ev.eval(args[0], sheet)))


@function("TEXT", low=2, high=2)
def _text(ev, sheet, args):
    value = scalar(ev.eval(args[0], sheet))
    fmt = _text_arg(ev, sheet, args[1])
    if isinstance(value, str):
        try:
            value = to_number(value)
        except _Raise:
            return value
    return format_number(to_number(value), fmt)


@function("EXACT", low=2, high=2)
def _exact(ev, sheet, args):
    return _text_arg(ev, sheet, args[0]) == _text_arg(ev, sheet, args[1])


@function("SUBSTITUTE", low=3, high=4)
def _substitute(ev, sheet, args):
    text, old, new = (_text_arg(ev, sheet, a) for a in args[:3])
    if not old:
        return text
    if len(args) == 4:
        n = int(to_number(scalar(ev.eval(args[3], sheet))))
        parts = text.split(old)
        if n < 1:
            raise _Raise(VALUE)
        if n >= len(parts):
            return text
        return old.join(parts[:n]) + new + old.join(parts[n:])
    return text.replace(old, new)


# dates

def _today(ev):
    return ev.today or _dt.date.today()


@function("TODAY", high=0)
def _today_fn(ev, sheet, args):
    return date_serial(_today(ev))


@function("NOW", high=0)
def _now(ev, sheet, args):
    if ev.today:
        return date_serial(ev.today)
    return date_serial(_dt.datetime.now())


@function("DATE", low=3, high=3)
def _date(ev, sheet, args):
    y, m, d = (int(to_number(scalar(ev.eval(a, sheet)))) for a in args)
    if y < 1900:
        y += 1900
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    try:
        base = _dt.date(y, m, 1)
    except ValueError:
        raise _Raise(NUM) from None
    return date_serial(base) + d - 1


def _date_part(part):
    def fn(ev, sheet, args):
        if len(args) != 1:
            raise _Raise(VALUE)
        serial = to_number(scalar(ev.eval(args[0], sheet)))
        if serial < 0:
            raise _Raise(NUM)
        return float(getattr(serial_date(serial), part))
    return fn


FUNCTIONS["YEAR"] = _date_part("year")
FUNCTIONS["MONTH"] = _date_part("month")
FUNCTIONS["DAY"] = _date_part("day")


@function("WEEKDAY", low=1, high=2)
def _weekday(ev, sheet, args):
    serial = to_number(scalar(ev.eval(args[0], sheet)))
    kind = int(to_number(scalar(ev.eval(args[1], sheet)))) if len(args) > 1 else 1
    iso = serial_date(serial).isoweekday()  # Monday 1 .. Sunday 7
    if kind == 1:
        return float(iso % 7 + 1)
    if kind == 2:
        return float(iso)
    if kind == 3:
        return float(iso - 1)
    raise _Raise(NUM)


@function("EDATE", low=2, high=2)
def _edate(ev, sheet, args):
    start = serial_date(to_number(scalar(ev.eval(args[0], sheet))))
    months = int(to_number(scalar(ev.eval(args[1], sheet))))
    month = start.month - 1 + months
    year, month = start.year + month // 12, month % 12 + 1
    day = min(start.day, [31, 29 if year % 4 == 0 and (year % 100 or year % 400 == 0) else 28, 31, 30, 31, 30, 31,
                          31, 30, 31, 30, 31][month - 1])
    return float(int(date_serial(_dt.date(year, month, day))))


# finance

def _fin_args(ev, sheet, args, names):
    values = []
    for i, _name in enumerate(names):
        values.append(to_number(scalar(ev.eval(args[i], sheet))) if i < len(args) and args[i][0] != "blank" else 0.0)
    return values


@function("PMT", low=3, high=5)
def _pmt(ev, sheet, args):
    rate, nper, pv, fv, when = _fin_args(ev, sheet, args, ("rate", "nper", "pv", "fv", "type"))
    if nper == 0:
        raise _Raise(NUM)
    if rate == 0:
        return -(pv + fv) / nper
    factor = (1 + rate) ** nper
    return -(rate * (pv * factor + fv)) / ((1 + rate * (1 if when else 0)) * (factor - 1))


@function("FV", low=3, high=5)
def _fv(ev, sheet, args):
    rate, nper, pmt, pv, when = _fin_args(ev, sheet, args, ("rate", "nper", "pmt", "pv", "type"))
    if rate == 0:
        return -(pv + pmt * nper)
    factor = (1 + rate) ** nper
    return -(pv * factor + pmt * (1 + rate * (1 if when else 0)) * (factor - 1) / rate)


@function("PV", low=3, high=5)
def _pv(ev, sheet, args):
    rate, nper, pmt, fv, when = _fin_args(ev, sheet, args, ("rate", "nper", "pmt", "fv", "type"))
    if rate == 0:
        return -(fv + pmt * nper)
    factor = (1 + rate) ** nper
    return -(fv + pmt * (1 + rate * (1 if when else 0)) * (factor - 1) / rate) / factor


@function("NPV", low=2)
def _npv(ev, sheet, args):
    rate = to_number(scalar(ev.eval(args[0], sheet)))
    return math.fsum(v / (1 + rate) ** (i + 1) for i, v in enumerate(_numbers(ev, sheet, args[1:])))


# --- number formats (enough for TEXT() and for showing cells) -------------------------------------------------------------

def format_number(value: float, fmt: str) -> str:
    """A number shown with an Excel number format: General, 0, 0.00, #,##0, #,##0.00, 0%, 0.0%, currency prefixes in
    quotes, simple dates (yyyy, mm, dd, mmm, d, hh, ss). Sections ; for negative numbers."""
    if fmt is None or fmt.lower() in ("general", "@", ""):
        return number_text(value) if abs(value) < 1e11 or value == int(value) else f"{value:.6g}"
    sections = _split_sections(fmt)
    section = sections[0]
    if value < 0 and len(sections) > 1:
        section, value = sections[1], -value
    elif value == 0 and len(sections) > 2:
        section = sections[2]
    section = re.sub(r"\[(?:Red|Black|Blue|Green|White|Yellow|Cyan|Magenta|Color\d+)\]", "", section, flags=re.I)
    section = re.sub(r"\[\$([^\]-]*)(?:-[0-9A-Fa-f]+)?\]", lambda m: '"' + m[1] + '"', section)
    plain = re.sub(r'"[^"]*"|\\.', "", section)
    if re.search(r"[ymdhs]", plain, re.I) and not re.search(r"[0#]", plain):
        return _format_date(value, section)
    return _format_numeric(value, section)


def _split_sections(fmt):
    out, cur, quoted = [], "", False
    for ch in fmt:
        if ch == '"':
            quoted = not quoted
        if ch == ";" and not quoted:
            out.append(cur)
            cur = ""
        else:
            cur += ch
    out.append(cur)
    return out


def _format_numeric(value, section):
    percent = section.count("%")
    value = value * (100 ** percent)
    pieces = re.findall(r'"[^"]*"|\\.|[0#?.,]+|_.|\*.|.', section)
    number_spec = "".join(p for p in pieces if re.fullmatch(r"[0#?.,]+", p))
    decimals = len(number_spec.split(".")[1].rstrip(",")) if "." in number_spec else 0
    comma = "," in number_spec.split(".")[0]
    negative = value < 0
    body = f"{abs(_round(value, decimals, 'near')):,.{decimals}f}" if comma else \
        f"{abs(_round(value, decimals, 'near')):.{decimals}f}"
    integer_part = number_spec.split(".")[0].replace(",", "")
    if integer_part and set(integer_part) == {"#"} and body.startswith("0") and not body.startswith("0."):
        body = body[1:] if decimals == 0 else body
    out, placed = "", False
    for piece in pieces:
        if re.fullmatch(r"[0#?.,]+", piece):
            if not placed:
                out += body
                placed = True
        elif piece.startswith('"'):
            out += piece[1:-1]
        elif piece.startswith("\\"):
            out += piece[1:]
        elif piece.startswith("_"):
            out += " "
        elif piece.startswith("*"):
            continue
        else:
            out += piece
    return ("-" if negative and out.strip() else "") + out


_MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
           "November", "December"]
_DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]


def _format_date(value, section):
    when = serial_date(value)
    pieces = re.findall(r'"[^"]*"|\\.|y+|m+|d+|h+|s+|AM/PM|.', section, re.I)
    out, last_was_hour = "", False
    for piece in pieces:
        low = piece.lower()
        if piece.startswith('"'):
            out += piece[1:-1]
        elif piece.startswith("\\"):
            out += piece[1:]
        elif low.startswith("y"):
            out += str(when.year) if len(low) > 2 else f"{when.year % 100:02d}"
        elif low.startswith("m"):
            if last_was_hour and len(low) <= 2:
                out += f"{when.minute:0{len(low)}d}"
            elif len(low) == 1:
                out += str(when.month)
            elif len(low) == 2:
                out += f"{when.month:02d}"
            elif len(low) == 3:
                out += _MONTHS[when.month - 1][:3]
            else:
                out += _MONTHS[when.month - 1]
        elif low.startswith("d"):
            out += (str(when.day) if len(low) == 1 else f"{when.day:02d}" if len(low) == 2 else
                    _DAYS[when.weekday()][:3] if len(low) == 3 else _DAYS[when.weekday()])
        elif low.startswith("h"):
            out += f"{when.hour:0{min(len(low), 2)}d}"
        elif low.startswith("s"):
            out += f"{when.second:02d}"
        elif low == "am/pm":
            out += "AM" if when.hour < 12 else "PM"
        else:
            out += piece
        if low.startswith("h"):
            last_was_hour = True
        elif not low.startswith(("m", ":")) and low.strip():
            last_was_hour = False
    return out


# --- moving formulas (copy, fill, insert) ---------------------------------------------------------------------------------

def shift(formula: str, rows: int, cols: int) -> str:
    """The formula as it reads when copied `rows` down and `cols` right: relative references move, $ ones stay.
    A reference pushed off the sheet becomes #REF!."""
    out, pos = [], 0
    text = formula
    for m in re.finditer(rf"(\"(?:[^\"]|\"\")*\")|((?:{_SHEET})?)(\$?)([A-Za-z]{{1,3}})(\$?)(\d{{1,7}})"
                         r"(?![A-Za-z0-9_(])", text):
        if m.group(1):
            continue
        before = text[m.start() - 1] if m.start() else ""
        if before.isalnum() or before in "_.":
            continue
        out.append(text[pos:m.start()])
        sheet, col_abs, col, row_abs, row = m.group(2), m.group(3), m.group(4), m.group(5), m.group(6)
        c = col_number(col) + (0 if col_abs else cols)
        r = int(row) + (0 if row_abs else rows)
        if not (1 <= c <= MAX_COL and 1 <= r <= MAX_ROW):
            out.append(sheet + "#REF!")
        else:
            out.append(f"{sheet}{col_abs}{col_letters(c)}{row_abs}{r}")
        pos = m.end()
    out.append(text[pos:])
    return "".join(out)


def adjust_insert(formula: str, home_sheet: str, target_sheet: str, at: int, count: int, rows: bool) -> str:
    """The formula after `count` rows (or columns) are put in before row (column) `at` of `target_sheet`, as
    Excel rewrites it: every reference into that sheet at or past `at` moves by `count`, $ or not. `home_sheet` is
    the sheet the formula lives on (its unqualified references point there)."""
    out, pos = [], 0
    for m in re.finditer(rf"(\"(?:[^\"]|\"\")*\")|((?:{_SHEET})?)(\$?)([A-Za-z]{{1,3}})(\$?)(\d{{1,7}})"
                         r"(?![A-Za-z0-9_(])", formula):
        if m.group(1):
            continue
        before = formula[m.start() - 1] if m.start() else ""
        if before.isalnum() or before in "_.":
            continue
        sheet_text = m.group(2)
        if sheet_text:
            name = sheet_text[:-1]
            name = name[1:-1].replace("''", "'") if name.startswith("'") else name
        else:
            # the second half of a range (A1:B2) belongs to the same sheet as the first half
            name = home_sheet
            j = m.start() - 1
            if j >= 0 and formula[j] == ":":
                head = re.search(rf"({_SHEET})\$?[A-Za-z]{{1,3}}\$?\d{{1,7}}$", formula[:j])
                if head:
                    q = head.group(1)[:-1]
                    name = q[1:-1].replace("''", "'") if q.startswith("'") else q
        col, row = col_number(m.group(4)), int(m.group(6))
        if name.lower() == target_sheet.lower():
            if rows and row >= at:
                row += count
            elif not rows and col >= at:
                col += count
        out.append(formula[pos:m.start()])
        out.append(f"{sheet_text}{m.group(3)}{col_letters(col)}{m.group(5)}{row}")
        pos = m.end()
    out.append(formula[pos:])
    return "".join(out)
