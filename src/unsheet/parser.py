"""Turn formula text into a typed tree.

References are stored relative to the cell that holds the formula, so `=B2*C2` in D2 and
`=B3*C3` in D3 give the *same* tree. That is what lets the pattern finder merge copied cells.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Iterator
from dataclasses import dataclass

from .reader import MAX_COL, MAX_ROW, Table, Workbook, column_number

MAX_LENGTH = 40_000
MAX_DEPTH = 150


class FormulaError(Exception):
    """This formula cannot be converted. The message says why, in plain words."""


@dataclass(frozen=True, slots=True)
class Axis:
    """One coordinate: a fixed row or column number, or an offset from the formula's own cell."""

    at: int
    moves: bool

    def resolve(self, base: int) -> int:
        return base + self.at if self.moves else self.at


@dataclass(frozen=True, slots=True)
class Number:
    value: float | int


@dataclass(frozen=True, slots=True)
class Text:
    value: str


@dataclass(frozen=True, slots=True)
class Boolean:
    value: bool


@dataclass(frozen=True, slots=True)
class ErrorLiteral:
    code: str


@dataclass(frozen=True, slots=True)
class Missing:
    """An argument left empty, as in IF(A1,,2)."""


@dataclass(frozen=True, slots=True)
class Ref:
    sheet: str | None  # None means the formula's own sheet
    row: Axis
    col: Axis


@dataclass(frozen=True, slots=True)
class Range:
    sheet: str | None
    row0: Axis
    col0: Axis
    row1: Axis
    col1: Axis


@dataclass(frozen=True, slots=True)
class Union:
    parts: tuple[Node, ...]


@dataclass(frozen=True, slots=True)
class Binary:
    op: str  # + - * / ^ & = <> < > <= >=
    left: Node
    right: Node


@dataclass(frozen=True, slots=True)
class Unary:
    op: str  # - + %
    operand: Node


@dataclass(frozen=True, slots=True)
class Call:
    name: str  # upper case, without _xlfn.
    args: tuple[Node, ...]


@dataclass(frozen=True, slots=True)
class ArrayLiteral:
    rows: tuple[tuple[Node, ...], ...]


@dataclass(frozen=True, slots=True)
class LocalName:
    """A name bound by LET or LAMBDA."""

    name: str


@dataclass(frozen=True, slots=True)
class Unsupported:
    """Something we do not convert. Only the cells that need it are affected."""

    reason: str


Node = (
    Number | Text | Boolean | ErrorLiteral | Missing | Ref | Range | Union | Binary | Unary | Call
    | ArrayLiteral | LocalName | Unsupported
)  # fmt: skip

ERRORS = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA",
          "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!", "#BUSY!", "#UNKNOWN!")  # fmt: skip

_NUMBER = re.compile(r"(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?")
_CELL = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w.(\[!])")
_COLUMNS = re.compile(r"(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\w.(!])")
_ROWS = re.compile(r"(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\w.(])")
_QUOTED_SHEET = re.compile(r"'((?:[^']|'')*)'!")
_PLAIN_SHEET = re.compile(r"((?:\[[^\]]*\])?[^\s'\"!#%&()*+,\-/;<=>@^{}\[\]$]*)!")
_WORD = re.compile(r"[^\W\d][\w.?\\]*|\\[\w.?\\]*")
_COMPARE = ("<=", ">=", "<>", "=", "<", ">")
# Functions added after Excel 2007. Excel always stores them as _xlfn.NAME, so without that prefix the name is a macro's.
_LATER = frozenset(
    ["ACOT", "ACOTH", "ARABIC", "BASE", "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR", "CHOOSECOLS", "CHOOSEROWS", "COMBINA", "CONCAT", "COT", "COTH", "CSC", "CSCH", "DAYS", "DECIMAL", "DROP", "EXPAND", "FILTER", "FILTERXML", "FORMULATEXT", "GAMMA", "GAUSS", "HSTACK", "IFNA", "IFS", "ISFORMULA", "ISOWEEKNUM", "MAXIFS", "MINIFS", "MUNIT", "NUMBERVALUE", "PDURATION", "PERMUTATIONA", "PHI", "RANDARRAY", "RRI", "SEC", "SECH", "SEQUENCE", "SHEET", "SHEETS", "SORT", "SORTBY", "SWITCH", "TAKE", "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TOCOL", "TOROW", "UNICHAR", "UNICODE", "UNIQUE", "VSTACK", "WEBSERVICE", "WRAPCOLS", "WRAPROWS", "XLOOKUP", "XMATCH", "XOR"]
)
_PREFIXES = ("_xlfn._xlws.", "_xlfn.", "_xlws.")


def children(node: Node) -> Iterator[Node]:
    match node:
        case Binary(_, left, right):
            yield left
            yield right
        case Unary(_, operand):
            yield operand
        case Call(_, args):
            yield from args
        case Union(parts):
            yield from parts
        case ArrayLiteral(rows):
            for row in rows:
                yield from row


def walk(node: Node) -> Iterator[Node]:
    stack = [node]
    while stack:
        current = stack.pop()
        yield current
        stack.extend(reversed(list(children(current))))


MAX_DEPTH = 400  # A1+A2+... is one level for each plus sign. Later steps call themselves once a level.


def depth(node: Node) -> int:
    level, deepest = [node], 0
    while level:
        deepest += 1
        level = [child for parent in level for child in children(parent)]
    return deepest


def rebuild(node: Node, change: Callable[[Node], Node]) -> Node:
    """Apply `change` to every node, children first."""
    match node:
        case Binary(op, left, right):
            node = Binary(op, rebuild(left, change), rebuild(right, change))
        case Unary(op, operand):
            node = Unary(op, rebuild(operand, change))
        case Call(name, args):
            node = Call(name, tuple(rebuild(a, change) for a in args))
        case Union(parts):
            node = Union(tuple(rebuild(p, change) for p in parts))
    return change(node)


_TOKEN = re.compile(
    r"""("(?:[^"]|"")*"|'(?:[^']|'')*')"""  # a text or a quoted sheet name: left alone
    r"""|(?<![\w.$'\]])(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w.(\[!])"""
)
# Whole rows and columns, tables, other workbooks and spans of sheets take the slow road.
_NOT_SIMPLE = re.compile(r"[\[@#]|(?<![\w])\$?(?:[A-Za-z]{1,3}|\d+):\$?(?:[A-Za-z]{1,3}|\d+)(?![\w(])|:[^,()!]*[A-Za-z]\w*!")


def copy_key(text: str, row: int, col: int) -> str | None:
    """The formula with its cell addresses as offsets, so that copies share one tree.

    Returns None when that shortcut might mistake two different formulas for copies.
    """
    if _NOT_SIMPLE.search(text):
        return None

    def offset(match: re.Match[str]) -> str:
        if match[1]:
            return match[1]
        if column_number(match[3]) > MAX_COL or not 1 <= int(match[5]) <= MAX_ROW:
            return match[0]  # a defined name such as YTD1
        r = match[5] if match[4] else f"[{int(match[5]) - row}]"
        c = match[3].upper() if match[2] else f"[{column_number(match[3]) - col}]"
        return f"\0{r},{c}\0"

    return _TOKEN.sub(offset, text)


class Parser:
    """Parses the formulas of one workbook. Names and tables are resolved on the way."""

    def __init__(self, book: Workbook) -> None:
        self.book = book
        self.sheet_names = {s.name.lower(): s.name for s in book.sheets}
        self.order = [s.name for s in book.sheets]
        self.external = {(b, s) for b, s, _, _ in book.external}
        self.tables = {t.name.lower(): t for t in book.tables}
        self.names = {(n.sheet.lower() if n.sheet else None, n.name.lower()): n.text for n in book.names}
        self.resolving: set[tuple[str | None, str]] = set()
        self.cache: dict[tuple[str, str, int, int], Node] = {}

    def parse(self, text: str, sheet: str, row: int, col: int) -> Node:
        """Parse formula `text` as written in the given cell. Never raises for bad formulas."""
        copied = copy_key(text, row, col)
        key = (copied, sheet, 0, 0) if copied else (text, sheet, row, col)
        found = self.cache.get(key)
        if found is None:
            try:
                found = _Scan(self, text, sheet, row, col).whole()
                if depth(found) > MAX_DEPTH:
                    found = Unsupported("the formula has too many steps")
            except FormulaError as problem:
                found = Unsupported(str(problem))
            except RecursionError:
                found = Unsupported("the formula is nested too deeply")
            self.cache[key] = found
        return found

    def lookup_name(self, name: str, sheet: str, home: str) -> Node | None:
        """What a defined name stands for on `sheet`, written for a formula on the sheet `home`."""
        lowered = name.lower()
        for scope in (sheet.lower(), None):
            if (scope, lowered) not in self.names:
                continue
            key = (scope, lowered)
            if key in self.resolving:
                raise FormulaError("a defined name refers to itself")
            self.resolving.add(key)
            try:
                # Relative parts of a defined name are written as if the formula sat in A1.
                return _Scan(self, self.names[key], sheet, 1, 1, home=home).whole()
            finally:
                self.resolving.discard(key)
        return None


class _Scan:
    def __init__(
        self, parser: Parser, text: str, sheet: str, row: int, col: int, *, home: str | None = None
    ) -> None:
        self.p, self.sheet, self.row, self.col = parser, sheet, row, col
        self.text = text[1:] if text.startswith("=") else text
        self.at = 0
        self.depth = 0
        self.locals: list[dict[str, Node]] = []
        self.home = home or sheet  # the sheet that holds the formula, which needs no name
        self.own = None if self.home == sheet else sheet
        if len(self.text) > MAX_LENGTH:
            raise FormulaError("the formula is too long")

    # -- small helpers -------------------------------------------------------------------------

    def space(self) -> bool:
        start = self.at
        while self.at < len(self.text) and self.text[self.at] in " \t\r\n\xa0":
            self.at += 1
        return self.at > start

    def peek(self) -> str:
        return self.text[self.at] if self.at < len(self.text) else ""

    def take(self, symbol: str) -> bool:
        self.space()
        if self.text.startswith(symbol, self.at):
            self.at += len(symbol)
            return True
        return False

    def expect(self, symbol: str) -> None:
        if not self.take(symbol):
            raise FormulaError(f"the formula could not be read (expected {symbol!r})")

    def whole(self) -> Node:
        node = self.union_or_expression()
        self.space()
        if self.at != len(self.text):
            raise FormulaError("the formula could not be read")
        return node

    def union_or_expression(self) -> Node:
        node = self.compare()
        if self.take(","):
            parts = [node, self.compare()]
            while self.take(","):
                parts.append(self.compare())
            return Union(tuple(parts))
        return node

    # -- operators, loosest first --------------------------------------------------------------

    def compare(self) -> Node:
        self.depth += 1
        if self.depth > MAX_DEPTH:
            raise FormulaError("the formula is nested too deeply")
        left = self.joined()
        while True:
            self.space()
            op = next((o for o in _COMPARE if self.text.startswith(o, self.at)), None)
            if op is None:
                self.depth -= 1
                return left
            self.at += len(op)
            left = Binary(op, left, self.joined())

    def joined(self) -> Node:
        left = self.sum()
        while self.take("&"):
            left = Binary("&", left, self.sum())
        return left

    def sum(self) -> Node:
        left = self.product()
        while True:
            self.space()
            op = self.peek()
            if op not in ("+", "-"):
                return left
            self.at += 1
            left = Binary(op, left, self.product())

    def product(self) -> Node:
        left = self.power()
        while True:
            self.space()
            op = self.peek()
            if op not in ("*", "/"):
                return left
            self.at += 1
            left = Binary(op, left, self.power())

    def power(self) -> Node:
        left = self.signed()
        while self.take("^"):
            left = Binary("^", left, self.signed())
        return left

    def signed(self) -> Node:
        signs = []
        while True:
            self.space()
            if self.peek() in ("+", "-"):
                signs.append(self.peek())
                self.at += 1
            elif self.peek() == "@":
                self.at += 1
            else:
                break
        node = self.percent()
        if signs.count("-") % 2:
            node = Number(-node.value) if isinstance(node, Number) else Unary("-", node)
        elif signs and not isinstance(node, Number):
            # A double minus turns text and TRUE/FALSE into numbers; a lone plus does nothing.
            node = Unary("-", Unary("-", node)) if "-" in signs else node
        return node

    def percent(self) -> Node:
        node = self.reference_operators()
        while self.take("%"):
            node = Unary("%", node)
        return node

    def reference_operators(self) -> Node:
        node = self.joined_range()
        while _is_reference(node) or isinstance(node, ErrorLiteral):
            # Between two references a space means "the cells they share".
            mark = self.at
            if self.space() and re.match(r"[A-Za-z$'(\[_]", self.peek()):
                other = self.joined_range()
                if isinstance(node, ErrorLiteral):
                    continue
                if _is_reference(other):
                    node = Call("UNSHEET.INTERSECT", (node, other))
                    continue
            self.at = mark
            break
        return node

    def joined_range(self) -> Node:
        node = self.operand()
        while True:
            if self.peek() == ":" and _is_reference(node):
                self.at += 1
                node = self.span(node, self.operand())
            elif self.peek() == "#" and isinstance(node, Ref) and self.text[self.at + 1 : self.at + 2] != "N":
                self.at += 1
                node = Call("ANCHORARRAY", (node,))
            else:
                return node

    def span(self, left: Node, right: Node) -> Node:
        """The smallest range that holds both sides, as in A1:B2 or A1:B2:C9."""
        if not (isinstance(left, (Ref, Range)) and isinstance(right, (Ref, Range))):
            return Call("UNSHEET.SPAN", (left, right))
        a = Range(left.sheet, left.row, left.col, left.row, left.col) if isinstance(left, Ref) else left
        b = Range(right.sheet, right.row, right.col, right.row, right.col) if isinstance(right, Ref) else right
        if isinstance(left, Ref) and isinstance(right, Ref):
            return Range(a.sheet, a.row0, a.col0, b.row1, b.col1)
        rows = sorted((a.row0, a.row1, b.row0, b.row1), key=lambda axis: axis.resolve(self.row))
        cols = sorted((a.col0, a.col1, b.col0, b.col1), key=lambda axis: axis.resolve(self.col))
        return Range(a.sheet, rows[0], cols[0], rows[-1], cols[-1])

    # -- operands ------------------------------------------------------------------------------

    def operand(self) -> Node:
        self.space()
        text, at = self.text, self.at
        ch = self.peek()
        if not ch:
            raise FormulaError("the formula ends too early")
        if ch == '"':
            return self.string()
        if ch == "(":
            self.at += 1
            node = self.union_or_expression()
            self.expect(")")
            return node
        if ch == "{":
            return self.array()
        if ch == "#":
            for code in ERRORS:
                if text[at : at + len(code)].upper() == code:
                    self.at += len(code)
                    return ErrorLiteral(code)
            raise FormulaError("the formula could not be read")
        if ch == "[" and re.match(r"\[(@|\[|[^\]\d]|\d+[^\]\d])", text[at:]):
            return self.structured(None)
        match = _ROWS.match(text, at)
        if match:
            self.at = match.end()
            return self.rows(self.own, match)
        if ch.isdigit() or ch == ".":
            match = _NUMBER.match(text, at)
            if not match:
                raise FormulaError("the formula could not be read")
            self.at = match.end()
            value = float(match[0])
            if value.is_integer() and abs(value) < 2**53 and "e" not in match[0].lower():
                return Number(int(value))
            return Number(value)
        match = _QUOTED_SHEET.match(text, at) or _PLAIN_SHEET.match(text, at)
        if match:
            self.at = match.end()
            return self.sheet_reference(match[1].replace("''", "'"))
        return self.reference(self.own) or self.word()

    def string(self) -> Node:
        end = self.at + 1
        while True:
            end = self.text.find('"', end)
            if end < 0:
                raise FormulaError("a text in the formula has no closing quote")
            if self.text[end + 1 : end + 2] != '"':
                break
            end += 2
        value = self.text[self.at + 1 : end].replace('""', '"')
        self.at = end + 1
        return Text(value)

    def array(self) -> Node:
        self.expect("{")
        rows: list[tuple[Node, ...]] = []
        row: list[Node] = []
        while True:
            row.append(self.signed())
            if self.take(","):
                continue
            rows.append(tuple(row))
            row = []
            if self.take(";"):
                continue
            self.expect("}")
            if len({len(r) for r in rows}) != 1:
                raise FormulaError("an array constant has rows of different lengths")
            return ArrayLiteral(tuple(rows))

    def reference(self, sheet: str | None) -> Node | None:
        match = _COLUMNS.match(self.text, self.at)
        if match and column_number(match[2]) <= MAX_COL and column_number(match[4]) <= MAX_COL:
            self.at = match.end()
            return Range(
                sheet, Axis(1, False), self.axis_col(match[1], match[2]),
                Axis(MAX_ROW, False), self.axis_col(match[3], match[4]),
            )  # fmt: skip
        match = _CELL.match(self.text, self.at)
        if match and column_number(match[2]) <= MAX_COL and 1 <= int(match[4]) <= MAX_ROW:
            self.at = match.end()
            return Ref(sheet, self.axis_row(match[3], match[4]), self.axis_col(match[1], match[2]))
        return None

    def rows(self, sheet: str | None, match: re.Match[str]) -> Node:
        return Range(
            sheet, self.axis_row(match[1], match[2]), Axis(1, False),
            self.axis_row(match[3], match[4]), Axis(MAX_COL, False),
        )  # fmt: skip

    def axis_row(self, dollar: str, digits: str) -> Axis:
        return Axis(int(digits), False) if dollar else Axis(int(digits) - self.row, True)

    def axis_col(self, dollar: str, letters: str) -> Axis:
        number = column_number(letters)
        return Axis(number, False) if dollar else Axis(number - self.col, True)

    def sheet_reference(self, name: str) -> Node:
        span: list[str | None]
        external = re.match(r"^(?:.*[\\/])?\[(\d+)\](.+)$", name)
        if external:
            book, tab = int(external[1]), external[2].lower()
            if (book, tab) not in self.p.external:
                self.after_sheet(None)
                return Unsupported("it reads another workbook whose values are not saved in this file")
            span = [f"[{book}]{tab}"]
        elif re.fullmatch(r"\[\d+\]", name):
            return self.name_elsewhere(int(name[1:-1]))
        elif not name:
            return self.after_sheet(None)
        elif name.lower() in self.p.sheet_names:
            span = [self.p.sheet_names[name.lower()]]
        elif ":" in name:
            first, _, last = (part.lower() for part in name.partition(":"))
            if first not in self.p.sheet_names or last not in self.p.sheet_names:
                self.after_sheet(None)
                return ErrorLiteral("#REF!")
            a, b = sorted(self.p.order.index(self.p.sheet_names[n]) for n in (first, last))
            span = list(self.p.order[a : b + 1])
        else:
            self.after_sheet(None)
            if name.lower().endswith((".xls", ".xla", ".xlsx", ".xlsm", ".xlam")):
                return Unsupported("it uses a name or macro from another workbook")
            return ErrorLiteral("#REF!")
        start = self.at
        parts = []
        for tab_name in span:
            self.at = start
            # A sheet that names itself is the same as no sheet, so copies still line up.
            parts.append(self.after_sheet(None if tab_name == self.home else tab_name))
        return parts[0] if len(parts) == 1 else Union(tuple(parts))

    def name_elsewhere(self, book: int) -> Node:
        """A name in another workbook, or an item of a live data link. Both keep their last values in this file."""
        match = re.compile(r"'((?:[^']|'')+)'").match(self.text, self.at) or _WORD.match(self.text, self.at)
        if not match:
            raise FormulaError("it reads a live data link or a name in another workbook")
        self.at = match.end()
        if self.peek() == "(":
            raise FormulaError("it calls a macro")
        word = match[1].replace("''", "'") if match[0][0] == "'" else match[0]
        found = self.p.book.external_names.get((book, word.lower()))
        if found is None or (book, found[0]) not in self.p.external:
            return Unsupported("it reads a live data link or a name in another workbook")
        tab, r0, c0, r1, c1 = found
        first = Ref(f"[{book}]{tab}", Axis(r0, False), Axis(c0, False))
        if (r0, c0) == (r1, c1):
            return first
        return Range(first.sheet, first.row, first.col, Axis(r1, False), Axis(c1, False))

    def after_sheet(self, sheet: str | None) -> Node:
        match = _ROWS.match(self.text, self.at)
        if match:
            self.at = match.end()
            return self.rows(sheet, match)
        node = self.reference(sheet)
        if node is not None:
            if self.peek() == ":" and isinstance(node, Ref):
                mark = self.at
                self.at += 1
                other = self.reference(sheet)
                if other is not None:
                    return self.span(node, other)
                self.at = mark
            return node
        if self.text[self.at : self.at + 5].upper() == "#REF!":
            self.at += 5
            return ErrorLiteral("#REF!")
        match = _WORD.match(self.text, self.at)
        if not match:
            raise FormulaError("the formula could not be read")
        self.at = match.end()
        if self.peek() == "(":
            raise FormulaError("it calls a macro")
        found = self.p.lookup_name(match[0], sheet or self.home, self.home)
        if found is None:
            return ErrorLiteral("#NAME?") if sheet is None or sheet[0] != "[" else Unsupported(
                "it uses a name from another workbook"
            )
        return found

    def word(self) -> Node:
        match = _WORD.match(self.text, self.at)
        if not match:
            raise FormulaError("the formula could not be read")
        word = match[0]
        self.at = match.end()
        for prefix in _PREFIXES:
            if word.lower().startswith(prefix):
                word = word[len(prefix) :]
        upper = word.upper()
        if self.peek() == "(":
            if upper in _LATER and len(word) == len(match[0]):
                raise FormulaError("it calls a macro")
            return self.call(upper)
        if self.peek() == "[":
            table = self.p.tables.get(word.lower())
            if table is None:
                raise FormulaError("it uses a table that is not in this workbook")
            return self.structured(table)
        for scope in reversed(self.locals):
            if upper in scope:
                return scope[upper]
        if upper in ("TRUE", "FALSE"):
            return Boolean(upper == "TRUE")
        found = self.p.lookup_name(word, self.sheet, self.home)
        if found is not None:
            return found
        table = self.p.tables.get(word.lower())
        if table:
            return self.table_range(table, "#data", None, None)
        return ErrorLiteral("#NAME?")

    def call(self, name: str) -> Node:
        self.expect("(")
        if name == "LET":
            return self.let()
        if name in ("LAMBDA", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY"):
            raise FormulaError(f"it uses {name}, which is not supported")
        args: list[Node] = []
        if self.take(")"):
            return Call(name, ())
        while True:
            args.append(self.argument())
            if self.take(","):
                continue
            self.expect(")")
            break
        if name == "SINGLE" and len(args) == 1:
            return args[0]
        return Call(name, tuple(args))

    def argument(self) -> Node:
        self.space()
        return Missing() if self.peek() in (",", ")") else self.compare()

    def let(self) -> Node:
        scope: dict[str, Node] = {}
        self.locals.append(scope)
        try:
            while True:
                self.space()
                mark = self.at
                match = _WORD.match(self.text, self.at)
                if match:
                    self.at = match.end()
                    if self.take(","):
                        # The value is dropped in wherever the name is used.
                        name = match[0].upper().removeprefix("_XLFN.")
                        scope[name] = self.argument()
                        self.expect(",")
                        continue
                self.at = mark
                result = self.argument()
                self.expect(")")
                return result
        finally:
            self.locals.pop()

    # -- structured references such as Table1[[#This Row],[Price]] -----------------------------

    def structured(self, table: Table | None) -> Node:
        depth, end = 0, self.at
        while end < len(self.text):
            ch = self.text[end]
            if ch == "'":
                end += 1
            elif ch == "[":
                depth += 1
            elif ch == "]":
                depth -= 1
                if depth == 0:
                    break
            end += 1
        if depth:
            raise FormulaError("a table reference could not be read")
        inner = self.text[self.at + 1 : end]
        self.at = end + 1
        if table is None:
            table = next((t for t in self.p.book.tables if t.sheet == self.sheet
                          and t.first_row <= self.row <= t.last_row
                          and t.first_col <= self.col <= t.last_col), None)  # fmt: skip
            if table is None:
                raise FormulaError("a table reference is used outside its table")
        part, this_row, names = "#data", False, []
        inner = inner.strip()
        if inner.startswith("@"):
            this_row, inner = True, inner[1:]
        pieces = re.findall(r"\[((?:'.|[^\]'])*)\]", inner) if "[" in inner else [inner] if inner else []
        for piece in pieces:
            lowered = piece.strip().lower()
            if lowered == "#this row":
                this_row = True
            elif lowered in ("#all", "#data", "#headers", "#totals"):
                part = lowered if part == "#data" else f"{part}+{lowered}"
            else:
                names.append(re.sub(r"'(.)", r"\1", piece).lower())
        columns = [c.lower() for c in table.columns]
        try:
            positions = [columns.index(n) if n in columns else columns.index(n.strip()) for n in names]
        except ValueError:
            return ErrorLiteral("#REF!")
        first = min(positions) if positions else None
        last = max(positions) if positions else None
        if this_row:
            sheet = None if table.sheet == self.home else table.sheet
            c0 = table.first_col + (first or 0)
            c1 = table.first_col + (last if last is not None else len(columns) - 1)
            row = Axis(0, True)
            if c0 == c1:
                return Ref(sheet, row, Axis(c0, False))
            return Range(sheet, row, Axis(c0, False), row, Axis(c1, False))
        return self.table_range(table, part, first, last)

    def table_range(self, table: Table, part: str, first: int | None, last: int | None) -> Node:
        body0 = table.first_row + table.header_rows
        body1 = table.last_row - table.totals_rows
        rows = {
            "#data": (body0, body1),
            "#all": (table.first_row, table.last_row),
            "#headers": (table.first_row, table.first_row),
            "#totals": (table.last_row, table.last_row),
            "#headers+#data": (table.first_row, body1),
            "#data+#totals": (body0, table.last_row),
        }.get(part)
        if rows is None:
            raise FormulaError("this form of table reference is not supported")
        c0 = table.first_col + (first or 0)
        c1 = table.first_col + (last if last is not None else len(table.columns) - 1)
        sheet = None if table.sheet == self.home else table.sheet
        if rows[0] == rows[1] and c0 == c1:
            return Ref(sheet, Axis(rows[0], False), Axis(c0, False))
        return Range(sheet, Axis(rows[0], False), Axis(c0, False), Axis(rows[1], False), Axis(c1, False))


def _is_reference(node: Node) -> bool:
    return isinstance(node, (Ref, Range, Union)) or (
        isinstance(node, Call) and node.name in ("OFFSET", "INDEX", "INDIRECT", "UNSHEET.INTERSECT")
    )
