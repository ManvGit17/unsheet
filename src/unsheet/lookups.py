"""Lookups and references written as directly as possible.

`resolve_references` rewrites a formula tree before anything else looks at it: OFFSET, INDIRECT and
INDEX with known positions become the cells they name, and a VLOOKUP keeps only the two lines it
reads. The writers below turn what is left into Python.
"""

from __future__ import annotations

import re
from collections.abc import Callable
from functools import cached_property
from typing import Any, cast
from weakref import WeakKeyDictionary

from .expressions import Expressions, GridScope, LineScope, LoopScope, Scope
from .functions import REGISTRY
from .layout import ADD, ATOM, SIGN, Code, E, K, N, T
from .parser import (
    ArrayLiteral,
    Axis,
    Binary,
    Boolean,
    Call,
    ErrorLiteral,
    FormulaError,
    Missing,
    Node,
    Number,
    Parser,
    Range,
    Ref,
    Text,
    Unary,
    Union,
    Unsupported,
    rebuild,
    walk,
)  # fmt: skip
from .patterns import ACROSS, DOWN, Rect
from .reader import MAX_COL, MAX_ROW
from .specials import special as _special

special = cast(Callable[..., Callable[[Any], Any]], _special)
TOP, BOTTOM, LEFT, RIGHT = Axis(1, False), Axis(MAX_ROW, False), Axis(1, False), Axis(MAX_COL, False)
ROW, COL = "UNSHEET.ROW", "UNSHEET.COLUMN"
LONGEST_TABLE = 3_000  # letters of code
NOT_PUSHED = ("IF", "IFERROR", "IFNA", "CHOOSE", "COUNT", "COUNTA", "ISERROR", "ISERR", "ISNA", "AGGREGATE")

# -- 1. rewriting the tree -----------------------------------------------------------------------


def resolve_references(tree: Node, sheet: str, row: int, col: int, parser: Parser) -> Node:
    """Replace references that are calculated from constants by the cells they name.

    `row` and `col` are the cell the tree was parsed for. The result is relative to it as well, and
    right for every cell that `parser` gives the same tree.
    """
    if not any(isinstance(n, Call) for n in walk(tree)):
        return tree
    return rebuild(tree, _Resolver(tree, sheet, row, col, parser).change)


_BOXES: WeakKeyDictionary[Parser, dict[str, dict[int, Rect]]] = WeakKeyDictionary()


def _box(tree: Node, sheet: str, row: int, col: int, parser: Parser) -> Rect:
    """The smallest rectangle around all the cells that hold this formula."""
    sheets = _BOXES.setdefault(parser, {})
    if sheet not in sheets:
        boxes = sheets[sheet] = {}
        found = parser.book.sheet(sheet)
        for (r, c), cell in found.cells.items() if found else ():
            if cell.formula is not None:
                key = id(parser.parse(cell.formula, sheet, *(cell.origin or (r, c))))
                box = boxes.get(key, Rect(r, c, r, c))
                boxes[key] = Rect(min(box.r0, r), min(box.c0, c), max(box.r1, r), max(box.c1, c))
    return sheets[sheet].get(id(tree), Rect(row, col, row, col))


def _shift(axis: Axis, by: int) -> Axis:
    return Axis(axis.at + by, axis.moves)


def _count(first: Axis, last: Axis) -> int | None:
    """How many rows or columns lie between two ends, when copying does not change that."""
    return last.at - first.at + 1 if first.moves == last.moves and first.at <= last.at else None


def _size(node: Node) -> tuple[int | None, int | None]:
    if isinstance(node, Ref):
        return 1, 1
    if isinstance(node, Range):
        return _count(node.row0, node.row1), _count(node.col0, node.col1)
    return None, None


def _as_range(node: Ref | Range) -> Range:
    return Range(node.sheet, node.row, node.col, node.row, node.col) if isinstance(node, Ref) else node


def _cells(sheet: str | None, row0: Axis, col0: Axis, row1: Axis, col1: Axis) -> Ref | Range:
    return Ref(sheet, row0, col0) if (row0, col0) == (row1, col1) else Range(sheet, row0, col0, row1, col1)


def _row_of(table: Range, number: int) -> Range:
    row = _shift(table.row0, number - 1)
    return Range(table.sheet, row, table.col0, row, table.col1)


def _column_of(table: Range, number: int) -> Range:
    col = _shift(table.col0, number - 1)
    return Range(table.sheet, table.row0, col, table.row1, col)


def _constant(node: Node) -> float | str | bool | None:
    """The value of an expression without references. None when it is not constant."""
    match node:
        case Number(value) | Text(value) | Boolean(value):
            return value
        case Missing():
            return 0
        case Unary(op, operand):
            inner = _constant(operand)
            if isinstance(inner, str) or inner is None:
                return None
            return -inner if op == "-" else inner / 100
        case Binary(op, left, right):
            a, b = _constant(left), _constant(right)
            if a is None or b is None:
                return None
            if op == "&" and all(isinstance(v, (str, int)) and not isinstance(v, bool) for v in (a, b)):
                return f"{a}{b}"
            if isinstance(a, str) or isinstance(b, str):
                return None
            if op == "/":
                return a / b if b else None
            return {"+": a + b, "-": a - b, "*": a * b}.get(op)
    return None


def _whole(node: Node) -> int | None:
    value = _constant(node)
    return None if value is None or isinstance(value, str) or abs(value) > 1e9 else int(value)


def _place(node: Node) -> tuple[int, str] | None:
    """An expression as "a number" or "the formula's own row (or column) plus a number"."""
    if isinstance(node, Call) and node.name in (ROW, COL):
        assert isinstance(node.args[0], Number)
        return int(node.args[0].value), node.name
    value = _whole(node)
    return None if value is None else (value, "")


def _moved(axis: Axis, by: tuple[int, str] | None, way: str) -> Axis | None:
    """The axis after moving it, when the result is again fixed or a plain offset."""
    if by is None or by[1] not in ("", way) or (by[1] and axis.moves):
        return None
    return Axis(axis.at + by[0], axis.moves or bool(by[1]))


def _plus(node: Node, number: int) -> Node:
    if number == 0:
        return node
    if isinstance(node, Number):
        return Number(node.value + number)
    if isinstance(node, Call) and node.name in (ROW, COL):
        return Call(node.name, (_plus(node.args[0], number),))
    return Binary("+" if number > 0 else "-", node, Number(abs(number)))


def _position(axis: Axis, way: str) -> Node:
    """The row or column number an axis points at, without mentioning a cell."""
    return Call(way, (Number(axis.at),)) if axis.moves else Number(axis.at)


def _goes_back(node: Node) -> bool:
    match node:
        case Unary("-", _):
            return True
        case Number(value):
            return value < 0
        case Binary("+" | "-" | "*", left, _):
            return _goes_back(left)
    return False


class _Resolver:
    def __init__(self, tree: Node, sheet: str, row: int, col: int, parser: Parser) -> None:
        self.tree, self.sheet, self.row, self.col, self.parser = tree, sheet, row, col, parser
        self.rules: dict[str, Callable[[Call], Node]] = {
            "VLOOKUP": self.table_lookup, "HLOOKUP": self.table_lookup, "LOOKUP": self.lookup,
            "XLOOKUP": self.xlookup, "INDEX": self.index, "OFFSET": self.offset, "INDIRECT": self.indirect,
            "CHOOSE": self.choose, "AREAS": self.areas, "ROW": self.position, "COLUMN": self.position,
            "ROWS": self.measure, "COLUMNS": self.measure, "UNSHEET.SPAN": self.span,
            "UNSHEET.INTERSECT": self.intersect,
        }  # fmt: skip

    def change(self, node: Node) -> Node:
        if isinstance(node, Binary) and node.op in ("+", "-"):
            own, number = node.left, node.right
            if not isinstance(own, Call) or own.name not in (ROW, COL) or not isinstance(number, Number):
                return node
            if not isinstance(number.value, int):
                return node
            return _plus(own, number.value if node.op == "+" else -number.value)
        if not isinstance(node, Call):
            return node
        pushed = self.push_down(node)
        if pushed is not None:
            return pushed
        rule = self.rules.get(node.name)
        return rule(node) if rule else node

    @cached_property
    def box(self) -> Rect:
        return _box(self.tree, self.sheet, self.row, self.col, self.parser)

    def ends(self, axis: Axis, way: str) -> tuple[int, int]:
        """The lowest and highest row or column an axis points at, over all copies of the formula."""
        if not axis.moves:
            return axis.at, axis.at
        box = self.box
        return (box.r0 + axis.at, box.r1 + axis.at) if way == ROW else (box.c0 + axis.at, box.c1 + axis.at)

    def inside(self, *cells: tuple[Axis, Axis]) -> bool | None:
        """Are these (row, column) pairs on the sheet? None when some copies of the formula differ."""
        answer: bool | None = True
        for row, col in cells:
            for axis, way, limit in ((row, ROW, MAX_ROW), (col, COL, MAX_COL)):
                low, high = self.ends(axis, way)
                if high < 1 or low > limit:
                    return False
                if low < 1 or high > limit:
                    answer = None
        return answer

    def reference(self, call: Call, sheet: str | None, r0: Axis, c0: Axis, r1: Axis, c1: Axis) -> Node:
        """The cells, #REF! when they are off the sheet, or the call itself when that varies."""
        on_sheet = self.inside((r0, c0), (r1, c1))
        if on_sheet is None:
            return call
        return _cells(sheet, r0, c0, r1, c1) if on_sheet else ErrorLiteral("#REF!")

    def push_down(self, call: Call) -> Node | None:
        """SUM(IF(test, cells, other cells)) is IF(test, SUM(cells), SUM(other cells))."""
        entry = REGISTRY.get(call.name)
        if entry is None or call.name in NOT_PUSHED or call.name.startswith("UNSHEET."):
            return None
        kinds = list(entry.params) + list(entry.params[len(entry.params) - entry.repeat :]) * len(call.args)
        for at, (arg, kind) in enumerate(zip(call.args, kinds)):
            if not isinstance(arg, Call) or kind == "value" or arg.name not in ("IF", "CHOOSE"):
                continue
            test, *options = arg.args if arg.args else (Missing(),)
            if not any(isinstance(o, Range) for o in options) or (arg.name == "IF" and len(options) != 2):
                continue
            if any(isinstance(n, (Range, ArrayLiteral)) for n in walk(test)):
                continue
            done = [self.change(Call(call.name, (*call.args[:at], o, *call.args[at + 1 :]))) for o in options]
            return Call(arg.name, (test, *done))
        return None

    # -- lookups

    def table_lookup(self, call: Call) -> Node:
        """VLOOKUP(x, table, 3, FALSE) reads only the first and the third column."""
        if len(call.args) not in (3, 4):
            return call
        wanted, table = call.args[:2]
        number = _whole(call.args[2])
        nearest = _constant(call.args[3]) if len(call.args) == 4 else True
        if number is None or nearest is None or isinstance(nearest, str):
            return call
        name = "UNSHEET.NEAREST" if nearest else "UNSHEET.LOOKUP"
        down = call.name == "VLOOKUP"
        lines = self.joined_columns(table) if down else None
        if lines and 1 <= number <= len(lines):
            return Call(name, (wanted, lines[0], lines[number - 1]))
        if not isinstance(table, (Ref, Range)):
            return call
        table = _as_range(table)
        size = _size(table)[1 if down else 0]
        if size is None:
            return call
        if number < 1:
            return ErrorLiteral("#VALUE!")
        if number > size:
            return call  # #N/A or #REF!, which depends on whether the value is found
        pick = _column_of if down else _row_of
        return Call(name, (wanted, pick(table, 1), pick(table, number)))

    def joined_columns(self, table: Node) -> list[Range] | None:
        """The columns of CHOOSE({1,2}, B:B, A:A) or IF({1,0}, B:B, A:A), used to look to the left."""
        if not isinstance(table, Call) or table.name not in ("CHOOSE", "IF") or len(table.args) < 3:
            return None
        order, *options = table.args
        if not isinstance(order, ArrayLiteral) or len(order.rows) != 1:
            return None
        numbers = [_whole(n) for n in order.rows[0]]
        if table.name == "IF":
            numbers = [None if n is None else 1 if n else 2 for n in numbers]
        found = []
        for number in numbers:
            option = options[number - 1] if number and 1 <= number <= len(options) else None
            if not isinstance(option, Range) or _size(option)[1] != 1:
                return None
            found.append(option)
        return found if len({(r.row0, r.row1) for r in found}) == 1 else None

    def lookup(self, call: Call) -> Node:
        if len(call.args) == 3 and _same_length(call.args[1], call.args[2]):
            return Call("UNSHEET.NEAREST", call.args)
        if len(call.args) == 2 and isinstance(call.args[1], Range):
            table = call.args[1]
            height, width = _size(table)
            if height and width:
                pick, last = (_row_of, height) if width > height else (_column_of, width)
                return Call("UNSHEET.NEAREST", (call.args[0], pick(table, 1), pick(table, last)))
        return call

    def xlookup(self, call: Call) -> Node:
        if 3 <= len(call.args) <= 6 and _same_length(call.args[1], call.args[2]):
            return Call("UNSHEET.XLOOKUP", call.args)
        return call

    def index(self, call: Call) -> Node:
        """INDEX with known positions is a cell, a row or a column."""
        if not 2 <= len(call.args) <= 4:
            return call
        source, *places = call.args
        if len(places) == 3 or isinstance(source, Union):
            parts = source.parts if isinstance(source, Union) else (source,)
            area = _whole(places[2]) if len(places) == 3 else 1
            if area is None:
                return call
            if not 1 <= area <= len(parts):
                return ErrorLiteral("#REF!")
            source, places = parts[area - 1], places[:2]
        if not isinstance(source, (Ref, Range)):
            return self.index_of_values(call, source, places)
        table = _as_range(source)
        height, width = _size(table)
        if len(places) == 1:
            places = [Number(1), places[0]] if height == 1 and width != 1 else [places[0], Number(int(width == 1))]
        call = Call("INDEX", (table, *places))
        down, across = _place(places[0]), _place(places[1])
        all_rows = (table.row0, table.row1) == (TOP, BOTTOM)
        all_columns = (table.col0, table.col1) == (LEFT, RIGHT)
        rows = self.pick(table.row0, table.row1, down, ROW, all_rows)
        cols = self.pick(table.col0, table.col1, across, COL, all_columns)
        for picked in (rows, cols):
            if isinstance(picked, ErrorLiteral):
                return picked
        if isinstance(rows, tuple) and isinstance(cols, tuple):
            return self.reference(call, table.sheet, rows[0], cols[0], rows[1], cols[1])
        if isinstance(rows, tuple):
            if rows[0] != rows[1]:
                return Call("UNSHEET.WHOLECOLUMN", (table, places[1]))
            return self.item(Range(table.sheet, rows[0], table.col0, rows[1], table.col1), places[1])
        if isinstance(cols, tuple):
            if cols[0] != cols[1]:
                return Call("UNSHEET.WHOLEROW", (table, places[0]))
            return self.item(Range(table.sheet, table.row0, cols[0], table.row1, cols[1]), places[0])
        return call

    def pick(
        self, first: Axis, last: Axis, at: tuple[int, str] | None, way: str, everything: bool
    ) -> tuple[Axis, Axis] | ErrorLiteral | None:
        """One line of a range (or all for 0) as its first and last axis. None when it is not known."""
        size = _count(first, last)
        if at is None or size is None:
            return None
        if at[1]:
            axis = _moved(Axis(0, False), at, way) if everything else None
            return (axis, axis) if axis else None
        if at[0] == 0:
            return first, last
        if not 1 <= at[0] <= size:
            return ErrorLiteral("#VALUE!" if at[0] < 0 else "#REF!")
        axis = _shift(first, at[0] - 1)
        return axis, axis

    def item(self, line: Range, place: Node) -> Node:
        """INDEX(line, MATCH(x, keys, 0)) looks x up."""
        if isinstance(place, Call) and place.name == "MATCH" and len(place.args) in (2, 3):
            how = _whole(place.args[2]) if len(place.args) == 3 else 1
            if how is not None and how >= 0 and _same_length(place.args[1], line):
                return Call("UNSHEET.NEAREST" if how else "UNSHEET.LOOKUP", (*place.args[:2], line))
        return Call("INDEX", (line, place))

    def index_of_values(self, call: Call, source: Node, places: list[Node]) -> Node:
        """INDEX((a=x)*(b=y), 0) is a way to calculate cell by cell without an array formula."""
        down = _whole(places[0])
        across = _whole(places[1]) if len(places) == 2 else 0
        if isinstance(source, (ErrorLiteral, Unsupported)):
            return source
        if down == 0 and across is not None:
            widths = {_size(n)[1] for n in walk(source) if isinstance(n, Range)}
            if across == 0 or (across == 1 and widths == {1}):
                return Call("UNSHEET.ARRAY", (source,))
            return Call("UNSHEET.WHOLECOLUMN", (source, places[1]))
        if across == 0 and len(places) == 2:
            return Call("UNSHEET.WHOLEROW", (source, places[0]))
        return call

    def choose(self, call: Call) -> Node:
        number = _whole(call.args[0]) if len(call.args) > 1 else None
        if number is None:
            return call
        return call.args[number] if 1 <= number < len(call.args) else ErrorLiteral("#VALUE!")

    # -- references

    def offset(self, call: Call) -> Node:
        if not 3 <= len(call.args) <= 5 or not isinstance(call.args[0], (Ref, Range)):
            return call
        base = _as_range(call.args[0])
        down, across = call.args[1:3]
        sizes: list[Node | None] = [None, None]
        for place, size in enumerate(call.args[3:]):
            sizes[place] = None if isinstance(size, Missing) else size
        row0, col0 = _moved(base.row0, _place(down), ROW), _moved(base.col0, _place(across), COL)
        rows = self.stretch(row0, base.row0, base.row1, sizes[0], ROW)
        cols = self.stretch(col0, base.col0, base.col1, sizes[1], COL)
        if any(_whole(s) == 0 for s in sizes if s is not None):
            return ErrorLiteral("#REF!")
        if rows and cols:
            return self.reference(call, base.sheet, rows[0], cols[0], rows[1], cols[1])
        return self.open_offset(call, base, row0, col0, rows, cols, sizes)

    def stretch(
        self, start: Axis | None, first: Axis, last: Axis, size: Node | None, way: str
    ) -> tuple[Axis, Axis] | None:
        """The first and last axis of an OFFSET that starts at `start`, if they are known."""
        if start is None:
            return None
        if size is None:
            if start.moves != first.moves and first.moves != last.moves:
                return None
            return start, Axis(last.at + start.at - first.at, start.moves if first.moves == last.moves else last.moves)
        extent = _place(size)
        if extent and not extent[1] and extent[0] < 0:
            return _shift(start, extent[0] + 1), start
        end = _moved(_shift(start, -1), extent, way)
        if end is None or (end.moves == start.moves and end.at < start.at):
            return None
        return (start, end) if self.ends(end, way)[0] >= self.ends(start, way)[start.moves != end.moves] else None

    def open_offset(
        self, call: Call, base: Range, row0: Axis | None, col0: Axis | None,
        rows: tuple[Axis, Axis] | None, cols: tuple[Axis, Axis] | None, sizes: list[Node | None],
    ) -> Node:  # fmt: skip
        """An OFFSET that moves while calculating, as a position in all the cells it could reach."""
        down, across = call.args[1:3]
        height, width = _size(base)
        tall = sizes[0] or (Number(height) if height else None)
        wide = sizes[1] or (Number(width) if width else None)
        if tall is None or wide is None or (col0 is None and _goes_back(across)) or _goes_back(tall) or _goes_back(wide):
            return call
        upwards = row0 is None and _goes_back(down)
        first, last = rows or (row0 or base.row0, BOTTOM)
        left, right = cols or (col0 or base.col0, RIGHT)
        if upwards:
            first, last = TOP, base.row0
        if self.inside((first, left), (last, right)) is not True:
            return call
        area = Range(base.sheet, first, left, last, right)
        down = Number(0) if row0 else down
        across = Number(0) if col0 else across
        if upwards:
            down = Binary("+", _plus(_position(base.row0, ROW), -1), down)
        ends = (Boolean(False),) if upwards else ()
        if tall == wide == Number(1):
            if cols and left == right:
                return Call("UNSHEET.OFFSETITEM", (area, down, *ends))
            if rows and first == last:
                return Call("UNSHEET.OFFSETITEM", (area, across))
            return call if upwards else Call("UNSHEET.OFFSETCELL", (area, down, across))
        return Call("UNSHEET.OFFSETBLOCK", (area, down, across, tall, wide, *ends))

    def indirect(self, call: Call) -> Node:
        if not 1 <= len(call.args) <= 2:
            return call
        letters = _constant(call.args[1]) if len(call.args) == 2 else True
        target = call.args[0]
        if isinstance(target, Call) and target.name == "ADDRESS":
            return self.address(call, target)
        text = _constant(target)
        if not isinstance(text, str) or letters is None:
            return call
        text = text.strip()
        if not text or text.startswith("="):
            return ErrorLiteral("#REF!")
        if not letters:
            return self.numbered(text)
        found = self.parser.parse(text, self.sheet, self.row, self.col)
        if isinstance(found, Unsupported):
            return found
        if isinstance(found, Ref):
            return Ref(found.sheet, self.fixed(found.row, self.row), self.fixed(found.col, self.col))
        if isinstance(found, Range):
            return Range(
                found.sheet, self.fixed(found.row0, self.row), self.fixed(found.col0, self.col),
                self.fixed(found.row1, self.row), self.fixed(found.col1, self.col),
            )  # fmt: skip
        return ErrorLiteral("#REF!")

    def fixed(self, axis: Axis, base: int) -> Axis:
        """An address in a text does not change when the formula is copied."""
        return Axis(axis.resolve(base), False)

    def tab(self, name: str) -> str | None:
        """The sheet with this name, or None for the formula's own sheet. Raises KeyError."""
        found = self.parser.sheet_names[name.lower()]
        return None if found == self.sheet else found

    def address(self, call: Call, target: Call) -> Node:
        """INDIRECT(ADDRESS(row, column))."""
        if not 2 <= len(target.args) <= 5 or any(_constant(a) is None for a in target.args[2:]):
            return call
        row = _moved(Axis(0, False), _place(target.args[0]), ROW)
        col = _moved(Axis(0, False), _place(target.args[1]), COL)
        styles = [_constant(a) for a in target.args[2:4] if not isinstance(a, Missing)]
        if row is None or col is None or any(s != 1 for s in styles):
            return call
        try:
            sheet = self.tab(str(_constant(target.args[4]))) if len(target.args) == 5 else None
        except KeyError:
            return ErrorLiteral("#REF!")
        return self.reference(call, sheet, row, col, row, col)

    def numbered(self, text: str) -> Node:
        """INDIRECT("R2C3", FALSE)."""
        axis = r"(\d+|\[-?\d+\]|)"
        match = re.fullmatch(rf"(?:'?([^!]*?)'?!)?R{axis}C{axis}(?::R{axis}C{axis})?", text, re.IGNORECASE)
        if not match:
            return ErrorLiteral("#REF!")
        try:
            sheet = self.tab(match[1].replace("''", "'")) if match[1] else None
        except KeyError:
            return ErrorLiteral("#REF!")
        parts = [match[2], match[3], *([match[2], match[3]] if match[4] is None else [match[4], match[5]])]
        axes = [Axis(int(p.strip("[]") or 0), not p or p[0] == "[") for p in parts]
        call = Call("INDIRECT", (Text(text), Boolean(False)))
        return self.reference(call, sheet, axes[0], axes[1], axes[2], axes[3])

    def span(self, call: Call) -> Node:
        """A1:INDEX(A1:A9, n) is the first n cells."""
        left, right = call.args
        if isinstance(left, Ref) and isinstance(right, Ref):
            return Range(left.sheet, left.row, left.col, right.row, right.col)
        if not isinstance(left, Ref) or not isinstance(right, Call):
            return call
        if right.name in ("UNSHEET.LOOKUP", "UNSHEET.NEAREST"):
            line, how = right.args[2], Number(int(right.name == "UNSHEET.NEAREST"))
            count: Node = Call("MATCH", (*right.args[:2], how))
        elif right.name == "INDEX" and len(right.args) == 2:
            line, count = right.args
        else:
            return call
        if not isinstance(line, Range) or left.sheet != line.sheet:
            return call
        if line.col0 == line.col1 == left.col:
            start, end, own = line.row0, line.row1, left.row
            cut = Range(line.sheet, own, left.col, end, left.col)
        elif line.row0 == line.row1 == left.row:
            start, end, own = line.col0, line.col1, left.col
            cut = Range(line.sheet, left.row, own, left.row, end)
        else:
            return call
        skipped = _count(start, own)
        if skipped is not None:
            return Call("UNSHEET.FIRST", (cut, _plus(count, 1 - skipped)))
        way = ROW if own is left.row else COL
        if start.moves or self.ends(own, way)[0] < start.at:
            return call
        return Call("UNSHEET.FIRST", (cut, Binary("-", count, _plus(_position(own, way), -start.at))))

    def intersect(self, call: Call) -> Node:
        """The cells two ranges share."""
        a, b = call.args
        if not isinstance(a, (Ref, Range)) or not isinstance(b, (Ref, Range)):
            return call
        a, b = _as_range(a), _as_range(b)
        if a.sheet != b.sheet:
            return ErrorLiteral("#VALUE!")
        ends = []
        for one, two, all_of_it in (
            ((a.row0, a.row1), (b.row0, b.row1), (TOP, BOTTOM)),
            ((a.col0, a.col1), (b.col0, b.col1), (LEFT, RIGHT)),
        ):
            if all_of_it in (one, two):
                ends.append(two if one == all_of_it else one)
            elif _count(*one) is None or _count(*two) is None or one[0].moves != two[0].moves:
                return call
            else:
                moves = one[0].moves
                low, high = max(one[0].at, two[0].at), min(one[1].at, two[1].at)
                if low > high:
                    return ErrorLiteral("#NULL!")
                ends.append((Axis(low, moves), Axis(high, moves)))
        return _cells(a.sheet, ends[0][0], ends[1][0], ends[0][1], ends[1][1])

    # -- numbers that depend on where a reference is, not on what it holds

    def areas(self, call: Call) -> Node:
        if len(call.args) != 1:
            return call
        target = call.args[0]
        if isinstance(target, Union):
            return Number(len(target.parts))
        return Number(1) if isinstance(target, (Ref, Range)) else call

    def position(self, call: Call) -> Node:
        way = ROW if call.name == "ROW" else COL
        if not call.args:
            return Call(way, (Number(0),))
        target = call.args[0]
        if len(call.args) == 1 and isinstance(target, (Ref, Range)):
            table = _as_range(target)
            first, last = (table.row0, table.row1) if way == ROW else (table.col0, table.col1)
            size = _count(first, last)
            if size == 1:
                return _position(first, way)
            if size and size <= 20_000 and "SEQUENCE" in REGISTRY:
                shape = (Number(size), Number(1)) if way == ROW else (Number(1), Number(size))
                return Call("SEQUENCE", (*shape, _position(first, way)))
        if way == ROW and isinstance(target, Call) and target.name == "INDIRECT" and "SEQUENCE" in REGISTRY:
            # ROW(INDIRECT("1:" & n)) counts from 1 to n.
            match target.args[0]:
                case Binary("&", Text(start), end) if re.fullmatch(r"\$?([A-Za-z]*)\$?1:\$?\1\$?", start):
                    return Call("SEQUENCE", (end,))
        return call

    def measure(self, call: Call) -> Node:
        target = call.args[0] if len(call.args) == 1 else None
        if not isinstance(target, (Ref, Range)):
            return call
        table, down = _as_range(target), call.name == "ROWS"
        first, last = (table.row0, table.row1) if down else (table.col0, table.col1)
        size = _count(first, last)
        if size:
            return Number(size)
        if last.moves and not first.moves and self.ends(last, ROW if down else COL)[0] >= first.at:
            return Call(ROW if down else COL, (Number(last.at - first.at + 1),))
        return call


def _same_length(a: Node, b: Node) -> bool:
    """Are both one row or one column, with the same number of cells?"""
    if not isinstance(a, Range) or not isinstance(b, Range):
        return False
    sizes = []
    for node in (a, b):
        height, width = _size(node)
        if height != 1 and width != 1:
            return False
        ends = (node.row0, node.row1) if width == 1 else (node.col0, node.col1)
        # The ends of a growing range must grow together.
        sizes.append(height if width == 1 else width)
        if sizes[-1] is None:
            return width == 1 and _size(b)[1] == 1 and ends == (b.row0, b.row1)
    return sizes[0] == sizes[1]


# -- 2. writing what is left ---------------------------------------------------------------------


def _fixed(scope: Scope, node: Range) -> bool:
    """Does every copy of the formula read the same cells?"""
    if not isinstance(scope, LineScope):
        return True
    down = node.row0.moves or node.row1.moves
    across = node.col0.moves or node.col1.moves
    return not (down and scope.block.shape != ACROSS) and not (across and scope.block.shape != DOWN)


def _absolute(node: Range, rect: Rect) -> Range:
    return Range(node.sheet, *(Axis(at, False) for at in (rect.r0, rect.c0, rect.r1, rect.c1)))


def _named(w: Expressions, scope: Scope, node: Range, code: Code, ending: str) -> Code:
    """Work out a long list once, before the loop over the copies."""
    plain = code.text.replace(".", "").replace("_", "").isalnum()
    if plain or (code.text.endswith("]") and code.text[0] != "[") or not isinstance(scope, LineScope):
        return code
    rect, sheet = scope.clipped(node), scope.sheet_of(node)
    if not _fixed(scope, node) or (isinstance(scope, LoopScope) and scope.member(sheet, rect)):
        return code
    for name, value in scope.before:
        if value == code.text:
            return Code(name, code.kinds, rows=code.rows)
    region = next(iter(w.layout.inside(sheet, rect)), None)
    used = {name for name, _ in scope.before} | set(scope.iterators.values())
    name = w.fresh(f"{region.name}_{ending}" if region and region.name else ending, used)
    scope.before.append((name, code.text))
    return Code(name, code.kinds, rows=code.rows)


def _forced(w: Expressions, node: Node, scope: Scope, how: str) -> Code:
    """An argument that Excel always works out cell by cell, array formula or not."""
    if isinstance(node, Call) and node.name == "UNSHEET.ARRAY":
        node = node.args[0]
    saved, w.arrays = w.arrays, True
    try:
        code = w.block(node, scope, how)
    finally:
        w.arrays = saved
    if isinstance(node, Range) and node not in w.bound:
        return _named(w, scope, node, code, "cells" if how == "line" else "table")
    return code


def _line(w: Expressions, node: Node, scope: Scope) -> Code:
    values = isinstance(node, Call) and node.name == "UNSHEET.ARRAY"
    if values or (isinstance(node, Range) and node not in w.bound):
        return _forced(w, node, scope, "line")
    return w.block(node, scope, "line")


def _filled(w: Expressions, scope: Scope, line: Range) -> tuple[int, int] | None:
    """The first and last cell of a line that can hold something, counted from 0."""
    if not _fixed(scope, line):
        return None
    rect = scope.clipped(line)
    axis = DOWN if rect.width == 1 else ACROSS
    start, end = rect.span(axis)
    spans = [region.rect.span(axis) for region in w.layout.inside(scope.sheet_of(line), rect)]
    if not spans:
        return 0, 0
    return max(start, min(a for a, _ in spans)) - start, min(end, max(b for _, b in spans)) - start


def _part(scope: Scope, line: Range, first: int, last: int) -> Range:
    """Some cells of a line that does not move."""
    rect = scope.rect(line)
    axis = DOWN if rect.width == 1 else ACROSS
    start = rect.span(axis)[0]
    return _absolute(line, rect.cut(axis, start + first, start + last))


def _keys_and_results(w: Expressions, scope: Scope, keys: Node, results: Node, *, trim: bool = True) -> list[Code]:
    """Both lines of a lookup, without the empty cells around the keys."""
    if trim and isinstance(keys, Range) and isinstance(results, Range) and _fixed(scope, results):
        part = _filled(w, scope, keys)
        if part:
            keys, results = _part(scope, keys, *part), _part(scope, results, *part)
    return [_line(w, keys, scope), _line(w, results, scope)]


@special("UNSHEET.LOOKUP", "UNSHEET.NEAREST")
def write_lookup(w: Expressions, call: Call, scope: Scope) -> Code:
    return _lookup(w, call, scope)


def _lookup(w: Expressions, call: Call, scope: Scope) -> Code:
    wanted = w.write(call.args[0], scope)
    keys, results = _keys_and_results(w, scope, call.args[1], call.args[2])
    name = w.helper("lookup_exact" if call.name == "UNSHEET.LOOKUP" else "lookup_nearest")
    return Code(f"{name}({wanted.text}, {keys.text}, {results.text})", results.kinds | E)


@special("UNSHEET.XLOOKUP")
def write_xlookup(w: Expressions, call: Call, scope: Scope) -> Code:
    wanted = w.write(call.args[0], scope)
    keys, results = _keys_and_results(w, scope, call.args[1], call.args[2], trim=not wanted.kinds & K)
    if len(call.args) == 3 and not wanted.kinds & (T | K):
        return Code(f"{w.helper('lookup_exact')}({wanted.text}, {keys.text}, {results.text})", results.kinds | E)
    rest = []
    for place, arg in enumerate(call.args[3:]):
        given = not isinstance(arg, Missing)
        rest.append(w.write(arg, scope) if given else w.error("#N/A") if place == 0 else Code("01"[place - 1], N))
    texts = [c.text for c in (wanted, keys, results, *rest)]
    kinds = results.kinds | (rest[0].kinds if rest else 0) | E
    return Code(f"{w.helper('lookup_flexible')}({', '.join(texts)})", kinds)


@special("VLOOKUP", "HLOOKUP")
def write_table_lookup(w: Expressions, call: Call, scope: Scope) -> Code | None:
    """A lookup whose column number is only known while calculating."""
    if len(call.args) not in (3, 4) or not isinstance(call.args[1], Range) or call.args[1] in w.bound:
        return None
    table, down = call.args[1], call.name == "VLOOKUP"
    rect = scope.rect(table)
    size = rect.width if down else rect.height
    if size > 60 or not _fixed(scope, table):
        return None
    pick = _column_of if down else _row_of
    whole = _absolute(table, rect)
    wanted, number = w.write(call.args[0], scope), w.write(call.args[2], scope)
    nearest = w.write(call.args[3], scope) if len(call.args) == 4 else Code("True")
    sure = _constant(call.args[3]) if len(call.args) == 4 else True
    if number.exact and number.text.isdigit() and sure is not None and not isinstance(sure, str):
        place = int(number.text)
        if place < 1:
            return w.error("#VALUE!")
        if place > size:  # Excel looks first: not found is #N/A, and only then is a missing column #REF!
            keys = scope.line(pick(whole, 1))
            return Code(f"{w.helper('lookup_nearest' if sure else 'lookup_exact')}({wanted.text}, {keys.text}, [])", E)
        name = "UNSHEET.NEAREST" if sure else "UNSHEET.LOOKUP"
        return _lookup(w, Call(name, (call.args[0], pick(whole, 1), pick(whole, place))), scope)
    part = _filled(w, scope, pick(whole, 1)) or (0, 0)
    lines = [scope.line(_part(scope, pick(whole, n), *part)) for n in range(1, size + 1)]
    kinds = E
    for line in lines:
        kinds |= line.kinds
    code = Code(f"[{', '.join(line.text for line in lines)}]", kinds)
    if any(line.text.startswith("[row[") for line in lines):
        rows = Rect(rect.r0 + part[0], rect.c0, rect.r0 + part[1], rect.c1)
        code = Code(f"{w.helper('transpose')}({scope.table(_absolute(table, rows)).text})", kinds)
    if any(not line.text.replace(".", "").replace("_", "").isalnum() for line in lines):
        code = _named(w, scope, whole, code, "columns" if down else "rows")
    texts = [wanted.text, code.text, number.text] + ([nearest.text] if len(call.args) == 4 else [])
    return Code(f"{w.helper('lookup_in_lines')}({', '.join(texts)})", kinds)


@special("LOOKUP")
def write_lookup_in_array(w: Expressions, call: Call, scope: Scope) -> Code:
    if len(call.args) not in (2, 3):
        raise FormulaError("LOOKUP has the wrong number of arguments")
    wanted = w.write(call.args[0], scope)
    how = "table" if len(call.args) == 2 else "line"
    parts = [_forced(w, arg, scope, how) for arg in call.args[1:]]
    name = w.helper("lookup_in_array" if how == "table" else "lookup_nearest")
    return Code(f"{name}({', '.join(c.text for c in (wanted, *parts))})", parts[-1].kinds | E)


@special("MATCH")
def write_match(w: Expressions, call: Call, scope: Scope) -> Code:
    if len(call.args) not in (2, 3):
        raise FormulaError("MATCH has the wrong number of arguments")
    wanted, keys = w.write(call.args[0], scope), call.args[1]
    how = _constant(call.args[2]) if len(call.args) == 3 else 1
    if isinstance(keys, Range) and keys not in w.bound:
        rect = scope.rect(keys)
        if rect.height > 1 and rect.width > 1:
            return w.error("#N/A")
        part = _filled(w, scope, keys)
        if part:
            keys = _part(scope, keys, 0, part[1])
    line = _line(w, keys, scope)
    if how is None or isinstance(how, str):
        kind = w.write(call.args[2], scope)
        return Code(f"{w.helper('position_of')}({wanted.text}, {line.text}, {kind.text})", N | E)
    name = "position_exact" if how == 0 else "position_nearest" if how > 0 else "position_nearest_above"
    return Code(f"{w.helper(name)}({wanted.text}, {line.text})", N | E)


@special("INDEX")
def write_index(w: Expressions, call: Call, scope: Scope) -> Code:
    if len(call.args) not in (2, 3):
        raise FormulaError("this form of INDEX is not supported")
    table = call.args[0]
    places = [w.write(a, scope) for a in call.args[1:]]
    texts = [p.text for p in places]
    if not isinstance(table, Range) or table in w.bound:
        code = _forced(w, table, scope, "table")
        return Code(f"{w.helper('cell_at')}({', '.join([code.text, *texts])})", code.kinds | E)
    rect, used = scope.rect(table), scope.clipped(table)
    if len(places) == 1 and 1 in (rect.height, rect.width):
        if _fixed(scope, table) and places[0].exact and texts[0].isdigit() and 1 <= int(texts[0]) <= rect.size:
            at = _part(scope, table, int(texts[0]) - 1, int(texts[0]) - 1)
            return scope.ref(Ref(at.sheet, at.row0, at.col0))
        part = _filled(w, scope, table)
        short = part is not None and part[1] + 1 < rect.size
        line = _line(w, _part(scope, table, 0, part[1]) if part else table, scope)
        size = f", {rect.size}" if short or used.size < rect.size else ""
        return Code(f"{w.helper('item_at')}({line.text}, {texts[0]}{size})", line.kinds | E | (K if size else 0))
    code = _forced(w, table, scope, "table")
    _limit(code)
    sizes = [str(rect.height), str(rect.width)] if used != rect and len(places) == 2 else []
    return Code(
        f"{w.helper('cell_at')}({', '.join([code.text, *texts, *sizes])})", code.kinds | E | (K if sizes else 0)
    )


def _limit(code: Code) -> None:
    if len(code.text) > LONGEST_TABLE:
        raise FormulaError("it can reach too many separate cells")


@special("UNSHEET.FIRST")
def write_first_cells(w: Expressions, call: Call, scope: Scope) -> Code:
    line, count = _line(w, call.args[0], scope), w.write(call.args[1], scope)
    assert isinstance(call.args[0], Range)
    size, used = scope.rect(call.args[0]).size, scope.clipped(call.args[0]).size
    more = f", {size}" if used < size else ""
    return _array(w, f"{w.helper('first_cells')}({line.text}, {count.text}{more})", line.kinds | K | E)


def _array(w: Expressions, text: str, kinds: int) -> Code:
    """A helper that gives rows. A cell on its own shows the top-left value."""
    return Code(text if w.arrays else f"{w.helper('first')}({text})", kinds)


@special("UNSHEET.ARRAY")
def write_values(w: Expressions, call: Call, scope: Scope) -> Code:
    code = _forced(w, call, scope, "table")
    return _array(w, code.text, code.kinds)


@special(
    "XLOOKUP", "XMATCH", "TRANSPOSE", "FILTER", "SORT", "SORTBY", "UNIQUE", "CHOOSEROWS", "CHOOSECOLS", "TAKE",
    "DROP", "VSTACK", "HSTACK", "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS", "EXPAND", "UNSHEET.WHOLEROW",
    "UNSHEET.WHOLECOLUMN", "UNSHEET.OFFSETITEM", "UNSHEET.OFFSETCELL", "UNSHEET.OFFSETBLOCK",
)  # fmt: skip
def write_table_function(w: Expressions, call: Call, scope: Scope) -> Code:
    """Functions whose table arguments are always worked out cell by cell."""
    entry = REGISTRY[call.name]
    args, kinds = [], E
    for place, (arg, kind) in enumerate(zip(call.args, w.params(call, entry))):
        if kind == "value" and isinstance(arg, Missing) and call.name == "XLOOKUP":
            code = [w.error("#N/A"), Code("0"), Code("1")][place - 3]
        elif kind == "value" and isinstance(arg, Missing) and place == len(call.args) - 1:
            continue
        else:
            code = w.write(arg, scope) if kind == "value" else _forced(w, arg, scope, kind)
            _limit(code)
        kinds |= code.kinds
        args.append(code.text)
    if call.name == "XMATCH":
        kinds = N | E
    if call.name.startswith("UNSHEET.OFFSET"):
        kinds |= K
    text = f"{w.helper(entry.helper)}({', '.join(args)})"
    return _array(w, text, kinds) if "A" in entry.returns else Code(text, kinds)


@special("CHOOSE")
def write_choose(w: Expressions, call: Call, scope: Scope) -> Code:
    if len(call.args) < 2:
        raise FormulaError("CHOOSE has the wrong number of arguments")
    number, *options = (w.write(a, scope) for a in call.args)
    if number.exact and number.text.isdigit():
        place = int(number.text)
        return options[place - 1] if 1 <= place <= len(options) else w.error("#VALUE!")
    kinds = E
    for option in options:
        kinds |= option.kinds
    return Code(f"{w.helper('choose_value')}({', '.join(c.text for c in (number, *options))})", kinds)


@special("HYPERLINK")
def write_hyperlink(w: Expressions, call: Call, scope: Scope) -> Code:
    if len(call.args) not in (1, 2):
        raise FormulaError("HYPERLINK has the wrong number of arguments")
    return w.write(call.args[-1], scope)


@special(ROW, COL)
def write_position(w: Expressions, call: Call, scope: Scope) -> Code:
    """The formula's own row or column number, plus a constant."""
    assert isinstance(call.args[0], Number)
    down, shape = call.name == ROW, scope.block.shape
    at = int(call.args[0].value) + (scope.row if down else scope.col)
    if shape == "cell" or shape == (ACROSS if down else DOWN):
        return Code(str(at), N, ATOM if at >= 0 else SIGN, exact=True)
    if isinstance(scope, GridScope) and not down:
        numbers = f"range({at}, {at + scope.block.rect.width})"
        if numbers not in scope.inner:
            used = set(scope.iterators.values()) | set(scope.inner.values())
            scope.inner[numbers] = w.fresh("column_number", used)
        return Code(scope.inner[numbers], N)
    assert isinstance(scope, LineScope)
    scope.indexed = True
    at -= scope.late
    return Code(f"i {'+' if at > 0 else '-'} {abs(at)}", N, ADD) if at else Code("i", N)


@special("OFFSET", "INDIRECT", "UNSHEET.SPAN", "UNSHEET.INTERSECT", "AREAS")
def write_unknown_reference(w: Expressions, call: Call, scope: Scope) -> Code:
    if call.name == "OFFSET" and scope.block.shape == "cell" and len(call.args) > 2:
        base, down, across = call.args[0], _whole(call.args[1]), _whole(call.args[2])
        if isinstance(base, (Ref, Range)) and down is not None and across is not None:
            rect = scope.rect(base)
            if not (1 <= rect.r0 + down <= MAX_ROW and 1 <= rect.c0 + across <= MAX_COL):
                return w.error("#REF!")
    what = {
        "OFFSET": "OFFSET with a position that is only known while calculating",
        "INDIRECT": "INDIRECT with an address that is only known while calculating",
        "UNSHEET.SPAN": "a range whose ends are only known while calculating",
    }
    return w.not_available(what.get(call.name, "this way of combining ranges is not supported"))
