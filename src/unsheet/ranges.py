"""Functions that read other cells than the ones written in the formula.

SUBTOTAL leaves out other subtotals and rows hidden by a filter. SUMIF takes the size of its last
range from its first. Both are settled here, before any code is written.
"""

from __future__ import annotations

import re
from collections.abc import Callable

from .parser import Axis, Call, ErrorLiteral, Node, Number, Range, Ref, rebuild
from .patterns import Rect, clip, rect_at
from .reader import Sheet, Workbook

PLAIN = {
    1: "AVERAGE", 2: "COUNT", 3: "COUNTA", 4: "MAX", 5: "MIN", 6: "PRODUCT", 7: "STDEV", 8: "STDEVP",
    9: "SUM", 10: "VAR", 11: "VARP",
}  # fmt: skip
ZERO_WHEN_EMPTY = ("SUM", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT")
_SUBTOTAL = re.compile(r"\b(SUBTOTAL|AGGREGATE)\s*\(", re.IGNORECASE)


def resize_sums(tree: Node, sheet: str, row: int, col: int) -> Node:
    """SUMIF(A2:A10, x, B2) adds up B2:B10: only the first cell of the last range counts.

    When that would reach the formula's own cell the range stays as written, since Excel sees no circle there.
    """

    def change(node: Node) -> Node:
        if not isinstance(node, Call) or node.name not in ("SUMIF", "AVERAGEIF") or len(node.args) != 3:
            return node
        keys, wanted, sums = node.args
        if not isinstance(keys, (Ref, Range)) or not isinstance(sums, (Ref, Range)):
            return node
        if isinstance(keys, Ref):
            tall = wide = 0
        elif keys.row0.moves == keys.row1.moves and keys.col0.moves == keys.col1.moves:
            tall, wide = keys.row1.at - keys.row0.at, keys.col1.at - keys.col0.at
        else:
            return node
        top, left = (sums.row, sums.col) if isinstance(sums, Ref) else (sums.row0, sums.col0)
        if not tall and not wide:
            return Call(node.name, (keys, wanted, Ref(sums.sheet, top, left)))
        ends = Axis(top.at + tall, top.moves), Axis(left.at + wide, left.moves)
        full = Range(sums.sheet, top, left, *ends)
        if (sums.sheet or sheet) == sheet and rect_at(full, row, col).meets(Rect(row, col, row, col)):
            width = 0 if isinstance(sums, Ref) else sums.col1.at - sums.col0.at
            if not isinstance(keys, Range) or not tall or wide <= width:
                return node
            # Still matched cell by cell, so both must be equally wide.
            narrow = Range(keys.sheet, keys.row0, keys.col0, keys.row1, Axis(keys.col0.at + width, keys.col0.moves))
            return Call(node.name, (narrow, wanted, sums))
        return Call(node.name, (keys, wanted, full))

    return rebuild(tree, change)


class Subtotals:
    def __init__(self, book: Workbook) -> None:
        self.sheets = {s.name: s for s in book.sheets}
        self.totals: dict[str, set[tuple[int, int]]] = {}

    def settle(self, tree: Node, sheet: str, row: int, col: int) -> Node:
        """The tree with every SUBTOTAL in it written as a plain total."""

        def change(node: Node) -> Node:
            if not isinstance(node, Call) or node.name != "SUBTOTAL" or len(node.args) < 2:
                return node
            if not isinstance(node.args[0], Number) or not all(isinstance(a, (Ref, Range)) for a in node.args[1:]):
                return node
            number = int(node.args[0].value)
            name = PLAIN.get(number - 100 if number > 100 else number)
            if name is None:
                return ErrorLiteral("#VALUE!")
            pieces: list[Node] = []
            for arg in node.args[1:]:
                assert isinstance(arg, (Ref, Range))
                pieces += self.counted(arg, arg.sheet or sheet, row, col, number > 100)
            if pieces:
                return Call(name, tuple(pieces))
            return Number(0) if name in ZERO_WHEN_EMPTY else ErrorLiteral("#DIV/0!")

        return rebuild(tree, change)

    def nested(self, sheet: Sheet) -> set[tuple[int, int]]:
        if sheet.name not in self.totals:
            self.totals[sheet.name] = {
                at for at, cell in sheet.cells.items() if cell.formula and _SUBTOTAL.search(cell.formula)
            }
        return self.totals[sheet.name]

    def counted(self, node: Ref | Range, name: str, row: int, col: int, skip_hidden: bool) -> list[Node]:
        """The parts of a reference that a subtotal takes into account."""
        sheet = self.sheets.get(name)
        area = clip(rect_at(node, row, col), sheet)
        if sheet is None or area is None:
            return [node]
        hidden = sheet.hidden_rows if skip_hidden else sheet.filtered_rows
        gone = {r for r in hidden if area.r0 <= r <= area.r1}
        nested = {at for at in self.nested(sheet) if area.r0 <= at[0] <= area.r1 and area.c0 <= at[1] <= area.c1}
        if not gone and not nested:
            return [node]
        # Rows that leave out the same columns stay together.
        left_out: dict[int, set[int]] = {}
        for r, c in nested:
            left_out.setdefault(r, set()).add(c)
        everything = set(range(area.c0, area.c1 + 1))
        for r in gone:
            left_out[r] = everything
        parts: list[Node] = []
        start = area.r0
        for r in [*sorted(left_out), area.r1 + 1]:
            if start < r:
                parts.append(_piece(node, Rect(start, area.c0, r - 1, area.c1), row, col))
            for first, last in _runs(everything - left_out.get(r, everything)):
                parts.append(_piece(node, Rect(r, first, r, last), row, col))
            start = r + 1
        return parts


def _runs(numbers: set[int]) -> list[tuple[int, int]]:
    runs: list[tuple[int, int]] = []
    for n in sorted(numbers):
        if runs and runs[-1][1] == n - 1:
            runs[-1] = (runs[-1][0], n)
        else:
            runs.append((n, n))
    return runs


def _piece(node: Ref | Range, rect: Rect, row: int, col: int) -> Ref | Range:
    """Part of a reference, moving with the formula in the same way as the whole."""
    if isinstance(node, Ref):
        return node
    down = _axis(node.row0.moves or node.row1.moves, row)
    across = _axis(node.col0.moves or node.col1.moves, col)
    if rect.size == 1:
        return Ref(node.sheet, down(rect.r0), across(rect.c0))
    return Range(node.sheet, down(rect.r0), across(rect.c0), down(rect.r1), across(rect.c1))


def _axis(moves: bool, home: int) -> Callable[[int], Axis]:
    return lambda at: Axis(at - home if moves else at, moves)
