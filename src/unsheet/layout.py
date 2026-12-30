"""Where every cell lives in the generated code, and how to write any rectangle of cells."""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass

from .patterns import ACROSS, DOWN, Rect
from .reader import ErrorValue, Sheet, Value

# What a value can be. Combined with |.
N, T, B, E, K = 1, 2, 4, 8, 16  # number, text, TRUE/FALSE, error, empty

# How tightly an expression binds, loosest first.
TERNARY, LOGIC, COMPARE, ADD, MULTIPLY, SIGN, POWER, ATOM = range(8)


@dataclass(slots=True)
class Code:
    text: str
    kinds: int = N
    binds: int = ATOM
    exact: bool = False  # a typed-in number or a constant, so == is safe
    blank: bool = False  # known to be an empty cell
    rows: bool = False  # a list of rows rather than single values

    def at(self, level: int) -> str:
        """The text, in brackets if it binds more loosely than `level`."""
        return self.text if self.binds >= level else f"({self.text})"


@dataclass(eq=False, slots=True)
class Region:
    """Cells that share one variable: a single value, a list, or a list of rows."""

    sheet: str
    rect: Rect
    shape: str  # "cell", "down", "across" or "grid"
    is_input: bool
    name: str = ""
    label: str = ""
    kinds: int = N
    path: str = ""  # how to write it from the function being generated
    stage: int = -1
    # Loops keep earlier values at the front of the list, so list position 0 is before rect
    lead: int = 0
    lead_after: int = 0
    loop_axis: str = ""
    # Set when this one cell is kept as an item of another region's list: (that region, position)
    inside: tuple[Region, int] | None = None


def kind_of(value: Value) -> int:
    if value is None:
        return K
    if isinstance(value, bool):
        return B
    if isinstance(value, str):
        return T
    return E if isinstance(value, ErrorValue) else N


LONG = 80  # a range that takes more code than this gets a name when it is used again


class Layout:
    def __init__(self, sheets: dict[str, Sheet]) -> None:
        self.sheets = sheets
        self.owner: dict[str, dict[tuple[int, int], Region]] = defaultdict(dict)
        self.known: dict[tuple[str, Rect], list[Region]] = {}  # what each range touches, kept because ranges repeat
        self.regions: list[Region] = []
        self.long: dict[str, tuple[str, Rect]] = {}  # ranges that take a lot of code, by that code
        # Cells copied to the front of a looped list: a line that starts there can use that list
        self.starts: dict[str, dict[tuple[int, int], Region]] = defaultdict(dict)

    def remember_start(self, region: Region) -> None:
        """After a loop, its list also holds the cells just before the looped ones."""
        first = region.rect.span(region.loop_axis)[0]
        if region.lead:
            before = region.rect.cut(region.loop_axis, first - region.lead, first - 1)
            for at in before.cells():
                self.starts[region.sheet][at] = region

    def add(self, region: Region) -> None:
        self.regions.append(region)
        self.known.clear()
        cells = self.owner[region.sheet]
        for at in region.rect.cells():
            cells[at] = region

    def find(self, sheet: str, row: int, col: int) -> Region | None:
        return self.owner[sheet].get((row, col))

    def _alone(self, sheet: str, looped: Region) -> bool:
        """Are the cells at the front of this looped list single cells, not parts of another list?"""
        return all(
            (r := self.find(sheet, *at)) is not None and r.shape == "cell"
            for at, owner in self.starts[sheet].items() if owner is looped
        )  # fmt: skip

    def region_at(self, sheet: str, row: int, col: int) -> Region | None:
        """Like find, but a cell kept at the front of a looped list belongs to that list."""
        return self.starts[sheet].get((row, col)) or self.find(sheet, row, col)

    def extent(self, sheet: str) -> tuple[int, int]:
        found = self.sheets.get(sheet)
        return (found.max_row, found.max_col) if found else (0, 0)

    def inside(self, sheet: str, rect: Rect) -> list[Region]:
        """The regions that `rect` touches, in reading order."""
        if (sheet, rect) not in self.known:
            self.known[sheet, rect] = self._search(sheet, rect)
        return self.known[sheet, rect]

    def _search(self, sheet: str, rect: Rect) -> list[Region]:
        cells = self.owner[sheet]
        if rect.size <= 5000 or rect.size <= 4 * len(self.regions):
            seen = {id(r): r for at in rect.cells() if (r := cells.get(at))}
            return list(seen.values())
        hits = [r for r in self.regions if r.sheet == sheet and r.rect.meets(rect)]
        return sorted(hits, key=lambda r: (r.rect.r0, r.rect.c0))

    # -- one cell --------------------------------------------------------------------------------

    def cell(self, sheet: str, row: int, col: int) -> Code:
        region = self.find(sheet, row, col)
        if region is None:
            return Code("None", K, blank=True)
        rect, path = region.rect, region.path
        exact = region.is_input
        if region.shape == "cell":
            return Code(path, region.kinds, exact=exact)
        if region.shape == "grid":
            return Code(f"{path}[{row - rect.r0}][{col - rect.c0}]", region.kinds, exact=exact)
        index = row - rect.r0 if region.shape == DOWN else col - rect.c0
        if index == rect.size - 1 and index > 0 and not region.lead_after:
            return Code(f"{path}[-1]", region.kinds, exact=exact)
        return Code(f"{path}[{index + region.lead}]", region.kinds, exact=exact)

    # -- a row or a column -----------------------------------------------------------------------

    def _slice(self, path: str, first: int, last: int, size: int) -> str:
        """path[first : last + 1], written as simply as possible."""
        if first == 0 and last == size - 1:
            return path
        start = str(first) if first else ""
        end = "" if last == size - 1 else str(last + 1)
        return f"{path}[{start}:{end}]"

    def pieces(self, sheet: str, rect: Rect, axis: str) -> list[tuple[str, int, int, Region | None]]:
        """A line of cells as (code, kinds, length, region) parts.

        A single value has length 0, a run of empty cells has code "".
        """
        parts: list[tuple[str, int, int, Region | None]] = []
        at, last = rect.span(axis)
        fixed = rect.c0 if axis == DOWN else rect.r0
        cells = self.owner[sheet]
        while at <= last:
            row, col = (at, fixed) if axis == DOWN else (fixed, at)
            region = cells.get((row, col))
            ahead = self.starts[sheet].get((row, col))
            if ahead and ahead.loop_axis == axis and ahead.rect.span(axis)[0] <= last:
                low = ahead.rect.span(axis)[0] - ahead.lead
                end = min(ahead.rect.span(axis)[1], last)
                size = ahead.rect.size + ahead.lead
                parts.append((self._slice(ahead.path, at - low, end - low, size), ahead.kinds, end - at + 1, ahead))
                at = end + 1
                continue
            if region is None:
                start = at
                while at <= last and ((at, fixed) if axis == DOWN else (fixed, at)) not in cells:
                    at += 1
                parts.append(("", K, at - start, None))
                continue
            low, high = region.rect.span(axis)
            if region.shape == axis or (region.shape == "grid" and region.rect.span(axis)[1] > at):
                end = min(high, last)
                size = high - low + 1
                if region.shape == axis:
                    code = self._slice(
                        region.path, at - low + region.lead, end - low + region.lead,
                        size + region.lead + region.lead_after,
                    )  # fmt: skip
                elif axis == ACROSS:
                    code = self._slice(f"{region.path}[{row - region.rect.r0}]", at - low, end - low, size)
                else:
                    rows = self._slice(region.path, at - low, end - low, size)
                    code = f"[row[{col - region.rect.c0}] for row in {rows}]"
                parts.append((code, region.kinds, end - at + 1, region))
                at = end + 1
            else:
                code_cell = self.cell(sheet, row, col)
                parts.append((code_cell.text, code_cell.kinds, 0, region))
                at += 1
        return parts

    def line(self, sheet: str, rect: Rect, axis: str, *, trim: bool = False) -> Code:
        """One row or column as a list."""
        parts = self.pieces(sheet, rect, axis)
        if trim:
            while parts and parts[-1][0] == "":
                parts.pop()
        kinds = 0
        for part in parts:
            kinds |= part[1]
        if len(parts) == 1 and parts[0][2] and parts[0][0]:
            return Code(parts[0][0], kinds)
        items = []
        for code, _, length, _ in parts:
            if code == "":
                items.append("None" if length == 1 else f"*[None] * {length}")
            else:
                items.append(f"*{code}" if length else code)
        return self._noted(Code(f"[{', '.join(items)}]", kinds, blank=all(p[0] == "" for p in parts)), sheet, rect)

    def _noted(self, code: Code, sheet: str, rect: Rect) -> Code:
        if len(code.text) >= LONG:
            self.long[code.text] = sheet, rect
        return code

    # -- a rectangle -----------------------------------------------------------------------------

    def table(self, sheet: str, rect: Rect) -> tuple[Code, str]:
        """A rectangle as a list of rows. Also returns the helper it needs, if any."""
        region = self.find(sheet, rect.r0, rect.c0)
        if region and region.shape == "grid" and region.rect.holds(rect):
            rows = self._slice(region.path, rect.r0 - region.rect.r0, rect.r1 - region.rect.r0, region.rect.height)
            if rect.width == region.rect.width:
                return Code(rows, region.kinds, rows=True), ""
            part = self._slice("row", rect.c0 - region.rect.c0, rect.c1 - region.rect.c0, region.rect.width)
            return Code(f"[{part} for row in {rows}]", region.kinds, rows=True), ""
        by_column = [self.line(sheet, r, DOWN) for r in rect.lines(DOWN)] if rect.width <= 400 else []
        by_row = [self.line(sheet, r, ACROSS) for r in rect.lines(ACROSS)] if rect.height <= 400 else []
        if not by_column and not by_row:
            by_row = [self.line(sheet, r, ACROSS) for r in rect.lines(ACROSS)]
        cost_down = sum(len(c.text) for c in by_column) if by_column else 1 << 60
        cost_across = sum(len(c.text) for c in by_row) if by_row else 1 << 60
        lines = by_row if cost_across <= cost_down else by_column
        kinds = 0
        for code in lines:
            kinds |= code.kinds
        text = ", ".join(c.text for c in lines)
        if lines is by_row:
            return self._noted(Code(f"[{text}]", kinds, rows=True), sheet, rect), ""
        return self._noted(Code(f"side_by_side({text})", kinds, rows=True), sheet, rect), "side_by_side"

    def values(self, sheet: str, rect: Rect) -> list[tuple[Code, bool]]:
        """Every filled part of a rectangle, in any order, as (code, is it a list)."""
        found: list[tuple[Code, bool]] = []
        hits = self.inside(sheet, rect)
        skip: set[tuple[int, int]] = set()  # cells that come along with a looped list
        whole: dict[int, Rect] = {}
        for at, ahead in self.starts[sheet].items():
            if rect.r0 <= at[0] <= rect.r1 and rect.c0 <= at[1] <= rect.c1 and any(
                r is ahead for r in hits
            ) and self._alone(sheet, ahead):
                skip.add(at)
                part = whole.get(id(ahead)) or ahead.rect.overlap(rect)
                assert part is not None
                whole[id(ahead)] = Rect(min(part.r0, at[0]), min(part.c0, at[1]), part.r1, part.c1)
        for region in hits:
            part = region.rect.overlap(rect)
            assert part is not None
            if id(region) in whole:
                found.append((self.line(sheet, whole[id(region)], region.shape), True))
                continue
            if region.shape == "cell" and (region.rect.r0, region.rect.c0) in skip:
                continue
            if region.shape == "cell":
                found.append((Code(region.path, region.kinds), False))
            elif region.shape == "grid":
                if part.height == 1 or part.width == 1:
                    axis = ACROSS if part.height == 1 else DOWN
                    if part.size == 1:
                        found.append((self.cell(sheet, part.r0, part.c0), False))
                    else:
                        found.append((self.line(sheet, part, axis), True))
                else:
                    found.append((self.table(sheet, part)[0], True))
            elif part.size == 1 and region.rect.size > 1:
                found.append((self.cell(sheet, part.r0, part.c0), False))
            else:
                found.append((self.line(sheet, part, region.shape), True))
        return found
