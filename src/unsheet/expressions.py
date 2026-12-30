"""Turn formula trees into Python expressions.

The rule everywhere: write the plain Python a person would write when the kinds of the values
prove it gives Excel's answer, and call a small helper when they do not.
"""

from __future__ import annotations

import keyword
from collections.abc import Callable

from .functions import REGISTRY
from .functions.spec import Spec
from .layout import (
    ADD,
    ATOM,
    COMPARE,
    LOGIC,
    MULTIPLY,
    POWER,
    SIGN,
    TERNARY,
    B,
    Code,
    E,
    K,
    Layout,
    N,
    Region,
    T,
)  # fmt: skip
from .naming import element_name, find_label, snake
from .parser import (
    ArrayLiteral,
    Binary,
    Boolean,
    Call,
    ErrorLiteral,
    FormulaError,
    LocalName,
    Missing,
    Node,
    Number,
    Range,
    Ref,
    Text,
    Unary,
    Union,
    Unsupported,
    walk,
)  # fmt: skip
from .patterns import ACROSS, DOWN, Block, Rect, place, rect_at
from .reader import MAX_COL, MAX_ROW, Sheet

ERROR_NAMES = {
    "#NULL!": "NULL", "#DIV/0!": "DIV0", "#VALUE!": "VALUE", "#REF!": "REF", "#NAME?": "NAME",
    "#NUM!": "NUM", "#N/A": "NA", "#GETTING_DATA": "GETTING_DATA", "#SPILL!": "SPILL", "#CALC!": "CALC",
}  # fmt: skip
COMPARE_HELPERS = {"=": "equal", "<>": "differs", "<": "less", "<=": "at_most", ">": "greater", ">=": "at_least"}
KIND_LETTERS = {"N": N, "T": T, "B": B, "K": K}


class Scope:
    """How references read inside one block. This one is for a formula in a single cell."""

    def __init__(self, writer: Expressions, block: Block) -> None:
        self.w, self.block, self.layout = writer, block, writer.layout
        self.row, self.col = block.rect.r0, block.rect.c0
        self.late = 0  # the loop turn that writes the block's first cell

    def sheet_of(self, node: Ref | Range) -> str:
        return node.sheet or self.block.sheet

    def rect(self, node: Ref | Range) -> Rect:
        return rect_at(node, self.row, self.col)

    def ref(self, node: Ref) -> Code:
        rect = self.rect(node)
        return self.layout.cell(self.sheet_of(node), rect.r0, rect.c0)

    def clipped(self, node: Range) -> Rect:
        """Cut whole-column and oversized ranges down to the part of the sheet that is used."""
        rect = self.rect(node)
        rows, cols = self.w.reach or self.layout.extent(self.sheet_of(node))
        return Rect(rect.r0, rect.c0, max(rect.r0, min(rect.r1, rows)), max(rect.c0, min(rect.c1, cols)))

    def values(self, node: Ref | Range) -> list[tuple[Code, bool]]:
        if isinstance(node, Ref):
            code = self.ref(node)
            return [] if code.blank else [(code, False)]
        return self.layout.values(self.sheet_of(node), self.clipped(node))

    def line(self, node: Ref | Range) -> Code:
        if isinstance(node, Ref):
            code = self.ref(node)
            return Code(f"[{code.text}]", code.kinds)
        rect = self.clipped(node)
        sheet = self.sheet_of(node)
        if rect.height == 1 or rect.width == 1:
            return self.layout.line(sheet, rect, DOWN if rect.width == 1 else ACROSS)
        table = self.table(node)
        return Code(f"[value for row in {table.text} for value in row]", table.kinds)

    def table(self, node: Ref | Range) -> Code:
        if isinstance(node, Ref):
            code = self.ref(node)
            return Code(f"[[{code.text}]]", code.kinds)
        code, helper = self.layout.table(self.sheet_of(node), self.clipped(node))
        if helper:
            self.w.helpers.add(helper)
        return code

    def shape(self, node: Range) -> tuple[int, int]:
        rect = self.clipped(node)
        return rect.height, rect.width

    def intersect(self, node: Range) -> Code:
        """A range where one value is expected means the cell in the same row or column."""
        rect = self.rect(node)
        moves_down = node.row0.moves or node.row1.moves
        moves_across = node.col0.moves or node.col1.moves
        if self.block.shape != "cell" and (moves_down or moves_across):
            raise FormulaError("it uses a moving range where one value is expected")
        sheet = self.sheet_of(node)
        if rect.width == 1 and rect.height == 1:
            return self.layout.cell(sheet, rect.r0, rect.c0)
        return self.crossing(sheet, rect)

    def crossing(self, sheet: str, rect: Rect) -> Code:
        if rect.width == 1 and rect.r0 <= self.row <= rect.r1:
            return self.layout.cell(sheet, self.row, rect.c0)
        if rect.height == 1 and rect.c0 <= self.col <= rect.c1:
            return self.layout.cell(sheet, rect.r0, self.col)
        if rect.r0 <= self.row <= rect.r1 and rect.c0 <= self.col <= rect.c1:
            return self.layout.cell(sheet, self.row, self.col)
        return self.w.error("#VALUE!")

    def build(self, code: Code) -> str:
        return code.text


class LineScope(Scope):
    """A formula copied down a column or across a row: becomes a list comprehension."""

    def __init__(self, writer: Expressions, block: Block) -> None:
        super().__init__(writer, block)
        self.axis = block.shape
        self.count = block.rect.size
        self.iterators: dict[str, str] = {}  # sequence code -> loop variable
        self.indexed = False
        self.before: list[tuple[str, str]] = []  # helper variables to set first

    # -- naming loop variables

    def taken(self) -> set[str]:
        return set(self.iterators.values())

    def variable(self, sequence: str, region: Region | None, fallback: str, line: Rect | None = None) -> str:
        found = self.iterators.get(sequence)
        if found:
            return found
        used = self.taken()
        name = self.w.item_name(region, used, line) if region else self.w.fresh(fallback, used)
        self.iterators[sequence] = name
        return name

    def hoist(self, code: str, region: Region | None) -> str:
        """Give a long expression a name before the loop, so indexing it stays readable."""
        if code.replace(".", "").replace("_", "").isalnum():
            return code
        for name, value in self.before:
            if value == code:
                return name
        base = f"{region.name}_by_{'row' if self.axis == DOWN else 'column'}" if region else "values"
        name = self.w.fresh(base, {n for n, _ in self.before} | set(self.iterators.values()))
        self.before.append((name, code))
        return name

    # -- references

    def moves(self, node: Ref | Range) -> tuple[bool, bool]:
        if isinstance(node, Ref):
            moves = node.row.moves if self.axis == DOWN else node.col.moves
            return moves, moves
        if self.axis == DOWN:
            return node.row0.moves, node.row1.moves
        return node.col0.moves, node.col1.moves

    def extended(self, rect: Rect, moves: tuple[bool, bool]) -> Rect:
        """Every cell touched over the whole block."""
        first, last = rect.span(self.axis)
        return rect.cut(self.axis, first, last + (self.count - 1) * moves[1])

    def region_at(self, sheet: str, rect: Rect) -> Region | None:
        return next((r for at in rect.cells() if (r := self.layout.region_at(sheet, *at))), None)

    def ref(self, node: Ref) -> Code:
        moves = self.moves(node)
        if not moves[0]:
            return super().ref(node)
        return self.each(self.sheet_of(node), self.extended(self.rect(node), moves))

    def each(self, sheet: str, rect: Rect) -> Code:
        code = self.layout.line(sheet, rect, self.axis)
        if code.blank:
            return Code("None", K, blank=True)
        region = self.region_at(sheet, rect)
        assert region is not None
        name = self.variable(code.text, region, "value", rect)
        return Code(name, code.kinds, exact=region.is_input)

    def intersect(self, node: Range) -> Code:
        moves = self.moves(node)
        rect = self.rect(node)
        first, last = rect.span(self.axis)
        sheet = self.sheet_of(node)
        if moves == (True, True) and rect.size == 1:
            return self.each(sheet, self.extended(rect, moves))
        if moves != (False, False):
            raise FormulaError("it uses a moving range where one value is expected")
        own = self.block.rect.span(self.axis)
        thin = rect.width == 1 if self.axis == DOWN else rect.height == 1
        if thin and rect.size > 1:
            if first <= own[0] and own[1] <= last:
                return self.each(sheet, rect.cut(self.axis, *own))
            raise FormulaError("it uses a range where one value is expected")
        other = rect.span(ACROSS if self.axis == DOWN else DOWN)
        place = self.col if self.axis == DOWN else self.row
        if not thin and rect.width > 1 and rect.height > 1 and first <= own[1] and own[0] <= last:
            if first <= own[0] and own[1] <= last and other[0] <= place <= other[1]:
                line = Rect(own[0], place, own[1], place) if self.axis == DOWN else Rect(place, own[0], place, own[1])
                return self.each(sheet, line)
            raise FormulaError("it uses a range where one value is expected")
        return self.crossing(sheet, rect)

    def _moving(self, node: Range, how: str) -> Code | None:
        """A range that slides, grows or shrinks as the formula is copied."""
        moves = self.moves(node)
        if moves == (False, False):
            return None
        rect, sheet = self.rect(node), self.sheet_of(node)
        full = self.extended(rect, moves)
        first, last = rect.span(self.axis)
        across = full.lines(self.axis)  # one line per perpendicular position
        if moves == (True, True) and first == last:
            if len(across) == 1:
                code = self.each(sheet, full)
                text = f"[{code.text}]" if how != "table" else f"[[{code.text}]]"
                return Code(text, code.kinds)
            sequence, kinds, region = self.slices(sheet, full)
            name = self.variable(sequence, None, "row" if self.axis == DOWN else "column")
            del region
            if how != "table":
                return Code(name, kinds)
            return Code(f"[{name}]" if self.axis == DOWN else f"[[value] for value in {name}]", kinds)
        self.indexed = True
        start = "i" if moves[0] else ""
        stop = _plus("i", last - first + 1) if moves[1] else ""
        window = f"[{start}:{stop}]" if start or stop else ""
        parts = []
        kinds = 0
        for line in across:
            code = self.layout.line(sheet, line, self.axis)
            kinds |= code.kinds
            parts.append(self.hoist(code.text, self.region_at(sheet, line)) + window)
        if how == "table":
            if self.axis == DOWN:
                self.w.helpers.add("side_by_side")
                return Code(f"side_by_side({', '.join(parts)})", kinds)
            return Code(f"[{', '.join(parts)}]", kinds)
        return Code(parts[0] if len(parts) == 1 else f"[{', '.join('*' + p for p in parts)}]", kinds)

    def slices(self, sheet: str, full: Rect) -> tuple[str, int, Region | None]:
        """Something to loop over that gives, per turn, the cells across the direction of travel."""
        code, helper = self.layout.table(sheet, full)
        if helper and self.axis == ACROSS:
            self.w.helpers.add(helper)
        if self.axis == ACROSS:
            lines = [self.layout.line(sheet, r, ACROSS) for r in full.lines(ACROSS)]
            region = self.region_at(sheet, full)
            if region and region.shape == "grid":
                return f"zip(*{code.text})", code.kinds, region
            return f"zip({', '.join(c.text for c in lines)}, strict=True)", code.kinds, region
        if helper:
            lines = [self.layout.line(sheet, r, DOWN) for r in full.lines(DOWN)]
            return f"zip({', '.join(c.text for c in lines)}, strict=True)", code.kinds, None
        return code.text, code.kinds, None

    def few_lines(self, node: Range) -> list[tuple[Code, bool]] | None:
        """SUM over two or three named lines reads best as a + b + c."""
        moves, rect = self.moves(node), self.rect(node)
        if moves != (True, True) or len(set(rect.span(self.axis))) > 1 or rect.size > 5:
            return None
        sheet, full = self.sheet_of(node), self.extended(rect, moves)
        lines = full.lines(self.axis)
        owners = [self.region_at(sheet, line) for line in lines]
        if any(r and r.shape != self.axis for r in owners) or len({id(r) for r in owners if r}) < 2:
            return None
        codes = [self.each(sheet, line) for line in lines]
        return [(code, False) for code in codes if not code.blank]

    def values(self, node: Ref | Range) -> list[tuple[Code, bool]]:
        if isinstance(node, Range) and type(self) is not GridScope:
            few = self.few_lines(node)
            if few is not None:
                return few
        if isinstance(node, Range):
            code = self._moving(node, "values")
            if code:
                return [(code, True)] if code.kinds != K else []
        return super().values(node)

    def line(self, node: Ref | Range) -> Code:
        if isinstance(node, Range):
            code = self._moving(node, "line")
            if code:
                rect = self.rect(node)
                if self.axis == DOWN and rect.height > 1 and rect.width > 1:
                    raise FormulaError("it reads a sliding table")
                return code
        return super().line(node)

    def table(self, node: Ref | Range) -> Code:
        if isinstance(node, Range):
            code = self._moving(node, "table")
            if code:
                return code
        return super().table(node)

    # -- the finished list

    def build(self, code: Code) -> str:
        names = list(self.iterators.values())
        sequences = list(self.iterators)
        if len(names) > 1:
            target, source = f"{', '.join(names)}", f"zip({', '.join(sequences)}, strict=True)"
        elif names:
            target, source = names[0], sequences[0]
        else:
            target = source = ""
        if self.indexed:
            if names:
                target = f"i, ({target})" if len(names) > 1 else f"i, {target}"
                source = f"enumerate({source})"
            else:
                target, source = "i", f"range({self.count})"
        elif not names:
            if not self.w.volatile_used:
                return f"[{code.text}] * {self.count}"
            target, source = "_", f"range({self.count})"
        elif code.text == target:
            simple = source.replace(".", "").replace("_", "").isalnum()
            return source if simple else source if source.startswith("[") else f"list({source})"
        return f"[{code.text} for {target} in {source}]"


class GridScope(LineScope):
    """A formula copied over a whole rectangle: a comprehension inside a comprehension."""

    def __init__(self, writer: Expressions, block: Block) -> None:
        super().__init__(writer, block)
        self.axis = DOWN
        self.count = block.rect.height
        self.inner: dict[str, str] = {}

    def taken(self) -> set[str]:
        return set(self.iterators.values()) | set(self.inner.values())

    def _inner_variable(self, sequence: str, region: Region | None, taken: str = "") -> str:
        if sequence not in self.inner:
            used = set(self.iterators.values()) | set(self.inner.values()) | {taken}
            self.inner[sequence] = self.w.item_name(region, used) if region else self.w.fresh("value", used)
        return self.inner[sequence]

    def ref(self, node: Ref) -> Code:
        down, across = node.row.moves, node.col.moves
        if not across:
            return super().ref(node)
        rect, sheet = self.rect(node), self.sheet_of(node)
        height, width = self.block.rect.height, self.block.rect.width
        full = Rect(rect.r0, rect.c0, rect.r0 + (height - 1) * down, rect.c0 + width - 1)
        region = self.region_at(sheet, full)
        if region is None:
            return Code("None", K, blank=True)
        if not down:
            code = self.layout.line(sheet, full, ACROSS)
            return Code(self._inner_variable(code.text, region), code.kinds, exact=region.is_input)
        code, helper = self.layout.table(sheet, full)
        if helper:
            self.w.helpers.add(helper)
        row = self.iterators.get(code.text) or self.w.fresh(
            f"{element_name(region.name, is_input=False)}_row".replace("_item_row", "_row"),
            set(self.iterators.values()) | set(self.inner.values()),
        )
        self.iterators[code.text] = row
        return Code(self._inner_variable(row, region, row), code.kinds, exact=region.is_input)

    def intersect(self, node: Range) -> Code:
        raise FormulaError("it uses a range where one value is expected")

    def _moving(self, node: Range, how: str) -> Code | None:
        if node.col0.moves or node.col1.moves:
            rect, sheet = self.rect(node), self.sheet_of(node)
            full = Rect(rect.r0, rect.c0, rect.r1, rect.c0 + self.block.rect.width - 1)
            code, helper = self.layout.table(sheet, full)
            if helper:
                self.w.helpers.add(helper)
            sequence = f"zip(*{code.text})"
            if sequence not in self.inner:
                used = set(self.iterators.values()) | set(self.inner.values())
                self.inner[sequence] = self.w.fresh("column", used)
            name = self.inner[sequence]
            return Code(name if how != "table" else f"[[value] for value in {name}]", code.kinds)
        return super()._moving(node, how)

    def build(self, code: Code) -> str:
        width = self.block.rect.width
        names, sequences = list(self.inner.values()), list(self.inner)
        if not names:
            row = f"[{code.text}] * {width}"
            if self.w.volatile_used:
                row = f"[{code.text} for _ in range({width})]"
        elif len(names) == 1:
            row = f"[{code.text} for {names[0]} in {sequences[0]}]"
            if code.text == names[0]:
                row = f"list({sequences[0]})"
        else:
            row = f"[{code.text} for {', '.join(names)} in zip({', '.join(sequences)}, strict=True)]"
        saved, self.w.volatile_used = self.w.volatile_used, True  # each row must be its own list
        built = super().build(Code(row))
        self.w.volatile_used = saved
        return built


class LoopScope(LineScope):
    """A formula that reads earlier results of its own loop."""

    def __init__(
        self, writer: Expressions, block: Block, members: dict[int, Region], late: int, backwards: bool = False
    ) -> None:
        super().__init__(writer, block)
        self.axis = next(iter(members.values())).loop_axis
        self.members, self.late = members, late
        self.own = None if backwards else members.get(id(block))
        self.indexed = True

    def member(self, sheet: str, line: Rect) -> Region | None:
        """The looped region that this line of cells belongs to."""
        for region in self.members.values():
            if region.sheet == sheet and region.rect.meets(line):
                return region
        return None

    def each(self, sheet: str, rect: Rect) -> Code:
        first = rect.span(self.axis)[0]
        region = self.member(sheet, rect)
        if region:
            offset = first - region.rect.span(self.axis)[0] + region.lead - self.late
            if region is self.own and offset == region.lead - 1 and not self.late:
                return Code(f"{region.path}[-1]", region.kinds)  # the item added just before this one
            return Code(f"{region.path}[{_plus('i', offset)}]", region.kinds)
        parts = self.layout.pieces(sheet, rect, self.axis)
        if len(parts) == 1 and parts[0][3] and parts[0][2]:
            found = parts[0][3]
            assert found is not None
            if found.shape == self.axis:
                offset = first - found.rect.span(self.axis)[0] + found.lead - self.late
                return Code(f"{found.path}[{_plus('i', offset)}]", found.kinds, exact=found.is_input)
        code = self.layout.line(sheet, rect, self.axis)
        if code.blank:
            return Code("None", K, blank=True)
        region = self.region_at(sheet, rect)
        return Code(f"{self.hoist(code.text, region)}[{_plus('i', -self.late)}]", code.kinds, exact=bool(region and region.is_input))

    def _moving(self, node: Range, how: str) -> Code | None:
        moves = self.moves(node)
        if moves == (False, False):
            return None
        rect, sheet = self.rect(node), self.sheet_of(node)
        full = self.extended(rect, moves)
        first, last = rect.span(self.axis)
        kinds, parts, single = 0, [], moves == (True, True) and first == last
        for line in full.lines(self.axis):
            if single:
                code = self.each(sheet, line)
                kinds |= code.kinds
                parts.append(code.text)
                continue
            region = self.member(sheet, line)
            if region:
                shift = first - region.rect.span(self.axis)[0] + region.lead
                path = region.path
                kinds |= region.kinds
            else:
                code = self.layout.line(sheet, line, self.axis)
                kinds |= code.kinds
                path, shift = self.hoist(code.text, self.region_at(sheet, line)), 0
            start = _plus("i", shift - self.late) if moves[0] else (str(shift) if shift else "")
            stop = _plus("i", shift - self.late + last - first + 1) if moves[1] else str(shift + last - first + 1)
            parts.append(f"{path}[{start}:{stop}]")
        if single:
            if how == "table":
                text = f"[[{', '.join(parts)}]]" if self.axis == DOWN else f"[{', '.join(f'[{p}]' for p in parts)}]"
                return Code(text, kinds)
            return Code(f"[{', '.join(parts)}]", kinds)
        if how == "table":
            if self.axis == DOWN:
                self.w.helpers.add("side_by_side")
                return Code(f"side_by_side({', '.join(parts)})", kinds)
            return Code(f"[{', '.join(parts)}]", kinds)
        return Code(parts[0] if len(parts) == 1 else f"[{', '.join('*' + p for p in parts)}]", kinds)

    def _fixed(self, node: Range) -> tuple[Region, Rect] | None:
        if self.moves(node) != (False, False):
            return None
        rect, sheet = self.rect(node), self.sheet_of(node)
        region = self.member(sheet, rect)
        return (region, rect) if region else None

    def ref(self, node: Ref) -> Code:
        if not self.moves(node)[0]:
            rect = self.rect(node)
            region = self.member(self.sheet_of(node), rect)
            if region:
                offset = rect.span(self.axis)[0] - region.rect.span(self.axis)[0] + region.lead
                return Code(f"{region.path}[{offset}]", region.kinds)
        return super().ref(node)

    def _own_range(self, node: Range) -> Code | None:
        found = self._fixed(node)
        if not found:
            return None
        region, rect = found
        if len(rect.lines(self.axis)) > 1:
            raise FormulaError("it reads a table that is still being calculated")
        low, high = (v - region.rect.span(self.axis)[0] + region.lead for v in rect.span(self.axis))
        return Code(f"{region.path}[{low}:{high + 1}]", region.kinds)

    def values(self, node: Ref | Range) -> list[tuple[Code, bool]]:
        own = self._own_range(node) if isinstance(node, Range) else None
        return [(own, True)] if own else super().values(node)

    def line(self, node: Ref | Range) -> Code:
        own = self._own_range(node) if isinstance(node, Range) else None
        return own or super().line(node)

    def table(self, node: Ref | Range) -> Code:
        if isinstance(node, Range) and self._fixed(node):
            raise FormulaError("it reads a table that is still being calculated")
        return super().table(node)


def _plus(name: str, offset: int) -> str:
    return name if offset == 0 else f"{name} + {offset}" if offset > 0 else f"{name} - {-offset}"


Special = Callable[["Expressions", Call, Scope], "Code | None"]
SPECIAL: dict[str, Special] = {}


class Expressions:
    """Writes expressions and keeps track of the helpers they need."""

    def __init__(self, layout: Layout) -> None:
        self.layout = layout
        self.helpers: set[str] = set()
        self.reserved: set[str] = set()
        self.volatile_used = False
        self.strict = False
        self.arrays = False  # True inside an array formula
        self.reach: tuple[int, int] | None = None  # where to cut whole columns, instead of at the sheet's end
        self.bound: dict[Node, Code] = {}
        self.sheets: dict[str, Sheet] = {}
        self.labels: dict[tuple[str, Rect], str] = {}

    def fresh(self, name: str, used: set[str]) -> str:
        """A variable name that hides nothing."""
        base, count = name, 2
        while name in self.reserved or name in used:
            name, count = f"{base}_{count}", count + 1
        return name

    def item_name(self, region: Region, used: set[str], line: Rect | None = None) -> str:
        """What to call one item of a list: `price` for prices, or `each_price` when that is taken."""
        name = element_name(region.name, is_input=region.is_input)
        if line and region.shape == "grid" and line.size > 1:  # one row or column of a table: use its own label
            key = region.sheet, line
            if key not in self.labels:
                self.labels[key] = snake(find_label(self.sheets[region.sheet], line, DOWN if line.width == 1 else ACROSS))
            if self.labels[key].isidentifier() and not keyword.iskeyword(self.labels[key]):
                name = self.labels[key]
        if name in self.reserved or name in used:
            name = f"each_{region.name}"
        return self.fresh(name, used)

    def helper(self, name: str) -> str:
        self.helpers.add(name)
        return name

    def error(self, code: str) -> Code:
        name = ERROR_NAMES.get(code)
        if name:
            return Code(self.helper(name), E)
        return Code(f"{self.helper('ExcelError')}({code!r})", E)

    def not_available(self, reason: str) -> Code:
        return Code(f"{self.helper('NotAvailable')}({reason!r})", E)

    # -- expressions -----------------------------------------------------------------------------

    def write(self, node: Node, scope: Scope) -> Code:
        bound = self.bound.get(node)
        if bound is not None:
            return bound
        match node:
            case Number(value):
                return Code(repr(value), N, ATOM if value >= 0 else SIGN, exact=True)
            case Text(value):
                return Code(repr(value), T, exact=True)
            case Boolean(value):
                return Code(repr(value), B, exact=True)
            case ErrorLiteral(code):
                return self.error(code)
            case Missing():
                return Code("None", K, blank=True)
            case Ref():
                return scope.ref(node)
            case Range():
                return scope.intersect(node)
            case Unsupported(reason):
                return self.not_available(reason)
            case Unary(op, operand):
                return self.unary(op, self.write(operand, scope))
            case Binary(op, left, right):
                return self.binary(op, self.write(left, scope), self.write(right, scope))
            case ArrayLiteral(rows):
                return self.write(rows[0][0], scope)
            case Call():
                return self.call(node, scope)
            case Union() | LocalName():
                return self.error("#VALUE!")
        raise FormulaError("it uses something unsheet does not know")

    def number(self, code: Code, level: int) -> str:
        """The code read as a number."""
        if code.blank:
            return "0"
        if code.kinds & (T | K):
            return f"{self.helper('num')}({code.text})"
        return code.at(level)

    def _number_kinds(self, *codes: Code) -> int:
        return N | (E if any(c.kinds & (E | T) for c in codes) else 0)

    def unary(self, op: str, value: Code) -> Code:
        if op == "%":
            return Code(f"{self.number(value, MULTIPLY)} / 100", self._number_kinds(value), MULTIPLY)
        return Code(f"-{self.number(value, POWER)}", self._number_kinds(value), SIGN)

    def binary(self, op: str, left: Code, right: Code) -> Code:
        kinds = self._number_kinds(left, right)
        if op in ("+", "-"):
            return Code(
                f"{self.number(left, ADD)} {op} {self.number(right, MULTIPLY)}", kinds, ADD
            )
        if op == "*":
            return Code(f"{self.number(left, MULTIPLY)} * {self.number(right, SIGN)}", kinds, MULTIPLY)
        if op == "/":
            if right.exact and _is_number(right.text) and float(right.text) != 0:
                return Code(f"{self.number(left, MULTIPLY)} / {right.at(SIGN)}", kinds, MULTIPLY)
            return Code(f"{self.helper('div')}({left.text}, {right.text})", N | E)
        if op == "^":
            if right.text in ("2", "3", "4") and not self.strict:
                return Code(f"{self.number(left, ATOM)} ** {right.text}", kinds, POWER)
            return Code(f"{self.helper('power')}({left.text}, {right.text})", N | E)
        if op == "&":
            return Code(f"{self.text(left)} + {self.text(right)}", T | (left.kinds | right.kinds) & E, ADD)
        return self.compare(op, left, right)

    def text(self, code: Code) -> str:
        if code.blank:
            return "''"
        if code.kinds & ~(T | E):
            return f"{self.helper('text')}({code.text})"
        return code.at(ADD)

    def compare(self, op: str, left: Code, right: Code) -> Code:
        kinds = left.kinds | right.kinds
        python = {"=": "==", "<>": "!="}.get(op, op)
        plain = False
        if kinds == N and not self.strict:
            plain = op not in ("=", "<>") or (left.exact and right.exact)
        elif kinds == T and op in ("=", "<>"):
            plain = any(c.exact and c.text[:1] in "'\"" and c.text.lower() == c.text.upper() for c in (left, right))
        if plain:
            return Code(f"{left.at(ADD)} {python} {right.at(ADD)}", B, COMPARE)
        name = self.helper(COMPARE_HELPERS[op])
        return Code(f"{name}({left.text}, {right.text})", B | kinds & E)

    def choose(self, condition: Code, yes: Code, no: Code) -> Code:
        kinds = yes.kinds | no.kinds
        if condition.kinds & (E | T):
            args = f"{condition.text}, {yes.text}" + ("" if no.text == "False" else f", {no.text}")
            return Code(f"{self.helper('when')}({args})", kinds | E)
        if condition.blank:
            return no
        return Code(f"{yes.at(LOGIC)} if {condition.at(LOGIC)} else {no.at(TERNARY)}", kinds, TERNARY)

    # -- function calls --------------------------------------------------------------------------

    def call(self, node: Call, scope: Scope) -> Code:
        entry = REGISTRY.get(node.name)
        saved = self.reach
        given = self.params(node, entry) if entry else []
        for n, (arg, kind) in enumerate(zip(node.args, given)):
            if kind in ("line", "table") and isinstance(arg, (ErrorLiteral, Unsupported)):
                # A broken range is an error, not a table with an error in it. An error in an earlier value comes first.
                before = [self.write(a, scope) for a, k in zip(node.args[:n], given) if k == "value"]
                texts = [c.text for c in before if c.kinds & E] if isinstance(arg, ErrorLiteral) else []
                broken = self.write(arg, scope)
                return Code(f"{self.helper('first_error')}({', '.join([*texts, broken.text])})", E) if texts else broken
        if entry and any(p in ("line", "table") for p in entry.params):
            # Whole columns of different sheets must be cut at the same row to stay equally long.
            sheets = {scope.sheet_of(n) for a in node.args for n in walk(a) if isinstance(n, Range)}
            if len(sheets) > 1:
                ends = [self.layout.extent(s) for s in sheets]
                self.reach = max(r for r, _ in ends), max(c for _, c in ends)
            # Tables that are matched cell by cell must stay equally wide, also when one runs past the sheet's edge.
            pairs = [a for a, k in zip(node.args, self.params(node, entry)) if k == "line" and isinstance(a, Range)]
            if len({scope.rect(a).width for a in pairs}) == 1 and len({scope.clipped(a).width for a in pairs}) > 1:
                rows = max(self.layout.extent(scope.sheet_of(a))[0] for a in pairs)
                self.reach = rows, max(scope.rect(a).c1 for a in pairs) + getattr(scope, "count", 0)
        try:
            special = SPECIAL.get(node.name)
            code = special(self, node, scope) if special else None
            if code is not None:
                return code
            if entry is None:
                return self.not_available(f"{node.name[:60]} is not supported")
            return self.helper_call(node, entry, scope)
        finally:
            self.reach = saved

    def params(self, node: Call, entry: Spec) -> list[str]:
        """The parameter kind for each argument given."""
        kinds = list(entry.params)
        if entry.repeat:
            tail = kinds[len(kinds) - entry.repeat :]
            while len(kinds) < len(node.args):
                kinds.extend(tail)
        least = entry.least if entry.least is not None else len(entry.params) - entry.repeat
        if not least <= len(node.args) <= len(kinds):
            raise FormulaError(f"{node.name} has the wrong number of arguments")
        return kinds[: len(node.args)]

    def helper_call(self, node: Call, entry: Spec, scope: Scope) -> Code:
        args: list[str] = []
        clean = True
        for arg, kind in zip(node.args, self.params(node, entry)):
            if kind == "value":
                code = self.write(arg, scope)
                clean = clean and not code.kinds & (E if entry.takes_text else E | T)
                args.append(code.text)
            elif kind == "values" and isinstance(arg, Missing):
                args.append("0")
            elif kind == "values":
                pieces = self.values(arg, scope)
                # Text written straight into the call is converted, which can fail; text in cells is skipped.
                clean = clean and not any(c.kinds & (E | T * (c.exact and not many)) for c, many in pieces)
                args.extend(as_argument(c, is_list) for c, is_list in pieces)
                if not pieces:
                    args.append("[]")
            else:
                args.append(self.block(arg, scope, kind).text)
        self.volatile_used = self.volatile_used or entry.volatile
        kinds = sum(KIND_LETTERS[letter] for letter in entry.returns if letter != "A")
        text = f"{self.helper(entry.helper)}({', '.join(args)})"
        # A volatile value is swapped for a marker while checking, and markers behave like errors.
        kinds |= 0 if entry.safe and clean and not entry.volatile else E
        if "A" in entry.returns and not self.arrays:
            text = f"{self.helper('first')}({text})"
        return Code(text, kinds)

    def values(self, node: Node, scope: Scope) -> list[tuple[Code, bool]]:
        """An argument that may be a range, as (code, is it a list or came from a cell)."""
        if node in self.bound:
            return [(self.bound[node], False)]
        if isinstance(node, (Ref, Range)):
            return [(Code(c.text, c.kinds, c.binds, rows=c.rows), is_list) for c, is_list in scope.values(node)]
        if isinstance(node, Union):
            return [piece for part in node.parts for piece in self.values(part, scope)]
        if isinstance(node, ArrayLiteral) or self.spreads(node) or self.gives_array(node):
            code, form = self.array(node, scope)
            return [(Code(code.text, code.kinds, rows=form == "table"), True)]
        code = self.write(node, scope)
        return [(Code(code.text, code.kinds, code.binds, True), False)]

    def block(self, node: Node, scope: Scope, how: str) -> Code:
        """An argument that must be a list ("line") or a list of rows ("table")."""
        if isinstance(node, (Ref, Range)) and node not in self.bound:
            return scope.line(node) if how == "line" else scope.table(node)
        if isinstance(node, Union):
            parts = [self.block(p, scope, "line") for p in node.parts]
            kinds = 0
            for part in parts:
                kinds |= part.kinds
            joined = Code(f"[{', '.join('*' + p.text for p in parts)}]", kinds)
            return joined if how == "line" else Code(f"[{joined.text}]", kinds)
        if isinstance(node, ArrayLiteral) or self.spreads(node) or self.gives_array(node):
            code, form = self.array(node, scope)
            if form == "table" and code.kinds & E and self.gives_array(node):
                code = Code(f"{self.helper('as_table')}({code.text})", code.kinds)
            if how == "table":
                if form == "row":
                    return Code(f"[{code.text}]", code.kinds)
                return Code(f"[[value] for value in {code.text}]", code.kinds) if form == "column" else code
            if form in ("row", "column"):
                return code
            return Code(f"[value for row in {code.text} for value in row]", code.kinds)
        code = Code("0", N) if isinstance(node, Missing) else self.write(node, scope)
        return Code(f"[{code.text}]" if how == "line" else f"[[{code.text}]]", code.kinds)

    # -- array formulas --------------------------------------------------------------------------

    def gives_array(self, node: Node) -> bool:
        if not isinstance(node, Call):
            return False
        entry = REGISTRY.get(node.name)
        return entry is not None and "A" in entry.returns

    def spreads(self, node: Node) -> bool:
        """Is this worked out cell by cell? Always so in an array formula, or with an array like {1,2}."""
        leaves = self.leaves(node)
        return bool(leaves) and (self.arrays or any(isinstance(leaf, ArrayLiteral) for leaf in leaves))

    def leaves(self, node: Node) -> list[Node]:
        """The ranges inside `node` that an array formula works through cell by cell."""
        if node in self.bound:
            return []
        match node:
            case Range() | ArrayLiteral():
                return [node]
            case Unary(_, operand):
                return self.leaves(operand)
            case Binary(_, left, right):
                return self.leaves(left) + self.leaves(right)
            case Call(name, args):
                if self.gives_array(node):
                    return [node]
                if name in ("IF", "IFERROR", "IFNA", "NOT", "ISERROR", "ISNA", "CHOOSE", "ABS"):
                    return [leaf for a in args for leaf in self.leaves(a)]
                entry = REGISTRY.get(name)
                if entry is None:
                    return []
                try:
                    kinds = self.params(node, entry)
                except FormulaError:
                    return []
                return [leaf for a, k in zip(args, kinds) if k == "value" for leaf in self.leaves(a)]
        return []

    def array(self, node: Node, scope: Scope) -> tuple[Code, str]:
        """An expression with a value per cell. The form is "row", "column" or "table"."""
        saved, self.arrays = self.arrays, True
        try:
            return self._array(node, scope)
        finally:
            self.arrays = saved

    def _array(self, node: Node, scope: Scope) -> tuple[Code, str]:
        if isinstance(node, ArrayLiteral):
            return self.literal(node, scope)
        if isinstance(node, Range):
            height, width = scope.shape(node)
            if width == 1 or height == 1:
                return scope.line(node), "column" if width == 1 else "row"
            return scope.table(node), "table"
        if self.gives_array(node):
            assert isinstance(node, Call)
            return self.call(node, scope), "table"
        leaves = list(dict.fromkeys(self.leaves(node)))
        if not leaves:
            code = self.write(node, scope)
            return Code(f"[[{code.text}]]", code.kinds), "table"
        shapes = set()
        for leaf in leaves:
            if isinstance(leaf, Range):
                rect = scope.clipped(leaf)
                shapes.add((rect.height, rect.width, isinstance(scope, LineScope) and scope.moves(leaf)))
            elif isinstance(leaf, ArrayLiteral):
                shapes.add((len(leaf.rows), len(leaf.rows[0]), False))
            else:
                shapes.add((0, 0, False))
        saved = dict(self.bound)
        try:
            if len({s[:2] for s in shapes}) == 1 and len({bool(s[2]) and s[2] for s in shapes}) == 1:
                height, width, _ = next(iter(shapes))
                if (height == 1 or width == 1) and height * width:
                    return self._line_array(node, leaves, scope), "row" if height == 1 else "column"
            sequences = []
            names: list[str] = []
            for leaf in leaves:
                code = self.block(leaf, scope, "table")
                name = self.fresh("abcdefghjklm"[len(names) % 12], set(names) | self._scope_names(scope))
                names.append(name)
                sequences.append(code.text)
                self.bound[leaf] = Code(name, code.kinds)
            code = self.write(node, scope)
            text = f"{self.helper('elementwise')}(lambda {', '.join(names)}: {code.text}, {', '.join(sequences)})"
            return Code(text, code.kinds | E), "table"
        finally:
            self.bound = saved

    def _scope_names(self, scope: Scope) -> set[str]:
        if not isinstance(scope, LineScope):
            return set()
        names = set(scope.iterators.values()) | {n for n, _ in scope.before} | {"i"}
        return names | (set(scope.inner.values()) if isinstance(scope, GridScope) else set())

    def _line_array(self, node: Node, leaves: list[Node], scope: Scope) -> Code:
        names: list[str] = []
        sequences = []
        for leaf in leaves:
            code = self.block(leaf, scope, "line")
            region = None
            if isinstance(leaf, Range):
                rect = scope.clipped(leaf)
                region = next((r for at in rect.cells() if (r := self.layout.find(scope.sheet_of(leaf), *at))), None)
            used = set(names) | self._scope_names(scope)
            name = self.item_name(region, used) if region else self.fresh("value", used)
            names.append(name)
            sequences.append(code.text)
            self.bound[leaf] = Code(name, code.kinds, exact=bool(region and region.is_input))
        code = self.write(node, scope)
        source = sequences[0] if len(names) == 1 else f"zip({', '.join(sequences)}, strict=True)"
        return Code(f"[{code.text} for {', '.join(names)} in {source}]", code.kinds)

    def literal(self, node: ArrayLiteral, scope: Scope) -> tuple[Code, str]:
        kinds = 0
        rows = []
        for row in node.rows:
            codes = [self.write(item, scope) for item in row]
            for code in codes:
                kinds |= code.kinds
            rows.append([c.text for c in codes])
        if len(rows) == 1:
            return Code(f"[{', '.join(rows[0])}]", kinds), "row"
        if len(rows[0]) == 1:
            return Code(f"[{', '.join(r[0] for r in rows)}]", kinds), "column"
        return Code("[" + ", ".join(f"[{', '.join(r)}]" for r in rows) + "]", kinds), "table"


def as_argument(code: Code, is_list: bool) -> str:
    """Single cells holding text or TRUE/FALSE are wrapped, since SUM skips those in cells.

    `exact` marks a value written directly into the call, which SUM does convert.
    """
    if is_list or code.exact or not code.kinds & (T | B):
        return code.text
    return f"[{code.text}]"


def _is_number(text: str) -> bool:
    try:
        float(text)
    except ValueError:
        return False
    return True


__all__ = ["SPECIAL", "Expressions", "GridScope", "LineScope", "LoopScope", "Scope", "place", "MAX_COL", "MAX_ROW"]
