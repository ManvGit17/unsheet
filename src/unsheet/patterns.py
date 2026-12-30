"""Find the logic behind copied formulas.

1. `find_blocks` merges cells whose formulas are copies of each other into rectangles.
2. `plan_inputs` groups the typed-in cells those formulas read into columns, rows and tables.
3. `order_blocks` sorts blocks into calculation order. Blocks that feed each other row by row,
   such as a loan balance and its interest, become one loop.
"""

from __future__ import annotations

from collections import defaultdict
from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass, field
from itertools import pairwise

from .parser import Axis, Node, Range, Ref, walk
from .reader import MAX_COL, MAX_ROW, Sheet, cell_name

DOWN, ACROSS = "down", "across"


@dataclass(frozen=True, slots=True)
class Rect:
    r0: int
    c0: int
    r1: int
    c1: int

    @property
    def height(self) -> int:
        return self.r1 - self.r0 + 1

    @property
    def width(self) -> int:
        return self.c1 - self.c0 + 1

    @property
    def size(self) -> int:
        return self.height * self.width

    def cells(self) -> Iterator[tuple[int, int]]:
        for r in range(self.r0, self.r1 + 1):
            for c in range(self.c0, self.c1 + 1):
                yield r, c

    def meets(self, other: Rect) -> bool:
        return (self.r0 <= other.r1 and other.r0 <= self.r1
                and self.c0 <= other.c1 and other.c0 <= self.c1)  # fmt: skip

    def holds(self, other: Rect) -> bool:
        return (self.r0 <= other.r0 and other.r1 <= self.r1
                and self.c0 <= other.c0 and other.c1 <= self.c1)  # fmt: skip

    def overlap(self, other: Rect) -> Rect | None:
        if not self.meets(other):
            return None
        return Rect(max(self.r0, other.r0), max(self.c0, other.c0),
                    min(self.r1, other.r1), min(self.c1, other.c1))  # fmt: skip

    def lines(self, axis: str) -> list[Rect]:
        """Cut into columns (axis down) or rows (axis across)."""
        if axis == DOWN:
            return [Rect(self.r0, c, self.r1, c) for c in range(self.c0, self.c1 + 1)]
        return [Rect(r, self.c0, r, self.c1) for r in range(self.r0, self.r1 + 1)]

    def span(self, axis: str) -> tuple[int, int]:
        return (self.r0, self.r1) if axis == DOWN else (self.c0, self.c1)

    def cut(self, axis: str, first: int, last: int) -> Rect:
        if axis == DOWN:
            return Rect(first, self.c0, last, self.c1)
        return Rect(self.r0, first, self.r1, last)

    def __str__(self) -> str:
        first = cell_name(self.r0, self.c0)
        return first if self.size == 1 else f"{first}:{cell_name(self.r1, self.c1)}"


@dataclass(eq=False, slots=True)
class Block:
    """A rectangle of cells that all hold the same formula, copied."""

    sheet: str
    rect: Rect
    tree: Node
    # "" for a normal formula, "single" for an array formula in one cell, "multi" for one array
    # formula that fills the whole rectangle
    array: str = ""
    _refs: list[Ref | Range] | None = None

    def part(self, rect: Rect) -> Block:
        """The same formula over other cells."""
        return Block(self.sheet, rect, self.tree, self.array, self.refs)

    @property
    def refs(self) -> list[Ref | Range]:
        """Every cell and range the formula mentions."""
        if self._refs is None:
            self._refs = [n for n in walk(self.tree) if isinstance(n, (Ref, Range))]
        return self._refs

    @property
    def shape(self) -> str:
        if self.rect.size == 1:
            return "cell"
        if self.rect.width == 1:
            return DOWN
        return ACROSS if self.rect.height == 1 else "grid"


@dataclass(eq=False, slots=True)
class Step:
    """One thing to calculate: a single block, or several blocks in one loop."""

    blocks: list[Block]
    axis: str = ""  # set for loops
    backwards: bool = False
    # How many cells before the first (or after the last) one each looped block also needs
    lead: dict[int, int] = field(default_factory=dict)
    # The turn on which each looped block starts, when it is shorter than the others
    late: dict[int, int] = field(default_factory=dict)
    # One-off cells just before a looped block, kept as the first items of its list
    heads: dict[int, list[Block]] = field(default_factory=dict)
    circular: bool = False

    @property
    def size(self) -> int:
        return max(b.rect.size for b in self.blocks)

    def everything(self) -> list[Block]:
        return self.blocks + [h for heads in self.heads.values() for h in heads]


# -- where a reference points --------------------------------------------------------------------


def place(axis: Axis, base: int, limit: int) -> int:
    """The row or column an axis points at. Offsets wrap around the sheet edge, as in Excel."""
    at = axis.resolve(base)
    if at < 1:
        at += limit
    elif at > limit:
        at -= limit
    return at


def rect_at(node: Ref | Range, row: int, col: int) -> Rect:
    if isinstance(node, Ref):
        r, c = place(node.row, row, MAX_ROW), place(node.col, col, MAX_COL)
        return Rect(r, c, r, c)
    r0, r1 = place(node.row0, row, MAX_ROW), place(node.row1, row, MAX_ROW)
    c0, c1 = place(node.col0, col, MAX_COL), place(node.col1, col, MAX_COL)
    return Rect(min(r0, r1), min(c0, c1), max(r0, r1), max(c0, c1))


def cover(node: Ref | Range, area: Rect) -> Rect:
    """Every cell a reference touches while its formula is copied over `area`."""
    a, b = rect_at(node, area.r0, area.c0), rect_at(node, area.r1, area.c1)
    return Rect(min(a.r0, b.r0), min(a.c0, b.c0), max(a.r1, b.r1), max(a.c1, b.c1))


def clip(rect: Rect, sheet: Sheet | None) -> Rect | None:
    if sheet is None or sheet.max_row == 0:
        return None
    return rect.overlap(Rect(1, 1, sheet.max_row, sheet.max_col))


# -- 1. copied formulas become blocks ------------------------------------------------------------


def find_blocks(
    sheet: Sheet, trees: dict[tuple[int, int], tuple[int, Node]], split: Callable[[Block], bool]
) -> list[Block]:
    """Merge equal formulas. `trees` maps a cell to (pattern number, tree)."""
    blocks: list[Block] = []
    todo: dict[tuple[int, int], int] = {}
    for at in sorted(trees):
        cell = sheet.cells[at]
        if cell.array and Rect(*cell.array).size > 1:
            if at == cell.array[:2]:
                blocks.append(Block(sheet.name, Rect(*cell.array), trees[at][1], "multi"))
            continue
        todo[at] = trees[at][0] * 2 + bool(cell.array)
    for at in sorted(todo):
        if at not in todo:
            continue
        rect = _grow(todo, at)
        block = Block(sheet.name, rect, trees[at][1], "single" if todo[at] % 2 else "")
        for cell_at in rect.cells():
            del todo[cell_at]
        if split(block):
            blocks.extend(Block(sheet.name, Rect(r, c, r, c), block.tree, block.array) for r, c in rect.cells())
        else:
            blocks.extend(_divide(block))
    return blocks


def _grow(todo: dict[tuple[int, int], int], at: tuple[int, int]) -> Rect:
    row, col = at
    key = todo[at]
    right = col
    while todo.get((row, right + 1)) == key:
        right += 1
    down = row
    while todo.get((down + 1, col)) == key:
        down += 1
    # Try both orders and keep the larger rectangle.
    bottom = row
    while all(todo.get((bottom + 1, c)) == key for c in range(col, right + 1)):
        bottom += 1
    edge = col
    while all(todo.get((r, edge + 1)) == key for r in range(row, down + 1)):
        edge += 1
    wide, tall = Rect(row, col, bottom, right), Rect(row, col, down, edge)
    return wide if wide.size > tall.size else tall


def _divide(block: Block) -> list[Block]:
    """Split a grid that is really a few separate lines, or that cannot be written as a grid."""
    rect = block.rect
    if block.shape == "grid":
        axis = ACROSS if rect.width >= rect.height else DOWN
        if min(rect.width, rect.height) <= 3 or not _fits_grid(block):
            lines = [block.part(r) for r in rect.lines(axis)]
            return [piece for line in lines for piece in _divide(line)]
        return [block]
    if block.shape != "cell" and not _fits_line(block):
        return [block.part(Rect(r, c, r, c)) for r, c in rect.cells()]
    return [block]


def tidy(blocks: list[Block]) -> list[Block]:
    """Undo merges that are correct but read badly.

    * A short column of totals, each adding up a different row of the sheet, is a set of separate
      results and not one list.
    * A row copied over twelve months and then over the year total is cut before the total.
    """
    index = _Index(blocks)
    apart: list[Block] = []
    for block in blocks:
        whole = block.array == "multi"  # one formula for all its cells, so it cannot be cut
        if not whole and block.shape in (DOWN, ACROSS) and block.rect.size <= 12 and _crosses_lines(block, index):
            apart.extend(block.part(Rect(r, c, r, c)) for r, c in block.rect.cells())
        else:
            apart.append(block)
    index = _Index(apart)
    done: list[Block] = []
    for block in apart:
        seams = _seams(block, index) if block.shape in (DOWN, ACROSS) and block.array != "multi" else []
        first, last = block.rect.span(block.shape) if seams else (0, 0)
        starts = [first, *seams]
        for a, b in zip(starts, [*[s - 1 for s in seams], last]):
            rect = block.rect.cut(block.shape, a, b) if seams else block.rect
            done.append(block.part(rect))
    return done


def _crosses_lines(block: Block, index: _Index) -> bool:
    """Does each cell read a different line that runs the other way?"""
    axis = block.shape
    other = ACROSS if axis == DOWN else DOWN
    for node in block.refs:
        if not all(_moving(node, axis)):
            continue
        area = cover(node, block.rect)
        if area.size > 50_000:
            continue
        lines = [b for b in index.touching(node.sheet or block.sheet, area) if b.shape == other]
        # A total of a whole line needs only one such line that is calculated; the others may be typed in.
        whole = isinstance(node, Range) and rect_at(node, block.rect.r0, block.rect.c0).size >= 3
        if len({b.rect.span(axis) for b in lines}) >= (1 if whole else 2):
            return True
    return False


def _seams(block: Block, index: _Index) -> list[int]:
    """Places where every moving reference passes from one formula block to another."""
    axis = block.shape
    first, last = block.rect.span(axis)
    common: set[int] | None = None
    for node in block.refs:
        if not all(_moving(node, axis)):
            continue
        cells = index.owner.get(node.sheet or block.sheet, {})
        a = rect_at(node, block.rect.r0, block.rect.c0)
        changes = set()
        previous = cells.get((a.r0, a.c0))
        for step in range(1, last - first + 1):
            current = cells.get((a.r0 + step, a.c0) if axis == DOWN else (a.r0, a.c0 + step))
            if current is None or current is previous or current is block:
                pass
            elif previous is None or current.tree != previous.tree:
                changes.add(first + step)
            previous = current
        common = changes if common is None else common & changes
        if not common:
            return []
    seams = sorted(common or ())
    if seams and seams[0] - first <= 3:
        # A different first cell or two is an opening value, which a loop handles well.
        following = seams[1] if len(seams) > 1 else last + 1
        if following - seams[0] > seams[0] - first:
            seams = seams[1:]
    return seams if len(seams) <= 3 else []


def _moves(node: Range, axis: str) -> tuple[bool, bool]:
    if axis == DOWN:
        return node.row0.moves, node.row1.moves
    return node.col0.moves, node.col1.moves


def _fits_line(block: Block) -> bool:
    """False when copying makes the ends of a range swap over, or wrap around the sheet."""
    rect, axis = block.rect, block.shape
    for node in block.refs:
        first, last = rect_at(node, rect.r0, rect.c0), rect_at(node, rect.r1, rect.c1)
        steps = rect.size - 1
        if isinstance(node, Ref):
            moves = node.row.moves if axis == DOWN else node.col.moves
            if last.span(axis)[0] - first.span(axis)[0] != steps * moves:
                return False
            continue
        ends = _moves(node, axis)
        shift = (last.span(axis)[0] - first.span(axis)[0], last.span(axis)[1] - first.span(axis)[1])
        if shift != (steps * ends[0], steps * ends[1]):
            return False
        raw = (node.row0, node.row1) if axis == DOWN else (node.col0, node.col1)
        base = rect.span(axis)[0]
        if ends[0] != ends[1] and raw[0].resolve(base) > raw[1].resolve(base):
            return False
    return True


def _fits_grid(block: Block) -> bool:
    for axis in (DOWN, ACROSS):
        line = block.rect.lines(axis)[0]
        if not _fits_line(block.part(line)):
            return False
    for node in block.refs:
        if isinstance(node, Range):
            rows, cols = _moves(node, DOWN), _moves(node, ACROSS)
            if rows[0] != rows[1] or cols[0] != cols[1] or (rows[0] and cols[0]):
                return False
            at = rect_at(node, block.rect.r0, block.rect.c0)
            if (rows[0] and at.height > 1) or (cols[0] and at.width > 1):
                return False
        if block.sheet == (node.sheet or block.sheet) and cover(node, block.rect).meets(block.rect):
            return False  # reads itself: lines are easier to follow
    return True


# -- 2. typed-in cells become inputs -------------------------------------------------------------


@dataclass(slots=True)
class Use:
    """One way a block reads cells: `each` means cell by cell, otherwise as a whole range."""

    sheet: str
    rect: Rect
    each: bool
    apart: str = ""  # the direction, when its few lines are read as separate lists


def uses(block: Block) -> list[Use]:
    found = []
    for node in block.refs:
        area = Rect(block.rect.r0, block.rect.c0, block.rect.r0, block.rect.c0) if block.array == "multi" else block.rect
        apart = ""
        if isinstance(node, Range) and block.shape in (DOWN, ACROSS) and _moves(node, block.shape) == (True, True):
            at = rect_at(node, block.rect.r0, block.rect.c0)
            if at.size <= 5 and len(set(at.span(block.shape))) == 1:
                apart = block.shape
        found.append(Use(node.sheet or block.sheet, cover(node, area), isinstance(node, Ref), apart))
    return found


def plan_inputs(sheet: Sheet, wanted: Iterable[Use]) -> list[Rect]:
    """Group the constant cells that formulas read into rectangles that become inputs."""
    taken: set[tuple[int, int]] = set()
    formula_cells = {at for at, cell in sheet.cells.items() if cell.formula is not None}
    filled = {at for at, cell in sheet.cells.items() if cell.formula is None}
    needed: set[tuple[int, int]] = set()  # cells read one by one, kept even when empty
    rects: dict[Rect, str] = {}
    for use in wanted:
        rect = clip(use.rect, sheet)
        if rect is None:
            continue
        rects[rect] = use.apart if rects.get(rect, use.apart) == use.apart else ""
        if use.each and rect.size <= 200_000:
            needed.update(at for at in rect.cells() if at not in formula_cells)
    result: list[Rect] = []

    def kind(at: tuple[int, int]) -> str:
        value = sheet.cells[at].constant
        return "text" if isinstance(value, str) else "number"

    def free(at: tuple[int, int]) -> bool:
        return at not in formula_cells and at not in taken

    def take(rect: Rect) -> None:
        taken.update(rect.cells())
        result.append(rect)

    lines: dict[tuple[str, int], list[tuple[int, int]]] = defaultdict(list)
    singles: set[tuple[int, int]] = set()

    def add_lines(rect: Rect, axis: str) -> None:
        for line in rect.lines(axis):
            lines[axis, line.c0 if axis == DOWN else line.r0].append(line.span(axis))

    for rect in sorted(rects, key=lambda r: (-r.size, r.r0, r.c0)):
        if rect.size == 1:
            singles.add((rect.r0, rect.c0))
        elif rect.height == 1 or rect.width == 1:
            add_lines(rect, DOWN if rect.width == 1 else ACROSS)
        else:
            if rect.size <= len(filled):
                values = [at for at in rect.cells() if at in filled]
            else:
                values = [(r, c) for r, c in filled if rect.r0 <= r <= rect.r1 and rect.c0 <= c <= rect.c1]
            if not values:
                continue
            tight = Rect(min(r for r, _ in values), min(c for _, c in values),
                         max(r for r, _ in values), max(c for _, c in values))  # fmt: skip
            same = len({kind(at) for at in values}) == 1
            dense = len(values) * 2 >= tight.size
            solid = dense and tight.height > 1 and tight.width > 1 and all(free(at) for at in tight.cells())
            if tight.size > 2_000_000 and not dense:  # far apart: only what is there
                for r, c in values:
                    lines[DOWN, c].append((r, r))
            elif same and solid and not rects[rect]:
                take(tight)
            else:
                add_lines(rect, rects[rect] or DOWN if rect.height >= rect.width else ACROSS)

    def merged(spans: list[tuple[int, int]]) -> list[tuple[int, int]]:
        joined: list[tuple[int, int]] = []
        for first, last in sorted(spans):
            if joined and first <= joined[-1][1]:
                joined[-1] = (joined[-1][0], max(joined[-1][1], last))
            else:
                joined.append((first, last))
        return joined

    runs: list[tuple[int, str, int, int, int]] = []
    for (axis, fixed), spans in lines.items():
        for first, last in merged(spans):
            runs.append((first - last, axis, fixed, first, last))
    for _, axis, fixed, first, last in sorted(runs):
        run: list[tuple[int, int]] = []
        for i in range(first, last + 2):
            at = (i, fixed) if axis == DOWN else (fixed, i)
            if i <= last and free(at):
                run.append(at)
                continue
            keep = [k for k, spot in enumerate(run) if spot in filled]
            if keep:
                wide = [k for k, spot in enumerate(run) if spot in filled or spot in needed]
                a, b = run[wide[0]], run[wide[-1]]
                take(Rect(a[0], a[1], b[0], b[1]))
            run = []
    for at in sorted(singles):
        if free(at) and at in filled:
            take(Rect(at[0], at[1], at[0], at[1]))
    return result


# -- 3. calculation order ------------------------------------------------------------------------


class _Index:
    """Finds the blocks that a rectangle touches."""

    def __init__(self, blocks: Iterable[Block]) -> None:
        self.owner: dict[str, dict[tuple[int, int], Block]] = defaultdict(dict)
        self.by_sheet: dict[str, list[Block]] = defaultdict(list)
        self.known: dict[tuple[str, Rect], list[Block]] = {}  # copied formulas ask for the same range again and again
        for block in blocks:
            self.by_sheet[block.sheet].append(block)
            cells = self.owner[block.sheet]
            for at in block.rect.cells():
                cells[at] = block

    def touching(self, sheet: str, rect: Rect) -> list[Block]:
        if sheet not in self.by_sheet:
            return []
        if (sheet, rect) not in self.known:
            self.known[sheet, rect] = self._search(sheet, rect)
        return self.known[sheet, rect]

    def _search(self, sheet: str, rect: Rect) -> list[Block]:
        if rect.size <= 4 * len(self.by_sheet[sheet]):
            cells = self.owner[sheet]
            return list({id(b): b for at in rect.cells() if (b := cells.get(at))}.values())
        return [b for b in self.by_sheet[sheet] if b.rect.meets(rect)]


def _feeds(blocks: list[Block]) -> dict[int, list[Block]]:
    index = _Index(blocks)
    feeds: dict[int, list[Block]] = {}
    for block in blocks:
        found: dict[int, Block] = {}
        for use in uses(block):
            for other in index.touching(use.sheet, use.rect):
                found[id(other)] = other
        feeds[id(block)] = list(found.values())
    return feeds


def components(blocks: list[Block], feeds: dict[int, list[Block]]) -> list[list[Block]]:
    """Strongly connected groups, each listed after the groups it reads (Tarjan, no recursion)."""
    number: dict[int, int] = {}
    low: dict[int, int] = {}
    on_stack: set[int] = set()
    stack: list[Block] = []
    groups: list[list[Block]] = []
    for start in blocks:
        if id(start) in number:
            continue
        number[id(start)] = low[id(start)] = len(number)
        stack.append(start)
        on_stack.add(id(start))
        work = [(start, iter(feeds[id(start)]))]
        while work:
            block, rest = work[-1]
            for other in rest:
                if id(other) not in number:
                    number[id(other)] = low[id(other)] = len(number)
                    stack.append(other)
                    on_stack.add(id(other))
                    work.append((other, iter(feeds[id(other)])))
                    break
                if id(other) in on_stack:
                    low[id(block)] = min(low[id(block)], number[id(other)])
            else:
                work.pop()
                if work:
                    parent = work[-1][0]
                    low[id(parent)] = min(low[id(parent)], low[id(block)])
                if low[id(block)] == number[id(block)]:
                    group = []
                    while True:
                        other = stack.pop()
                        on_stack.discard(id(other))
                        group.append(other)
                        if other is block:
                            break
                    groups.append(group)
    return groups


def order_blocks(blocks: list[Block]) -> list[Step]:
    """Sort into calculation order, cutting blocks up only where a true loop needs it."""
    return _fold_heads(_ordered(blocks))


def _ordered(blocks: list[Block]) -> list[Step]:
    feeds = _feeds(blocks)
    steps: list[Step] = []
    for group in components(blocks, feeds):
        if len(group) == 1 and group[0] not in feeds[id(group[0])]:
            steps.append(Step(group))
        else:
            steps.extend(_untangle(group))
    return steps


def _fold_heads(steps: list[Step]) -> list[Step]:
    """An opening balance above a looped column becomes the first item of that column's list."""
    loops = [s for s in steps if s.axis and not s.backwards and any(s.lead.values())]
    if not loops:
        return steps
    final = [b for s in steps for b in s.blocks]
    index = _Index(final)
    home = {id(b): n for n, s in enumerate(steps) for b in s.blocks}
    readers: dict[int, set[int]] = defaultdict(set)
    for block, sources in ((b, _feeds_of(b, index)) for b in final):
        for source in sources:
            readers[id(source)].add(home[id(block)])
    gone: set[int] = set()
    for loop in loops:
        number = home[id(loop.blocks[0])]
        for block in loop.blocks:
            lead = loop.lead[id(block)]
            first = block.rect.span(loop.axis)[0]
            if not 0 < lead <= 3 or first - lead < 1:
                continue
            cells = list(block.rect.cut(loop.axis, first - lead, first - 1).cells())
            heads = [index.owner[block.sheet].get(at) for at in cells]
            if all(h and h.shape == "cell" and not h.array and home[id(h)] not in gone
                   and home[id(h)] != number and not steps[home[id(h)]].circular
                   and all(n >= number for n in readers[id(h)]) for h in heads):  # fmt: skip
                loop.heads[id(block)] = [h for h in heads if h]
                gone.update(home[id(h)] for h in heads if h)
    return [s for n, s in enumerate(steps) if n not in gone]


def _feeds_of(block: Block, index: _Index) -> list[Block]:
    return [b for use in uses(block) for b in index.touching(use.sheet, use.rect)]


def _untangle(group: list[Block]) -> list[Step]:
    loop = _as_loop(group)
    if loop:
        return [loop]
    for pieces in _finer(group):
        if len(pieces) > len(group):
            return _ordered(pieces)
    return [Step(group, circular=True)]


def _finer(group: list[Block]) -> Iterator[list[Block]]:
    """Ways to cut a tangled group into smaller blocks, gentlest first."""

    fixed = [b for b in group if b.array == "multi"]
    free = [b for b in group if b.array != "multi"]
    if any(b.shape == "grid" for b in free):
        others = [b.shape for b in free if b.shape in (DOWN, ACROSS)]
        axis = max((DOWN, ACROSS), key=others.count) if others else _grid_axis(free)
        yield fixed + [b.part(r) for b in free for r in (b.rect.lines(axis) if b.shape == "grid" else [b.rect])]
    axes = {b.shape for b in free} - {"cell"}
    if len(axes) == 1 and not fixed:
        axis = axes.pop()
        marks = sorted({b.rect.span(axis)[0] for b in free} | {b.rect.span(axis)[1] + 1 for b in free})
        cut: list[Block] = []
        for block in free:
            first, last = block.rect.span(axis)
            inner = [first, *[m for m in marks if first < m <= last], last + 1]
            cut.extend(block.part(block.rect.cut(axis, a, b - 1)) for a, b in pairwise(inner))
        yield cut
    yield fixed + [b.part(Rect(r, c, r, c)) for b in free for r, c in b.rect.cells()]


def _grid_axis(blocks: list[Block]) -> str:
    """Pick the direction in which a self-reading grid moves."""
    for block in blocks:
        for node in block.refs:
            if isinstance(node, Ref) and node.sheet is None and node.row.moves and node.col.moves:
                if node.col.at and not node.row.at:
                    return ACROSS
                if node.row.at and not node.col.at:
                    return DOWN
    return DOWN


def _as_loop(group: list[Block]) -> Step | None:
    """Can these blocks be calculated together, one row (or column) at a time?"""
    axis = max((b.shape for b in group), key=[b.shape for b in group].count)
    if axis not in (DOWN, ACROSS) or any(b.array for b in group):
        return None
    if any(b.shape not in (axis, "cell") for b in group):
        return None
    size = max(b.rect.size for b in group)
    late = {id(b): size - b.rect.size for b in group}
    if any(late.values()):
        # Shorter blocks may start later, as long as all of them end on the same row.
        if len({b.rect.span(axis)[1] for b in group}) > 1 or max(late.values()) > 3:
            return None
    elif axis != group[0].shape or any(b.shape != axis for b in group):
        return None
    step = _loop_forwards(group, axis, late)
    if step is None and not any(late.values()):
        step = _loop_backwards(group, axis, size)
    return step


def _moving(node: Ref | Range, axis: str) -> tuple[bool, bool]:
    if isinstance(node, Range):
        return _moves(node, axis)
    moves = node.row.moves if axis == DOWN else node.col.moves
    return moves, moves


def _inner_reads(group: list[Block]) -> Iterator[tuple[Block, Block, Ref | Range]]:
    for block in group:
        for node in block.refs:
            for other in group:
                if (node.sheet or block.sheet) == other.sheet and cover(node, block.rect).meets(other.rect):
                    yield block, other, node


def _finish_loop(
    group: list[Block], same_turn: dict[int, list[Block]], step: Step
) -> Step | None:
    ordered = components(group, same_turn)
    if any(len(part) > 1 or part[0] in same_turn[id(part[0])] for part in ordered):
        return None
    step.blocks = [part[0] for part in ordered]
    return step


def _loop_forwards(group: list[Block], axis: str, late: dict[int, int]) -> Step | None:
    lead = {id(b): 0 for b in group}
    same_turn: dict[int, list[Block]] = {id(b): [] for b in group}
    for block, other, node in _inner_reads(group):
        # Turns are counted from 0; positions say on which turn a cell of `other` is written.
        zero = other.rect.span(axis)[0] - late[id(other)]
        first, last = (v - zero for v in rect_at(node, block.rect.r0, block.rect.c0).span(axis))
        start = late[id(block)]
        if last > start:
            return None
        if last == start:
            same_turn[id(block)].append(other)
        lead[id(other)] = max(lead[id(other)], late[id(other)] - first)
    return _finish_loop(group, same_turn, Step([], axis, False, lead, late))


def _loop_backwards(group: list[Block], axis: str, size: int) -> Step | None:
    lead = {id(b): 0 for b in group}
    same_turn: dict[int, list[Block]] = {id(b): [] for b in group}
    for block, other, node in _inner_reads(group):
        zero = other.rect.span(axis)[0]
        first, last = (v - zero for v in rect_at(node, block.rect.r0, block.rect.c0).span(axis))
        moves = _moving(node, axis)
        ready_from = 0 if moves[0] else size - 1
        if first < ready_from:
            return None
        if first == ready_from:
            same_turn[id(block)].append(other)
        end = last + (size - 1) * moves[1]
        lead[id(other)] = max(lead[id(other)], end - (size - 1))
    return _finish_loop(group, same_turn, Step([], axis, True, lead, {id(b): 0 for b in group}))
