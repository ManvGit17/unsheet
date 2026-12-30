"""Write the Python project for one workbook.

`write_model` returns source text and a map from cells to results. It never sees a saved
answer: it reads only `Cell.constant` and `Cell.formula`.
"""

from __future__ import annotations

import datetime
import heapq
import json
import re
from collections import defaultdict
from dataclasses import dataclass, field

from . import specials  # noqa: F401  (registers the plain-Python writers)
from .expressions import ERROR_NAMES, Expressions, GridScope, LineScope, LoopScope, Scope
from .functions import helper_names, helper_source
from .layout import ATOM, B, Code, E, K, Layout, N, Region, T, kind_of
from .lookups import resolve_references
from .naming import BUILTINS, class_name, name_regions, one_line, sheet_names, snake
from .parser import Binary, Call, FormulaError, Node, Parser, Unsupported, walk
from .patterns import DOWN, Block, Rect, Step, Use, find_blocks, order_blocks, plan_inputs, tidy, uses
from .ranges import Subtotals, resize_sums
from .reader import Cell, ErrorValue, Sheet, Value, Workbook, is_date_format

HELPER_FILE = "excel_functions"
OWN_NAMES = frozenset(
    ["inputs", "i", "calculate", "Inputs", "Results", "results", "saved_list", "json", "field", "dataclass", "Path", "Any", "LISTS", "row", "column", "value", "annotations", "model", "main", "replace"]
)
MAX_NODES = 5_000
TOO_LONG = Unsupported("the formula is too long once its names are filled in")

Key = tuple[str, Rect]


@dataclass(slots=True)
class Place:
    """Where the results of one block are found: `path` on the results, then list positions."""

    sheet: str
    rect: Rect
    shape: str
    path: str
    lead: int = 0
    item: int = -1  # when a single cell is kept inside a list, its position there


@dataclass(slots=True)
class Model:
    source: str
    helpers: str
    lists: dict[str, list[object]]
    places: list[Place]
    # (first line, last line, blocks) of every statement in `source`, to trace a crash
    lines: list[tuple[int, int, list[Key]]]
    split: set[Key] = field(default_factory=set)  # blocks that must be written cell by cell
    logic_lines: int = 0
    patterns: int = 0
    inputs: int = 0
    twins: int = 0  # functions that only repeat another sheet's


@dataclass(slots=True)
class _Stage:
    sheet: str
    name: str = ""
    steps: list[Step] = field(default_factory=list)
    reads: set[int] = field(default_factory=set)


class ModelWriter:
    def __init__(
        self, book: Workbook, *, split: set[Key], strict: set[Key], broken: dict[Key, str], fold: bool = False
    ) -> None:
        self.book, self.fold = book, fold
        self.classes: dict[str, str] = {}  # stage name -> the class of its results
        self.split, self.strict, self.broken = split, strict, broken
        self.sheets = {s.name: s for s in book.sheets}
        for sheet in _outside_sheets(book):
            self.sheets[sheet.name] = sheet
        self.layout = Layout(self.sheets)
        self.w = Expressions(self.layout)
        self.w.sheets = self.sheets
        self.region: dict[int, Region] = {}
        self.need_split: set[Key] = set()
        self.lists: dict[str, list[object]] = {}
        self.stages: list[_Stage] = []
        self.any_used = False

    # -- plan ------------------------------------------------------------------------------------

    def plan(self) -> None:
        steps = order_blocks(self._blocks())
        for step in steps:
            for block in step.everything():
                region = Region(block.sheet, block.rect, block.shape, is_input=False)
                self.region[id(block)] = region
                self.layout.add(region)
            for block in step.blocks:
                for position, head in enumerate(step.heads.get(id(block), [])):
                    self.region[id(head)].inside = (self.region[id(block)], position)
        wanted: dict[str, list[Use]] = defaultdict(list)
        for step in steps:
            for block in step.everything():
                for use in uses(block):
                    wanted[use.sheet].append(use)
        for name, sheet in self.sheets.items():
            for rect in plan_inputs(sheet, wanted.get(name, [])):
                shape = Block(name, rect, Unsupported("")).shape
                region = Region(name, rect, shape, is_input=True, kinds=0)
                for at in rect.cells():
                    cell = sheet.cells.get(at)
                    region.kinds |= kind_of(cell.constant if cell else None)
                self.layout.add(region)
        order = {name: i for i, name in enumerate(self.sheets)}
        regions = sorted(self.layout.regions, key=lambda r: (order[r.sheet], r.rect.r0, r.rect.c0))
        self.tabs = sheet_names(list(self.sheets), helper_names() | OWN_NAMES)
        reserved = helper_names() | OWN_NAMES | frozenset(self.tabs.values())
        name_regions(self.book, [r for r in regions if not r.inside], reserved, self.sheets.values())
        self.regions = regions
        self._plan_stages(steps)
        self.w.reserved = (set(reserved) | BUILTINS) - {"row", "column", "value"}
        self.w.reserved |= BUILTINS | {s.name for s in self.stages}
        self.w.reserved |= {r.name for r in regions if not r.is_input and r.name}

    def _blocks(self) -> list[Block]:
        if self.book.parsed is None:
            self.book.parsed = _parse_all(self.book)
        trees, self.patterns = self.book.parsed
        blocks: list[Block] = []
        for sheet in self.book.sheets:
            blocks.extend(find_blocks(sheet, trees[sheet.name], lambda b: (b.sheet, b.rect) in self.split))
        return tidy(blocks)

    def _plan_stages(self, steps: list[Step]) -> None:
        """Group steps into functions: one per sheet, or more when sheets feed each other."""
        home: dict[int, int] = {}
        for number, step in enumerate(steps):
            for block in step.everything():
                home[id(self.region[id(block)])] = number
        needs: list[set[int]] = []
        for number, step in enumerate(steps):
            found: set[int] = set()
            for block in step.everything():
                for use in uses(block):
                    for region in self.layout.inside(use.sheet, _clip(use.rect, self.sheets.get(use.sheet))):
                        if not region.is_input:
                            found.add(home[id(region)])
            found.discard(number)
            needs.append(found)
        waiting = [len(n) for n in needs]
        readers: list[list[int]] = [[] for _ in steps]
        for number, found in enumerate(needs):
            for other in found:
                readers[other].append(number)
        ready: dict[str, list[tuple[int, int, int]]] = defaultdict(list)

        def push(number: int) -> None:
            block = min(steps[number].blocks, key=lambda b: (b.rect.r0, b.rect.c0))
            heapq.heappush(ready[block.sheet], (block.rect.r0, block.rect.c0, number))

        for number, count in enumerate(waiting):
            if count == 0:
                push(number)
        counts: dict[str, int] = defaultdict(int)
        stage_of: dict[int, int] = {}
        while any(ready.values()):
            sheet = max((s for s in self.sheets if ready.get(s)), key=lambda s: len(ready[s]))
            stage = _Stage(sheet)
            index = len(self.stages)
            while ready[sheet]:
                number = heapq.heappop(ready[sheet])[2]
                stage.steps.append(steps[number])
                stage_of[number] = index
                stage.reads |= {stage_of[n] for n in needs[number]} - {index}
                for reader in readers[number]:
                    waiting[reader] -= 1
                    if waiting[reader] == 0:
                        push(reader)
            counts[sheet] += 1
            stage.name = self.tabs[sheet] + (f"_part_{counts[sheet]}" if counts[sheet] > 1 else "")
            self.stages.append(stage)
            for step in stage.steps:
                for block in step.everything():
                    self.region[id(block)].stage = index

    # -- write -----------------------------------------------------------------------------------

    def write(self) -> Model:
        self.plan()
        input_regions = [r for r in self.regions if r.is_input]
        input_sheets = list(dict.fromkeys(r.sheet for r in input_regions))
        nested = len(input_sheets) > 1
        for region in input_regions:
            region.path = f"inputs.{self.tabs[region.sheet]}.{region.name}" if nested else f"inputs.{region.name}"
        self._separate_sheets()
        body: list[str] = []
        marks: list[tuple[int, int, list[Key]]] = []
        single = len(self.stages) == 1
        logic = twins = 0
        known: dict[object, _Stage] = {}
        for index, stage in enumerate(self.stages):
            self._enter(index)
            statements: list[tuple[list[str], list[Key]]] = []
            ranges: list[dict[str, tuple[str, Rect]]] = []
            for step in stage.steps:
                self.layout.long = {}
                lines = self._step(step)
                text = "\n".join(lines)
                ranges.append({t: place for t, place in self.layout.long.items() if t in text})
                statements.append((lines, [(b.sheet, b.rect) for b in step.everything()]))
            self._name_ranges(stage, statements, ranges)
            size = sum(len(lines) for lines, _ in statements)
            owned = [self.region[id(b)] for s in stage.steps for b in s.blocks]
            result = "Results" if single else class_name(stage.name)
            self.classes[stage.name] = result
            reads = "".join(f", {self.stages[n].name}: {self.classes[self.stages[n].name]}" for n in sorted(stage.reads))
            own = f"inputs.{self.tabs[stage.sheet]}."
            text = "\n".join(line for lines, _ in statements for line in lines)
            pattern = text.replace(own, "\0"), tuple((r.name, _hint(r)) for r in owned), reads
            first = known.setdefault(pattern, stage) if size >= 3 and not single else stage
            if first is not stage:
                twins += 1
                if self.fold:
                    logic += 1
                    self.classes[stage.name] = self.classes[first.name]
                    other = self.tabs[first.sheet]
                    given = f"replace(inputs, {other}={own[:-1]})" if own in text else "inputs"
                    given += "".join(f", {self.stages[n].name}" for n in sorted(stage.reads))
                    body += ["", "", f"def {stage.name}(inputs: Inputs{reads}) -> {self.classes[first.name]}:"]
                    names = one_line(stage.sheet, 40), one_line(first.sheet, 40)
                    body.append(f'    """Work out the sheet {names[0]!r}, which has the same formulas as {names[1]!r}."""')
                    body.append(f"    return {first.name}({given})")
                    marks.append((len(body), len(body), [key for _, keys in statements for key in keys]))
                    continue
            logic += size
            body += ["", "", "@dataclass", f"class {result}:"]
            body.append(f'    """What the sheet {one_line(stage.sheet, 40)!r} works out."""')
            body.append("")
            body += [f"    {r.name}: {_hint(r)}" for r in owned]
            name = "calculate" if single else stage.name
            body += ["", "", f"def {name}(inputs: Inputs{reads}) -> {result}:"]
            title = "Work out every result from the inputs." if single else (
                f"Work out the sheet {one_line(stage.sheet, 40)!r}."
            )
            body.append(f'    """{title}"""')
            for lines, keys in statements:
                marks.append((len(body) + 1, len(body) + len(lines), keys))
                body += [f"    {line}" for line in lines]
            body.append(f"    return {result}({', '.join(f'{r.name}={r.name}' for r in owned)})")
        if not single:
            body += self._calculate()
        head = self._head(input_regions, input_sheets, nested)
        if twins and self.fold:
            at = next(n for n, line in enumerate(head) if line.startswith("from dataclasses import"))
            head[at] += ", replace"
        shift = len(head)
        body += ["", "", 'if __name__ == "__main__":', "    print(calculate(Inputs()))", ""]
        places = []
        for region in self.regions:
            if not region.is_input:
                prefix = "" if single else f"{self.stages[region.stage].name}."
                owner, item = region.inside or (region, -1)
                places.append(Place(region.sheet, region.rect, region.shape, prefix + owner.name, region.lead, item))
        return Model(
            "\n".join(head + body), helper_source(self.w.helpers | {"NotAvailable"} if self.w.helpers else set()), self.lists, places,
            [(a + shift, b + shift, keys) for a, b, keys in marks],
            self.need_split, logic, self.patterns, len(input_regions), twins,
        )  # fmt: skip

    def _name_ranges(
        self, stage: _Stage, statements: list[tuple[list[str], list[Key]]], ranges: list[dict[str, tuple[str, Rect]]]
    ) -> None:
        """A long range that is read again and again is put together once, under a name of its own."""
        users: dict[str, list[int]] = defaultdict(list)
        places: dict[str, tuple[str, Rect]] = {}
        for number, found in enumerate(ranges):
            for text, place in found.items():
                users[text].append(number)
                places[text] = place
        taken: set[str] = set()
        for text in sorted(users, key=lambda t: (-len(t), t)):
            sheet, rect = places[text]
            counts = {n: sum(line.count(text) for line in statements[n][0]) for n in users[text]}
            # A loop is still filling its lists, so the name must be set before it, by a statement that is no loop.
            start = next((n for n, c in counts.items() if c and not any(s.startswith((" ", "for ")) for s in statements[n][0])), None)
            if start is None or sum(c for n, c in counts.items() if n >= start) < 2:
                continue
            where = "" if sheet == stage.sheet else f"{self.tabs.get(sheet, 'other')}_"
            name = base = f"{where}{str(rect).lower().replace(':', '_to_')}"
            number = 2
            while name in taken or name in self.w.reserved:
                name, number = f"{base}_{number}", number + 1
            taken.add(name)
            for n in counts:
                if n >= start:
                    statements[n][0][:] = [line.replace(text, name) for line in statements[n][0]]
            source = f"{one_line(sheet, 40)}!{rect}" if where else str(rect)
            statements[start][0].insert(0, f"{name} = {text}  # {source}")

    def _separate_sheets(self) -> None:
        """Names are unique on one sheet, but sheets that need each other share one function."""
        for stage in self.stages:
            regions = [self.region[id(b)] for step in stage.steps for b in step.everything()]
            owners = {id(o): o for r in regions for o in [r.inside[0] if r.inside else r]}.values()
            taken: set[str] = {r.name for r in owners}
            seen: set[str] = set()
            for region in owners:
                if region.name in seen:
                    base = name = f"{self.tabs.get(region.sheet) or 'other'}_{region.name}"
                    number = 2
                    while name in taken:
                        name, number = f"{base}_{number}", number + 1
                    region.name = name
                    taken.add(name)
                seen.add(region.name)

    def _enter(self, stage: int) -> None:
        """Results of this function are read by name, those of earlier ones through their object."""
        for index in {stage, stage - 1} - {-1}:
            prefix = "" if index == stage else f"{self.stages[index].name}."
            for step in self.stages[index].steps:
                for block in step.everything():
                    region = self.region[id(block)]
                    owner = region.inside
                    region.path = f"{prefix}{owner[0].name}[{owner[1]}]" if owner else prefix + region.name

    def _calculate(self) -> list[str]:
        lines = ["", "", "@dataclass", "class Results:", '    """The results of every sheet."""', ""]
        lines += [f"    {s.name}: {self.classes[s.name]}" for s in self.stages]
        lines += ["", "", "def calculate(inputs: Inputs) -> Results:", '    """Work out the whole workbook."""']
        for stage in self.stages:
            reads = "".join(f", {self.stages[n].name}_results" for n in sorted(stage.reads))
            lines.append(f"    {stage.name}_results = {stage.name}(inputs{reads})")
        lines.append(f"    return Results({', '.join(f'{s.name}={s.name}_results' for s in self.stages)})")
        return lines

    def _head(self, regions: list[Region], sheets: list[str], nested: bool) -> list[str]:
        helpers = sorted(self.w.helpers, key=lambda n: (n.lower(), n))
        classes: list[str] = []
        by_sheet: dict[str, list[Region]] = defaultdict(list)
        for region in regions:
            by_sheet[region.sheet].append(region)
        for sheet in sheets:
            name = f"{class_name(self.tabs[sheet])}Inputs" if nested else "Inputs"
            classes += ["", "", "@dataclass", f"class {name}:"]
            what = one_line(sheet, 40)
            classes += [f'    """Values typed into the sheet {what!r}."""', ""]
            classes += [self._input_line(r, helpers) for r in by_sheet[sheet]]
        if nested or not sheets:
            classes += ["", "", "@dataclass", "class Inputs:"]
            classes += ['    """Every value typed into the workbook. Change any of them and calculate again."""', ""]
            for sheet in sheets:
                kind = f"{class_name(self.tabs[sheet])}Inputs"
                classes.append(f"    {self.tabs[sheet]}: {kind} = field(default_factory={kind})")
        source = one_line(self.book.path.replace("\\", "/").rsplit("/", 1)[-1])
        lines = [f'"""{source}, rewritten as Python by unsheet.', "",
                 "Change a value in Inputs and call calculate() to get new results.", '"""', "",
                 "from __future__ import annotations", ""]  # fmt: skip
        if self.lists:
            lines += ["import copy", "import json"]
        lines += ["from dataclasses import dataclass" + (", field" if "field(" in "\n".join(classes) or self.lists else "")]
        if self.lists:
            lines += ["from pathlib import Path"]
        if self.lists or self.any_used:
            lines += ["from typing import Any"]
        if self.w.helpers:
            helpers = sorted(self.w.helpers, key=lambda n: (n.lower(), n))
            lines += ["", f"from {HELPER_FILE} import {', '.join(helpers)}"]
        if self.lists:
            reader = "json.loads(text)"
            if any(r.kinds & E for r in regions if r.shape != "cell"):
                self.w.helpers.add("load_lists")
                lines[-1] = f"from {HELPER_FILE} import {', '.join(sorted(self.w.helpers, key=lambda n: (n.lower(), n)))}"
                reader = "load_lists(text)"
            lines += ["", 'text = Path(__file__).with_name("inputs.json").read_text(encoding="utf-8")'.replace("text =", "LISTS_TEXT ="),
                      f"LISTS = {reader.replace('text', 'LISTS_TEXT')}", "", "",
                      "def saved_list(name: str) -> Any:",
                      '    """A long list of typed-in values, kept in inputs.json."""',
                      "    return field(default_factory=lambda: copy.deepcopy(LISTS[name]))"]  # fmt: skip
        return lines + classes

    def _input_line(self, region: Region, helpers: list[str]) -> str:
        sheet = self.sheets[region.sheet]
        note = f"  # {region.rect}" + (f"  {region.label}" if region.label else "")
        if region.shape == "cell":
            note += _meaning(sheet.cells.get((region.rect.r0, region.rect.c0)), self.book.date1904)

        def value_at(row: int, col: int) -> Value:
            cell: Cell | None = sheet.cells.get((row, col))
            return cell.constant if cell else None

        hint = _hint(region, inputs=True)
        rect = region.rect
        if region.shape == "cell":
            return f"    {region.name}: {hint} = {self._literal(value_at(rect.r0, rect.c0))}{note}"
        if region.shape == "grid":
            rows = [[value_at(r, c) for c in range(rect.c0, rect.c1 + 1)] for r in range(rect.r0, rect.r1 + 1)]
            default = self._list(region, [[_plain(v) for v in row] for row in rows])
            return f"    {region.name}: {hint} = {default}{note}"
        values = [value_at(*at) for at in rect.cells()]
        text = f"[{', '.join(self._short(v) for v in values)}]"
        if len(text) <= 72 and not region.kinds & E:
            return f"    {region.name}: {hint} = field(default_factory=lambda: {text}){note}"
        return f"    {region.name}: {hint} = {self._list(region, [_plain(v) for v in values])}{note}"

    def _list(self, region: Region, values: list[object]) -> str:
        key = region.path.removeprefix("inputs.")
        self.lists[key] = values
        return f'saved_list("{key}")'

    def _short(self, value: Value) -> str:
        return repr(value) if not isinstance(value, ErrorValue) else "None"

    def _literal(self, value: Value) -> str:
        if not isinstance(value, ErrorValue):
            return repr(value)
        self.w.error(value.code)
        return ERROR_NAMES.get(value.code) or f"ExcelError({value.code!r})"

    # -- statements ------------------------------------------------------------------------------

    def _step(self, step: Step) -> list[str]:
        if step.circular:
            lines = []
            for block in step.blocks:
                lines += self._missing(block, "it is part of a circular reference")
            return lines
        if step.axis:
            return self._loop(step)
        block = step.blocks[0]
        reason = self.broken.get((block.sheet, block.rect))
        if reason:
            return self._missing(block, reason)
        try:
            return self._block(block)
        except FormulaError as problem:
            if block.shape != "cell" and block.array != "multi":
                self.need_split.add((block.sheet, block.rect))
            return self._missing(block, str(problem))

    def _missing(self, block: Block, reason: str) -> list[str]:
        region = self.region[id(block)]
        region.kinds = E
        code = self.w.not_available(reason).text
        rect = block.rect
        if region.shape == "grid":
            code = f"[[{code}] * {rect.width} for _ in range({rect.height})]"
        elif region.shape != "cell":
            code = f"[{code}] * {rect.size}"
        return [f"{region.name} = {code}{_note(region)}"]

    def _scope(self, block: Block) -> Scope:
        kind = {"cell": Scope, "grid": GridScope}.get(block.shape, LineScope)
        return kind(self.w, block)

    def _block(self, block: Block) -> list[str]:
        region = self.region[id(block)]
        w = self.w
        w.strict = (block.sheet, block.rect) in self.strict
        w.arrays, w.volatile_used, w.bound = False, False, {}
        if block.array == "multi":
            code = self._array_block(block)
            region.kinds = code.kinds
            return [f"{region.name} = {code.text}{_note(region)}"]
        scope = self._scope(block)
        w.arrays = block.array == "single"
        code = self._final(block, scope)
        region.kinds = code.kinds
        lines = []
        if isinstance(scope, LineScope):
            text = scope.build(code)
            lines = [f"{name} = {value}" for name, value in scope.before]
        else:
            text = code.text
        return [*lines, f"{region.name} = {text}{_note(region)}"]

    def _final(self, block: Block, scope: Scope) -> Code:
        """The value a cell shows: an empty result becomes 0, an array becomes its first value."""
        w = self.w
        if w.arrays and w.leaves(block.tree):
            code, _ = w.array(block.tree, scope)
            code = Code(f"{w.helper('first')}({code.text})", code.kinds)
        else:
            code = w.write(block.tree, scope)
            if w.strict and isinstance(block.tree, Binary) and block.tree.op in ("+", "-"):
                left = w.write(block.tree.left, scope)
                code = Code(f"{w.helper('settle')}({code.text}, {left.text})", code.kinds)
        if code.blank:
            return Code("0", N)
        if code.kinds & K:
            return Code(f"{w.helper('or_zero')}({code.text})", (code.kinds & ~K) | N, ATOM)
        return code

    def _array_block(self, block: Block) -> Code:
        """One array formula that fills several cells."""
        w, rect = self.w, block.rect
        w.arrays = True
        anchor = Block(block.sheet, Rect(rect.r0, rect.c0, rect.r0, rect.c0), block.tree)
        code, _ = w.array(block.tree, Scope(w, anchor))
        kinds = (code.kinds & ~K) | (N if code.kinds & K else 0) | E
        rows = f"{w.helper('fit')}({code.text}, {rect.height}, {rect.width})"
        if rect.width == 1 and rect.height > 1:
            return Code(f"[row[0] for row in {rows}]", kinds)
        if rect.height == 1:
            return Code(f"{rows}[0]" if rect.width > 1 else f"{rows}[0][0]", kinds)
        return Code(rows, kinds)

    def _loop(self, step: Step) -> list[str]:
        members = {id(b): self.region[id(b)] for b in step.blocks}
        size = step.size
        keys = [(b.sheet, b.rect) for b in step.blocks]
        reason = next((self.broken[k] for k in keys if k in self.broken), None)
        before: list[str] = []
        try:
            if reason:
                raise FormulaError(reason)
            for block in step.blocks:
                before += self._start_list(step, block, members[id(block)])
            for _ in range(8):
                saved = [r.kinds for r in members.values()]
                body, hoisted = self._loop_body(step, members)
                if saved == [r.kinds for r in members.values()]:
                    break
        except FormulaError as problem:
            if not reason:
                self.need_split.update(keys)
            for region in members.values():
                region.lead = region.lead_after = 0
            lines = []
            for block in step.blocks:
                heads = step.heads.get(id(block), [])
                if heads:  # keep the one-off cells, which may be fine on their own
                    members[id(block)].lead = len(heads)
                    lines += self._start_list(step, block, members[id(block)])
                    fill = self.w.not_available(str(problem)).text
                    lines.append(f"{members[id(block)].name} += [{fill}] * {block.rect.size}  # {block.rect}")
                    members[id(block)].kinds |= E
                else:
                    lines += self._missing(block, str(problem))
            return lines
        order = f"reversed(range({size}))" if step.backwards else f"range({size})"
        for block in step.blocks:
            if not step.backwards:
                self.layout.remember_start(members[id(block)])
        turn = "i" if any(re.search(r"\bi\b", line.partition("  # ")[0]) for line in body) else "_"
        return [*before, *hoisted, f"for {turn} in {order}:", *(f"    {line}" for line in body)]

    def _start_list(self, step: Step, block: Block, region: Region) -> list[str]:
        """The line before a loop that creates one of its lists."""
        lead = step.lead[id(block)]
        region.kinds, region.loop_axis = N, step.axis
        region.lead, region.lead_after = (0, lead) if step.backwards else (lead, 0)
        heads = step.heads.get(id(block))
        if heads:
            items = []
            for head in heads:
                self.w.strict = (head.sheet, head.rect) in self.strict
                self.w.arrays, self.w.volatile_used, self.w.bound = False, False, {}
                reason = self.broken.get((head.sheet, head.rect))
                try:
                    code = self.w.not_available(reason) if reason else self._final(head, Scope(self.w, head))
                except FormulaError as problem:
                    code = self.w.not_available(str(problem))
                region.kinds |= code.kinds
                self.region[id(head)].kinds = code.kinds
                items.append(code.text)
            return [f"{region.name} = [{', '.join(items)}]  # {heads[0].rect}"]
        seeds = Code("[]", 0)
        if lead:
            first, last = block.rect.span(step.axis)
            ends = (last + 1, last + lead) if step.backwards else (first - lead, first - 1)
            if ends[0] < 1:
                raise FormulaError("it reads cells outside the sheet")
            seeds = self.layout.line(block.sheet, block.rect.cut(step.axis, *ends), step.axis)
            region.kinds |= seeds.kinds
        if step.backwards:
            self.any_used = True
            text = f"[None] * {step.size}" + (f" + {seeds.text}" if lead else "")
            return [f"{region.name}: list[Any] = {text}"]
        # The loop appends to this list, so it must not be the input or earlier result itself.
        whole = re.fullmatch(r"[\w.]+(\[-?\w+\])*", seeds.text)
        return [f"{region.name} = {seeds.text}.copy()" if whole else f"{region.name} = {seeds.text}"]

    def _loop_body(self, step: Step, members: dict[int, Region]) -> tuple[list[str], list[str]]:
        w = self.w
        body: list[str] = []
        hoisted: dict[str, str] = {}
        for block in step.blocks:
            region = members[id(block)]
            w.strict = (block.sheet, block.rect) in self.strict
            w.arrays, w.volatile_used, w.bound = block.array == "single", False, {}
            late = step.late[id(block)]
            scope = LoopScope(w, block, members, late, step.backwards)
            scope.before = [(n, v) for v, n in hoisted.items()]
            code = self._final(block, scope)
            hoisted.update({v: n for n, v in scope.before})
            region.kinds |= code.kinds
            if step.backwards:
                body.append(f"{region.name}[i] = {code.text}{_note(region)}")
            else:
                line = f"{region.name}.append({code.text}){_note(region)}"
                body += [f"if i > {late - 1}:", f"    {line}"] if late else [line]
        return body, [f"{n} = {v}" for v, n in hoisted.items()]


def _parse_all(book: Workbook) -> tuple[dict[str, dict[tuple[int, int], tuple[int, Node]]], int]:
    """Every formula as (pattern number, tree), by sheet and cell, and the number of patterns."""
    parser = Parser(book)
    subtotals = Subtotals(book)
    numbers: dict[Node, int] = {}
    seen: dict[int, tuple[Node, Node, bool]] = {}  # by id: the tree as parsed, as resolved, has subtotals
    numbered: dict[int, int] = {}
    result: dict[str, dict[tuple[int, int], tuple[int, Node]]] = {}
    for sheet in book.sheets:
        trees = result[sheet.name] = {}
        for at, cell in sheet.cells.items():
            if cell.formula is None:
                continue
            row, col = cell.origin or at
            parsed = parser.parse(cell.formula, sheet.name, row, col)
            known = seen.get(id(parsed))
            if known is None:
                tree = resolve_references(parsed, sheet.name, row, col, parser)
                tree = _short(resize_sums(tree, sheet.name, row, col))
                # Keeping `parsed` here keeps its id from being used again.
                known = seen[id(parsed)] = parsed, tree, _has_subtotal(tree)
                numbered[id(tree)] = numbers.setdefault(tree, len(numbers))
            tree = known[1]
            if known[2]:
                tree = _short(subtotals.settle(tree, sheet.name, *at))
                trees[at] = numbers.setdefault(tree, len(numbers)), tree
            else:
                trees[at] = numbered[id(tree)], tree
    return result, len(numbers)


def _short(tree: Node) -> Node:
    return TOO_LONG if sum(1 for _ in zip(walk(tree), range(MAX_NODES))) >= MAX_NODES else tree


def _has_subtotal(tree: Node) -> bool:
    return any(isinstance(n, Call) and n.name == "SUBTOTAL" for n in walk(tree))


def _clip(rect: Rect, sheet: Sheet | None) -> Rect:
    if sheet is None:
        return Rect(rect.r0, rect.c0, rect.r0, rect.c0)
    return Rect(rect.r0, rect.c0, max(rect.r0, min(rect.r1, sheet.max_row)), max(rect.c0, min(rect.c1, sheet.max_col)))


def _outside_sheets(book: Workbook) -> list[Sheet]:
    """Values that other workbooks had when this one was saved, as if they were sheets here."""
    found: dict[str, Sheet] = {}
    for (number, tab, row, col), value in book.external.items():
        name = f"[{number}]{tab}"
        sheet = found.setdefault(name, Sheet(name))
        sheet.cells[row, col] = Cell(row, col, constant=value)
        sheet.max_row, sheet.max_col = max(sheet.max_row, row), max(sheet.max_col, col)
    return [found[name] for name in sorted(found)]


def _plain(value: Value) -> object:
    return {"error": value.code} if isinstance(value, ErrorValue) else value


def _note(region: Region) -> str:
    """Where a result comes from, with its label when the name does not already say it."""
    label = "" if not region.label or snake(region.label) in region.name else f"  {region.label}"
    return f"  # {region.rect}{label}"


def _meaning(cell: Cell | None, date1904: bool) -> str:
    """A percentage or date in words, since the bare number says little."""
    if cell is None or isinstance(cell.constant, bool) or not isinstance(cell.constant, (int, float)):
        return ""
    if "%" in cell.number_format:
        return f" ({cell.constant * 100:.6g}%)"
    if is_date_format(cell.number_format) and 61 <= cell.constant < 2_958_466:
        start = datetime.date(1904, 1, 1) if date1904 else datetime.date(1899, 12, 30)
        return f" ({start + datetime.timedelta(days=int(cell.constant))})" if cell.constant < 2_957_000 else ""
    return ""


def _hint(region: Region, *, inputs: bool = False) -> str:
    """A type hint. Any value may also be an Excel error; that is said once in the README."""
    names = [name for kind, name in ((N, "float"), (T, "str"), (B, "bool")) if region.kinds & kind]
    if inputs and region.kinds & K:
        names.append("None")
    if not names or (region.kinds & E and inputs):
        names = ["Any"] if False else ["object"]
    item = " | ".join(names)
    return {"cell": item, "grid": f"list[list[{item}]]"}.get(region.shape, f"list[{item}]")


def write_model(
    book: Workbook, *, split: set[Key] | None = None, strict: set[Key] | None = None,
    broken: dict[Key, str] | None = None, fold: bool = False,
) -> Model:  # fmt: skip
    """Write the model, cutting up any block that turns out not to fit one expression."""
    split = set(split or ())
    for _ in range(12):
        model = ModelWriter(book, split=split, strict=strict or set(), broken=broken or {}, fold=fold).write()
        if not model.split - split:
            break
        split |= model.split
    model.split = split
    return model


def lists_json(model: Model) -> str:
    return json.dumps(model.lists, ensure_ascii=False, indent=1) + "\n"


__all__ = ["DOWN", "Model", "Place", "lists_json", "write_model"]
