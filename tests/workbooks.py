"""Build small workbooks for tests. Answers come from IronCalc, an engine unsheet does not use."""

from __future__ import annotations

import random
from pathlib import Path
from typing import Any

import ironcalc
import xlsxwriter

from unsheet.reader import ErrorValue, split_cell_name
from unsheet.verify import Conversion, run_model, same

Cells = dict[str, Any]  # address -> constant, or text starting with "=" for a formula


class Engine:
    """IronCalc, loaded with the same cells as a workbook."""

    def __init__(self, sheets: dict[str, Cells], names: dict[str, str] | None = None) -> None:
        self.model = ironcalc.create("test", "en", "UTC", "en")
        self.order = list(sheets)
        self.model.rename_sheet(0, self.order[0])
        for name in self.order[1:]:
            self.model.add_sheet(name)
        for name, text in (names or {}).items():
            self.model.new_defined_name(name, None, text)
        for sheet, cells in sheets.items():
            for address, value in cells.items():
                self.put(sheet, address, value)
        self.model.evaluate()

    def put(self, sheet: str, address: str, value: Any) -> None:
        at = (self.order.index(sheet), *split_cell_name(address))
        if isinstance(value, bool):
            self.model.update_cell_with_bool(*at, value)
        elif isinstance(value, (int, float)):
            self.model.update_cell_with_number(*at, float(value))
        elif value.startswith("="):
            self.model.set_user_input(*at, value)
        else:
            self.model.update_cell_with_text(*at, value)

    def get(self, sheet: str, address: str) -> Any:
        at = (self.order.index(sheet), *split_cell_name(address))
        value = self.model.get_cell_value(*at)
        if isinstance(value, str) and self.model.get_cell_type(*at) == ironcalc.CellType.ErrorValue:
            return {"e": value}
        return value


def build(
    path: Path, sheets: dict[str, Cells], *, names: dict[str, str] | None = None,
    answers: dict[str, Any] | None = None, wrong: dict[str, Any] | None = None,
) -> Path:  # fmt: skip
    """Write an .xlsx whose formulas carry saved answers.

    `answers` gives documented answers ("Sheet!A1" -> value) and skips the engine for them.
    `wrong` plants false answers, to prove the verifier notices.
    """
    given = {**(answers or {}), **(wrong or {})}
    needs_engine = any(
        isinstance(v, str) and v.startswith("=") and f"{s}!{a}" not in given
        for s, cells in sheets.items() for a, v in cells.items()
    )  # fmt: skip
    engine = Engine(sheets, names) if needs_engine else None
    book = xlsxwriter.Workbook(str(path), {"strings_to_formulas": False, "strings_to_numbers": False, "use_future_functions": True})
    tabs = {name: book.add_worksheet(name) for name in sheets}
    for name, text in (names or {}).items():
        book.define_name(name, "=" + text.lstrip("="))
    for sheet, cells in sheets.items():
        for address, value in cells.items():
            row, col = (n - 1 for n in split_cell_name(address))
            if isinstance(value, str) and value.startswith("="):
                key = f"{sheet}!{address}"
                answer = given[key] if key in given else engine.get(sheet, address) if engine else 0
                if isinstance(answer, dict):
                    answer = answer["e"]
                elif isinstance(answer, ErrorValue):
                    answer = answer.code
                tabs[sheet].write_formula(row, col, value, None, "" if answer is None else answer)
            elif isinstance(value, bool):
                tabs[sheet].write_boolean(row, col, value)
            elif isinstance(value, str):
                tabs[sheet].write_string(row, col, value)
            else:
                tabs[sheet].write_number(row, col, value)
    book.close()
    return path


def disagreements(
    done: Conversion, sheets: dict[str, Cells], *, rounds: int = 5, seed: int = 1,
    names: dict[str, str] | None = None, choose: Any = None,
) -> list[str]:  # fmt: skip
    """Change number inputs at random and compare the generated code with IronCalc each time."""
    from unsheet.writer import ModelWriter

    writer = ModelWriter(done.book, split=done.model.split, strict=set(), broken={})
    writer.write()
    rng = random.Random(seed)
    engine = Engine(sheets, names)
    problems = []
    for _ in range(rounds):
        changes: dict[str, Any] = {}
        for region in writer.regions:
            if not region.is_input:
                continue
            values = []
            for row, col in region.rect.cells():
                cell = writer.sheets[region.sheet].cells.get((row, col))
                value = cell.constant if cell else None
                if isinstance(value, (int, float)) and not isinstance(value, bool):
                    value = choose(rng, value) if choose else round(value * rng.uniform(0.5, 1.5), 4)
                    from unsheet.reader import cell_name

                    engine.put(region.sheet, cell_name(row, col), value)
                values.append(value)
            width = region.rect.width
            new: Any = values
            if region.shape == "cell":
                new = values[0]
            elif region.shape == "grid":
                new = [values[i : i + width] for i in range(0, len(values), width)]
            changes[region.path.removeprefix("inputs.")] = new
        engine.model.evaluate()
        answer = run_model(done.model, changes=[changes])
        if "crash" in answer:
            return [answer["message"]]
        for place, got in zip(done.model.places, answer["values"]):
            for (row, col), value in zip(place.rect.cells(), got):
                from unsheet.reader import ErrorValue, cell_name

                expected = engine.get(place.sheet, cell_name(row, col))
                if isinstance(expected, dict):
                    expected = ErrorValue(expected["e"])
                if not same(expected, value):
                    problems.append(f"{place.sheet}!{cell_name(row, col)}: engine {expected!r}, ours {value!r}")
    return problems
