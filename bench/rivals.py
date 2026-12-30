"""Run pycel or formulas over workbooks and score them by unsheet's rules.

This runs in a separate environment (D:/unsheet-data/rivals/venv); neither tool is a dependency.

The rules lean towards the rivals where there is doubt:
* a tool that runs out of time keeps the cells it had already finished;
* an empty result counts as 0 or "" as the saved answer needs;
* an error returned as text ("#N/A") counts as that error;
* an error where Excel has a value counts as `unsupported`, not as a wrong answer;
* loading the tool itself is not part of the time.
Every other formula cell without a right answer is `mismatch` (it gave a value) or `unsupported`.
Cells that unsheet found to depend on TODAY, NOW or RAND are left out for every tool alike.
"""

from __future__ import annotations

import contextlib
import importlib
import json
import logging
import os
import sys
import time
import warnings
from collections.abc import Iterator
from itertools import islice
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "src"))

from unsheet.reader import ErrorValue, WorkbookError, cell_name, read_workbook  # noqa: E402
from unsheet.verify import same  # noqa: E402

Address = tuple[str, int, int]


def plain(value: Any, saved: Any) -> Any:
    """A rival's value in the form `same` compares: a Python value or {"e": code}."""
    if hasattr(value, "item") and getattr(value, "size", 1) == 1:
        value = value.item()
    if value is None or type(value).__name__ in ("Empty", "EmptyCell"):
        return "" if isinstance(saved, str) else 0
    if isinstance(value, (bool, int, float)):
        return value
    text = str(value)
    if isinstance(saved, ErrorValue) and text.startswith("#"):
        return {"e": text}
    return text


def pycel_values(path: str, wanted: list[Address]) -> Iterator[tuple[Address, Any]]:
    from pycel import ExcelCompiler

    compiler = ExcelCompiler(filename=path)
    seen = 0
    for sheet, row, col in wanted:
        address = "'" + sheet.replace("'", "''") + f"'!{cell_name(row, col)}"
        try:
            value = compiler.evaluate(address)
            # pycel starts with the answers saved in the file and gives those back until they are cleared.
            for _ in range(5):
                fresh = list(islice(compiler.cell_map.values(), seen, None))
                if not fresh:
                    break
                seen += len(fresh)
                for cell in fresh:
                    if type(cell).__name__ == "_CellRange" or cell.formula:
                        compiler._reset(cell)
                value = compiler.evaluate(address)
            yield (sheet, row, col), value
        except Exception:
            continue


def formulas_values(path: str, wanted: list[Address]) -> Iterator[tuple[Address, Any]]:
    import formulas

    solution = formulas.ExcelModel().loads(path).finish(circular=False).calculate()
    book = os.path.basename(path)
    for sheet, row, col in wanted:
        found = solution.get(f"'[{book}]{sheet.upper()}'!{cell_name(row, col)}")
        if found is not None and hasattr(found, "value"):
            try:
                yield (sheet, row, col), found.value[0, 0]
            except (IndexError, TypeError):
                continue


TOOLS = {"pycel": pycel_values, "formulas": formulas_values}


def score(tool: str, path: str, volatile: list[Address], limit: float) -> dict[str, Any]:
    start = time.time()
    counts = {"match": 0, "mismatch": 0, "unsupported": 0, "volatile": 0}
    try:
        book = read_workbook(path)
    except WorkbookError:
        return {"path": path, "error": "unreadable"}
    skip = {tuple(v) for v in volatile}
    answers: dict[Address, Any] = {}
    total = 0
    for sheet in book.sheets:
        for (row, col), cell in sheet.cells.items():
            if cell.formula is None:
                continue
            total += 1
            if (sheet.name, row, col) in skip:
                counts["volatile"] += 1
            elif cell.has_saved and cell.saved is not None:
                answers[sheet.name, row, col] = cell.saved
    with contextlib.suppress(Exception, RecursionError):
        for address, value in TOOLS[tool](path, list(answers)):
            found = plain(value, answers[address])
            if same(answers[address], found):
                counts["match"] += 1
            elif isinstance(found, dict) or str(found).startswith("#"):
                continue  # an error where Excel has none: the tool said it could not do this one
            else:
                counts["mismatch"] += 1
            # formulas works out everything at once, so whatever it finished counts, however late.
            if tool == "pycel" and time.time() - start > limit:
                break
    counts["unsupported"] = total - counts["match"] - counts["mismatch"] - counts["volatile"]
    return {"path": path, "counts": counts, "seconds": round(time.time() - start, 1)}


def serve() -> None:
    warnings.filterwarnings("ignore")
    logging.disable(logging.CRITICAL)
    sys.setrecursionlimit(5000)
    answers = sys.stdout
    sys.stdout = sys.stderr
    for line in sys.stdin:
        job = json.loads(line)
        importlib.import_module(job["tool"])
        row = score(job["tool"], job["path"], job["volatile"], job["limit"])
        answers.write(json.dumps(row) + "\n")
        answers.flush()


if __name__ == "__main__":
    serve()
