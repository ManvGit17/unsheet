"""Assemble the output folder: the code, its data, a test and a report."""

from __future__ import annotations

import hashlib
import json
import re
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

from .naming import one_line
from .reader import ErrorValue, Workbook, cell_name
from .runner import HELPERS
from .verify import MATCH, MISMATCH, UNSUPPORTED, VOLATILE, CellResult, Conversion, format_code
from .writer import Place, lists_json

FILES = ("model.py", f"{HELPERS}.py", "inputs.json", "test_model.py", "excel_answers.json", "REPORT.md")
MARK = "rewritten as Python by unsheet"

TEST = '''"""Compares model.py with the answers Excel saved in the workbook. Run: python -m pytest"""

import json
from pathlib import Path

import pytest

from model import Inputs, calculate

ANSWERS = json.loads(Path(__file__).with_name("excel_answers.json").read_text(encoding="utf-8"))
RESULTS = calculate(Inputs())
CELLS = {
%s
}


def matches(ours, excel):
    """Numbers to 9 digits, anything else exactly. None means there was nothing to compare."""
    if excel is None:
        return True
    if isinstance(excel, dict):
        if ours in (float("inf"), float("-inf")):  # too large for Excel, which shows an error
            return excel["error"] == "#NUM!"
        return repr(ours) == excel["error"]
    if isinstance(excel, bool) or isinstance(ours, bool) or isinstance(excel, str):
        return type(ours) is type(excel) and ours == excel
    return ours == pytest.approx(excel, rel=1e-9, abs=1e-9)


@pytest.mark.parametrize("cells", CELLS)
def test_matches_excel(cells):
    ours, excel = CELLS[cells](RESULTS), ANSWERS[cells]
    wrong = [i for i, (a, b) in enumerate(zip(ours, excel, strict=True)) if not matches(a, b)]
    assert not wrong, f"{len(wrong)} of {len(excel)} cells differ, first at position {wrong[0]}"
'''


def _picker(place: Place) -> str:
    path = f"r.{place.path}"
    if place.item >= 0:
        return f"[{path}[{place.item}]]"
    if place.shape == "cell":
        return f"[{path}]"
    if place.shape == "grid":
        return f"[value for row in {path} for value in row]"
    size = place.rect.size
    return path if not place.lead else f"{path}[{place.lead}:{place.lead + size}]"


def _answer(result: CellResult | None) -> object:
    if result is None or result.status in (UNSUPPORTED, VOLATILE):
        return None
    return {"error": result.saved.code} if isinstance(result.saved, ErrorValue) else result.saved


def test_files(done: Conversion) -> tuple[str, str]:
    """test_model.py and excel_answers.json. The answers stay out of every .py file."""
    by_cell = {(c.sheet, c.row, c.col): c for c in done.check.cells}
    answers: dict[str, list[object]] = {}
    lines = []
    for place in done.model.places:
        values = [_answer(by_cell.get((place.sheet, r, c))) for r, c in place.rect.cells()]
        if all(v is None for v in values):
            continue
        key = f"{place.sheet}!{place.rect}"
        answers[key] = values
        lines.append(f"    {key!r}: lambda r: {_picker(place)},")
    return TEST % "\n".join(lines), json.dumps(answers, ensure_ascii=False) + "\n"


def _plain(text: str, limit: int = 60) -> str:
    """Text from the workbook, unable to act as Markdown or HTML."""
    safe = one_line(text, limit).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return re.sub(r"([\\`*_\[\]|~#!])", r"\\\1", safe)


def _show(value: Any) -> str:
    if isinstance(value, ErrorValue):
        return value.code
    if isinstance(value, dict):
        return str(value.get("e", value.get("u", "")))
    return _plain(repr(value), 40)


def odd_cells(book: Workbook) -> list[tuple[str, str]]:
    """Cells between copies of one formula that hold something else, as (address, what)."""
    found: dict[tuple[str, int, int], str] = {}
    patterns = book.parsed[0] if book.parsed else {}
    for sheet in book.sheets:
        trees = patterns.get(sheet.name, {})
        for (row, col), (number, _) in trees.items():
            for down, across in ((1, 0), (0, 1)):
                around = [trees.get((row + down * n, col + across * n)) for n in (1, 3, 4)]
                if any(other is None or other[0] != number for other in around):
                    continue
                at = row + down * 2, col + across * 2
                cell, own = sheet.cells.get(at), trees.get(at)
                if cell is None or cell.array or (own and own[0] == number):
                    continue
                if own:
                    found[(sheet.name, *at)] = "a different formula"
                elif isinstance(cell.constant, (int, float)) and not isinstance(cell.constant, bool):
                    found[(sheet.name, *at)] = "a typed-in number instead of the formula"
    return [(f"{sheet}!{cell_name(row, col)}", what) for (sheet, row, col), what in sorted(found.items())]


def report(done: Conversion) -> str:
    counts = done.check.counts
    total = sum(counts.values())
    name = _plain(Path(done.book.path).name)
    checked = counts[MATCH] + counts[MISMATCH]
    lines = [
        f"# {name}", "",
        f"{len(done.book.sheets)} sheets, {total:,} formula cells, "
        f"{done.model.patterns:,} different formulas, {done.model.logic_lines:,} lines of logic.", "",
        "| Status | Cells | Meaning |", "|---|---:|---|",
        f"| match | {counts[MATCH]:,} | the Python gives the answer Excel saved |",
        f"| mismatch | {counts[MISMATCH]:,} | the Python gives something else |",
        f"| unsupported | {counts[UNSUPPORTED]:,} | not converted, or it depends on a cell that was not |",
        f"| volatile | {counts[VOLATILE]:,} | depends on today's date or a random number |",
        f"| **total** | **{total:,}** | |", "",
        f"{counts[MATCH]:,} of the {checked:,} cells that could be checked match.", "",
    ]  # fmt: skip
    if done.check.problem:
        lines += [f"**The code could not be run:** {_plain(done.check.problem, 200)}", ""]
    if counts[MISMATCH]:
        lines += ["## Cells that do not match", "", "| Cell | Excel | Python |", "|---|---|---|"]
        wrong = [c for c in done.check.cells if c.status == MISMATCH]
        lines += [f"| {_plain(c.address)} | {_show(c.saved)} | {_show(c.got)} |" for c in wrong[:50]]
        if len(wrong) > 50:
            lines.append(f"| … and {len(wrong) - 50:,} more | | |")
        lines.append("")
    if counts[UNSUPPORTED]:
        lines += ["## Cells that were not converted", "",
                  "Using one of these values raises an error that says why.", "",
                  "| Reason | Cells | First |", "|---|---:|---|"]  # fmt: skip
        first: dict[str, CellResult] = {}
        for cell in done.check.cells:
            if cell.status == UNSUPPORTED:
                first.setdefault(cell.reason, cell)
        for reason, count in done.check.reasons(UNSUPPORTED)[:50]:
            lines.append(f"| {_plain(reason, 120)} | {count:,} | {_plain(first[reason].address)} |")
        lines.append("")
    if odd := odd_cells(done.book):
        lines += ["## Worth checking", "", "These cells break a pattern that the two cells on either side share. It may be on purpose, "
                  "or a slip in the workbook.", "", "| Cell | What it holds |", "|---|---|"]  # fmt: skip
        lines += [f"| {_plain(address)} | {what} |" for address, what in odd[:50]]
        if len(odd) > 50:
            lines.append(f"| … and {len(odd) - 50:,} more | |")
        lines.append("")
    if done.book.warnings:
        lines += ["## Notes", "", *(f"- {_plain(w, 200)}" for w in done.book.warnings), ""]
    where: dict[str, list[Place]] = defaultdict(list)
    for place in done.model.places:
        where[place.sheet].append(place)
    lines += ["## Where each result came from", ""]
    for sheet, places in where.items():
        lines += [f"### {_plain(sheet)}", "", "| Cells | Python |", "|---|---|"]
        lines += [f"| {p.rect} | `{p.path}{f'[{p.item}]' if p.item >= 0 else ''}` |" for p in places[:200]]
        if len(places) > 200:
            lines.append(f"| … and {len(places) - 200:,} more | |")
        lines.append("")
    return "\n".join(lines)


def _marked(done: Conversion) -> str:
    """The model with a remark on each result that differs from Excel's saved answer."""
    wrong = {(c.sheet, c.row, c.col) for c in done.check.cells if c.status == MISMATCH}
    lines = done.model.source.split("\n")
    shared: Counter[int] = Counter()  # a sheet that uses another sheet's function has one line for all its cells
    for place in done.model.places if wrong else ():
        count = sum((place.sheet, r, c) in wrong for r, c in place.rect.cells())
        if not count:
            continue
        for first, last, keys in done.model.lines:
            if (place.sheet, place.rect) in keys:
                spot = next((n for n in range(first - 1, last) if f"  # {place.rect}" in lines[n]), None)
                if spot is not None:
                    lines[spot] += f"  [{count} of {place.rect.size} differ from Excel, see REPORT.md]"
                elif first == last:
                    shared[first - 1] += count
    for spot, count in shared.items():
        lines[spot] += f"  # [{count} cells differ from Excel, see REPORT.md]"
    return "\n".join(lines)


def project_files(done: Conversion) -> dict[str, str]:
    """Every file of the output folder, by name."""
    test, answers = test_files(done)
    code = format_code({"model.py": _marked(done), f"{HELPERS}.py": done.model.helpers, "test_model.py": test})
    files = {**code, "excel_answers.json": answers, "REPORT.md": f"{report(done)}\n{_seal(code['model.py'])}\n"}
    if done.model.lists:
        files["inputs.json"] = lists_json(done.model)
    return files


def _seal(source: str) -> str:
    """A remark in REPORT.md that tells later whether somebody has edited model.py."""
    return f"<!-- model.py {hashlib.sha256(source.replace(chr(13), '').encode()).hexdigest()[:16]} -->"


def keep_edited(folder: Path) -> Path | None:
    """Move a model.py that was edited by hand out of the way, so that a second run does not lose it."""
    model, remarks = folder / "model.py", folder / "REPORT.md"
    if not model.exists():
        return None
    source = model.read_text(encoding="utf-8", errors="replace")
    if remarks.exists() and _seal(source) in remarks.read_text(encoding="utf-8", errors="replace"):
        return None
    number = 1
    while (kept := folder / f"model_edited_{number}.py").exists():
        number += 1
    return model.rename(kept)


def write_project(files: dict[str, str], folder: Path) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    for name in FILES:
        path = folder / name
        if name in files:
            path.write_text(files[name], encoding="utf-8", newline="\n")
        elif path.exists():
            path.unlink()


def is_ours(folder: Path) -> bool:
    """True when it is safe to write here: a new or empty folder, or one unsheet made before."""
    if not folder.exists():
        return True
    if not folder.is_dir():
        return False
    model = folder / "model.py"
    if any((folder / name).is_dir() for name in FILES):
        return False
    if model.exists():
        return MARK in model.read_text(encoding="utf-8", errors="replace")[:500]
    return not any((folder / name).exists() for name in FILES)
