"""Run the generated code and compare every formula cell with the answer Excel saved."""

from __future__ import annotations

import json
import math
import os
import shutil
import subprocess
import sys
import tempfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from . import runner
from .patterns import Rect
from .reader import ErrorValue, Value, Workbook, cell_name
from .writer import Key, Model, Place, lists_json, write_model

MATCH, MISMATCH, UNSUPPORTED, VOLATILE = "match", "mismatch", "unsupported", "volatile"
STATUSES = (MATCH, MISMATCH, UNSUPPORTED, VOLATILE)
TOLERANCE = 1e-9
TIME_LIMIT = 60.0


@dataclass(slots=True)
class CellResult:
    sheet: str
    row: int
    col: int
    status: str
    saved: Value
    got: Any
    reason: str = ""

    @property
    def address(self) -> str:
        return f"{self.sheet}!{cell_name(self.row, self.col)}"


@dataclass(slots=True)
class Check:
    """The verdict on every formula cell of a workbook."""

    cells: list[CellResult] = field(default_factory=list)
    problem: str = ""  # set when the code could not be run at all

    @property
    def counts(self) -> dict[str, int]:
        found = Counter(c.status for c in self.cells)
        return {status: found[status] for status in STATUSES}

    def reasons(self, status: str) -> list[tuple[str, int]]:
        return Counter(c.reason for c in self.cells if c.status == status).most_common()


@dataclass(slots=True)
class Conversion:
    book: Workbook
    model: Model
    check: Check


def same(saved: Value, got: Any) -> bool:
    """Numbers within 1e-9 (relative or absolute); everything else exactly."""
    if isinstance(saved, ErrorValue):
        return isinstance(got, dict) and got.get("e") == saved.code
    if isinstance(saved, bool) or isinstance(got, bool):
        return isinstance(saved, bool) and isinstance(got, bool) and saved == got
    if isinstance(saved, (int, float)):
        if not isinstance(got, (int, float)):
            return False
        if not (math.isfinite(saved) and math.isfinite(got)):
            return False
        gap = abs(saved - got)
        return gap <= TOLERANCE or gap <= TOLERANCE * max(abs(saved), abs(got))
    return isinstance(saved, str) and isinstance(got, str) and saved == got


def job_for(places: list[Place], changes: list[dict[str, Any]] | None = None) -> dict[str, Any]:
    listed = [
        {"path": p.path, "shape": p.shape, "lead": p.lead, "item": p.item, "size": p.rect.size}
        for p in places
    ]
    return {"places": listed, "changes": changes or []}


def run_model(
    model: Model, *, changes: list[dict[str, Any]] | None = None, time_limit: float = TIME_LIMIT
) -> dict[str, Any]:
    """Run the code in its own process, or in this one when there are no processes (a browser)."""
    job = job_for(model.places, changes)
    if sys.platform == "emscripten":
        return runner.run_sources(model.source, model.helpers, lists_json(model), job)
    with tempfile.TemporaryDirectory(prefix="unsheet-") as name:
        folder = Path(name)
        write_sources(model, folder)
        return run_folder(folder, job, time_limit)


def write_sources(model: Model, folder: Path) -> None:
    (folder / "model.py").write_text(model.source, encoding="utf-8", newline="\n")
    (folder / f"{runner.HELPERS}.py").write_text(model.helpers, encoding="utf-8", newline="\n")
    if model.lists:
        (folder / "inputs.json").write_text(lists_json(model), encoding="utf-8", newline="\n")


def run_folder(folder: Path, job: dict[str, Any], time_limit: float = TIME_LIMIT) -> dict[str, Any]:
    with tempfile.TemporaryDirectory(prefix="unsheet-job-") as name:
        job_file, out_file = Path(name, "job.json"), Path(name, "out.json")
        job_file.write_text(json.dumps(job), encoding="utf-8")
        command = [sys.executable, "-I", "-B", runner.__file__, str(folder.resolve()), str(job_file), str(out_file)]
        keep = ("SYSTEMROOT", "PATH", "TEMP", "TMP", "TMPDIR", "HOME", "LANG")
        clean = {k: v for k, v in os.environ.items() if k.upper() in keep}
        try:
            done = subprocess.run(
                command, capture_output=True, timeout=time_limit, env=clean, cwd=name, check=False
            )
        except subprocess.TimeoutExpired:
            return {"crash": 0, "message": f"the generated code ran longer than {time_limit:.0f} seconds"}
        if not out_file.exists():
            return {"crash": 0, "message": f"the generated code stopped (exit code {done.returncode})"}
        answer: dict[str, Any] = json.loads(out_file.read_text(encoding="utf-8"))
        return answer


def judge(book: Workbook, model: Model, answer: dict[str, Any]) -> Check:
    """Give each formula cell exactly one status. Every formula cell in the file is counted."""
    check = Check(problem=answer["message"] if "crash" in answer else "")
    got: dict[tuple[str, int, int], Any] = {}
    for place, values in zip(model.places, answer.get("values", [])):
        for (row, col), value in zip(place.rect.cells(), values):
            got[place.sheet, row, col] = value
    for sheet in book.sheets:
        for (row, col), cell in sheet.cells.items():
            if cell.formula is None:
                continue
            value = got.get((sheet.name, row, col), {"u": check.problem or "not converted"})
            result = CellResult(sheet.name, row, col, MATCH, cell.saved, value)
            if isinstance(value, dict) and "u" in value:
                result.status = VOLATILE if value["u"] == "volatile" else UNSUPPORTED
                result.reason = "changes every time (TODAY, NOW, RAND)" if value["u"] == "volatile" else value["u"]
            elif not cell.has_saved or cell.saved is None:
                result.status, result.reason = UNSUPPORTED, "the file has no saved answer to compare with"
            elif not same(cell.saved, value):
                result.status = MISMATCH
            check.cells.append(result)
    return check


def convert(book: Workbook, *, time_limit: float = TIME_LIMIT) -> Conversion:
    """Write the code, run it, and fall back to simpler code for any block that fails."""
    split: set[Key] = set()
    strict: set[Key] = set()
    broken: dict[Key, str] = {}
    model = write_model(book)
    answer = run_model(model, time_limit=time_limit)
    for _ in range(15):
        if "crash" not in answer:
            break
        keys = next((k for a, b, k in model.lines if a <= answer["crash"] <= b), None)
        if keys is None:
            break
        fresh = {k for k in keys if k[1].size > 1 and k not in split and k[1].size <= 2000}
        if fresh:
            split |= fresh
        else:
            for key in keys:
                broken[key] = f"it could not be calculated ({answer['message'].partition(':')[0]})"
        model = write_model(book, split=split, strict=strict, broken=broken)
        answer = run_model(model, time_limit=time_limit)
    check = judge(book, model, answer)
    wrong = _wrong_blocks(model, check)
    if wrong:
        retry = write_model(book, split=split, strict=wrong, broken=broken)
        if retry.source != model.source:
            again = judge(book, retry, run_model(retry, time_limit=time_limit))
            if not again.problem and again.counts[MISMATCH] < check.counts[MISMATCH]:
                # Keep the strict form only where it helped.
                useful = wrong - _wrong_blocks(retry, again)
                final = write_model(book, split=split, strict=useful, broken=broken)
                verdict = judge(book, final, run_model(final, time_limit=time_limit))
                if not verdict.problem and verdict.counts[MISMATCH] <= again.counts[MISMATCH]:
                    model, check, strict = final, verdict, useful
                else:
                    model, check, strict = retry, again, wrong
    if model.twins and not check.problem:
        # Sheets with the same formulas share one function, as long as every result stays what it was.
        folded = write_model(book, split=split, strict=strict, broken=broken, fold=True)
        verdict = judge(book, folded, run_model(folded, time_limit=time_limit))
        if not verdict.problem and verdict.cells == check.cells:
            model, check = folded, verdict
    return Conversion(book, model, check)


def _wrong_blocks(model: Model, check: Check) -> set[Key]:
    bad = {(c.sheet, c.row, c.col) for c in check.cells if c.status == MISMATCH}
    found: set[Key] = set()
    for place in model.places if bad else ():
        if any((place.sheet, r, c) in bad for r, c in place.rect.cells()):
            found.add((place.sheet, place.rect))
    return found


def format_code(sources: dict[str, str]) -> dict[str, str]:
    """Format with Ruff when it is installed; the code is the same either way."""
    ruff = _find_ruff()
    if ruff is None:
        return sources
    done: dict[str, str] = {}
    for name, source in sources.items():
        run = subprocess.run(
            [ruff, "format", "--isolated", "--no-cache", "--line-length", "100", "--stdin-filename", name, "-"],
            input=source.encode(), capture_output=True, check=False, timeout=120,
        )  # fmt: skip
        done[name] = run.stdout.decode() if run.returncode == 0 and run.stdout else source
    return done


def _find_ruff() -> str | None:
    if sys.platform == "emscripten":
        return None
    try:
        from ruff.__main__ import find_ruff_bin  # type: ignore[import-untyped]

        return str(find_ruff_bin())
    except (ImportError, FileNotFoundError):
        return shutil.which("ruff")


__all__ = ["Check", "Conversion", "Rect", "convert", "format_code", "judge", "run_folder", "run_model", "same"]
