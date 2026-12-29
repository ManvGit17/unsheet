"""Score the holdout workbooks: unsheet on all of them, then unsheet, pycel and formulas on a random part.

Usage: python bench/score_holdout.py

This is the only script that may read the holdout list. It prints and keeps totals only, never names, cells or
reasons. The result is final: once a stage has finished, running the script again shows the kept totals. A run that was
cut off carries on, but only with the same version of the code.
"""

from __future__ import annotations

import json
import os
import random
import time
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path
from typing import Any

from compare import run_rival
from score import FILE_LIMIT, WORKERS, code_version, run_all, save_totals, totals

from unsheet.reader import WorkbookError, read_workbook

DATA = Path(os.environ.get("UNSHEET_DATA", "D:/unsheet-data"))
WORK = DATA / "results" / "holdout"
KEPT = Path(__file__).with_name("results")
SUBSET, SEED = 200, 20261228
COMMAND = "python bench/score_holdout.py"


def count(path: str) -> tuple[str, int, int]:
    """How many formula cells a file has, and how many of them hold a saved answer. -1 when unreadable."""
    try:
        book = read_workbook(path)
    except WorkbookError:
        return path, -1, 0
    formulas = [cell for sheet in book.sheets for cell in sheet.cells.values() if cell.formula is not None]
    return path, len(formulas), sum(cell.has_saved for cell in formulas)


def main() -> None:
    WORK.mkdir(parents=True, exist_ok=True)
    lock = WORK / "code_version.txt"
    if not lock.exists():
        lock.write_text(code_version(), encoding="utf-8")
    elif lock.read_text(encoding="utf-8") != code_version() and not (KEPT / "holdout.json").exists():
        raise SystemExit("The code changed after the holdout run began. The holdout may be scored only once.")
    paths = [p for p in (DATA / "split" / "holdout.txt").read_text(encoding="utf-8").split("\n") if p]
    listing = WORK / "counts.json"
    if not listing.exists():
        with ProcessPoolExecutor(max_workers=WORKERS) as pool:
            found = list(pool.map(count, sorted(paths, key=lambda p: -Path(p).stat().st_size), chunksize=4))
        listing.write_text(json.dumps(found), encoding="utf-8")
    counted = json.loads(listing.read_text(encoding="utf-8"))
    print(f"holdout files: {len(counted)}, unreadable: {sum(n < 0 for _, n, _ in counted)}")
    expected = {path: n for path, n, saved in sorted(counted, key=lambda r: -r[1]) if saved}
    rows = stage("holdout", expected, lambda log: run_all(list(expected), details=False, label="holdout", log=log))
    chosen = set(random.Random(SEED).sample(sorted(expected), min(SUBSET, len(expected))))
    ours = [row for row in rows if row["path"] in chosen]
    part = {path: n for path, n in expected.items() if path in chosen}
    stage("holdout_subset_unsheet", part, lambda log: ours)
    for tool in ("pycel", "formulas"):
        stage(f"holdout_subset_{tool}", part, lambda log, tool=tool: run_rival(tool, ours, FILE_LIMIT, log))


def stage(name: str, expected: dict[str, int], run: Any) -> list[dict[str, Any]]:
    done, kept = WORK / f"{name}.json", KEPT / f"{name}.json"
    if done.exists() and kept.exists():
        print(name, kept.read_text(encoding="utf-8"))
        return json.loads(done.read_text(encoding="utf-8"))  # type: ignore[no-any-return]
    start = time.time()
    rows = run(WORK / f"{name}.log.jsonl")
    result = totals(rows, expected)
    done.write_text(json.dumps(rows), encoding="utf-8")
    save_totals(name, result, COMMAND)
    print(name, json.dumps(result, indent=1), f"{time.time() - start:.0f} s", flush=True)
    return rows  # type: ignore[no-any-return]


if __name__ == "__main__":
    main()
