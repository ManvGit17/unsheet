"""Convert many workbooks and classify every formula cell. Used by score_dev.py.

Each workbook runs in its own process with a time limit, so one bad file cannot stop the run.
"""

from __future__ import annotations

import json
import queue
import subprocess
import sys
import threading
import time
import traceback
from collections import Counter
from typing import Any

FILE_LIMIT = 120  # seconds per workbook, for reading, writing and checking together
WORKERS = 6


def one(path: str, *, details: bool) -> dict[str, Any]:
    """Runs inside the worker process."""
    from unsheet.reader import WorkbookError, read_workbook
    from unsheet.verify import MISMATCH, UNSUPPORTED, VOLATILE, convert

    start = time.time()
    try:
        book = read_workbook(path)
    except WorkbookError as problem:
        return {"path": path, "error": str(problem)}
    done = convert(book)
    row: dict[str, Any] = {
        "path": path, "counts": done.check.counts, "lines": done.model.logic_lines,
        "patterns": done.model.patterns, "problem": done.check.problem, "seconds": round(time.time() - start, 2),
    }  # fmt: skip
    row["volatile_cells"] = [[c.sheet, c.row, c.col] for c in done.check.cells if c.status == VOLATILE]
    if details:
        row["unsupported"] = dict(done.check.reasons(UNSUPPORTED))
        row["mismatches"] = [[c.sheet, c.row, c.col, str(c.saved)[:60], str(c.got)[:60]]
                             for c in done.check.cells if c.status == MISMATCH][:200]  # fmt: skip
    return row


class Worker:
    """A warm process that converts one workbook after another. Replaced when it dies or hangs."""

    def __init__(self, command: list[str]) -> None:
        self.command = command
        self.process: subprocess.Popen[bytes] | None = None

    def ask(self, path: str) -> dict[str, Any]:
        """Send one path and wait for the answer."""
        if self.process is None or self.process.poll() is not None:
            self.process = subprocess.Popen(
                self.command, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL
            )
        process = self.process
        assert process.stdin and process.stdout
        late = threading.Event()

        def stop() -> None:
            late.set()
            kill_tree(process.pid)

        timer = threading.Timer(FILE_LIMIT, stop)
        timer.start()
        try:
            process.stdin.write((json.dumps(path) + "\n").encode())
            process.stdin.flush()
            line = process.stdout.readline()
        except OSError:
            line = b""
        finally:
            timer.cancel()
        if line:
            found: dict[str, Any] = json.loads(line)
            return found
        self.process = None
        return {"path": path, "error": "time limit" if late.is_set() else "crash"}

    def close(self) -> None:
        if self.process and self.process.stdin:
            self.process.stdin.close()
            self.process.wait(timeout=30)


def kill_tree(pid: int) -> None:
    """Stop a worker and the generated code it is running."""
    import psutil

    try:
        parent = psutil.Process(pid)
        for process in [*parent.children(recursive=True), parent]:
            process.kill()
    except psutil.Error:
        pass


def serve(details: bool) -> None:
    sys.setrecursionlimit(3000)
    answers = sys.stdout
    sys.stdout = sys.stderr
    for line in sys.stdin:
        path = json.loads(line)
        try:
            row = one(path, details=details)
        except Exception as problem:
            row = {"path": path, "error": "crash"}
            if details:
                row["trace"] = traceback.format_exception(problem)[-4:]
        answers.write(json.dumps(row) + "\n")
        answers.flush()


def run_all(paths: list[str], *, details: bool, label: str) -> list[dict[str, Any]]:
    """Convert every file, in the given order. Callers put the largest first, so none is left for the end."""
    command = [sys.executable, __file__, "--serve", "--details" if details else "--plain"]
    rows: list[dict[str, Any]] = []
    waiting: queue.Queue[str] = queue.Queue()
    for path in paths:
        waiting.put(path)
    start = time.time()

    def work() -> None:
        worker = Worker(command)
        while True:
            try:
                path = waiting.get_nowait()
            except queue.Empty:
                worker.close()
                return
            rows.append(worker.ask(path))
            if len(rows) % 1000 == 0:
                print(f"{label}: {len(rows)}/{len(paths)} files, {time.time() - start:.0f} s", file=sys.stderr, flush=True)

    threads = [threading.Thread(target=work) for _ in range(WORKERS)]
    for thread in threads:
        thread.start()
    for thread in threads:
        thread.join()
    return sorted(rows, key=lambda r: r["path"])


def totals(rows: list[dict[str, Any]], expected: dict[str, int]) -> dict[str, Any]:
    """Add up. A file that crashed or ran out of time has all of its formula cells unsupported."""
    cells: Counter[str] = Counter()
    fully = shares = files = 0.0
    failed: Counter[str] = Counter()
    for row in rows:
        count = expected[row["path"]]
        counts = row.get("counts") or {"unsupported": count}
        if sum(counts.values()) != count:
            raise SystemExit("cell counts do not add up")
        cells.update(counts)
        failed[row.get("error") or ("could not run" if row.get("problem") else "")] += 1
        checkable = count - counts.get("volatile", 0)
        if checkable:
            files += 1
            shares += counts.get("match", 0) / checkable
            fully += counts.get("match", 0) == checkable
    failed.pop("", None)
    total = sum(cells.values())
    checked = cells["match"] + cells["mismatch"]
    usable = total - cells["volatile"]
    return {
        "files": len(rows), "formula_cells": total,
        **{s: cells[s] for s in ("match", "mismatch", "unsupported", "volatile")},
        "match_pct_of_all_checkable_cells": round(100 * cells["match"] / max(usable, 1), 2),
        "match_pct_of_supported_cells": round(100 * cells["match"] / max(checked, 1), 3),
        "average_file_pct": round(100 * shares / max(files, 1), 2),
        "files_fully_matched_pct": round(100 * fully / max(files, 1), 2),
        "failed_files": dict(failed),
    }  # fmt: skip


if __name__ == "__main__":
    if sys.argv[1:2] == ["--serve"]:
        serve(sys.argv[2:] == ["--details"])
