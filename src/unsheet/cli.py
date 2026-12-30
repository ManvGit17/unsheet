"""The command line: unsheet FILE [-o DIR] [--json] [--check]"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .naming import snake
from .project import is_ours, keep_edited, project_files, write_project
from .reader import WorkbookError, read_workbook
from .verify import (
    MATCH,
    MISMATCH,
    UNSUPPORTED,
    VOLATILE,
    Conversion,
    convert,
    job_for,
    judge,
    run_folder,
)  # fmt: skip


def plural(count: int, word: str) -> str:
    return f"{count:,} {word}" + ("" if count == 1 else "s")


def summary(done: Conversion) -> list[str]:
    counts = done.check.counts
    total, checked = sum(counts.values()), counts[MATCH] + counts[MISMATCH]
    lines = [
        f"{plural(len(done.book.sheets), 'sheet')}, {plural(total, 'formula')}, "
        f"collapsed into {plural(done.model.logic_lines, 'line')} of logic",
        f"{counts[MATCH]:,} of {plural(checked, 'supported formula cell')} match Excel",
    ]
    if done.check.problem:
        lines.append(f"the code could not be run: {done.check.problem}")
    for status in (VOLATILE, UNSUPPORTED):
        reasons = done.check.reasons(status)
        for reason, count in reasons[:5]:
            lines.append(f"{count:,} skipped: {reason}")
        if len(reasons) > 5:
            lines.append(f"{sum(n for _, n in reasons[5:]):,} skipped for other reasons, see REPORT.md")
    if counts[MISMATCH]:
        lines.append(f"{plural(counts[MISMATCH], 'cell')} DO NOT match, see REPORT.md")
    return lines


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="unsheet", description="Turn an Excel workbook into readable Python and check every cell."
    )
    parser.add_argument("file", type=Path, help="an .xlsx or .xlsm workbook")
    parser.add_argument("-o", "--output", type=Path, help="folder to write (default: named after the workbook)")
    parser.add_argument("--json", action="store_true", help="print the result as JSON")
    parser.add_argument("--check", action="store_true", help="only check, write nothing")
    parser.add_argument("--version", action="version", version=f"unsheet {__version__}")
    options = parser.parse_args(argv)
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    file: Path = options.file
    folder: Path = options.output or Path(snake(file.stem) or "workbook")
    if not options.check and not is_ours(folder):
        print(f"unsheet: {folder} already has files in it; choose another folder with -o", file=sys.stderr)
        return 2
    try:
        done = convert(read_workbook(file))
    except WorkbookError as problem:
        print(f"unsheet: {file.name}: {problem}", file=sys.stderr)
        return 2
    written: list[str] = []
    if not options.check:
        files = project_files(done)
        if kept := keep_edited(folder):
            print(f"unsheet: model.py was edited since the last run; your version is now {kept.name}", file=sys.stderr)
        write_project(files, folder)
        # The files on disk are what the user keeps, so they are what gets the last check.
        done.check = judge(done.book, done.model, run_folder(folder, job_for(done.model.places)))
        written = sorted(files)
    counts = done.check.counts
    if options.json:
        print(json.dumps({
            "file": str(file), "sheets": len(done.book.sheets), "formulas": sum(counts.values()),
            "lines_of_logic": done.model.logic_lines, "counts": counts, "problem": done.check.problem or None,
            "unsupported": dict(done.check.reasons(UNSUPPORTED)),
            "mismatches": [c.address for c in done.check.cells if c.status == MISMATCH],
            "folder": None if options.check else str(folder), "files": written,
        }, ensure_ascii=False, indent=2))  # fmt: skip
    else:
        print()
        for line in summary(done):
            print(f"  {line}")
        if written:
            print(f"\n  wrote {folder}/   {'  '.join(written)}")
        print()
    return 1 if counts[MISMATCH] or done.check.problem else 0


if __name__ == "__main__":
    sys.exit(main())
