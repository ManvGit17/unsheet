"""Entry point for the web page: workbook bytes in, output files and a summary out."""

from __future__ import annotations

import json

from .cli import summary
from .project import project_files
from .reader import WorkbookError, read_workbook
from .verify import convert

BROWSER_LIMIT = 200 * 2**20


def convert_bytes(data: bytes, name: str) -> str:
    """JSON: {"error": text} or {"summary": [...], "counts": {...}, "files": {name: text}}."""
    try:
        book = read_workbook(bytes(data), limit=BROWSER_LIMIT)
    except WorkbookError as problem:
        return json.dumps({"error": str(problem)})
    book.path = name
    done = convert(book)
    return json.dumps({
        "summary": summary(done), "counts": done.check.counts, "problem": done.check.problem,
        "lines_of_logic": done.model.logic_lines, "files": project_files(done),
    })  # fmt: skip
