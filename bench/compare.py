"""Score rivals on workbooks unsheet has already been scored on. Same cells, rules and time limit."""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any

from score import run_jobs

DATA = Path(os.environ.get("UNSHEET_DATA", "D:/unsheet-data"))
PYTHON = DATA / "rivals" / "venv" / "Scripts" / "python.exe"


def run_rival(tool: str, ours: list[dict[str, Any]], limit: float, log: Path | None = None) -> list[dict[str, Any]]:
    """`ours` are unsheet's rows for the same files; their volatile cells are skipped for all tools."""
    ordered = sorted(ours, key=lambda r: -sum(r.get("counts", {}).values()))
    jobs = {
        r["path"]: {"tool": tool, "path": r["path"], "volatile": r.get("volatile_cells", []), "limit": limit}
        for r in ordered
    }
    command = [str(PYTHON), str(Path(__file__).with_name("rivals.py"))]
    return run_jobs(jobs, command, limit + 10, tool, log)
