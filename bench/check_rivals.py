"""Check that the rivals really calculate, instead of giving back the answers saved in the file.

Usage: python bench/check_rivals.py

It makes a workbook with wrong saved answers. A tool that calculates gives the right ones.
"""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from pathlib import Path

from compare import PYTHON

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from tests.workbooks import build  # noqa: E402

RIGHT = {"B1": 2, "B2": 4, "B3": 6, "C1": 12, "C2": 6, "D1": 24}
CELLS = {"A1": 1, "A2": 2, "A3": 3, "B1": "=A1*2", "B2": "=A2*2", "B3": "=A3*2"}
CELLS |= {"C1": "=SUM(B1:B3)", "C2": '=IF(B2>3,B3,"")', "D1": "=C1*2"}


def main() -> None:
    failed = False
    with tempfile.TemporaryDirectory() as folder:
        for name, shift in (("right", 0), ("wrong", 100)):
            path = build(Path(folder, f"{name}.xlsx"), {"S": CELLS}, answers={f"S!{k}": v + shift for k, v in RIGHT.items()})
            for tool in ("pycel", "formulas"):
                job = json.dumps({"tool": tool, "path": str(path), "volatile": [], "limit": 60})
                command = [str(PYTHON), str(Path(__file__).with_name("rivals.py"))]
                done = subprocess.run(command, input=job + "\n", capture_output=True, text=True, timeout=120, check=True)
                counts = json.loads(done.stdout)["counts"]
                good = counts["match" if name == "right" else "mismatch"] == len(RIGHT)
                failed |= not good
                print(f"{tool:9} {name} saved answers: {counts} {'ok' if good else 'IT DOES NOT CALCULATE'}")
    raise SystemExit(failed)


if __name__ == "__main__":
    main()
