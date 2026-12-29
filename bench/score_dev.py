"""Score development workbooks.

Usage: python bench/score_dev.py            the fixed 300-file sample
       python bench/score_dev.py --all      every development file with formulas
Writes details to D:/unsheet-data/results (never into the project) and prints totals only.
"""

from __future__ import annotations

import hashlib
import json
import os
import sys
import time
from collections import Counter
from pathlib import Path

from score import run_all, save_totals, totals

DATA = Path(os.environ.get("UNSHEET_DATA", "D:/unsheet-data"))


def main() -> None:
    listing = json.loads((DATA / "split" / "dev_with_formulas.json").read_text(encoding="utf-8"))
    everything = "--all" in sys.argv
    if not everything:
        listing = sorted(listing, key=lambda r: hashlib.sha256(Path(r[0]).name.encode()).hexdigest())[:300]
    expected = {path: count for path, count in sorted(listing, key=lambda r: -r[1])}
    start = time.time()
    log = DATA / "results" / "dev_all.log.jsonl" if everything else None
    rows = run_all(list(expected), details=True, label="dev", log=log)
    result = totals(rows, expected)
    out = DATA / "results"
    out.mkdir(exist_ok=True)
    name = "dev_all" if everything else "dev_sample"
    (out / f"{name}.json").write_text(json.dumps(rows), encoding="utf-8")
    print(json.dumps(result, indent=1))
    save_totals(name, result, "python bench/score_dev.py" + (" --all" if everything else ""))
    reasons: Counter[str] = Counter()
    files: Counter[str] = Counter()
    for row in rows:
        reasons.update(row.get("unsupported", {}))
        files.update(list(row.get("unsupported", {})))
        if row.get("mismatches"):
            files["MISMATCH"] += 1
            reasons["MISMATCH"] += row["counts"]["mismatch"]
        if row.get("problem"):
            reasons["RUN: " + row["problem"][:70]] += 1
        if row.get("trace"):
            reasons["CRASH: " + row["trace"][-1][:90]] += 1
    print("\n  cells  files  why not matched")
    for reason, count in reasons.most_common(45):
        print(f"{count:7} {files[reason]:6}  {reason[:110]}")
    print(f"\n{time.time() - start:.0f} s")


if __name__ == "__main__":
    main()
