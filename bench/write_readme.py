"""Fill in the numbers in README.md from bench/results/*.json. Usage: python bench/write_readme.py"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

import unsheet.writer  # noqa: F401  (registers the plain-Python functions)
from unsheet.expressions import SPECIAL
from unsheet.functions import REGISTRY

ROOT = Path(__file__).resolve().parent.parent
RESULTS = ROOT / "bench" / "results"


def load(name: str) -> dict[str, Any] | None:
    path = RESULTS / f"{name}.json"
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else None


def table(columns: list[tuple[str, dict[str, Any]]]) -> list[str]:
    rows = [
        ("Workbooks", lambda r: f"{r['files']:,}"),
        ("Formula cells", lambda r: f"{r['formula_cells']:,}"),
        ("match", lambda r: f"{r['match']:,}"),
        ("mismatch", lambda r: f"{r['mismatch']:,}"),
        ("unsupported", lambda r: f"{r['unsupported']:,}"),
        ("volatile", lambda r: f"{r['volatile']:,}"),
        ("**Matched, of all cells that can be checked**", lambda r: f"**{r['match_pct_of_all_checkable_cells']}%**"),
        ("Matched, of supported cells only", lambda r: f"{r['match_pct_of_supported_cells']}%"),
        ("Average over workbooks", lambda r: f"{r['average_file_pct']}%"),
        ("Workbooks where every such cell matches", lambda r: f"{r['files_fully_matched_pct']}%"),
    ]
    lines = ["| | " + " | ".join(name for name, _ in columns) + " |", "|---|" + "---:|" * len(columns)]
    return lines + [f"| {label} | " + " | ".join(show(r) for _, r in columns) + " |" for label, show in rows]


def results() -> str:
    lines = ["Real business workbooks from the public Enron collection, split by owner before any was opened."]
    holdout = load("holdout")
    if holdout:
        lines += ["These workbooks were kept aside during development and scored once.", "", *table([("unsheet", holdout)])]
        rivals = [(n, r) for n in ("unsheet", "pycel", "formulas") if (r := load(f"holdout_subset_{n}"))]
        if rivals:
            lines += ["", "The same comparison on a random part of them, with the same cells, rules and time limit:", "", *table(rivals), "",
                      "A few large workbooks hold most of the cells, so look at the average over workbooks too. When pycel and formulas give an "
                      "answer it is almost always right, slightly more often than unsheet; they leave many more cells without an answer. "
                      "`python bench/check_rivals.py` checks that both really calculate."]  # fmt: skip
        shown = [holdout, *(r for _, r in rivals)]
        if dev := load("dev_all"):
            lines += ["", f"On the {dev['files']:,} development workbooks, which were used to find and fix mistakes, "
                      f"{dev['match_pct_of_all_checkable_cells']}% of the cells that can be checked match "
                      f"(`{dev['command']}` on {dev['date']})."]  # fmt: skip
    else:
        everything = load("dev_all")
        found = everything or load("dev_sample")
        assert found
        kind = "all development workbooks" if everything else "a fixed sample of development workbooks"
        lines += [f"**These are {kind}, which were used to find and fix mistakes, so expect lower numbers on new files.**",
                  "The part kept aside has not been scored yet, and neither have the other tools.", "",
                  *table([("Development", found)])]  # fmt: skip
        shown = [found]
    commands = "; ".join(dict.fromkeys(f"`{r['command']}` on {r['date']}" for r in shown))
    lines += ["", f"Made with {commands}, {shown[0]['file_limit_seconds']} seconds per workbook at most.",
              "Some mismatches are saved values that Excel itself had not brought up to date. They are counted against unsheet."]  # fmt: skip
    return "\n".join(lines)


def main() -> None:
    path = ROOT / "README.md"
    text = path.read_text(encoding="utf-8")
    if "<!-- /results -->" not in text:
        text = text.replace("<!-- results -->", "<!-- results -->\n<!-- /results -->")
    text = re.sub(r"(<!-- results -->\n).*?(<!-- /results -->)", lambda m: f"{m[1]}{results()}\n{m[2]}", text, flags=re.DOTALL)
    count = len({n for n in {*REGISTRY, *SPECIAL} if not n.startswith("UNSHEET.")})
    text = re.sub(r"(<!-- functions -->).*?(<!-- /functions -->)", rf"\g<1>{count} functions\2", text)
    path.write_text(text, encoding="utf-8", newline="\n")
    print(results())


if __name__ == "__main__":
    main()
