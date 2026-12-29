"""Run a generated model and hand back its results as plain data.

Used in two ways: as a script in a separate process with a time limit, and as a function in the
browser, which is already a sandbox. It imports nothing from unsheet.
"""

from __future__ import annotations

import importlib.util
import json
import math
import sys
import traceback
from pathlib import Path
from types import ModuleType
from typing import Any

HELPERS = "excel_functions"
VOLATILE = ("today", "now", "random_number", "random_between", "random_array")


def encode(value: Any) -> Any:
    """JSON form of one result: a value, {"e": error code} or {"u": reason it is unavailable}."""
    kind = type(value).__name__
    if kind == "NotAvailable":
        return {"u": value.reason}
    if kind == "ExcelError":
        return {"e": value.code}
    if isinstance(value, float) and not math.isfinite(value):
        return {"e": "#NUM!"}
    if value is None or isinstance(value, (bool, int, float, str)):
        return value
    return {"u": f"unexpected {kind}"}


def silence_volatile(helpers: Any) -> None:
    """Make TODAY, NOW and RAND give a marker that spreads to every cell that depends on them."""
    if hasattr(helpers, "NotAvailable"):
        marker = helpers.NotAvailable("volatile")
        for name in VOLATILE:
            if hasattr(helpers, name):
                setattr(helpers, name, lambda *_, **__: marker)


def collect(results: Any, places: list[dict[str, Any]]) -> list[list[Any]]:
    """The values of every place, each flattened in reading order."""
    found = []
    for place in places:
        value = results
        for part in place["path"].split("."):
            value = getattr(value, part)
        if place["item"] >= 0:
            values = [value[place["item"]]]
        elif place["shape"] == "cell":
            values = [value]
        elif place["shape"] == "grid":
            values = [v for row in value for v in row]
        else:
            values = value[place["lead"] : place["lead"] + place["size"]]
        found.append([encode(v) for v in values])
    return found


def change_inputs(inputs: Any, changes: dict[str, Any]) -> None:
    """Set inputs by path, for example {"loan.rate": 0.05}. Lists are replaced whole."""
    for path, value in changes.items():
        *parents, last = path.split(".")
        target = inputs
        for part in parents:
            target = getattr(target, part)
        setattr(target, last, value)


def run(model: Any, helpers: Any, job: dict[str, Any], file_name: str) -> dict[str, Any]:
    try:
        runs = []
        for changes in job.get("changes") or [{}]:
            inputs = model.Inputs()
            change_inputs(inputs, changes)
            runs.append(collect(model.calculate(inputs), job["places"]))
        return {"values": runs[0], "runs": runs}
    except Exception as problem:
        lines = [f.lineno for f in traceback.extract_tb(problem.__traceback__) if f.filename.endswith(file_name)]
        return {"crash": lines[-1] if lines else 0, "message": f"{type(problem).__name__}: {problem}"[:300]}


def run_sources(source: str, helper_source: str, lists: str, job: dict[str, Any]) -> dict[str, Any]:
    """Run from source text in this process. Only for the browser."""
    helpers = ModuleType(HELPERS)
    exec(compile(helper_source, f"{HELPERS}.py", "exec"), helpers.__dict__)
    silence_volatile(helpers)
    model = ModuleType("generated_model")
    sys.modules[HELPERS], sys.modules["generated_model"] = helpers, model
    folder = Path("/tmp/unsheet_run")
    folder.mkdir(parents=True, exist_ok=True)
    (folder / "inputs.json").write_text(lists, encoding="utf-8")
    model.__file__ = str(folder / "model.py")
    try:
        exec(compile(source, "model.py", "exec"), model.__dict__)
    except Exception as problem:
        return {"crash": 0, "message": f"{type(problem).__name__}: {problem}"[:300]}
    return run(model, helpers, job, "model.py")


def load(folder: Path, name: str) -> Any:
    """Import one file by its path, so that no other file in the folder can take the place of a library."""
    spec = importlib.util.spec_from_file_location(name, folder / f"{name}.py")
    assert spec and spec.loader
    module = sys.modules[name] = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def main() -> None:
    folder, job_file, out_file = (Path(p) for p in sys.argv[1:4])
    sys.setrecursionlimit(5000)
    job = json.loads(job_file.read_text(encoding="utf-8"))
    try:
        helpers: Any = None
        if (folder / f"{HELPERS}.py").exists():
            helpers = load(folder, HELPERS)
            silence_volatile(helpers)
        model = load(folder, "model")
        answer = run(model, helpers, job, "model.py")
    except Exception as problem:
        answer = {"crash": 0, "message": f"{type(problem).__name__}: {problem}"[:300]}
    out_file.write_text(json.dumps(answer), encoding="utf-8")


if __name__ == "__main__":
    main()
