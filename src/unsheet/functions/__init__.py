"""Excel functions as plain Python helpers.

`REGISTRY` maps an Excel name to its Spec. `helper_source` returns the source of exactly the
helpers a workbook needs, so generated code never imports unsheet.
"""

from __future__ import annotations

import ast
import importlib
from functools import cache
from importlib import resources

from .spec import Spec

MODULES = ("core", "logic", "math", "stats", "lookup", "text", "dates", "finance", "conditional")


@cache
def _registry() -> dict[str, Spec]:
    found: dict[str, Spec] = {}
    for module in MODULES:
        try:
            loaded = importlib.import_module(f"{__name__}.{module}")
        except ModuleNotFoundError:
            continue
        for name, entry in loaded.EXCEL.items():
            if name in found:
                raise RuntimeError(f"{name} is registered twice")
            found[name] = entry
    return found


REGISTRY = _registry()


@cache
def _definitions() -> tuple[dict[str, tuple[int, str, frozenset[str]]], dict[str, str]]:
    """Top-level name -> (position, source, names it uses), and import name -> import line."""
    found: dict[str, tuple[int, str, frozenset[str]]] = {}
    imports: dict[str, str] = {}
    position = 0
    for module in MODULES:
        file = resources.files(__name__).joinpath(f"{module}.py")
        if not file.is_file():
            continue
        source = file.read_text(encoding="utf-8").replace("\r\n", "\n")
        lines = source.split("\n")
        for node in ast.parse(source).body:
            position += 1
            if isinstance(node, ast.Import):
                for alias in node.names:
                    line = f"import {alias.name}" + (f" as {alias.asname}" if alias.asname else "")
                    imports[alias.asname or alias.name] = line
                continue
            if isinstance(node, ast.ImportFrom):
                if node.level == 0 and node.module != "__future__":
                    for alias in node.names:
                        imports[alias.asname or alias.name] = f"from {node.module} import {alias.name}"
                continue
            if isinstance(node, (ast.FunctionDef, ast.ClassDef)):
                names = [node.name]
                first = min([node.lineno, *[d.lineno for d in node.decorator_list]])
            elif isinstance(node, ast.Assign):
                names = [t.id for t in node.targets if isinstance(t, ast.Name)]
                first = node.lineno
            elif isinstance(node, ast.AnnAssign) and isinstance(node.target, ast.Name):
                names, first = [node.target.id], node.lineno
            else:
                continue
            if names == ["EXCEL"]:
                continue
            text = "\n".join(lines[first - 1 : node.end_lineno])
            used = frozenset(n.id for n in ast.walk(node) if isinstance(n, ast.Name)) - set(names)
            for name in names:
                if name in found:
                    raise RuntimeError(f"two helpers are called {name}")
                found[name] = (position, text, used)
    return found, imports


def helper_names() -> frozenset[str]:
    """Every name a helper file defines or imports, which generated code must not reuse."""
    found, imports = _definitions()
    return frozenset(found) | frozenset(imports)


def helper_source(wanted: set[str]) -> str:
    """The source of the wanted helpers and everything they need, as one stand-alone module."""
    found, imports = _definitions()
    needed: set[str] = set()
    queue = sorted(wanted)
    while queue:
        name = queue.pop()
        if name in needed or name not in found:
            continue
        needed.add(name)
        queue.extend(found[name][2])
    used = set().union(*(found[n][2] for n in needed)) if needed else set()
    lines = sorted({imports[n] for n in used if n in imports}, key=lambda s: (s.startswith("from"), s))
    pieces: dict[int, str] = {found[n][0]: found[n][1] for n in needed}
    head = '"""Excel\'s rules, in plain Python. Written by unsheet; only what this workbook needs."""\n'
    body = "\n\n\n".join(pieces[p] for p in sorted(pieces))
    return f"{head}\nfrom __future__ import annotations\n\n" + "\n".join(lines) + f"\n\n\n{body}\n"
