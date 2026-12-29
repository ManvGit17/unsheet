"""Functions that read better as plain Python than as a helper call.

Each writer returns None when the plain form would not be exact, and the helper is used instead.
"""

from __future__ import annotations

import math
from collections.abc import Callable

from .expressions import SPECIAL, Expressions, Scope, Special
from .functions import REGISTRY
from .layout import ADD, ATOM, COMPARE, LOGIC, B, Code, E, K, N, T
from .parser import Binary, Call, FormulaError, Missing, Node, Number, Range, Ref
from .patterns import DOWN


def special(*names: str) -> Callable[[Special], Special]:
    def register(function: Special) -> Special:
        for name in names:
            SPECIAL[name] = function
        return function

    return register


def _count(call: Call, least: int, most: int) -> None:
    if not least <= len(call.args) <= most:
        raise FormulaError(f"{call.name} has the wrong number of arguments")


@special("IF")
def write_if(w: Expressions, call: Call, scope: Scope) -> Code:
    _count(call, 1, 3)
    condition = call.args[0]
    yes = call.args[1] if len(call.args) > 1 else Missing()
    no = call.args[2] if len(call.args) > 2 else None
    # IF(ISERROR(x), fallback, x) is the old way to write IFERROR(x, fallback).
    if isinstance(condition, Call) and len(condition.args) == 1 and condition.args[0] == no and no is not None:
        helper = {"ISERROR": "if_error", "ISNA": "if_na"}.get(condition.name)
        if helper:
            return _fallback(w, helper, w.write(no, scope), w.write(yes, scope))
    test = w.write(condition, scope)
    first = w.write(yes, scope)
    second = w.write(no, scope) if no is not None else Code("False", B, exact=True)
    if isinstance(yes, Missing):
        first = Code("0", N, exact=True)
    if isinstance(no, Missing):
        second = Code("0", N, exact=True)
    return w.choose(test, first, second)


def _fallback(w: Expressions, helper: str, value: Code, fallback: Code) -> Code:
    if not value.kinds & E:
        return value
    if fallback.blank:
        fallback = Code("0", N)
    kinds = value.kinds & (~E if helper == "if_error" else ~0) | fallback.kinds
    # A value that could not be worked out still counts as an error later on.
    return Code(f"{w.helper(helper)}({value.text}, {fallback.text})", kinds | E)


@special("IFERROR", "IFNA")
def write_iferror(w: Expressions, call: Call, scope: Scope) -> Code:
    _count(call, 2, 2)
    helper = "if_error" if call.name == "IFERROR" else "if_na"
    return _fallback(w, helper, w.write(call.args[0], scope), w.write(call.args[1], scope))


@special("AND", "OR")
def write_and(w: Expressions, call: Call, scope: Scope) -> Code | None:
    if not call.args or any(isinstance(a, (Range, Ref)) or a in w.bound for a in call.args):
        return None
    if any(w.spreads(a) for a in call.args):
        return None
    codes = [w.write(a, scope) for a in call.args]
    if any(c.kinds != B for c in codes):
        return None
    word = " and " if call.name == "AND" else " or "
    return Code(word.join(c.at(COMPARE) for c in codes), B, LOGIC) if len(codes) > 1 else codes[0]


@special("NOT")
def write_not(w: Expressions, call: Call, scope: Scope) -> Code | None:
    _count(call, 1, 1)
    code = w.write(call.args[0], scope)
    return Code(f"not {code.at(COMPARE)}", B, LOGIC) if code.kinds == B else None


@special("TRUE")
def write_true(w: Expressions, call: Call, scope: Scope) -> Code:
    return Code("True", B, exact=True)


@special("FALSE")
def write_false(w: Expressions, call: Call, scope: Scope) -> Code:
    return Code("False", B, exact=True)


@special("NA")
def write_na(w: Expressions, call: Call, scope: Scope) -> Code:
    return w.error("#N/A")


@special("PI")
def write_pi(w: Expressions, call: Call, scope: Scope) -> Code:
    return Code(repr(math.pi), N, exact=True)


@special("SUM")
def write_sum(w: Expressions, call: Call, scope: Scope) -> Code | None:
    if not call.args or any(isinstance(a, Missing) for a in call.args):
        return None
    pieces = [piece for arg in call.args for piece in w.values(arg, scope)]
    if not pieces:
        return Code("0", N, exact=True)
    if any(code.kinds & ~(N | E) for code, _ in pieces):
        return None
    if any(is_list and code.text[:2] == "[*" for code, is_list in pieces):
        return None
    lists = [code for code, is_list in pieces if is_list]
    if any(code.rows for code in lists) or len(lists) > 3 or len(pieces) > 12:
        return None
    kinds = N | E * any(code.kinds & E for code, _ in pieces)
    if len(pieces) == 1:
        return Code(f"sum({_generator(lists[0].text)})", kinds) if lists else pieces[0][0]
    parts = [f"sum({_generator(c.text)})" if is_list else c.at(ADD) for c, is_list in pieces]
    return Code(" + ".join(parts), kinds, ADD)


def _generator(text: str) -> str:
    """sum([x for ...]) reads better as sum(x for ...)."""
    if not (text.startswith("[") and " for " in text and text.endswith("]")):
        return text
    depth = 0
    for i, ch in enumerate(text):
        depth += ch == "["
        depth -= ch == "]"
        if depth == 0 and i < len(text) - 1:
            return text
    return text[1:-1]


@special("MAX", "MIN")
def write_max(w: Expressions, call: Call, scope: Scope) -> Code | None:
    if not call.args or any(isinstance(a, Missing) for a in call.args):
        return None
    pieces = [piece for arg in call.args for piece in w.values(arg, scope)]
    if not pieces or any(code.kinds != N for code, _ in pieces):
        return None
    name = call.name.lower()
    if len(pieces) == 1:
        code, is_list = pieces[0]
        if not is_list or code.rows or code.text.startswith("[*"):
            return None if is_list else code
        return Code(f"{name}({code.text})", N)
    if any(is_list for _, is_list in pieces):
        return None
    return Code(f"{name}({', '.join(c.text for c, _ in pieces)})", N)


@special("ABS")
def write_abs(w: Expressions, call: Call, scope: Scope) -> Code | None:
    _count(call, 1, 1)
    code = w.write(call.args[0], scope)
    return None if code.kinds & (T | K) else Code(f"abs({code.text})", N | code.kinds & E)


@special("ISERROR", "ISNA", "ISERR")
def write_iserror(w: Expressions, call: Call, scope: Scope) -> Code | None:
    _count(call, 1, 1)
    code = w.write(call.args[0], scope)
    return None if code.kinds & E else Code("False", B, exact=True)


@special("CONCATENATE")
def write_concatenate(w: Expressions, call: Call, scope: Scope) -> Code:
    if not call.args:
        raise FormulaError("CONCATENATE has the wrong number of arguments")
    node: Node = call.args[0]
    for arg in call.args[1:]:
        node = Binary("&", node, arg)
    code = w.write(node, scope)
    return code if len(call.args) > 1 else Code(w.text(code), T | code.kinds & E, ADD)


@special("SUMPRODUCT")
def write_sumproduct(w: Expressions, call: Call, scope: Scope) -> Code:
    """SUMPRODUCT works cell by cell even outside an array formula."""
    code = _plain_sumproduct(w, call, scope)
    if code is not None:
        return code
    return _cell_by_cell(w, call, scope)


def _cell_by_cell(w: Expressions, call: Call, scope: Scope) -> Code:
    saved, w.arrays = w.arrays, True
    try:
        return w.helper_call(call, REGISTRY[call.name], scope)
    finally:
        w.arrays = saved


@special("AGGREGATE")
def write_aggregate(w: Expressions, call: Call, scope: Scope) -> Code | None:
    """Functions 14 to 19 work through their argument cell by cell, as in AGGREGATE(14, 6, A1:A9/B1:B9, 1)."""
    number = call.args[0] if call.args else None
    return _cell_by_cell(w, call, scope) if isinstance(number, Number) and 14 <= number.value < 20 else None


@special("COUNTBLANK")
def write_countblank(w: Expressions, call: Call, scope: Scope) -> Code | None:
    """A whole column also has the empty cells below the last used row."""
    _count(call, 1, 1)
    target = call.args[0]
    if not isinstance(target, Range):
        return None
    code = w.helper_call(call, REGISTRY["COUNTBLANK"], scope)
    beyond = scope.rect(target).size - scope.clipped(target).size
    return Code(f"{code.text} + {beyond}", code.kinds, ADD) if beyond else code


def _plain_sumproduct(w: Expressions, call: Call, scope: Scope) -> Code | None:
    if not call.args:
        raise FormulaError("SUMPRODUCT has the wrong number of arguments")
    if len(call.args) > 1:
        shapes = set()
        for arg in call.args:
            if not isinstance(arg, Range):
                return None
            shapes.add(scope.shape(arg))
        if len(shapes) > 1 or 1 not in next(iter(shapes)):
            return None
        codes = [scope.line(a) for a in call.args if isinstance(a, Range)]
        if any(c.kinds & ~(N | E) for c in codes):
            return None
    node: Node = call.args[0]
    for arg in call.args[1:]:
        node = Binary("*", node, arg)
    code, form = w.array(node, scope)
    if form == "table" or code.kinds & ~(N | E):
        return None
    return Code(f"sum({_generator(code.text)})", N | code.kinds & E)


@special("ROW", "COLUMN")
def write_row(w: Expressions, call: Call, scope: Scope) -> Code | None:
    """The row number is known when the code is written, except inside a copied formula."""
    _count(call, 0, 1)
    down = call.name == "ROW"
    target = call.args[0] if call.args else None
    if target is not None and not isinstance(target, (Ref, Range)):
        return None
    if w.arrays and isinstance(target, Range):
        rect = scope.clipped(target)
        first, last = (rect.r0, rect.r1) if down else (rect.c0, rect.c1)
        if down:
            return Code(f"[[n] for n in range({first}, {last + 1})]", N)
        return Code(f"[list(range({first}, {last + 1}))]", N)
    start = scope.rect(target) if target is not None else None
    at = (start.r0 if down else start.c0) if start else (scope.row if down else scope.col)
    moves = True
    if isinstance(target, Ref):
        moves = target.row.moves if down else target.col.moves
    elif isinstance(target, Range):
        moves = target.row0.moves if down else target.col0.moves
    shape = scope.block.shape
    if not moves or shape == "cell" or ((shape == DOWN) != down and shape != "grid"):
        return Code(str(at), N, exact=True)
    if shape == "grid":
        raise FormulaError("it uses its own position inside a grid")
    scope.indexed = True  # type: ignore[attr-defined]
    return Code(f"i + {at - scope.late}", N, ADD)


@special("ROWS", "COLUMNS")
def write_rows(w: Expressions, call: Call, scope: Scope) -> Code | None:
    _count(call, 1, 1)
    target = call.args[0]
    if isinstance(target, Ref):
        return Code("1", N, exact=True)
    if not isinstance(target, Range):
        return None
    rect = scope.rect(target)
    ends = (target.row0, target.row1) if call.name == "ROWS" else (target.col0, target.col1)
    if scope.block.shape != "cell" and ends[0].moves != ends[1].moves:
        raise FormulaError("it measures a range that grows")
    return Code(str(rect.height if call.name == "ROWS" else rect.width), N, exact=True)


@special("LEN", "LEFT", "ISNUMBER", "ISTEXT")
def write_text_part(w: Expressions, call: Call, scope: Scope) -> Code | None:
    """Plain Python when the argument is known to be text (or known to be a number)."""
    if not call.args or w.arrays:
        return None
    if call.name == "LEFT" and len(call.args) == 2:
        size = call.args[1]
        if not isinstance(size, Number) or size.value != int(size.value) or size.value < 1:
            return None
        end = int(size.value)
    elif len(call.args) != 1:
        return None
    else:
        end = 1
    code = w.write(call.args[0], scope)
    if call.name.startswith("IS"):
        if code.kinds not in (N, T):
            return None
        return Code(str((code.kinds == N) == (call.name == "ISNUMBER")), B, exact=True)
    if code.kinds != T:
        return None
    return Code(f"len({code.text})", N) if call.name == "LEN" else Code(f"{code.at(ATOM)}[:{end}]", T)


@special("N")
def write_n(w: Expressions, call: Call, scope: Scope) -> Code | None:
    _count(call, 1, 1)
    code = w.write(call.args[0], scope)
    return code if not code.kinds & ~(N | E) else None


