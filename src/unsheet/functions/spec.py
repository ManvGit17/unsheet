"""How an Excel function maps to a helper."""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True, slots=True)
class Spec:
    """One Excel function.

    params: one word per argument.
        value   one cell. In an array formula the helper is called once per cell.
        values  any cells, order and shape irrelevant (SUM, MAX). Ranges arrive as lists,
                possibly nested. Empty cells may be left out.
        line    a range as one flat list, in reading order, empty cells as None (SUMIF).
        table   a range as a list of rows, always (INDEX, MMULT).
    repeat: how many of the last params may repeat, as in SUMIFS.
    returns: letters for what can come back. N number, T text, B TRUE/FALSE, K empty,
        A an array (a list of rows).
    safe: True when it cannot give an error as long as every `value` argument is a number,
        TRUE/FALSE or empty.
    takes_text: `safe` holds for text arguments too.
    volatile: the result changes on its own (TODAY, RAND).
    """

    helper: str
    params: tuple[str, ...] = ()
    repeat: int = 0
    returns: str = "N"
    safe: bool = False
    volatile: bool = False
    takes_text: bool = False  # safe holds for text arguments too
    least: int | None = None  # fewest arguments allowed; defaults to len(params) - repeat


def spec(helper: str, params: str = "", **options: object) -> Spec:
    """Shorthand: spec("add_months", "value value")."""
    return Spec(helper, tuple(params.split()), **options)  # type: ignore[arg-type]
