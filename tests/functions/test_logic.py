"""Logical and information functions, against Microsoft's documentation."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from unsheet.functions import logic
from unsheet.functions.core import CALC, DIV0, NA, NAME, NULL, NUM, REF, VALUE, NotAvailable
from unsheet.reader import read_workbook
from unsheet.verify import convert

from ..workbooks import build, disagreements

MISSING = NotAvailable("volatile")


@pytest.mark.parametrize(
    ("helper", "arguments", "expected"),
    [
        ("odd_count_true", (True, False), True), ("odd_count_true", (True, True), False),
        ("odd_count_true", ([1, 0, "x", None], True), False), ("odd_count_true", ("x",), VALUE),
        ("odd_count_true", ([NA], True), NA),
        ("first_true", (False, 1, 5, "five"), "five"), ("first_true", (False, 1, None, 2), NA),
        ("first_true", (True, 1, DIV0, 2), 1), ("first_true", (DIV0, 1, True, 2), DIV0),
        ("first_true", ("x", 1), VALUE),
        ("match_case", (2, 1, "Sunday", 2, "Monday", 3, "Tuesday", "No match"), "Monday"),
        ("match_case", (99, 1, "Sunday", 2, "Monday"), NA),
        ("match_case", (99, 1, "Sunday", "No match"), "No match"), ("match_case", ("A", "a", 1), 1),
        ("match_case", ("1", 1, "number", "other"), "other"), ("match_case", (NUM, 1, 2, 3), NUM),
        ("is_number", (4,), True), ("is_number", ("4",), False), ("is_number", (True,), False),
        ("is_number", (NA,), False), ("is_number", (None,), False),
        ("is_text", ("",), True), ("is_text", (None,), False), ("is_text", (NA,), False),
        ("is_not_text", (None,), True), ("is_not_text", ("a",), False), ("is_not_text", (NA,), True),
        ("is_logical", (True,), True), ("is_logical", ("TRUE",), False), ("is_logical", (1,), False),
        ("is_blank", (None,), True), ("is_blank", ("",), False), ("is_blank", (0,), False),
        ("is_error_except_na", (REF,), True), ("is_error_except_na", (NA,), False),
        ("is_error_except_na", (1,), False),
        ("is_even", (-1,), False), ("is_even", (2.5,), True), ("is_even", (0,), True), ("is_even", (None,), True),
        ("is_even", ("x",), VALUE), ("is_even", (True,), VALUE), ("is_even", ("4",), True),
        ("is_odd", (-1,), True), ("is_odd", (2.5,), False), ("is_odd", (5,), True), ("is_odd", (NA,), NA),
        ("number_or_zero", (7,), 7), ("number_or_zero", ("7",), 0), ("number_or_zero", (True,), 1),
        ("number_or_zero", (None,), 0), ("number_or_zero", (NA,), NA),
        ("error_number", (NULL,), 1), ("error_number", (DIV0,), 2), ("error_number", (VALUE,), 3),
        ("error_number", (REF,), 4), ("error_number", (NAME,), 5), ("error_number", (NUM,), 6),
        ("error_number", (NA,), 7), ("error_number", (CALC,), 14), ("error_number", (1,), NA),
        ("type_number", ("Smith",), 2), ("type_number", (VALUE,), 16), ("type_number", ([[1, 2]],), 64),
        ("type_number", (True,), 4), ("type_number", (None,), 1),
        ("if_error", (DIV0, 0), 0), ("if_na", (DIV0, 0), DIV0), ("negate", ("x",), VALUE),
    ],
)  # fmt: skip
def test_documented(helper: str, arguments: tuple[Any, ...], expected: Any) -> None:
    result = getattr(logic, helper)(*arguments)
    assert result == expected and type(result) is type(expected)


@pytest.mark.parametrize(
    "helper",
    ["is_number", "is_text", "is_not_text", "is_logical", "is_blank", "is_error_except_na", "is_error", "is_na",
     "is_even", "is_odd", "number_or_zero", "error_number", "type_number", "odd_count_true"],
)  # fmt: skip
def test_unavailable_values_are_never_hidden(helper: str) -> None:
    assert getattr(logic, helper)(MISSING) is MISSING


def test_workbook(tmp_path: Path) -> None:
    cells: dict[str, Any] = {"A1": 5, "A2": 12, "A3": "word", "A4": True, "A5": "=1/0", "A6": 3}
    formulas = [
        "ISNUMBER(A1)", "ISNUMBER(A3)", "ISTEXT(A3)", "ISNONTEXT(A9)", "ISLOGICAL(A4)", "ISBLANK(A9)", "ISERR(A5)",
        "ISEVEN(A1)", "ISODD(A2)", "N(A4)", "N(A3)", "TYPE(A5)", "ERROR.TYPE(A5)", "XOR(A1>4,A2>10)",
        'IFS(A1>6,"high",A1>3,"middle",TRUE,"low")', 'IFS(A1>1000,"high")', "ISNUMBER(A5)",
        'SWITCH(A6,1,"one",3,"three","many")', 'IF(ISNUMBER(A1),A1*2,"none")',
    ]  # fmt: skip
    cells |= {f"C{r}": f"={f}" for r, f in enumerate(formulas, 1)}
    done = convert(read_workbook(build(tmp_path / "book.xlsx", {"S": cells})))
    assert done.check.counts["match"] == len(formulas) + 1, done.check.cells
    assert disagreements(done, {"S": cells}, choose=lambda rng, _: rng.randint(1, 12)) == []
