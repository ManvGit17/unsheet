"""Arithmetic helpers against the examples in Microsoft's documentation, plus the edge cases."""

from __future__ import annotations

import inspect
import math
import random
from pathlib import Path
from typing import Any

import pytest

from unsheet.functions import helper_names
from unsheet.functions import math as m
from unsheet.functions import stats as s
from unsheet.functions.core import (
    CALC,
    DIV0,
    NA,
    NUM,
    VALUE,
    ExcelError,
    NotAvailable,
    power,
)  # fmt: skip
from unsheet.reader import read_workbook
from unsheet.verify import convert

from ..workbooks import build, disagreements


def close(got: Any, want: Any, tolerance: float = 1e-12) -> bool:
    if isinstance(want, list):
        return isinstance(got, list) and len(got) == len(want) and all(close(a, b, tolerance) for a, b in zip(got, want))
    if isinstance(want, ExcelError) or isinstance(got, ExcelError):
        return got is want
    return bool(math.isclose(got, want, rel_tol=tolerance, abs_tol=1e-12))


CASES: list[tuple[Any, tuple[Any, ...], Any]] = [
    # adding and multiplying
    (m.sum_numbers, ([1, "x", True, None], "3", True), 5),
    (m.sum_squares, (3, 4), 25),
    (m.sum_squares, ([3, "4", None],), 9),
    (m.multiply_numbers, ([5, 15, 30], 2), 4500),
    (m.multiply_numbers, ([None, "a"],), 0),
    (m.multiply_numbers, ([1e200, 1e200],), NUM),
    (m.multiply_numbers, ([2, DIV0],), DIV0),
    (m.sum_of_products, ([[3, 4], [8, 6], [1, 9]], [[2, 7], [6, 7], [5, 3]]), 156),
    (m.sum_of_products, ([[1], ["a"], [True], [None]], [[5], [5], [5], [5]]), 5),
    (m.sum_of_products, ([[1], [2]], [[1, 2]]), VALUE),
    (m.sum_of_products, ([[1], [NA]], [[1], [2]]), NA),
    # rounding
    (m.round_away_from_zero, (3.2, 0), 4),
    (m.round_away_from_zero, (76.9, 0), 77),
    (m.round_away_from_zero, (3.14159, 3), 3.142),
    (m.round_away_from_zero, (-3.14159, 1), -3.2),
    (m.round_away_from_zero, (31415.92654, -2), 31500),
    (m.round_away_from_zero, (1.1, 2), 1.1),
    (m.round_away_from_zero, ("x", 2), VALUE),
    (m.round_toward_zero, (3.2, 0), 3),
    (m.round_toward_zero, (3.14159, 3), 3.141),
    (m.round_toward_zero, (-3.14159, 1), -3.1),
    (m.round_toward_zero, (31415.92654, -2), 31400),
    (m.round_toward_zero, (1.15, 2), 1.15),
    (m.round_toward_zero, (-8.9,), -8),
    (m.round_toward_zero, (None,), 0),
    (m.whole_number_below, (8.9,), 8),
    (m.whole_number_below, (-8.9,), -9),
    (m.whole_number_below, ("19.5",), 19),
    (m.whole_number_below, (True,), 1),
    (m.modulo, (3, 2), 1),
    (m.modulo, (-3, 2), 1),
    (m.modulo, (3, -2), -1),
    (m.modulo, (-3, -2), -1),
    (m.modulo, (3, 0), DIV0),
    (m.modulo, (1e15, 1e-3), NUM),
    (m.whole_quotient, (5, 2), 2),
    (m.whole_quotient, (-10, 3), -3),
    (m.whole_quotient, (1, None), DIV0),
    (m.round_up_to_multiple, (2.5, 1), 3),
    (m.round_up_to_multiple, (-2.5, -2), -4),
    (m.round_up_to_multiple, (-2.5, 2), -2),
    (m.round_up_to_multiple, (1.5, 0.1), 1.5),
    (m.round_up_to_multiple, (0.234, 0.01), 0.24),
    (m.round_up_to_multiple, (2.5, -2), NUM),
    (m.round_up_to_multiple, (2.5, 0), 0),
    (m.round_down_to_multiple, (3.7, 2), 2),
    (m.round_down_to_multiple, (-2.5, -2), -2),
    (m.round_down_to_multiple, (2.5, -2), NUM),
    (m.round_down_to_multiple, (1.58, 0.1), 1.5),
    (m.round_down_to_multiple, (0.234, 0.01), 0.23),
    (m.round_down_to_multiple, (1, 0), DIV0),
    (m.ceiling_multiple, (24.3, 5), 25),
    (m.ceiling_multiple, (6.7,), 7),
    (m.ceiling_multiple, (-8.1, 2), -8),
    (m.ceiling_multiple, (-5.5, 2, -1), -6),
    (m.ceiling_multiple, (-5.5, None, 1), -6),
    (m.floor_multiple, (24.3, 5), 20),
    (m.floor_multiple, (-8.1, 2), -10),
    (m.floor_multiple, (-5.5, 2, -1), -4),
    (m.round_to_multiple, (10, 3), 9),
    (m.round_to_multiple, (-10, -3), -9),
    (m.round_to_multiple, (1.3, 0.2), 1.4),
    (m.round_to_multiple, (5, -2), NUM),
    (m.next_even, (1.5,), 2),
    (m.next_even, (3,), 4),
    (m.next_even, (2,), 2),
    (m.next_even, (-1,), -2),
    (m.next_odd, (1.5,), 3),
    (m.next_odd, (3,), 3),
    (m.next_odd, (2,), 3),
    (m.next_odd, (-1,), -1),
    (m.next_odd, (-2,), -3),
    (m.next_odd, (0,), 1),
    (m.sign_of, (10,), 1),
    (m.sign_of, (4 - 4,), 0),
    (m.sign_of, (-0.00001,), -1),
    # powers and logarithms
    (power, (5, 2), 25),
    (power, (98.6, 3.2), 2401077.2220695773),
    (power, (4, 5 / 4), 5.656854249492381),
    (power, (0, 0), NUM),
    (power, (-8, 0.5), NUM),
    (m.square_root, (16,), 4),
    (m.square_root, (-16,), NUM),
    (m.square_root, (NA,), NA),
    (m.square_root_of_pi_times, (2,), 2.5066282746310002),
    (m.exponential, (1,), math.e),
    (m.exponential, (710,), NUM),
    (m.natural_log, (86,), 4.454347296253507),
    (m.natural_log, (0,), NUM),
    (m.log_base_10, (1e5,), 5),
    (m.logarithm, (10,), 1),
    (m.logarithm, (8, 2), 3),
    (m.logarithm, (125, 5), 3),
    (m.logarithm, (86, 2.7182818), 4.454347342888286),
    (m.logarithm, (5, 1), DIV0),
    (m.logarithm, (5, 0), NUM),
    # trigonometry
    (m.sine, (math.pi / 2,), 1),
    (m.sine, (2**27,), NUM),
    (m.cosine, (1.047,), 0.5001710745970701),
    (m.tangent, (0.785,), 0.9992039901050427),
    (m.arcsine, (-0.5,), -math.pi / 6),
    (m.arcsine, (2,), NUM),
    (m.arccosine, (-0.5,), 2 * math.pi / 3),
    (m.arctangent, (1,), math.pi / 4),
    (m.angle_to_point, (1, 1), math.pi / 4),
    (m.angle_to_point, (-1, -1), -3 * math.pi / 4),
    (m.angle_to_point, (0, 0), DIV0),
    (m.hyperbolic_sine, (1,), 1.1752011936438014),
    (m.hyperbolic_cosine, (4,), 27.308232836016487),
    (m.hyperbolic_cosine, (800,), NUM),
    (m.hyperbolic_tangent, (0.5,), 0.46211715726000973),
    (m.inverse_hyperbolic_sine, (-2.5,), -1.6472311463710958),
    (m.inverse_hyperbolic_cosine, (10,), 2.993222846126381),
    (m.inverse_hyperbolic_cosine, (0,), NUM),
    (m.inverse_hyperbolic_tangent, (1,), NUM),
    (m.to_radians, (270,), 1.5 * math.pi),
    (m.to_degrees, (math.pi,), 180),
    # counting
    (m.factorial_of, (5,), 120),
    (m.factorial_of, (1.9,), 1),
    (m.factorial_of, (0,), 1),
    (m.factorial_of, (-1,), NUM),
    (m.factorial_of, (171,), NUM),
    (m.double_factorial, (6,), 48),
    (m.double_factorial, (7,), 105),
    (m.combinations_of, (8, 2), 28),
    (m.combinations_of, (49, 6), 13983816),
    (m.combinations_of, (2, 8), NUM),
    (m.combinations_with_repeats, (4, 3), 20),
    (m.arrangements_of, (100, 3), 970200),
    (m.arrangements_of, (3, 2), 6),
    (m.greatest_common_divisor, (24, 36), 12),
    (m.greatest_common_divisor, (5, 0), 5),
    (m.greatest_common_divisor, ([7, -1],), NUM),
    (m.least_common_multiple, (24, 36), 72),
    (m.multinomial, (2, 3, 4), 1260),
    (m.power_series, (math.pi / 4, 0, 2, [1, -1 / 2, 1 / 24, -1 / 720]), 0.7071032148228457),
    # pairs
    (m.sum_squares_minus_squares, ([2, 3, 9, 1, 8, 7, 5], [6, 5, 11, 7, 5, 4, 4]), -55),
    (m.sum_squares_plus_squares, ([2, 3, 9, 1, 8, 7, 5], [6, 5, 11, 7, 5, 4, 4]), 521),
    (m.sum_squared_differences, ([2, 3, 9, 1, 8, 7, 5], [6, 5, 11, 7, 5, 4, 4]), 79),
    (m.sum_squared_differences, ([2, "x", 9], [6, 5, None]), 16),
    (m.sum_squared_differences, ([2], [6, 5]), NA),
    # matrices
    (m.matrix_product, ([[1, 3], [7, 2]], [[2, 0], [0, 2]]), [[2, 6], [14, 4]]),
    (m.matrix_product, ([[1, 3]], [[2, 0]]), VALUE),
    (m.matrix_product, ([[1, None]], [[2], [0]]), VALUE),
    (m.matrix_product, ([[1, NA]], [[2], [0]]), NA),
    (m.matrix_inverse, ([[4, -1], [2, 0]],), [[0, 0.5], [-1, 2]]),
    (m.matrix_inverse, ([[1, 2, 1], [3, 4, -1], [0, 2, 0]],), [[0.25, 0.25, -0.75], [0, 0, 0.5], [0.75, -0.25, -0.25]]),
    (m.matrix_inverse, ([[1, 2], [2, 4]],), NUM),
    (m.matrix_inverse, ([[1, 2]],), VALUE),
    (m.matrix_determinant, ([[1, 3, 8, 5], [1, 3, 6, 1], [1, 1, 1, 0], [7, 3, 10, 2]],), 88),
    (m.matrix_determinant, ([[3, 6], [1, 1]],), -3),
    (m.matrix_determinant, ([[1, "x"], [1, 1]],), VALUE),
    (m.identity_matrix, (2,), [[1, 0], [0, 1]]),
    (m.number_sequence, (2, 3), [[1, 2, 3], [4, 5, 6]]),
    (m.number_sequence, (2, None, 10, -5), [[10], [5]]),
    (m.number_sequence, (0,), CALC),
    (m.number_sequence, (-1,), VALUE),
    (m.random_between, (3, 2), NUM),
    (m.random_between, (5, 5), 5),
    (m.random_array, (1, 1, 5, 2), VALUE),
]


@pytest.mark.parametrize("function, args, want", CASES, ids=lambda v: getattr(v, "__name__", None))
def test_documented_answers(function: Any, args: tuple[Any, ...], want: Any) -> None:
    got = function(*args)
    assert close(got, want), f"{function.__name__}{args} gave {got!r}, not {want!r}"


def test_random_helpers_stay_in_range() -> None:
    assert all(m.random_between(1, 3) in (1, 2, 3) for _ in range(50))
    table = m.random_array(4, 3, 10, 20, True)
    assert len(table) == 4 and all(len(row) == 3 and all(10 <= v <= 20 and v == int(v) for v in row) for row in table)


SCALARS = [0, 1, -1, 2, 3.7, -2.5, 0.5, 1e-9, 1e9, 1e300, -1e300, 5e-324, None, True, False, "", "x", "12", NA, DIV0]


@pytest.mark.parametrize("module", [m, s], ids=["math", "stats"])
def test_helpers_never_raise(module: Any) -> None:
    """Every registered helper, with awkward arguments of the kinds it is registered for."""
    rng = random.Random(4)
    names = helper_names()
    for excel, entry in module.EXCEL.items():
        assert entry.helper in names
        function = getattr(module, entry.helper)
        least = entry.least if entry.least is not None else len(entry.params) - entry.repeat
        for _ in range(150):
            params = entry.params[: rng.randint(max(least, 1), len(entry.params))] if entry.params else ()
            pool = SCALARS if rng.random() < 0.5 else [v for v in SCALARS if type(v) in (int, float)]
            args: list[Any] = []
            for kind in params:
                size = rng.randint(1, 5)
                line = [rng.choice(pool) for _ in range(size)]
                shaped = {"value": line[0], "values": line, "line": line, "table": [line] if size % 2 else [[v] for v in line]}
                args.append(shaped[kind])
            try:
                result = function(*args)
            except Exception as error:
                raise AssertionError(f"{excel}{tuple(args)} raised {error!r}") from error
            assert not isinstance(result, complex), (excel, args)
            if isinstance(result, float):
                assert math.isfinite(result), (excel, args, result)


@pytest.mark.parametrize("module", [m, s], ids=["math", "stats"])
def test_unavailable_values_always_come_through(module: Any) -> None:
    gone = NotAvailable("a reason")
    for excel, entry in module.EXCEL.items():
        if not entry.params:
            continue
        shaped = {"value": gone, "values": [1, gone], "line": [1, gone], "table": [[1, gone]]}
        got = getattr(module, entry.helper)(*(shaped[kind] for kind in entry.params))
        assert got is gone, excel


def test_every_helper_says_what_it_does() -> None:
    for module in (m, s):
        for entry in module.EXCEL.values():
            assert inspect.getdoc(getattr(module, entry.helper)), entry.helper


def test_workbook_end_to_end(tmp_path: Path) -> None:
    cells: dict[str, Any] = {}
    formulas = [
        "=INT(A{r})", "=MOD(A{r},B{r})", "=ROUNDUP(A{r},2)", "=ROUNDDOWN(A{r},1)", "=TRUNC(A{r})", "=SQRT(A{r})",
        "=EXP(B{r}/10)", "=LN(A{r})", "=POWER(A{r},B{r}/5)", "=LOG(A{r},3)", "=LOG10(A{r})", "=SIGN(A{r}-5)",
        "=CEILING(A{r},0.5)", "=FLOOR(A{r},0.5)", "=MROUND(A{r},3)", "=EVEN(A{r})", "=ODD(A{r})", "=QUOTIENT(A{r},B{r})",
        "=SIN(A{r})", "=ATAN2(A{r},B{r})", "=SUMSQ(A{r},B{r})", "=PRODUCT(A{r},B{r})", "=COMBIN(20,INT(B{r}))",
    ]  # fmt: skip
    for r in range(1, 9):
        cells[f"A{r}"], cells[f"B{r}"] = r * 3.137, r + 1.5
        for c, formula in enumerate(formulas):
            cells[f"{chr(68 + c) if c < 23 else 'A' + chr(42 + c)}{r}"] = formula.format(r=r)
    cells["C1"] = "x"
    cells["A12"], cells["A13"] = "=PRODUCT(A1:C3)", "=SUMSQ(A1:B8)"
    cells["A14"] = "=INT(SQRT(A1))+ROUNDUP(B2,0)"
    sheets = {"Data": cells}
    done = convert(read_workbook(build(tmp_path / "book.xlsx", sheets)))
    assert done.check.counts["match"] == sum(done.check.counts.values()) > 180, [
        c for c in done.check.cells if c.status != "match"
    ]
    assert disagreements(done, sheets) == []
