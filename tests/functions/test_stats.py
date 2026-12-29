"""Statistics helpers against Microsoft's documented examples, exact formulas and edge cases."""

from __future__ import annotations

import math
from fractions import Fraction
from pathlib import Path
from typing import Any

import pytest

from unsheet.functions import stats as s
from unsheet.functions.core import DIV0, NA, NUM, REF, VALUE, NotAvailable
from unsheet.reader import read_workbook
from unsheet.verify import convert

from ..workbooks import build, disagreements
from .test_math import close

TOOLS = [1345, 1301, 1368, 1322, 1310, 1370, 1318, 1350, 1303, 1299]
SKEWED = [3, 4, 5, 2, 3, 4, 5, 6, 4, 7]
MIXED = [1, "a", True, None, 3, ""]

# Answers here are exact or carry all the digits, so they are held to 1e-12.
EXACT: list[tuple[Any, tuple[Any, ...], Any]] = [
    (s.count_numbers, (MIXED,), 2),
    (s.count_numbers, (MIXED, "7", "x", True, DIV0, [DIV0]), 4),
    (s.count_filled, (MIXED, [DIV0]), 6),
    (s.count_filled, ([],), 0),
    (s.count_blank, (MIXED,), 2),
    (s.average_numbers, ([10, 7, 9, 27, 2],), 11),
    (s.average_numbers, ([10, 7, 9, 27, 2], 5), 10),
    (s.average_numbers, (MIXED,), 2),
    (s.average_numbers, (["a"],), DIV0),
    (s.average_numbers, ([1, NA],), NA),
    (s.average_numbers, ("x",), VALUE),
    (s.max_number, ([10, 7, 9, 27, 2], 30), 30),
    (s.min_number, ([10, 7, 9, 27, 2], 0), 0),
    (s.max_number, ([],), 0),
    (s.max_number, ([-5, True, "9"],), -5),
    (s.average_with_text, ([10, 7, 9, 2, "Not available"],), 5.6),
    (s.max_with_text, ([0, 0.2, 0.5, 0.4, True],), 1),
    (s.min_with_text, ([5, "x", 3],), 0),
    (s.median_of, ([1, 2, 3, 4, 5],), 3),
    (s.median_of, ([1, 2, 3, 4, 5, 6],), 3.5),
    (s.median_of, ([],), NUM),
    (s.most_common, ([5.6, 4, 4, 3, 2, 4],), 4),
    (s.most_common, ([1, 2, 2, 1],), 1),
    (s.most_common, ([1, 2],), NA),
    (s.all_most_common, ([1, 2, 3, 4, 3, 2, 1, 2, 3, 5, 6, 1],), [[1], [2], [3]]),
    (s.geometric_mean, ([4, 0],), NUM),
    (s.trimmed_mean, ([4, 5, 6, 7, 2, 3, 4, 5, 1, 2, 3], 0.2), 34 / 9),
    (s.sum_of_squared_deviations, ([4, 5, 8, 7, 11, 4, 3],), 48),
    (s.average_deviation, ([4, 5, 6, 7, 5, 4, 3],), 50 / 49),
    (s.variance_of_sample, (TOOLS,), 6788.4 / 9),
    (s.variance_of_all, (TOOLS,), 678.84),
    (s.deviation_of_sample, (TOOLS,), math.sqrt(6788.4 / 9)),
    (s.deviation_of_all, (TOOLS,), math.sqrt(678.84)),
    (s.deviation_of_sample, ([5],), DIV0),
    (s.deviation_of_all, ([5],), 0),
    (s.deviation_of_sample, ([0.1, 0.1, 0.1],), 0),
    (s.variance_of_sample, ([1e9 + 4, 1e9 + 7, 1e9 + 13, 1e9 + 16],), 30),
    (s.deviation_of_sample_with_text, ([1, "x", True],), math.sqrt(1 / 3)),
    (s.skewness_of, ([1, 1, 1],), DIV0),
    (s.excess_kurtosis, ([1, 2, 3],), DIV0),
    (s.nth_largest, ([3, 5, 3, 5, 4, 4, 2, 4, 6, 7], 3), 5),
    (s.nth_largest, ([3, 5, 3, 5, 4, 4, 2, 4, 6, 7], 7), 4),
    (s.nth_largest, ([3, None, "x"], 2), NUM),
    (s.nth_smallest, ([3, 4, 5, 2, 3, 4, 6, 4, 7], 4), 4),
    (s.nth_smallest, ([3], 0), NUM),
    (s.percentile_of, ([1, 3, 2, 4], 0.3), 1.9),
    (s.percentile_of, ([1, 3, 2, 4], 1.1), NUM),
    (s.percentile_of, ([None], 0.5), NUM),
    (s.percentile_inside, ([1, 2, 3, 6, 6, 6, 7, 8, 9], 0.25), 2.5),
    (s.percentile_inside, ([1, 2, 3, 6, 6, 6, 7, 8, 9], 0.01), NUM),
    (s.quartile_of, ([1, 2, 4, 7, 8, 9, 10, 12], 1), 3.5),
    (s.quartile_of, ([1, 2], 5), NUM),
    (s.quartile_inside, ([6, 7, 15, 36, 39, 40, 41, 42, 43, 47, 49], 1), 15),
    (s.quartile_inside, ([6, 7, 15, 36, 39, 40, 41, 42, 43, 47, 49], 3), 43),
    (s.rank_in, (3.5, [7, 3.5, 3.5, 1, 2], 1), 3),
    (s.rank_in, (7, [7, 3.5, 3.5, 1, 2], 1), 5),
    (s.rank_in, (3.5, [7, 3.5, 3.5, 1, 2]), 2),
    (s.rank_in, (8, [7, 3.5]), NA),
    (s.average_rank_in, (94, [89, 88, 92, 101, 94, 97, 95]), 4),
    (s.average_rank_in, (3.5, [7, 3.5, 3.5, 1, 2]), 2.5),
    (s.percent_rank, ([13, 12, 11, 8, 4, 3, 2, 1, 1, 1], 2), 0.333),
    (s.percent_rank, ([13, 12, 11, 8, 4, 3, 2, 1, 1, 1], 4), 0.555),
    (s.percent_rank, ([13, 12, 11, 8, 4, 3, 2, 1, 1, 1], 8), 0.666),
    (s.percent_rank, ([13, 12, 11, 8, 4, 3, 2, 1, 1, 1], 5), 0.583),
    (s.percent_rank, ([1, 2], 3), NA),
    (s.percent_rank_inside, ([1, 2, 3, 6, 6, 6, 7, 8, 9], 7), 0.7),
    (s.percent_rank_inside, ([1, 2, 3, 6, 6, 6, 7, 8, 9], 5.43), 0.381),
    (s.frequency_table, ([79, 85, 78, 85, 50, 81, 95, 88, 97], [70, 79, 89]), [[1], [2], [4], [2]]),
    (s.frequency_table, ([1, 2, 3], [2, 1, 2]), [[1], [1], [0], [1]]),
    (s.covariance_of_all, ([3, 2, 4, 5, 6], [9, 7, 12, 15, 17]), 5.2),
    (s.covariance_of_sample, ([2, 4, 8], [5, 11, 12]), 29 / 3),
    (s.correlation, ([1, 2], [3, 3]), DIV0),
    (s.correlation, ([1, 2], [3]), NA),
    (s.correlation, ([1, "x", 2, 3], [2, 9, 4, 6]), 1),
    (s.slope_of_line, ([2, 3, 9, 1, 8, 7, 5], [6, 5, 11, 7, 5, 4, 4]), 11 / 36),
    (s.slope_of_line, ([1, NA], [DIV0, 2]), DIV0),
    (s.slope_of_line, ([1, 2], [2, 2]), DIV0),
    (s.error_of_line, ([1, 2], [1, 2]), DIV0),
    (s.standard_score, (42, 40, 1.5), 4 / 3),
    (s.standard_score, (42, 40, 0), NUM),
    (s.normal_share_below, (0,), 0.5),
    (s.normal_share_below, (NA,), NA),
    (s.normal_point, (0,), NUM),
    (s.normal_point, (1,), NUM),
    (s.normal_point, (0.975,), 1.9599639845400545),
    (s.normal_point, (1e-10,), -6.361340902404056),
    (s.normal_value, (0.5, 7, 2), 7),
    (s.normal_distribution, (1, 0, 0, True), NUM),
    (s.probability_between, ([0, 1, 2, 3], [0.2, 0.3, 0.1, 0.4], 2), 0.1),
    (s.probability_between, ([0, 1, 2, 3], [0.2, 0.3, 0.1, 0.4], 1, 3), 0.8),
    (s.binomial_value, (6, 0.5, 0.75), 4),
    (s.binomial_distribution, (7, 6, 0.5, False), NUM),
    (s.poisson_distribution, (2, 5, False), 12.5 * math.exp(-5)),
    (s.poisson_distribution, (2, 5, True), 18.5 * math.exp(-5)),
    (s.poisson_distribution, (-1, 5, True), NUM),
    (s.exponential_distribution, (0.2, 10, True), 1 - math.exp(-2)),
    (s.exponential_distribution, (0.2, 10, False), 10 * math.exp(-2)),
    (s.weibull_distribution, (105, 20, 100, True), 1 - math.exp(-(1.05**20))),
    (s.weibull_distribution, (105, 20, 100, False), 20 / 100**20 * 105**19 * math.exp(-(1.05**20))),
    (s.draw_probability, (1, 4, 8, 20), 8 * 220 / 4845),
    (s.draw_distribution, (1, 4, 8, 20, True), (8 * 220 + 495) / 4845),
    (s.draw_distribution, (3, 4, 8, 20, True), 1 - 70 / 4845),
    (s.negative_binomial_density, (10, 5, 0.25), 1001 * 0.25**5 * 0.75**10),
    (s.gamma_function, (2.5,), 0.75 * math.sqrt(math.pi)),
    (s.gamma_function, (-1,), NUM),
    (s.log_of_gamma, (4,), math.log(6)),
    # regression
    (s.linear_fit, ([[1], [9], [5], [7]], [[0], [4], [2], [3]], None, False), [[2, 1]]),
    (s.linear_fit, ([[1, 2, 4]],), [[1.5, -2 / 3]]),
    (s.linear_fit, ([[2], [4], [6]], [[1], [2], [3]], False), [[2, 0]]),
    (s.linear_fit, ([[3], [5], [7]], [[1, 2], [2, 4], [3, 6]]), [[0, 2, 1]]),
    (s.linear_fit, ([[1], [None]], [[1], [2]]), VALUE),
    (s.linear_fit, ([[1], [2]], [[1], [2], [3]]), REF),
    (s.linear_fit, ([[1], [2]], [[1], [2]], True, True), [[1, 0], [0, 0], [1, 0], [NUM, 0], [0.5, 0]]),
    (s.linear_fit, ([[1], [2], [4]], [[1], [2], [3]], True, True),
     [[1.5, -2 / 3], [math.sqrt(1 / 12), math.sqrt(7 / 18)], [27 / 28, math.sqrt(1 / 6)], [27, 1], [4.5, 1 / 6]]),
    (s.line_values, ([[1], [2], [4]], [[1], [2], [3]], [[4], [5]]), [[16 / 3], [41 / 6]]),
    (s.line_values, ([[1, 2, 3]],), [[1, 2, 3]]),
    (s.line_values, ([[8], [9], [16], [15]], [[1, 1], [2, 1], [1, 3], [4, 2]], [[2, 2]]), [[13]]),
    (s.line_values, ([[8], [9]], [[1, 1], [2, 1]], [[2]]), REF),
    (s.growth_values, ([[2], [4], [8]], None, [[4]]), [[16]]),
    (s.growth_values, ([[2], [0]],), NUM),
    (s.growth_fit, ([[6], [12], [24]],), [[2, 3]]),
    # chosen by number
    (s.subtotal_by_number, (9, [120, 10, 150, 23]), 303),
    (s.subtotal_by_number, (101, [120, 10, 150, 23]), 75.75),
    (s.subtotal_by_number, (12, [1]), VALUE),
    (s.subtotal_by_number, (3, [1, "x"], [None, 2]), 3),
    (s.aggregate_by_number, (4, 6, [DIV0, 72, 96, NUM]), 96),
    (s.aggregate_by_number, (14, 6, [DIV0, 72, 96, NUM, 53], 3), 53),
    (s.aggregate_by_number, (15, 6, [DIV0, 72]), VALUE),
    (s.aggregate_by_number, (9, 4, [DIV0, 72]), DIV0),
    (s.aggregate_by_number, (12, 6, [1, 3], [NA, 8]), 3),
]  # fmt: skip

# Documented answers, printed to the digits given in the documentation.
DOCUMENTED: list[tuple[Any, tuple[Any, ...], float]] = [
    (s.geometric_mean, ([4, 5, 8, 7, 11, 4, 3],), 5.476986970),
    (s.harmonic_mean, ([4, 5, 8, 7, 11, 4, 3],), 5.028375962),
    (s.skewness_of, (SKEWED,), 0.359543071),
    (s.skewness_of_all, (SKEWED,), 0.303193339),
    (s.excess_kurtosis, (SKEWED,), -0.151799637),
    (s.correlation, ([3, 2, 4, 5, 6], [9, 7, 12, 15, 17]), 0.997054486),
    (s.r_squared, ([2, 3, 9, 1, 8, 7, 5], [6, 5, 11, 7, 5, 4, 4]), 0.057950192),
    (s.intercept_of_line, ([2, 3, 9, 1, 8], [6, 5, 11, 7, 5]), 0.048387097),
    (s.predict_from_line, (30, [6, 7, 9, 15, 21], [20, 28, 31, 38, 40]), 10.607253086),
    (s.error_of_line, ([2, 3, 9, 1, 8, 7, 5], [6, 5, 11, 7, 5, 4, 4]), 3.305718950),
    (s.normal_share_below, (1.333333,), 0.908788726),
    (s.normal_point, (0.908789,), 1.333334673),
    (s.normal_distribution, (42, 40, 1.5, True), 0.908788780),
    (s.normal_distribution, (42, 40, 1.5, False), 0.109340050),
    (s.normal_value, (0.908789, 40, 1.5), 42.000002009),
    (s.lognormal_share_below, (4, 3.5, 1.2), 0.039083556),
    (s.lognormal_distribution, (4, 3.5, 1.2, False), 0.017617597),
    (s.lognormal_value, (0.039084, 3.5, 1.2), 4.000025219),
    (s.normal_margin, (0.05, 2.5, 50), 0.692951912),
    (s.student_margin, (0.05, 1, 50), 0.284196855),
    (s.fisher_transform, (0.75,), 0.972955075),
    (s.fisher_inverse, (0.972955,), 0.749999967),
    (s.gamma_distribution, (10.00001131, 9, 2, False), 0.032639130),
    (s.gamma_distribution, (10.00001131, 9, 2, True), 0.068094004),
    (s.gamma_value, (0.068094, 9, 2), 10.000011191),
    (s.chi_squared_share_above, (18.307, 10), 0.050000589),
    (s.chi_squared_value_above, (0.050001, 10), 18.306973),
    (s.chi_squared_value, (0.93, 1), 3.283020287),
    (s.chi_squared_distribution, (0.5, 1, True), 0.520499878),
    (s.chi_squared_distribution, (2, 3, False), 0.207553749),
    (s.chi_squared_test, ([[58, 35], [11, 25], [10, 23]], [[45.35, 47.65], [17.56, 18.44], [16.09, 16.91]]), 0.000308192),
    (s.beta_share_below, (2, 8, 10, 1, 3), 0.685470581),
    (s.beta_distribution, (2, 8, 10, False, 1, 3), 1.483764648),
    (s.beta_value, (0.685470581, 8, 10, 1, 3), 2.0),
    (s.student_tails, (1.959999998, 60, 2), 0.054644930),
    (s.student_tails, (1.959999998, 60, 1), 0.027322465),
    (s.student_value_both_tails, (0.05464, 60), 1.960041187),
    (s.student_value, (0.75, 2), 0.816496581),
    (s.student_distribution, (60, 1, True), 0.994695326),
    (s.f_share_above, (15.20686486, 6, 4), 0.01),
    (s.f_distribution, (15.20686486, 6, 4, False), 0.0012238),
    (s.f_value_above, (0.01, 6, 4), 15.206864861),
    (s.f_value, (0.01, 6, 4), 0.109309914),
    (s.f_test, ([6, 7, 9, 15, 21], [20, 28, 31, 38, 40]), 0.648317847),
    (s.student_test, ([3, 4, 5, 8, 9, 1, 2, 4, 5], [6, 19, 3, 2, 14, 4, 5, 17, 1], 2, 1), 0.196015785),
    (s.normal_test, ([3, 6, 7, 8, 6, 5, 4, 2, 1, 9], 4), 0.090574197),
    (s.normal_test, ([3, 6, 7, 8, 6, 5, 4, 2, 1, 9], 6), 0.863043389),
    (s.binomial_distribution, (6, 10, 0.5, False), 0.205078125),
    (s.negative_binomial_distribution, (10, 5, 0.25, True), 0.313514058),
]  # fmt: skip


@pytest.mark.parametrize("function, args, want", EXACT, ids=lambda v: getattr(v, "__name__", None))
def test_exact_answers(function: Any, args: tuple[Any, ...], want: Any) -> None:
    got = function(*args)
    assert close(got, want), f"{function.__name__}{args} gave {got!r}, not {want!r}"


@pytest.mark.parametrize("function, args, want", DOCUMENTED, ids=lambda v: getattr(v, "__name__", None))
def test_documented_answers(function: Any, args: tuple[Any, ...], want: float) -> None:
    got = function(*args)
    assert abs(got - want) <= 6e-9 * max(1, abs(want)) or want in (round(got, 6), round(got, 7)), (function.__name__, got, want)


def test_linest_documented_office_buildings() -> None:
    xs = [
        [2310, 2, 2, 20], [2333, 2, 2, 12], [2356, 3, 1.5, 33], [2379, 3, 2, 43], [2402, 2, 3, 53], [2425, 4, 2, 23],
        [2448, 2, 1.5, 99], [2471, 2, 2, 34], [2494, 3, 3, 23], [2517, 4, 4, 55], [2540, 2, 3, 22],
    ]  # fmt: skip
    ys = [[v] for v in (142000, 144000, 151000, 150000, 139000, 169000, 126000, 142900, 163000, 169000, 149000)]
    found = s.linear_fit(ys, xs, True, True)
    want = [-234.2371645, 2553.21066, 12529.76817, 27.64138737, 52317.83051]
    assert all(math.isclose(a, b, rel_tol=1e-8) for a, b in zip(found[0], want))
    assert math.isclose(found[2][0], 0.996747993, rel_tol=1e-8) and math.isclose(found[2][1], 970.5784629, rel_tol=1e-8)
    assert math.isclose(found[3][0], 459.7536742, rel_tol=1e-8) and found[3][1] == 6
    assert math.isclose(found[1][0], 13.26801148, rel_tol=1e-8) and found[4][2] is NA


def test_polynomial_fit_is_exact() -> None:
    years = range(2000, 2021)
    ys = [[3 + 2 * (y - 2000) - 0.5 * (y - 2000) ** 2] for y in years]
    square, slope, _ = s.linear_fit(ys, [[y, y * y] for y in years])[0]
    assert math.isclose(square, -0.5, rel_tol=1e-9) and math.isclose(slope, 2002, rel_tol=1e-9)


def test_distributions_against_exact_formulas() -> None:
    for t in (1e-6, 0.3, 1, 5, 400):
        assert close(s.student_tails(t, 1, 2), 1 - 2 * math.atan(t) / math.pi, 1e-11)
        assert close(s.student_tails(t, 2, 2), 1 - t / math.sqrt(2 + t * t), 1e-10)
        assert close(s.student_distribution(t, 2, False), (2 + t * t) ** -1.5, 1e-12)
    for x in (0.01, 1, 9, 30, 200):
        tail = math.exp(-x / 2) * sum((x / 2) ** k / math.factorial(k) for k in range(5))
        assert close(s.chi_squared_share_above(x, 10), tail, 1e-12)
        assert close(s.f_share_above(x, 2, 8), (1 + x / 4) ** -4, 1e-12)
    for n, k, p in ((10, 3, 0.2), (500, 140, 0.25), (3000, 1450, 0.5)):
        exact, q = Fraction(p), 1 - Fraction(p)
        terms = [math.comb(n, i) * exact**i * q ** (n - i) for i in range(k + 1)]
        assert close(s.binomial_distribution(k, n, p, False), float(terms[-1]), 1e-12)
        assert close(s.binomial_distribution(k, n, p, True), float(sum(terms)), 1e-11)


def test_student_density_agrees_where_the_formula_changes() -> None:
    direct = math.exp(math.lgamma(50.5) - math.lgamma(50)) / math.sqrt(100 * math.pi)
    assert math.isclose(s.student_peak(100), direct, rel_tol=1e-11)


@pytest.mark.parametrize("share", [1e-12, 1e-4, 0.05, 0.3, 0.5, 0.77, 0.999])
def test_inverses_undo_distributions(share: float) -> None:
    for freedom in (1, 2, 7, 60, 5000):
        assert close(s.student_tails(s.student_value_both_tails(share, freedom), freedom, 2), share, 1e-10)
        assert close(s.chi_squared_share_above(s.chi_squared_value_above(share, freedom), freedom), share, 1e-10)
        assert close(s.f_share_above(s.f_value_above(share, freedom, 9), freedom, 9), share, 1e-10)
        assert close(s.gamma_distribution(s.gamma_value(share, freedom, 3), freedom, 3, True), share, 1e-10)
    assert close(s.beta_share_below(s.beta_value(share, 2, 5), 2, 5), share, 1e-10)
    assert close(s.normal_share_below(s.normal_point(share)), share, 1e-11)


def test_errors_are_hidden_but_unavailable_values_are_not() -> None:
    gone = NotAvailable("a reason")
    assert s.count_numbers([DIV0, gone]) is gone
    assert s.aggregate_by_number(9, 6, [DIV0, gone]) is gone


def test_workbook_end_to_end(tmp_path: Path) -> None:
    cells: dict[str, Any] = {f"A{r}": v for r, v in enumerate([4.5, 7, 1.25, 9, 12.5, 3, 8, 6.75], 1)}
    cells |= {f"B{r}": v for r, v in enumerate([10, 16, 5, 19, 24, 9, 18, 11.5], 1)}
    cells |= {"C1": "note", "C2": True, "C3": 5}
    formulas = [
        "AVERAGE(A1:A8)", "AVERAGE(A1:C8)", "MAX(A1:C8)", "MIN(A1:C8)", "COUNT(A1:C8)", "COUNTA(A1:C8)",
        "COUNTBLANK(A1:C8)", "STDEV(A1:A8)", "STDEVP(A1:A8)", "VAR(A1:A8)", "VARP(A1:A8)", "MEDIAN(A1:A8)",
        "LARGE(A1:A8,2)", "SMALL(A1:A8,3)", "CORREL(A1:A8,B1:B8)", "SLOPE(B1:B8,A1:A8)", "INTERCEPT(B1:B8,A1:A8)",
        "RSQ(B1:B8,A1:A8)", "STEYX(B1:B8,A1:A8)", "GEOMEAN(A1:A8)", "HARMEAN(A1:A8)", "DEVSQ(A1:A8)", "AVEDEV(A1:A8)",
        "SUBTOTAL(1,A1:A8)", "SUBTOTAL(9,B1:B8)", "NORMSDIST(A1/10)", "NORMDIST(A1,5,2,TRUE)", "NORMSINV(0.9)",
        "NORMINV(0.2,A1,2)", "MAXA(A1:C8)", "AVERAGEA(A1:C8)", "TDIST(2,10,2)", "CHIDIST(A1,5)", "FDIST(A1,3,9)",
        "TINV(0.05,12)", "BINOMDIST(3,10,0.4,TRUE)", "POISSON(3,A1,TRUE)", "RANK(A2,A1:A8)", "STANDARDIZE(A1,5,2)",
        "PERCENTILE(A1:A8,0.3)", "QUARTILE(A1:A8,1)", "FORECAST(5,B1:B8,A1:A8)", "SKEW(A1:A8)", "KURT(A1:A8)",
    ]  # fmt: skip
    cells |= {f"E{r}": "=" + formula for r, formula in enumerate(formulas, 1)}
    sheets = {"Data": cells}
    done = convert(read_workbook(build(tmp_path / "book.xlsx", sheets)))
    assert done.check.counts["match"] == sum(done.check.counts.values()) == len(formulas), [
        c for c in done.check.cells if c.status != "match"
    ]
    assert disagreements(done, sheets) == []


def test_huge_parameters_reach_the_normal_limit_quickly() -> None:
    for freedom in (2e5, 9.9e5, 2.1e6, 1e8, 5e9):
        correction = 10 * math.exp(-2) / math.sqrt(2 * math.pi) / (2 * freedom)  # first term of the expansion
        assert close(s.student_tails(2, freedom, 2), math.erfc(math.sqrt(2)) + correction, 2e-10), freedom
    assert abs(s.poisson_distribution(4e9, 4e9, True) - 0.5) < 1e-5
    assert abs(s.binomial_distribution(3e9, 6e9, 0.5, True) - 0.5) < 1e-5
    assert s.draw_distribution(3, 10, 20, 1e300, True) is NUM
