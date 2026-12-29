"""Finance helpers against Microsoft's documented examples, edge cases and another engine."""

from __future__ import annotations

import datetime
from pathlib import Path
from typing import Any

import pytest

from unsheet.functions import finance
from unsheet.functions.core import DIV0, NA, NUM, VALUE, ExcelError, NotAvailable
from unsheet.functions.finance import EXCEL
from unsheet.reader import read_workbook
from unsheet.verify import convert

from ..workbooks import Cells, build, disagreements


def day(year: int, month: int, date: int) -> int:
    return (datetime.date(year, month, date) - datetime.date(1899, 12, 30)).days


def call(name: str, *args: Any) -> Any:
    return getattr(finance, EXCEL[name].helper)(*args)


FLOWS = [-70000, 12000, 15000, 18000, 21000, 26000]
DATED = [-10000, 2750, 4250, 3250, 2750]
DATES = [day(2008, 1, 1), day(2008, 3, 1), day(2008, 10, 30), day(2009, 2, 15), day(2009, 4, 1)]
BOND = (day(2011, 1, 25), day(2011, 11, 15), 2, 1)
BILL = (day(2008, 3, 31), day(2008, 6, 1))

DOCUMENTED = [  # name, arguments, documented answer, digits after the point in the documentation
    ("PMT", (0.08 / 12, 10, 10000), -1037.03, 2),
    ("PMT", (0.08 / 12, 10, 10000, 0, 1), -1030.16, 2),
    ("PMT", (0.06 / 12, 18 * 12, 0, 50000), -129.08, 2),
    ("PPMT", (0.1 / 12, 1, 24, 2000), -75.62, 2),
    ("PPMT", (0.08, 10, 10, 200000), -27598.05, 2),
    ("IPMT", (0.1 / 12, 1, 36, 8000), -66.67, 2),
    ("IPMT", (0.1, 3, 3, 8000), -292.45, 2),
    ("NPV", (0.1, [-10000], [3000], [4200], [6800]), 1188.44, 2),
    ("NPV", (0.08, [8000, 9200, 10000, 12000, 14500]), 41922.06, 2),
    ("IRR", (FLOWS[:5],), -0.021, 3),
    ("IRR", (FLOWS,), 0.087, 3),
    ("IRR", (FLOWS[:3], -0.1), -0.444, 3),
    ("XNPV", (0.09, DATED, DATES), 2086.65, 2),
    ("XIRR", (DATED, DATES, 0.1), 0.373362535, 8),
    ("MIRR", ([-120000, 39000, 30000, 21000, 37000, 46000], 0.1, 0.12), 0.126, 3),
    ("MIRR", ([-120000, 39000, 30000, 21000], 0.1, 0.12), -0.048, 3),
    ("PV", (0.08 / 12, 240, 500), -59777.15, 2),
    ("FV", (0.06 / 12, 10, -200, -500, 1), 2581.40, 2),
    ("FV", (0.12 / 12, 12, -1000), 12682.50, 2),
    ("FV", (0.11 / 12, 35, -2000, 0, 1), 82846.25, 2),
    ("NPER", (0.01, -100, -1000, 10000, 1), 59.6738657, 7),
    ("NPER", (0.01, -100, -1000, 10000), 60.0821229, 7),
    ("NPER", (0.01, -100, -1000), -9.57859404, 8),
    ("RATE", (48, -200, 8000), 0.0077, 4),
    ("SLN", (30000, 7500, 10), 2250, 6),
    ("SYD", (30000, 7500, 10, 1), 4090.91, 2),
    ("SYD", (30000, 7500, 10, 10), 409.09, 2),
    *[("DB", (1000000, 100000, 6, n, 7), a, 2) for n, a in enumerate(
        (186083.33, 259639.42, 176814.44, 120410.64, 81999.64, 55841.76, 15845.10), 1)],
    ("DDB", (2400, 300, 3650, 1), 1.32, 2),
    ("DDB", (2400, 300, 120, 1, 2), 40, 2),
    ("DDB", (2400, 300, 10, 2, 1.5), 306, 2),
    ("DDB", (2400, 300, 10, 10), 22.12, 2),
    ("VDB", (2400, 300, 3650, 0, 1), 1.32, 2),
    ("VDB", (2400, 300, 10, 0, 1), 480, 2),
    ("VDB", (2400, 300, 120, 6, 18), 396.31, 2),
    ("VDB", (2400, 300, 120, 6, 18, 1.5), 311.81, 2),
    ("VDB", (2400, 300, 10, 0, 0.875, 1.5), 315, 2),
    ("CUMIPMT", (0.09 / 12, 360, 125000, 13, 24, 0), -11135.23213, 5),
    ("CUMIPMT", (0.09 / 12, 360, 125000, 1, 1, 0), -937.5, 2),
    ("CUMPRINC", (0.09 / 12, 360, 125000, 13, 24, 0), -934.1071234, 7),
    ("CUMPRINC", (0.09 / 12, 360, 125000, 1, 1, 0), -68.27827118, 8),
    ("EFFECT", (0.0525, 4), 0.0535427, 7),
    ("NOMINAL", (0.053543, 4), 0.05250032, 8),
    ("ISPMT", (0.1 / 12, 1, 36, 8000000), -64814.8, 1),
    ("PRICE", (day(2008, 2, 15), day(2017, 11, 15), 0.0575, 0.065, 100, 2, 0), 94.63, 2),
    ("YIELD", (day(2008, 2, 15), day(2016, 11, 15), 0.0575, 95.04287, 100, 2, 0), 0.065, 6),
    ("DURATION", (day(2018, 7, 1), day(2048, 1, 1), 0.08, 0.09, 2, 1), 10.9191453, 7),
    ("MDURATION", (day(2008, 1, 1), day(2016, 1, 1), 0.08, 0.09, 2, 1), 5.73567, 5),
    ("ACCRINT", (day(2008, 3, 1), day(2008, 8, 31), day(2008, 5, 1), 0.1, 1000, 2, 0), 16.666667, 6),
    ("ACCRINT", (day(2008, 3, 5), day(2008, 8, 31), day(2008, 5, 1), 0.1, 1000, 2, 0, False), 15.555556, 6),
    ("ACCRINT", (day(2008, 4, 5), day(2008, 8, 31), day(2008, 5, 1), 0.1, 1000, 2, 0, True), 7.2222222, 6),
    ("ACCRINTM", (day(2008, 4, 1), day(2008, 6, 15), 0.1, 1000, 3), 20.54794521, 8),
    ("DISC", (day(2018, 7, 1), day(2048, 1, 1), 97.975, 100, 1), 0.000686384, 9),
    ("INTRATE", (day(2008, 2, 15), day(2008, 5, 15), 1000000, 1014420, 2), 0.05768, 5),
    ("RECEIVED", (day(2008, 2, 15), day(2008, 5, 15), 1000000, 0.0575, 2), 1014584.65, 2),
    ("PRICEDISC", (day(2008, 2, 16), day(2008, 3, 1), 0.0525, 100, 2), 99.79583, 5),
    ("PRICEMAT", (day(2008, 2, 15), day(2008, 4, 13), day(2007, 11, 11), 0.061, 0.061, 0), 99.98449888, 8),
    ("YIELDDISC", (day(2008, 2, 16), day(2008, 3, 1), 99.795, 100, 2), 0.052822572, 9),
    ("YIELDMAT", (day(2008, 3, 15), day(2008, 11, 3), day(2007, 11, 8), 0.0625, 100.0123, 0), 0.06095433, 8),
    ("COUPNUM", (day(2007, 1, 25), day(2008, 11, 15), 2, 1), 4, 0),
    ("COUPPCD", BOND, day(2010, 11, 15), 0),
    ("COUPNCD", BOND, day(2011, 5, 15), 0),
    ("COUPDAYS", BOND, 181, 0),
    ("COUPDAYBS", BOND, 71, 0),
    ("COUPDAYSNC", BOND, 110, 0),
    ("TBILLEQ", (*BILL, 0.0914), 0.0942, 4),
    ("TBILLPRICE", (*BILL, 0.09), 98.45, 2),
    ("TBILLYIELD", (*BILL, 98.45), 0.091417, 6),
    ("FVSCHEDULE", (1, [0.09, 0.11, 0.1]), 1.3308900, 7),
    ("DOLLARDE", (1.02, 16), 1.125, 6),
    ("DOLLARDE", (1.1, 32), 1.3125, 6),
    ("DOLLARFR", (1.125, 16), 1.02, 6),
    ("DOLLARFR", (1.125, 32), 1.04, 6),
    ("RRI", (96, 10000, 11000), 0.0009933, 7),
    ("PDURATION", (0.025, 2000, 2200), 3.86, 2),
    ("PDURATION", (0.025 / 12, 1000, 1200), 87.6, 1),
]  # fmt: skip


@pytest.mark.parametrize(("name", "args", "answer", "digits"), DOCUMENTED)
def test_documented_examples(name: str, args: tuple[Any, ...], answer: float, digits: int) -> None:
    assert call(name, *args) == pytest.approx(answer, rel=0, abs=0.51 * 10.0**-digits)


def test_every_function_has_a_documented_example() -> None:
    assert {case[0] for case in DOCUMENTED} == set(EXCEL)


EDGES = [
    # Zero rate, payments at the start, blanks.
    ("PMT", (0, 10, 100), -10), ("PMT", (None, 10, 100, None, None), -10), ("PMT", (0.1, 0, 100), NUM),
    ("PMT", ("8%", 10, 10000), call("PMT", 0.08, 10, 10000)), ("PMT", ("abc", 10, 100), VALUE),
    ("PMT", (NA, "abc", 100), NA), ("PMT", (1e300, 1e300, 1), NUM),
    ("PV", (0, 10, -5), 50), ("FV", (0, 10, -5, -50), 100), ("NPER", (0, -10, 100), 10),
    ("NPER", (0, 0, 100), DIV0), ("NPER", (0.1, -10, 100), NUM), ("PV", (-1, 10, 100), DIV0),
    ("IPMT", (0.1, 1, 3, 100, 0, 1), 0), ("IPMT", (0.1, 0, 3, 100), NUM), ("IPMT", (0.1, 4, 3, 100), NUM),
    ("IPMT", (0, 1, 3, 90), 0), ("PPMT", (0, 1, 3, 90), -30),
    ("RATE", (10, -10, 100), 0), ("RATE", (10, 10, 100), NUM), ("RATE", (0, -10, 100), NUM),
    ("CUMIPMT", (0, 10, 100, 1, 1, 0), NUM), ("CUMIPMT", (0.1, 10, 100, 1, 11, 0), NUM),
    ("CUMPRINC", (0.1, 10, 100, 2, 1, 0), NUM), ("CUMPRINC", (0.1, 10, 100, 1, 1, 2), NUM),
    # Order matters; text, TRUE/FALSE and blanks inside ranges are skipped; errors are not.
    ("NPV", (0.1, [None, 110, "x", True, 121]), 200), ("NPV", (0.1, [1, DIV0]), DIV0), ("NPV", (0.1, []), 0),
    ("IRR", ([-100, None, "x", True, 110],), 0.1), ("IRR", ([-100, NA],), NA), ("IRR", ([1, 2],), NUM),
    ("IRR", ([None],), NUM), ("IRR", ([100, -110],), 0.1), ("IRR", ([-100, 110], None), 0.1),
    ("MIRR", ([1, 2], 0.1, 0.1), DIV0),
    ("XIRR", ([-100, 110], [1, 366]), 0.1), ("XIRR", ([-100, None, 110], [1, None, 366]), 0.1),
    ("XIRR", ([-100, 110], [366, 1]), NUM), ("XIRR", ([-100, 110], [1]), NUM), ("XIRR", ([1, 2], [1, 2]), NUM),
    ("XIRR", ([-100, "x"], [1, 366]), VALUE), ("XNPV", (0.1, [-100, 110], [1.9, 366.2]), 0),
    ("XNPV", (-0.1, [-100, 110], [1, 366]), NUM),
    ("FVSCHEDULE", (10, [None, 0.1]), 11), ("FVSCHEDULE", (10, ["x"]), VALUE),
    ("RRI", (5, 0, 100), NUM), ("RRI", (5, 100, -100), NUM), ("RRI", (5, 100, 0), -1),
    ("PDURATION", (0, 1, 2), NUM), ("EFFECT", (0, 4), NUM), ("NOMINAL", (0.05, 0.9), NUM),
    ("SLN", (1, 0, 0), DIV0), ("SYD", (100, 10, 5, 6), NUM), ("DB", (0, 10, 5, 1), 0), ("DB", (100, 10, 5, 6), NUM),
    ("DDB", (100, 10, 1, 1), 90), ("DDB", (10, 100, 5, 1), 0), ("DDB", (100, 10, 5, 0), NUM),
    ("VDB", (2400, 300, 10, 0, 11), NUM), ("VDB", (2400, 300, 10, 0, 10), 2100),
    ("VDB", (2400, 300, 10, 0.5, 2.5), 777.6), ("VDB", (2400, 0, 5, 0, 5, 1, True), 1613.568),
    ("ISPMT", (0.1, 1, 0, 100), DIV0), ("DOLLARDE", (1.02, 0.5), DIV0), ("DOLLARDE", (1.02, -1), NUM),
    ("DOLLARDE", (-1.02, 16), -1.125), ("DOLLARFR", (1.5, 1), 1.5),
    # Bonds: end of month, the last coupon period, wrong frequency, basis and order of dates.
    ("COUPPCD", (day(2009, 1, 10), day(2009, 2, 28), 2), day(2008, 8, 31)),
    ("COUPPCD", (day(2008, 8, 31), day(2009, 2, 28), 2), day(2008, 8, 31)),
    ("COUPNUM", (day(2008, 8, 30), day(2009, 2, 28), 2), 2), ("COUPNUM", (2, 1, 2), NUM),
    ("COUPNUM", (1, 100, 3), NUM), ("COUPNUM", (1, 100, 2, 5), NUM), ("COUPNUM", ("x", 100, 2), VALUE),
    ("PRICE", (40000, 40100, 0.05, -0.1, 100, 2), NUM), ("YIELD", (40000, 40100, 0.05, 0, 100, 2), NUM),
    ("DISC", (40100, 40000, 97, 100), NUM), ("TBILLEQ", (40000, 40400, 0.05), NUM),
    ("TBILLPRICE", (40000, 40360, 1.01), NUM), ("ACCRINT", (40100, 40200, 40000, 0.1, 1000, 2), NUM),
]  # fmt: skip


@pytest.mark.parametrize(("name", "args", "answer"), EDGES)
def test_edges(name: str, args: tuple[Any, ...], answer: Any) -> None:
    got = call(name, *args)
    if isinstance(answer, ExcelError):
        assert got is answer
    else:
        assert got == pytest.approx(answer, rel=1e-11, abs=1e-9)


@pytest.mark.parametrize("name", sorted(EXCEL))
def test_errors_come_through_from_any_argument(name: str) -> None:
    args = next(case[1] for case in DOCUMENTED if case[0] == name)
    for place, arg in enumerate(args):
        for error in (NA, NotAvailable("test")):
            broken = list(args)
            broken[place] = [*arg[:-1], error] if isinstance(arg, list) else error
            assert call(name, *broken) is error


@pytest.mark.parametrize("name", sorted(EXCEL))
def test_strange_numbers_never_raise(name: str) -> None:
    args = next(case[1] for case in DOCUMENTED if case[0] == name)
    for place, arg in enumerate(args):
        for odd in (None, 0, -1, -2.5, 0.5, 1e-300, 1e300, -1e300, 61, True, "", "x"):
            changed = list(args)
            changed[place] = [*arg[:-1], odd] if isinstance(arg, list) else odd
            assert isinstance(call(name, *changed), (int, float, ExcelError))


def test_iterative_answers_are_exact() -> None:
    assert abs(call("NPV", call("IRR", FLOWS), FLOWS)) < 1e-9
    for due in (0, 1):
        found = call("RATE", 360, -1500, 250000, 0, due)
        assert call("PMT", found, 360, 250000, 0, due) == pytest.approx(-1500, rel=1e-12)
    for basis in range(5):
        bond = (day(2020, 2, 29), day(2031, 8, 31), 0.04)
        found = call("YIELD", *bond, 87.5, 100, 2, basis)
        assert call("PRICE", *bond, found, 100, 2, basis) == pytest.approx(87.5, rel=1e-12)
    assert call("IRR", [-1, 0, 0, 1e6]) == pytest.approx(99, rel=1e-12)
    assert call("IRR", [-100, 1]) == pytest.approx(-0.99, rel=1e-12)


def test_dates_around_the_day_that_never_was() -> None:
    assert finance.bond_date_parts(60) == (1900, 2, 29)
    assert [finance.bond_date_parts(n) for n in (1, 59, 61)] == [(1900, 1, 1), (1900, 2, 28), (1900, 3, 1)]
    assert [finance.shift_coupon_date(n, 0) for n in (1, 59, 61, 40000)] == [1, 59, 61, 40000]


def investment() -> dict[str, Cells]:
    cells: Cells = {"A1": "Loan", "B1": 25000, "A2": "Yearly interest", "B2": 0.07, "A3": "Months", "B3": 36,
                    "A4": "Monthly payment", "B4": "=PMT(B2/12,B3,B1)", "A5": "Payment at start",
                    "B5": "=PMT(B2/12,B3,B1,0,1)", "A6": "Interest found", "B6": "=RATE(B3,B4,B1)*12",
                    "A7": "Net worth", "B7": "=NPV(B2,E3:E8)+E2", "A8": "Return", "B8": "=IRR(E2:E8)",
                    "A9": "Dated return", "B9": "=XIRR(E2:E8,D2:D8)", "A10": "Dated worth",
                    "B10": "=XNPV(B2,E2:E8,D2:D8)", "A11": "Adjusted return", "B11": "=MIRR(E2:E8,B2,0.05)",
                    "A12": "Bond price", "B12": "=PRICE(D2,D8,B2,0.05,100,2,1)", "A13": "Second year interest",
                    "B13": "=CUMIPMT(B2/12,B3,B1,13,24,0)",
                    "D1": "Paid on", "E1": "Flow", "G1": "Month", "H1": "Interest", "I1": "Principal"}  # fmt: skip
    for r, flow in enumerate((-9000, 1200, 1900, 2500, 2700, 2900, 3100), 2):
        cells |= {f"D{r}": 43000 + 181 * r, f"E{r}": flow}
    for r in range(2, 38):
        cells |= {f"G{r}": r - 1, f"H{r}": f"=IPMT($B$2/12,G{r},$B$3,$B$1)",
                  f"I{r}": f"=PPMT($B$2/12,G{r},$B$3,$B$1)"}  # fmt: skip
    return {"Plan": cells}


def test_workbook(tmp_path: Path) -> None:
    sheets = investment()
    done = convert(read_workbook(build(tmp_path / "book.xlsx", sheets)))
    assert [c for c in done.check.cells if c.status != "match"] == []
    assert (
        disagreements(
            done,
            sheets,
            choose=lambda rng, v: (
                v if v == 36 or v < 40 else round(v * rng.uniform(0.97, 1.03)) if v < 40000 else v
            ),
        )
        == []
    )
