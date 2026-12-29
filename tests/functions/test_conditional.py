"""Conditional totals against Microsoft's documented examples, edge cases and another engine."""

from __future__ import annotations

import math
import random
import time
from pathlib import Path
from typing import Any

import pytest

from unsheet.functions import conditional
from unsheet.functions.conditional import EXCEL, count_where, sum_where
from unsheet.functions.core import DIV0, NA, NUM, VALUE, ExcelError, NotAvailable
from unsheet.reader import read_workbook
from unsheet.verify import convert

from ..workbooks import Cells, build, disagreements


def call(name: str, *args: Any) -> Any:
    return getattr(conditional, EXCEL[name].helper)(*args)


VALUES = [100000, 200000, 300000, 400000]
FEES = [7000, 14000, 21000, 28000]
KINDS = ["Vegetables", "Vegetables", "Fruits", None, "Vegetables", "Fruits"]
FOODS = ["Tomatoes", "Celery", "Oranges", "Butter", "Carrots", "Apples"]
SOLD = [2300, 5500, 800, 400, 4200, 1200]
QUANTITY = [5, 4, 15, 3, 22, 12, 10, 33]
PRODUCT = ["Apples", "Apples", "Artichokes", "Artichokes", "Bananas", "Bananas", "Carrots", "Carrots"]
SELLER = ["Tom", "Sarah"] * 4
GRADES = [89, 93, 96, 85, 91, 88]
TREES = [
    ["Tree", "Height", "Age", "Yield", "Profit"],
    ["Apple", 18, 20, 14, 105], ["Pear", 12, 12, 10, 96], ["Cherry", 13, 14, 9, 105],
    ["Apple", 14, 15, 10, 75], ["Pear", 9, 8, 8, 76.8], ["Apple", 8, 9, 6, 45],
]  # fmt: skip
TALL_APPLES = [["Tree", "Height", "Height"], ["=Apple", ">10", "<16"]]
APPLES_OR_PEARS = [["Tree", "Height"], ["=Apple", ">10"], ["=Pear", None]]

DOCUMENTED = [
    ("SUMIF", (VALUES, ">160000", FEES), 63000), ("SUMIF", (VALUES, ">160000"), 900000),
    ("SUMIF", (VALUES, 300000, FEES), 21000), ("SUMIF", (VALUES, ">250000", FEES), 49000),
    ("SUMIF", (KINDS, "Fruits", SOLD), 2000), ("SUMIF", (KINDS, "Vegetables", SOLD), 12000),
    ("SUMIF", (FOODS, "*es", SOLD), 4300), ("SUMIF", (KINDS, "", SOLD), 400),
    ("COUNTIF", (["apples", "oranges", "peaches", "apples"], "apples"), 2),
    ("COUNTIF", ([32, 54, 75, 86], ">55"), 2), ("COUNTIF", ([32, 54, 75, 86], "<>75"), 3),
    ("COUNTIF", (["apples", "oranges", "peaches", "apples"], "*"), 4),
    ("COUNTIF", (["apples", "oranges", "peaches", "apples"], "?????es"), 2),
    ("SUMIFS", (QUANTITY, PRODUCT, "=A*", SELLER, "Tom"), 20),
    ("SUMIFS", (QUANTITY, PRODUCT, "<>Bananas", SELLER, "Tom"), 30),
    ("COUNTIFS", ([1, 2, 3, 4, 5, 6], "<6", [1, 2, 3, 4, 5, 6], ">1"), 4),
    ("AVERAGEIF", (FEES, "<23000"), 14000), ("AVERAGEIF", (VALUES, "<250000"), 150000),
    ("AVERAGEIF", (VALUES, "<95000"), DIV0), ("AVERAGEIF", (VALUES, ">250000", FEES), 24500),
    ("AVERAGEIFS", ([75, 94, 86, None], [75, 94, 86, None], ">70", [75, 94, 86, None], "<90"), 80.5),
    ("AVERAGEIFS", ([85, 80, 93, 75], [85, 80, 93, 75], ">95"), DIV0),
    ("MAXIFS", (GRADES, [1, 2, 2, 3, 1, 1], 1), 91), ("MINIFS", (GRADES, [1, 2, 2, 3, 1, 1], 1), 88),
    ("MAXIFS", ([10, 11, 100, 111], ["a", "a", "b", "a"], "A"), 111), ("MAXIFS", ([10, 1], [1, 1], 2), 0),
    ("DSUM", (TREES, "Profit", [["Tree"], ["=Apple"]]), 225), ("DSUM", (TREES, "Profit", TALL_APPLES), 75),
    ("DAVERAGE", (TREES, "Yield", [["Tree", "Height"], ["=Apple", ">10"]]), 12),
    ("DAVERAGE", (TREES, 3, TREES), 13), ("DCOUNT", (TREES, "Age", TALL_APPLES), 1),
    ("DCOUNTA", (TREES, "Profit", TALL_APPLES), 1), ("DMAX", (TREES, "Profit", APPLES_OR_PEARS), 105),
    ("DMIN", (TREES, "Profit", APPLES_OR_PEARS), 75), ("DPRODUCT", (TREES, "Yield", [["Tree"], ["Pear"]]), 80),
    ("DSTDEV", (TREES, "Yield", [["Tree"], ["Apple"], ["Pear"]]), 2.9664793948382653),
    ("DSTDEVP", (TREES, "Yield", [["Tree"], ["Apple"], ["Pear"]]), 2.6532998322843198),
    ("DVAR", (TREES, "Yield", [["Tree"], ["Apple"], ["Pear"]]), 8.8),
    ("DVARP", (TREES, "Yield", [["Tree"], ["Apple"], ["Pear"]]), 7.04),
    ("DGET", (TREES, "Yield", APPLES_OR_PEARS), NUM), ("DGET", (TREES, "Yield", TALL_APPLES), 10),
]  # fmt: skip


@pytest.mark.parametrize(("name", "args", "answer"), DOCUMENTED)
def test_documented_examples(name: str, args: tuple[Any, ...], answer: Any) -> None:
    found = call(name, *args)
    assert found == answer or math.isclose(found, answer, rel_tol=1e-12)


def test_every_function_has_a_documented_example() -> None:
    assert {case[0] for case in DOCUMENTED} == set(EXCEL)


MIXED = [1, "1", True, "abc", "ABD", NA, None, 0, "", -5, "a*c", "TRUE", 1000, 0.1 + 0.2, "x\ny", DIV0]


@pytest.mark.parametrize(
    ("criterion", "places"),
    [
        (1, [0, 1]), ("1", [0, 1]), ("=1", [0, 1]), ("1,000", [12]), ("100%", [0, 1]), (0.3, [13]), ("0.3", [13]),
        (None, [7]), (0, [7]), ("0", [7]), (True, [2]), ("true", [2]), ("=TRUE", [2]),
        ("ABC", [3]), ("=abc", [3]), ("a?c", [3, 10]), ("a~*c", [10]), ("ab*", [3, 4]), ("*b*", [3, 4]), ("x*", [14]),
        ("*", [1, 3, 4, 8, 10, 11, 14]), ("", [6, 8]), ("=", [6]), ("<>", [i for i in range(16) if i != 6]),
        ("<>1", [i for i in range(16) if i > 1]), ("<>abc", [i for i in range(16) if i != 3]),
        ("<>a*", [i for i in range(16) if i not in (3, 4, 10)]),
        (">0", [0, 12, 13]), ("<0", [9]), (">=1", [0, 12]), ("<=0.3", [7, 9, 13]), ("<abd", [1, 3, 8, 10]),
        (">=abd", [4, 11, 14]), (">", []), (NA, [5]), ("#n/a", [5]), ("<>#N/A", [i for i in range(16) if i != 5]),
        ("(5)", [9]), ("~", []),
    ],
)  # fmt: skip
def test_criteria(criterion: Any, places: list[int]) -> None:
    amounts = [2**i for i in range(len(MIXED))]
    for _ in range(3):  # the first search scans, later ones use the index
        assert sum_where(MIXED, criterion, amounts) == sum(2**i for i in places)
        assert count_where(MIXED, criterion) == len(places)


def test_blanks_errors_and_lengths() -> None:
    missing = NotAvailable("test")
    assert sum_where(["a", "b", "a"], "a", [1, NA, 3]) == 4  # an error that is not selected
    assert sum_where(["a", "b", "a"], "a", [1, 2, NA]) is NA
    assert sum_where(["a", "b", "a"], "a", [1, missing, 3]) == 4
    assert sum_where(["a", "b", "a"], "a", [NA, 2, missing]) is missing
    assert sum_where(["a", missing], "a", [1, 2]) is missing
    assert count_where(["a", "b"], missing) is missing
    assert sum_where(["a", "b", "a"], "a", [1]) == 1
    assert sum_where(["a"], "a", [1, 2, 3]) == 1
    assert sum_where(["a", "a", "a", "a"], "a", ["5", True, None, 2]) == 2
    assert sum_where([], "a") == 0
    assert call("SUMIFS", [1, 2], ["a"], "a") is VALUE
    assert call("COUNTIFS", ["a", missing], "a", [1, 2], 2) is missing
    assert call("AVERAGEIFS", [NA, 2], ["b", "a"], "a") == 2


def test_database_edges() -> None:
    missing = NotAvailable("test")
    assert call("DGET", TREES, "Yield", [["Tree"], ["Plum"]]) is VALUE
    assert call("DSUM", TREES, "Colour", TALL_APPLES) is VALUE
    assert call("DSUM", TREES, 6, TALL_APPLES) is VALUE
    assert call("DSUM", TREES, NA, TALL_APPLES) is NA
    assert call("DCOUNT", TREES, None, [["Tree"], ["a"]]) == 3  # plain text means "starts with"
    assert call("DCOUNT", TREES, "Tree", [["Tree"], [None]]) == 0
    assert call("DCOUNTA", TREES, "Tree", [["tree"], [None]]) == 6
    assert call("DAVERAGE", TREES, "Yield", [["Tree"], ["Plum"]]) is DIV0
    assert isinstance(call("DSUM", TREES, "Yield", [["Rule"], [True]]), NotAvailable)
    assert call("DSUM", [*TREES, [missing, 1, 1, 1, 1]], "Yield", TALL_APPLES) is missing


def test_index_is_never_out_of_date() -> None:
    """Change, grow and swap ranges at random: the answer must equal a plain scan."""
    rng = random.Random(4)
    choices = [1, 1.0, True, False, 0, "1", "a", "A", "b", None, "", NA, "TRUE"]
    ranges: list[list[Any]] = [[rng.choice(choices) for _ in range(8)] for _ in range(3)]
    for _ in range(4000):
        cells = rng.choice(ranges)
        change = rng.random()
        if change < 0.2:
            cells[rng.randrange(len(cells))] = rng.choice(choices)
        elif change < 0.3:
            cells.append(rng.choice(choices))
        elif change < 0.35:
            del cells[4:]
        criterion = rng.choice([1, "1", True, "a", 0, "A", ""])
        meets = conditional.criterion_test(*conditional.read_criterion(criterion))
        assert conditional.positions_where(cells, criterion) == [i for i, c in enumerate(cells) if meets(c)]


def test_thousands_of_rows_are_quick() -> None:
    names: list[Any] = [f"Item {i % 900}" for i in range(6000)]
    amounts = list(range(6000))
    start = time.perf_counter()
    totals = [sum_where(names, name, amounts) for name in names]
    running = [count_where(names[: i + 1], name) for i, name in enumerate(names)]
    assert totals[0] == sum(range(0, 6000, 900))
    assert running[-1] == 7
    assert time.perf_counter() - start < 10


def test_results_are_plain_values() -> None:
    for name, args, _ in DOCUMENTED:
        assert isinstance(call(name, *args), (int, float, str, ExcelError))


def orders() -> dict[str, Cells]:
    cells: Cells = {"A1": "Region", "B1": "Units", "C1": "Region total", "D1": "Seen so far", "F1": "Region",
                    "G1": "Units", "H1": "Orders", "I1": "Mean", "J1": "Large orders", "K1": "Largest",
                    "F8": "Above 20", "G8": '=SUMIF(B2:B41,">20")', "F9": "Limit", "G9": 15,
                    "F10": "Above limit", "G10": '=COUNTIF(B2:B41,">"&G9)', "F11": "Starts with n",
                    "G11": '=SUMIF(A2:A41,"n*",B2:B41)'}  # fmt: skip
    for r in range(2, 42):
        cells |= {f"A{r}": ["North", "South", "East", "West"][r * r % 7 % 4], f"B{r}": (r * 11) % 37 + 1,
                  f"C{r}": f"=SUMIF($A$2:$A$41,A{r},$B$2:$B$41)", f"D{r}": f"=COUNTIF($A$2:A{r},A{r})"}  # fmt: skip
    for r, region in enumerate(("North", "South", "East"), 2):
        cells |= {f"F{r}": region, f"G{r}": f"=SUMIF($A$2:$A$41,F{r},$B$2:$B$41)", f"H{r}": f"=COUNTIF(A:A,F{r})",
                  f"I{r}": f"=AVERAGEIF($A$2:$A$41,F{r},$B$2:$B$41)",
                  f"J{r}": f'=SUMIFS($B$2:$B$41,$A$2:$A$41,F{r},$B$2:$B$41,">=20")',
                  f"K{r}": f"=MAXIFS($B$2:$B$41,$A$2:$A$41,F{r})"}  # fmt: skip
    return {"Orders": cells}


def test_workbook(tmp_path: Path) -> None:
    sheets = orders()
    done = convert(read_workbook(build(tmp_path / "book.xlsx", sheets)))
    assert [c for c in done.check.cells if c.status != "match"] == []
    assert disagreements(done, sheets) == []


def test_database_workbook(tmp_path: Path) -> None:
    cells: Cells = {
        f"{'ABCDE'[c]}{r}": value for r, row in enumerate(TREES, 5) for c, value in enumerate(row)
    }
    cells |= {"A1": "Tree", "B1": "Height", "A2": "=\"=Apple\"", "B2": ">10", "G1": '=DSUM(A5:E11,"Profit",A1:B2)',
              "G2": "=DCOUNT(A5:E11,3,A1:B2)", "G3": '=DMAX(A5:E11,"Yield",A1:B2)'}  # fmt: skip
    answers = {"Trees!G1": 180, "Trees!G2": 2, "Trees!G3": 14, "Trees!A2": "=Apple"}
    done = convert(read_workbook(build(tmp_path / "book.xlsx", {"Trees": cells}, answers=answers)))
    assert [c for c in done.check.cells if c.status != "match"] == []
