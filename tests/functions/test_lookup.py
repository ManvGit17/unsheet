"""Lookup and reference functions: documented examples, edge cases, speed, whole workbooks."""

from __future__ import annotations

import random
import time
from pathlib import Path
from typing import Any

import pytest

from unsheet.functions import lookup as f
from unsheet.functions.core import CALC, DIV0, NA, REF, VALUE, NotAvailable
from unsheet.reader import read_workbook
from unsheet.verify import Conversion, convert

from ..workbooks import build, disagreements

GONE = NotAvailable("test")
FRUIT = ["Apples", None, "bananas", 7, "7", True, "a*c", "abc"]
PLACES = list(range(1, 9))

# (function, arguments, answer)
CASES: list[tuple[Any, tuple[Any, ...], Any]] = [
    # equal keys: case, kinds, blanks, wildcards, errors
    (f.position_exact, ("APPLES", FRUIT), 1),
    (f.position_exact, (7, FRUIT), 4),
    (f.position_exact, ("7", FRUIT), 5),
    (f.position_exact, (True, FRUIT), 6),
    (f.position_exact, (1, FRUIT), NA),
    (f.position_exact, (None, FRUIT), NA),
    (f.position_exact, (None, [3, 0]), 2),
    (f.position_exact, ("b*", FRUIT), 3),
    (f.position_exact, ("?bc", FRUIT), 8),
    (f.position_exact, ("a~*c", FRUIT), 7),
    (f.position_exact, ("x" * 256, FRUIT), VALUE),
    (f.position_exact, (DIV0, FRUIT), DIV0),
    (f.position_exact, (3, [9, 3, 1, 3]), 2),
    (f.position_exact, (3, [DIV0, 3]), 2),
    (f.position_exact, (3, [3, GONE]), 1),
    (f.position_exact, (3, [GONE, 3]), GONE),
    (f.position_exact, (4, [3, GONE]), GONE),
    # MATCH, documentation: 25, 38, 40, 41
    (f.position_of, (39, [25, 38, 40, 41], 1), 2),
    (f.position_of, (41, [25, 38, 40, 41], 0), 4),
    (f.position_of, (40, [25, 38, 40, 41], -1), NA),
    (f.position_of, (4, [9, 5, 3], -1), 2),
    (f.position_nearest, (1, [25, 38]), NA),
    (f.position_nearest, (5, [1, None, "x", 5, 5, 9]), 5),
    (f.position_nearest, (1e300, [4, "a", 2, None]), 3),
    (f.position_nearest, ("M", ["a", "k", 3, "z"]), 2),
    # LOOKUP, documentation: frequencies and colours
    (f.lookup_nearest, (5.75, [4.14, 4.19, 5.17, 5.77, 6.39], ["red", "orange", "yellow", "green", "blue"]), "yellow"),
    (f.lookup_nearest, (0, [4.14, 4.19], ["red", "orange"]), NA),
    (f.lookup_in_array, ("C", [["a", "b", "c", "d"], [1, 2, 3, 4]]), 3),
    (f.lookup_in_array, ("bump", [["a", 1], ["b", 2], ["c", 3]]), 2),
    (f.lookup_exact, ("b", ["a", "b"], [1, None]), None),
    # VLOOKUP / HLOOKUP
    (f.lookup_down, (2, [[1, "x"], [2, "y"]], 2, False), "y"),
    (f.lookup_down, (2, [[1, "x"], [2, "y"]], 3, False), REF),
    (f.lookup_down, (2, [[1, "x"], [2, "y"]], 0, False), VALUE),
    (f.lookup_down, (2.5, [[1, "x"], [2, "y"]], 2), "y"),
    (f.lookup_in_lines, ("Axles", [["Axles", "Bearings"], [4, 4], [5, 7]], 2, True), 4),
    (f.lookup_in_lines, ("Bolts", [["Axles", "Bearings", "Bolts"], [4, 4, 9]], 2), 9),
    # XLOOKUP / XMATCH
    (f.lookup_flexible, ("x", ["a"], [1], "none"), "none"),
    (f.lookup_flexible, (4, [1, 3, 5], "abc", NA, -1), "b"),
    (f.lookup_flexible, (4, [1, 3, 5], "abc", NA, 1), "c"),
    (f.lookup_flexible, (3, [3, 1, 3], "abc", NA, 0, -1), "c"),
    (f.lookup_flexible, ("a*", ["b", "abc"], [1, 2]), NA),
    (f.lookup_flexible, ("a*", ["b", "abc"], [1, 2], NA, 2), 2),
    (f.lookup_flexible, (1, [1, 2], [1]), VALUE),
    (f.lookup_flexible, (NA, [1], [1], "none"), NA),
    (f.lookup_whole_line, (2, [[1], [2]], [[1, 2], [3, 4]]), [[3, 4]]),
    (f.lookup_whole_line, (2, [[1, 2]], [[1, 2], [3, 4]]), [[2], [4]]),
    (f.position_flexible, (4, [5, 3, 1], 1), 1),
    # INDEX, CHOOSE, OFFSET
    (f.item_at, ([1, 2], 3), REF),
    (f.item_at, ([1, 2], 3, 10), None),
    (f.item_at, ([1, 2], -1), VALUE),
    (f.cell_at, ([["Apples", "Lemons"], ["Bananas", "Pears"]], 2, 2), "Pears"),
    (f.cell_at, ([[1, 2]], 1, 3), REF),
    (f.whole_column, ([[1, 2], [3, 4]], 2), [[2], [4]]),
    (f.choose_value, (2, "1st", "2nd"), "2nd"),
    (f.choose_value, (3, "1st", "2nd"), VALUE),
    (f.offset_item, ([1, 2], 5), None),
    (f.offset_block, ([[1, 2], [3, 4]], 1, 0, 2, 1), [[3], [None]]),
    (f.offset_block, ([[1], [2], [3]], 2, 0, -2, 1), [[2], [3]]),
    (f.offset_block, ([[1]], 0, 0, 0, 1), REF),
    # ADDRESS, documentation
    (f.cell_address, (2, 3), "$C$2"),
    (f.cell_address, (2, 3, 2), "C$2"),
    (f.cell_address, (2, 3, 2, False), "R2C[3]"),
    (f.cell_address, (2, 3, 1, False, "[Book1]Sheet1"), "'[Book1]Sheet1'!R2C3"),
    (f.cell_address, (2, 3, 1, False, "EXCEL SHEET"), "'EXCEL SHEET'!R2C3"),
    (f.cell_address, (1, 703), "$AAA$1"),
    (f.cell_address, (0, 1), VALUE),
    # tables
    (f.transpose, ([[1, 2], [3, None]],), [[1, 3], [2, None]]),
    (f.rows_where, ([[1], [2], [3]], [[True], [0], [1]]), [[1], [3]]),
    (f.rows_where, ([[1, 2]], [[False, True]]), [[2]]),
    (f.rows_where, ([[1]], [[False]]), CALC),
    (f.rows_where, ([[1]], [[False]], ""), ""),
    (f.sort_table, ([["b"], [None], [3], [True], ["A"]],), [[3], ["A"], ["b"], [True], [None]]),
    (f.sort_table, ([["b"], [None], [3]], [1], [-1]), [["b"], [3], [None]]),
    (f.sort_table, ([[1, 2], [1, 1]], [1, 2]), [[1, 1], [1, 2]]),
    (f.sort_table_by, ([["x"], ["y"]], [2, 1], 1), [["y"], ["x"]]),
    (f.unique_rows, ([["a"], ["A"], [1], [True]],), [["a"], [1], [True]]),
    (f.unique_rows, ([[1], [2], [1]], False, True), [[2]]),
    (f.pick_columns, ([[1, 2, 3]], [1], [-1]), [[1, 3]]),
    (f.pick_rows, ([[1]], [2]), VALUE),
    (f.take_cells, ([[1, 2], [3, 4]], -1, 1), [[3]]),
    (f.take_cells, ([[1]], 0), CALC),
    (f.drop_cells, ([[1, 2], [3, 4]], 1, -1), [[3]]),
    (f.stack_down, ([[1, 2]], [[3]]), [[1, 2], [3, NA]]),
    (f.stack_across, ([[1], [2]], [[3]]), [[1, 3], [2, NA]]),
    (f.into_one_column, ([[1, None], [DIV0, 2]], 3), [[1], [2]]),
    (f.into_one_row, ([[1, 2], [3, 4]], 0, True), [[1, 3, 2, 4]]),
    (f.wrap_into_rows, ([[1, 2, 3]], 2, "x"), [[1, 2], [3, "x"]]),
    (f.wrap_into_columns, ([[1, 2, 3]], 2), [[1, 3], [2, NA]]),
    (f.expand_table, ([[1]], 2, 2, 0), [[1, 0], [0, 0]]),
]


@pytest.mark.parametrize(("function", "arguments", "answer"), CASES)
def test_function(function: Any, arguments: tuple[Any, ...], answer: Any) -> None:
    got = function(*arguments)
    assert got == answer and isinstance(got, bool) == isinstance(answer, bool)


def test_many_lookups_in_a_long_list_are_fast() -> None:
    keys = [f"Item {n}" for n in range(20_000)]
    random.Random(1).shuffle(keys)
    results = list(range(20_000))
    start = time.perf_counter()
    assert [f.lookup_exact(key.upper(), keys, results) for key in keys] == results
    assert time.perf_counter() - start < 10


def test_an_index_never_outlives_a_change() -> None:
    keys = [5, 6, 7]
    assert f.position_exact(8, keys) is NA
    keys[1] = 8
    assert f.position_exact(8, keys) == 2
    keys.append(9)
    assert f.position_exact(9, keys) == 4
    del keys[0]
    assert f.position_exact(9, keys) == 3
    for size in range(1, 200):  # short-lived lists that take each other's place in memory
        assert f.position_exact(size, [*range(size), size]) == size + 1


# -- whole workbooks -----------------------------------------------------------------------------


def converted(folder: Path, sheets: dict[str, Any], **options: Any) -> Conversion:
    done = convert(read_workbook(build(folder / "book.xlsx", sheets, **options)))
    wrong = [(c.address, c.status, c.saved, c.got) for c in done.check.cells if c.status != "match"]
    assert not wrong, f"{wrong[:8]}\n{done.model.source}"
    return done


def shop(rows: int = 12) -> dict[str, Any]:
    prices: dict[str, Any] = {"A1": "Product", "B1": "Cost", "C1": "Price", "D1": "Group"}
    for n in range(8):
        prices |= {f"A{n + 2}": f"Item {n}", f"B{n + 2}": n * 1.5 + 1, f"C{n + 2}": n * 2 + 3, f"D{n + 2}": f"G{n % 3}"}
    orders: dict[str, Any] = {"A1": "Product", "B1": "Units", "D1": "Outcome"}
    for n in range(rows):
        orders |= {f"A{n + 2}": f"item {n * 5 % 8}", f"B{n + 2}": n + 1}
    return {"Orders": orders, "Prices": prices}


# One formula per case, copied down D2:D13 of Orders. The text must appear in the code.
COPIED = {
    "=VLOOKUP(A2,Prices!$A$2:$D$9,3,FALSE)*B2": "lookup_exact(product, inputs.prices.product, inputs.prices.price)",
    "=VLOOKUP(A2,Prices!A:D,4,0)": "lookup_exact(product, inputs.prices.product",
    "=INDEX(Prices!$C$2:$C$9,MATCH(A2,Prices!$A$2:$A$9,0))": "lookup_exact(product, inputs.prices.product, inputs.prices.price)",
    "=INDEX(Prices!C:C,MATCH(A2,Prices!A:A,0))": "lookup_exact(product",
    "=INDEX(Prices!$A$2:$D$9,MATCH(A2,Prices!$A$2:$A$9,0),3)": "lookup_exact(product",
    "=INDEX(Prices!$A$2:$D$9,MATCH(A2,Prices!$A$2:$A$9,0),MATCH(\"Price\",Prices!$A$1:$D$1,0))": "cell_at(",
    "=INDEX(Prices!$C$2:$C$9,ROW()-1)": "item_at(",
    "=INDEX(Prices!$C$2:$C$9,ROWS(A$2:A2))": "item_at(",
    "=IFERROR(VLOOKUP(A2&\"x\",Prices!$A$2:$D$9,3,FALSE),0)": "if_error(lookup_exact(",
    "=VLOOKUP(A2,Prices!$A$2:$D$9,MOD(B2,3)+2,FALSE)": "lookup_in_lines(",
    "=MATCH(A2,Prices!$A$1:$A$9,0)": "position_exact(",
    "=VLOOKUP(B2,$B$2:$B$13,1)": "lookup_nearest(units, inputs.units, inputs.units)",
    "=OFFSET(Prices!$C$2,B2,0)": "offset_item(",
    "=SUM(OFFSET(Prices!$C$2,0,0,B2,1))": "offset_block(",
    "=SUM(OFFSET($B$2,0,0,ROW()-1,1))": "[:i",
    "=OFFSET(Prices!$A$1,1,2)+OFFSET(B2,0,0)": "+ units",
    "=INDIRECT(\"Prices!C3\")*B2": "inputs.prices.item_1_price * units",
    "=CHOOSE(MOD(B2,3)+1,B2,B2*2,5)": "choose_value(",
    "=LOOKUP(B2,Prices!$C$2:$C$9)": "lookup_nearest(",
    "=SUM(INDEX(Prices!$B$2:$C$9,0,2))": "sum(inputs.price)",
    "=ROW()*2+COLUMN()": "i + 2",
    "=ROW(A5)": "i + 5",
    "=SUM(CHOOSE(MOD(B2,2)+1,Prices!$B$2:$B$9,Prices!$C$2:$C$9))": "choose_value(",
}  # fmt: skip


@pytest.mark.parametrize("formula", COPIED)
def test_copied_formula(tmp_path: Path, formula: str) -> None:
    import re

    sheets = shop()
    for n in range(2, 14):
        own = re.sub(r"(?<![$A-Z!:\d])([AB])([25])(?!\d)", lambda m, n=n: f"{m[1]}{int(m[2]) + n - 2}", formula)
        own = re.sub(r"(\$2:A)2", rf"\g<1>{n}", own)
        sheets["Orders"][f"D{n}"] = own
    done = converted(tmp_path, sheets)
    assert COPIED[formula] in done.model.source, done.model.source
    assert done.model.logic_lines <= 4
    whole = lambda rng, value: value  # noqa: E731  (positions must stay whole numbers)
    keep = "B2" in formula or "ROW" in formula
    assert disagreements(done, sheets, rounds=2, choose=whole if keep else None) == []


# formula in F1 of a sheet with A1:C4 filled -> documented or engine answer (None: ask the engine)
SINGLE: dict[str, Any] = {
    "=HLOOKUP(\"b\",A1:C4,3,FALSE)": 5,
    "=INDEX(A1:C4,2,3)": 3,
    "=INDEX((A1:A4,B1:C4),3,2,2)": 6,
    "=INDEX(A2:A4,9)": "#REF!",
    "=SUM(INDEX(A2:C4,0,MATCH(\"b\",A1:C1,0)))": 15,
    "=SUM(A2:INDEX(A2:A9,2))": 5,
    "=SUM(A2:INDEX(A2:A4,MATCH(4,A2:A4,0)))": 5,
    "=SUM(A2:INDEX(A:A,COUNT(A2:A4)))": 5,
    "=SUM(OFFSET(A1,1,0,3,2))": 27,
    "=SUM(OFFSET(C4,0,0,-2,-2))": 28,
    "=OFFSET(A1,-1,0)": "#REF!",
    "=INDIRECT(\"B\"&2)": 2,
    "=INDIRECT(\"R3C2\",FALSE)": 5,
    "=INDIRECT(\"nothing here\")": "#REF!",
    "=INDIRECT(ADDRESS(2,3))": 3,
    "=SUM(A2:B3 B2:C4)": 7,
    "=VLOOKUP(6,CHOOSE({1,2},C2:C4,A2:A4),2,FALSE)": 4,
    "=LOOKUP(2,1/(A2:A4<5),B2:B4)": 5,
    "=INDEX(C2:C4,MATCH(1,INDEX((A2:A4=4)*(B2:B4=5),0,1),0))": 6,
    "=MATCH(\"z\",A1:C1,0)": "#N/A",
    "=VLOOKUP(4,A2:C4,4,FALSE)": "#REF!",
    "=XLOOKUP(5,B2:B4,C2:C4)": 6,
    "=XLOOKUP(\"q\",A1:C1,A2:C2,\"none\")": "none",
    "=SUM(XLOOKUP(\"b\",A1:C1,A2:C4))": 15,
    "=XMATCH(5,B2:B4)": 2,
    "=SUM(FILTER(A2:A4,B2:B4>4))": 11,
    "=INDEX(SORT(A2:A4,1,-1),1)": 7,
    "=SUM(TRANSPOSE(A2:C2))": 6,
    "=SUM(TAKE(A2:C4,1))+SUM(DROP(A2:C4,1))": 45,
    "=SUM(VSTACK(A2:A3,C2:C3))": 14,
    "=AREAS((A1:B2,C1))": 2,
    "=ADDRESS(2,3)": "$C$2",
    "=HYPERLINK(\"http://example.com\",\"Site\")": "Site",
    "=MAX(ROW(A3:A5))": 5,
    "=ROWS(A1:A4)*COLUMNS(A1:C1)": 12,
    "=CHOOSE(2,A2,B2,C2)": 2,
    "=SUM(IF(A2>0,B2:B4,C2:C4))": 15,
}  # fmt: skip


@pytest.mark.parametrize("formula", SINGLE)
def test_single_formula(tmp_path: Path, formula: str) -> None:
    cells: dict[str, Any] = dict(zip(("A1", "B1", "C1"), "abc"))
    for n in range(9):
        cells["ABC"[n % 3] + str(n // 3 + 2)] = n + 1
    answer = SINGLE[formula]
    converted(tmp_path, {"S": {**cells, "F1": formula}}, answers={"S!F1": answer})


def test_a_shared_tree_is_right_for_every_copy(tmp_path: Path) -> None:
    """The same relative formula in the first row, where the cell above does not exist, and lower down."""
    cells: dict[str, Any] = {f"A{n}": n * n for n in range(1, 6)}
    cells |= {f"B{n}": f"=OFFSET(A{n},-1,0)" for n in range(2, 6)}
    converted(tmp_path, {"S": cells}, answers={f"S!B{n}": (n - 1) ** 2 for n in range(2, 6)})
    cells["B1"] = "=OFFSET(A1,-1,0)"
    sheets = {"S": cells}
    answers = {"S!B1": "#REF!", **{f"S!B{n}": (n - 1) ** 2 for n in range(2, 6)}}
    done = convert(read_workbook(build(tmp_path / "mixed.xlsx", sheets, answers=answers)))
    assert done.check.counts["mismatch"] == 0


def test_grid_with_a_column_counter(tmp_path: Path) -> None:
    sheets = shop(6)
    for row in range(2, 8):
        for at, col in enumerate("DEFG"):
            letter = "ABCD"[at]
            sheets["Orders"][f"{col}{row}"] = f"=VLOOKUP($A{row},Prices!$A$2:$D$9,COLUMN({letter}1),FALSE)"
    done = converted(tmp_path, sheets)
    assert done.model.logic_lines <= 4 or "lookup_exact(" in done.model.source


def test_what_cannot_be_known_is_reported(tmp_path: Path) -> None:
    sheets = {"S": {"A1": "B", "B2": 4, "C1": '=INDIRECT(A1&"2")', "C2": "=B2*2"}}
    done = convert(read_workbook(build(tmp_path / "book.xlsx", sheets)))
    assert done.check.counts == {"match": 1, "mismatch": 0, "unsupported": 1, "volatile": 0}
    assert "INDIRECT" in done.check.reasons("unsupported")[0][0]


def test_long_columns_convert_quickly(tmp_path: Path) -> None:
    size = 20_000
    sheets: dict[str, Any] = {"Data": {"A1": "Key", "B1": "Amount"}, "Out": {"A1": "Wanted", "B1": "Found"}}
    answers = {}
    for n in range(size):
        sheets["Data"][f"A{n + 2}"], sheets["Data"][f"B{n + 2}"] = f"k{n}", n
        sheets["Out"][f"A{n + 2}"] = f"K{size - 1 - n}"
        sheets["Out"][f"B{n + 2}"] = f"=VLOOKUP(A{n + 2},Data!$A$2:$B${size + 1},2,FALSE)"
        answers[f"Out!B{n + 2}"] = size - 1 - n
    converted(tmp_path, sheets, answers=answers)
