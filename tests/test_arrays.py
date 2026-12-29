"""Arrays inside ordinary formulas, which Excel works through cell by cell in some functions."""

from pathlib import Path

import pytest

from unsheet.functions.core import VALUE, num
from unsheet.reader import ErrorValue, read_workbook
from unsheet.verify import convert

from .workbooks import Cells, build

CELLS = {"A2": 1, "A3": 2, "A4": 3, "B2": 1, "B3": 2, "B4": 3, "C2": 10, "C3": 20, "C4": 30, "D2": "x", "D3": "y", "D4": "x",
         "H1": "Tree", "I1": "Yield", "H2": "apple", "I2": 4, "H3": "apple", "I3": 5, "H4": "pear", "I4": 9}  # fmt: skip


@pytest.mark.parametrize(
    ("formula", "answer"),
    [
        ("=SUMPRODUCT((A2:A4>1)*(B2:C4))", 55),
        ("=SUMPRODUCT((A2:A4>1)*(C2:C4))", 50),
        ("=SUMPRODUCT(--(D2:D4=\"x\"),C2:C4)", 40),
        ("=SUMPRODUCT(A2:A4,B2:B4,C2:C4)", 360),
        ("=SUMPRODUCT(1*(D2:D4=\"y\"))", 1),
        ("=SUM({1,2,3})", 6),
        ("=SUM({1,2,3}*A3)", 12),
        ("=SUM(LARGE(C2:C4,{1,2}))", 50),
        ("=SUM(SUMIF(D2:D4,{\"x\",\"y\"},C2:C4))", 60),
        ("=OR(D2={\"y\",\"x\"})", True),
        ("=MAX({3,9,4})", 9),
        ("=AVERAGE(C2:C4*{1;1;1})", 20),
        ("={1,2}+1", 2),
        ("=AGGREGATE(14,6,C2:C4/(A2:A4>1),1)", 30),
        ("=COUNTBLANK(A:A)", 1048573),
        ("=AVERAGE(1,)", 0.5),
        ("=SUMPRODUCT(A:A,Other!A:A)", 14),
        ('=IF(MAX(D2&"x",1)>0,1,2)', ErrorValue("#VALUE!")),
        ("=ERF(1)", 0.8427007929497149),
        ("=DSTDEV(H1:I4,\"Yield\",H1:H2)", 0.7071067811865476),
        ("=DVARP(H1:I4,2,H1:H2)", 0.25),
    ],
)
def test_arrays_in_ordinary_formulas(tmp_path: Path, formula: str, answer: object) -> None:
    path = tmp_path / "array.xlsx"
    other: Cells = {"A2": 1, "A3": 2, "A4": 3, "A9": 7}
    build(path, {"S": {**CELLS, "F2": formula}, "Other": other}, answers={"S!F2": answer})
    done = convert(read_workbook(path))
    assert done.check.counts["match"] == 1, (done.check.cells[0].got, done.model.source)


@pytest.mark.parametrize(
    ("words", "number"),
    [
        ("31-Jan-2001", 36922), ("2020-01-31", 43861), ("1/31/29", 47149), ("1/31/30", 10989), ("January 5, 2001", 36896),
        ("14:30", 0.6041666666666666), ("2:30 PM", 0.6041666666666666), ("1/1/1900", 1), ("2/28/1900", 59),
        ("E+0", None), ("1e999", None), ("AB-12", None), ("13/1/2001", None), ("", None),
    ],
)  # fmt: skip
def test_texts_that_excel_reads_as_numbers(words: str, number: float | None) -> None:
    found = num(words)
    assert found is VALUE if number is None else found == number
