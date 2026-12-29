"""Formula text to trees."""

from __future__ import annotations

import pytest

from unsheet.parser import (
    Axis,
    Binary,
    Call,
    ErrorLiteral,
    Node,
    Number,
    Parser,
    Range,
    Ref,
    Text,
    Unary,
    Unsupported,
)
from unsheet.reader import DefinedName, Sheet, Table, Workbook


@pytest.fixture
def parser() -> Parser:
    book = Workbook("book.xlsx", sheets=[Sheet("Data"), Sheet("My Sheet"), Sheet("It's")])
    book.names = [
        DefinedName("tax", "Data!$B$1"), DefinedName("tax", "'My Sheet'!$C$9", "My Sheet"),
        DefinedName("loop", "loop+1"),
    ]  # fmt: skip
    book.tables = [Table("Sales", "Data", 1, 1, 10, 3, ["Region", "Unit Price", "Qty"])]
    book.external = {(1, "other", 1, 1): 5}
    return Parser(book)


def at(row: int, col: int, *, sheet: str | None = None) -> Ref:
    return Ref(sheet, Axis(row, False), Axis(col, False))


def test_copies_give_the_same_tree(parser: Parser) -> None:
    assert parser.parse("B2*$C$1", "Data", 2, 4) == parser.parse("B3*$C$1", "Data", 3, 4)
    assert parser.parse("B2*$C$1", "Data", 2, 4) != parser.parse("B2*$C$1", "Data", 3, 4)


@pytest.mark.parametrize(
    ("text", "tree"),
    [
        ("-2^2", Binary("^", Number(-2), Number(2))),
        ("2^-1", Binary("^", Number(2), Number(-1))),
        ("1+2*3", Binary("+", Number(1), Binary("*", Number(2), Number(3)))),
        ("1&2+3", Binary("&", Number(1), Binary("+", Number(2), Number(3)))),
        ("1=2&3", Binary("=", Number(1), Binary("&", Number(2), Number(3)))),
        ("50%", Unary("%", Number(50))),
        ('"say ""hi"""', Text('say "hi"')),
        ("Data!$A$1", at(1, 1)),
        ("'It''s'!$A$1", at(1, 1, sheet="It's")),
        ("tax", at(1, 2)),
        ("'My Sheet'!tax", at(9, 3, sheet="My Sheet")),
        ("nosuchname", ErrorLiteral("#NAME?")),
        ("nosuchname $A$1", ErrorLiteral("#NAME?")),
        ("Gone!A1", ErrorLiteral("#REF!")),
        ("#REF!", ErrorLiteral("#REF!")),
        ("[1]Other!$A$1", at(1, 1, sheet="[1]other")),
        ("_xlfn.LET(_xlpm.x,2,_xlpm.x+1)", Binary("+", Number(2), Number(1))),
    ],
)  # fmt: skip
def test_trees(parser: Parser, text: str, tree: Node) -> None:
    assert parser.parse(text, "Data", 5, 5) == tree


def test_chained_range_is_the_outer_box(parser: Parser) -> None:
    fixed = [Axis(1, False), Axis(1, False), Axis(4, False), Axis(5, False)]
    assert parser.parse("$A$1:$B$2:$E$4", "Data", 1, 1) == Range(None, *fixed)


def test_table_references(parser: Parser) -> None:
    this_row = Ref(None, Axis(0, True), Axis(2, False))
    assert parser.parse("Sales[@[Unit Price]]", "Data", 4, 4) == this_row
    assert parser.parse("Sales[[#This Row],[Unit Price]]", "Data", 4, 4) == this_row
    column = Range(None, Axis(2, False), Axis(3, False), Axis(10, False), Axis(3, False))
    assert parser.parse("SUM(Sales[Qty])", "Data", 20, 1) == Call("SUM", (column,))


@pytest.mark.parametrize("text", ["1+", "(1", '"open', "[2]Gone!A1", "[2]!'x y'", "loop", "SUM(" * 500, "LAMBDA(x,x)(1)", "{1,2;3}"])
def test_bad_formulas_are_reported_not_raised(parser: Parser, text: str) -> None:
    assert isinstance(parser.parse(text, "Data", 1, 1), Unsupported)


def test_the_copy_shortcut_never_changes_a_tree(parser: Parser) -> None:
    """Parse each formula in two places, with and without help from earlier formulas."""
    texts = [
        "A1+B2", "$A1+B$2", "SUM(A1:B3)", "SUM(1:3)", "SUM(A:B)", "Q1!A1", "Q2!A1", "'Q1'!A1", "'Q2'!A1", '"A1"&A1',
        '"A2"&A1', "LOG10(A1)", "Data!A1", "Data!A2", "tax*A1", "SUM(Data:'My Sheet'!A1)", "Sales[@Qty]", "A1:A2",
        "Q1:Q2!A1", "Q2:Q3!A1", "XFE1", "a1+$b$2",
    ]  # fmt: skip
    for row, col in ((2, 2), (3, 2), (2, 3), (7, 9)):
        for text in texts:
            shared = parser.parse(text, "Data", row, col)
            assert shared == Parser(parser.book).parse(text, "Data", row, col), (text, row, col)
