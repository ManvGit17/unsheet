"""SUBTOTAL leaves out other subtotals and rows hidden by a filter. Answers follow Microsoft's description."""

from pathlib import Path

import xlsxwriter

from unsheet.reader import read_workbook
from unsheet.verify import convert


def test_nested_subtotals_are_counted_once(tmp_path: Path) -> None:
    path = tmp_path / "nested.xlsx"
    with xlsxwriter.Workbook(path) as book:
        sheet = book.add_worksheet("Data")
        for row, (a, b) in enumerate([(1, 10), (2, 20)]):
            sheet.write_row(row, 0, [a, b])
        sheet.write_formula("A3", "=SUBTOTAL(9,A1:A2)", None, 3)
        sheet.write_formula("B3", "=SUBTOTAL(9,B1:B2)", None, 30)
        sheet.write_row(3, 0, [3, 30])
        sheet.write_row(4, 0, [4, 40])
        sheet.write_formula("A6", "=SUBTOTAL(9,A4:A5)", None, 7)
        sheet.write_formula("B6", "=SUBTOTAL(9,B4:B5)", None, 70)
        sheet.write_formula("A7", "=SUBTOTAL(9,A1:A6)", None, 10)
        sheet.write_formula("B7", "=SUBTOTAL(9,B1:B6)", None, 100)
        sheet.write_formula("A8", "=SUBTOTAL(1,A1:B6)", None, 110 / 8)
        sheet.write_formula("A9", "=SUBTOTAL(9,A3)", None, 0)
    done = convert(read_workbook(path))
    assert done.check.counts == {"match": 8, "mismatch": 0, "unsupported": 0, "volatile": 0}, done.model.source


def test_filtered_rows_are_left_out_and_hidden_rows_only_by_109(tmp_path: Path) -> None:
    path = tmp_path / "filter.xlsx"
    with xlsxwriter.Workbook(path) as book:
        for name, filtered in (("Filter", True), ("Hidden", False)):
            sheet = book.add_worksheet(name)
            sheet.write_row(0, 0, ["Kind", "Amount"])
            for row, (kind, amount) in enumerate([("a", 1), ("b", 2), ("a", 4), ("b", 8)], start=1):
                sheet.write_row(row, 0, [kind, amount])
                if kind == "b":
                    sheet.set_row(row, None, None, {"hidden": True})
            if filtered:
                sheet.autofilter("A1:B5")
                sheet.filter_column("A", "x == a")
            sheet.write_formula("B7", "=SUBTOTAL(9,B2:B5)", None, 5 if filtered else 15)
            sheet.write_formula("B8", "=SUBTOTAL(109,B2:B5)", None, 5)
            sheet.write_formula("B9", "=SUM(B2:B5)", None, 15)
    done = convert(read_workbook(path))
    assert done.check.counts == {"match": 6, "mismatch": 0, "unsupported": 0, "volatile": 0}, done.model.source


def test_conditional_totals_with_ranges_of_other_sizes(tmp_path: Path) -> None:
    path = tmp_path / "sums.xlsx"
    with xlsxwriter.Workbook(path) as book:
        one, two = book.add_worksheet("One"), book.add_worksheet("Two")
        for row, (key, amount) in enumerate([("x", 1), ("y", 2), ("x", 4)]):
            one.write(row, 0, key)
            two.write(row, 1, amount)
        two.write(9, 1, 100)
        one.write_formula("D1", '=SUMIF(A1:A3,"x",Two!B1)', None, 5)
        one.write_formula("D2", '=SUMIF(A1:A3,"x",Two!B1:B9)', None, 5)
        one.write_formula("D3", '=SUMIFS(Two!B:B,A:A,"x")', None, 5)
        one.write_formula("D4", '=COUNTIFS(A:A,"x",Two!B:B,">1")', None, 1)
    done = convert(read_workbook(path))
    assert done.check.counts == {"match": 4, "mismatch": 0, "unsupported": 0, "volatile": 0}, done.model.source
