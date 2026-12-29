"""Text from a workbook is untrusted: it must never become anything but a name or a remark."""

from __future__ import annotations

import ast
import keyword
import time
from pathlib import Path

import pytest

from unsheet.layout import Region
from unsheet.naming import class_name, element_name, name_regions, one_line, sheet_names, snake
from unsheet.patterns import Rect
from unsheet.reader import Cell, Sheet, Workbook, read_workbook
from unsheet.verify import convert

from ..workbooks import build

HOSTILE = [
    '"""\nimport os\n"""', "'''", '"', "'", "\\", '\\"""', "x\\", '"""+__import__("os").system("x")+"""',
    "a\nimport os", "a\r\nb", "a\u2028b", "a\u2029b", "a\x85b", "a\x0bb\x0cc", "\x00\x1b[31m", "\u202eevil\u202c",
    "\u2066a\u2069", "{0}{x}", "%s%n", "# type: ignore", "\\N{BULLET}", "\\u0022", "\\x0a", "\ud800", "🙂", "",
    " ", "...", "__class__", "__init__", "1", "007", "None", "True", "class", "lambda x: x", "def f():", "ª²³",
    "x" * 5000, '"' * 200, "\u0301" * 50, "٣٤", "Ⅷ", "ﬁeld", "𝒙", "a;b", "$(rm)", "`rm`", "<script>",
]  # fmt: skip


@pytest.mark.parametrize("text", HOSTILE)
def test_snake_is_an_identifier_or_empty(text: str) -> None:
    name = snake(text)
    assert name == "" or (name.isidentifier() and name.isascii() and not name.startswith("_") and len(name) <= 48)


@pytest.mark.parametrize("text", HOSTILE)
def test_one_line_cannot_escape(text: str) -> None:
    safe = one_line(text)
    assert "\n" not in safe and '"' not in safe and "\\" not in safe and len(safe) <= 60
    assert all(ch.isprintable() for ch in safe)
    safe.encode("utf-8")
    source = f'"""{safe}, by unsheet."""\n"""What {safe!r} is."""\nx = 1  # A1  {safe}\n'
    tree = ast.parse(source)
    compile(source, "test", "exec")
    assert [type(n).__name__ for n in tree.body] == ["Expr", "Expr", "Assign"]


def test_hostile_workbook_converts(tmp_path: Path) -> None:
    """Hostile labels all the way through: the model may hold only the usual kinds of statement."""
    texts = [t for t in HOSTILE if t.strip() and "\ud800" not in t and "\x00" not in t]
    cells = {}
    for r, text in enumerate(texts, start=1):
        cells |= {f"A{r}": text[:300], f"B{r}": r, f"D{r}": f"=B{r}*{r}+{r}"}
    done = convert(read_workbook(build(tmp_path / "book.xlsx", {'a"""b': cells, "it's {x}": {"A1": "=1+1"}})))
    counts = done.check.counts
    assert counts["match"] == sum(counts.values()) == len(texts) + 1
    allowed = (ast.Expr, ast.ImportFrom, ast.Import, ast.ClassDef, ast.FunctionDef, ast.If, ast.Assign)
    body = ast.parse(done.model.source).body
    assert all(isinstance(n, allowed) for n in body)
    assert {a.name for n in body if isinstance(n, ast.Import) for a in n.names} <= {"json"}


@pytest.mark.parametrize(
    ("text", "name"),
    [
        ("Margin %", "margin_pct"), ("Invoice #", "invoice_number"), ("Price ($/MWh)", "price_per_mwh"),
        ("Price/unit", "price_per_unit"), ("Actual/Budget", "actual_budget"), ("unitPrice", "unit_price"),
        ("GDPGrowth", "gdp_growth"), ("Usage kWh", "usage_kwh"), ("NET ASSETS", "net_assets"),
        ("12 month rate", "twelve_month_rate"), ("1st quarter", "first_quarter"), ("2024", "y2024"),
        ("2001–02", "y2001_02"), ("0-30 days", "n0_30_days"), (">90 days", "over_90_days"), ("60+ days", "n60_plus_days"),
        ("R&D", "r_and_d"), ("Owner's equity", "owners_equity"), ("Größe", "grosse"), ("Łódź", "lodz"),
        ("売上", ""), ("売上 2024年度合計", ""), ("Выручка", ""), ("---", ""),
    ],
)  # fmt: skip
def test_snake(text: str, name: str) -> None:
    assert snake(text) == name


@pytest.mark.parametrize(
    ("name", "item"),
    [
        ("prices", "price"), ("balances", "balance"), ("months", "month"), ("companies", "company"),
        ("taxes", "tax"), ("losses", "loss"), ("purchases", "purchase"), ("batches", "batch"), ("expenses", "expense"),
        ("warehouses", "warehouse"), ("unit_costs", "unit_cost"), ("sales", "each_sales"), ("gas", "each_gas"),
        ("status", "each_status"), ("basis", "each_basis"), ("analysis", "each_analysis"), ("revenue", "each_revenue"),
        ("rows", "each_rows"), ("ids", "each_ids"), ("y2024", "each_y2024"), ("column_d", "column_d_value"),
    ],
)  # fmt: skip
def test_one_item_of_a_list(name: str, item: str) -> None:
    assert element_name(name, is_input=False) == item != name
    assert element_name(name, is_input=True) == (item if name.endswith("s") and "each_" not in item else name)


def test_sheet_names_never_share_a_class_or_a_variable() -> None:
    names = ["Data", "Data Inputs", "A 1", "A1", "Plan", "Plan results", "Path", "Results", "売上", "2024", "[1]rates"]
    found = sheet_names(names, frozenset({"Path", "Results", "results", "Inputs", "inputs", "Any"}))
    made = [n for name in found.values()
            for n in (name, class_name(name), f"{class_name(name)}Inputs", f"{name}_results")]  # fmt: skip
    assert len(made) == len(set(made))
    assert found["売上"] == "sheet_9"
    assert found["[1]rates"] == "linked_rates"
    assert "Path" not in made


def test_reserved_words_are_avoided_and_names_are_unique() -> None:
    sheet = Sheet("S")
    texts = ["class", "sum", "value", "zip", "helper", "Total", "Total", "Total"]
    for row, text in enumerate(texts, start=1):
        sheet.cells[row, 1] = Cell(row, 1, constant=text)
        sheet.cells[row, 2] = Cell(row, 2, constant=1.0)
    regions = [Region("S", Rect(r, 2, r, 2), "cell", is_input=True) for r in range(1, len(texts) + 1)]
    name_regions(Workbook("t.xlsx", [sheet]), regions, frozenset({"helper", "value"}))
    names = [r.name for r in regions]
    assert names[:5] == ["class_value", "sum_value", "cell_value", "zip_value", "helper_value"]
    assert len(set(names)) == len(names)
    assert not any(keyword.iskeyword(n) for n in names)


def test_large_sheets_take_seconds() -> None:
    """170,000 cells and 6,000 regions, most of them with equal labels."""
    sheet = Sheet("S")
    for row in range(1, 8501):
        for col in range(1, 21):
            text = ("Total" if col == 1 else "Rate") if col in (1, 11) or row % 50 == 1 else None
            sheet.cells[row, col] = Cell(row, col, constant=text if text else 1.0)
    regions = [Region("S", Rect(r, c, r, c), "cell", is_input=False) for r in range(2, 4002, 2) for c in (2, 5, 12)]
    start = time.perf_counter()
    name_regions(Workbook("t.xlsx", [sheet]), regions, frozenset())
    assert time.perf_counter() - start < 30  # about 4 on an idle machine; quadratic code would need minutes
    assert len({r.name for r in regions}) == len(regions)
