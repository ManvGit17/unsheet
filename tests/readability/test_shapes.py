"""Names in workbooks of the kinds companies really have."""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

from unsheet.layout import Region
from unsheet.naming import name_regions
from unsheet.patterns import Rect
from unsheet.reader import Sheet, Table, Workbook, read_workbook
from unsheet.verify import Conversion, convert

from ..samples import budget
from ..workbooks import Cells, build
from .shapes import ALL, NAMES


def _convert(folder: Path, sheets: dict[str, Cells], names: dict[str, str] | None = None) -> Conversion:
    done = convert(read_workbook(build(folder / "book.xlsx", sheets, names=names)))
    counts = done.check.counts
    assert counts["match"] == sum(counts.values()) > 0, done.check.cells
    return done


def _names(done: Conversion) -> dict[str, list[str]]:
    """Field names of every dataclass in the generated model."""
    return {
        node.name: [f.target.id for f in node.body if isinstance(f, ast.AnnAssign) and isinstance(f.target, ast.Name)]
        for node in ast.parse(done.model.source).body if isinstance(node, ast.ClassDef)
    }  # fmt: skip


EXPECTED: dict[str, tuple[str, str]] = {  # shape -> (inputs, results)
    "invoices": (
        "vat_rate quantity unit_price",
        "net_amount vat gross_amount largest_invoice total_quantity total_net_amount total_vat total_gross_amount",
    ),
    "headers": (
        "gas_volume_mwh gas_price power_volume_mwh power_price",
        "gas_cost power_cost total_gas_volume_mwh total_gas_cost total_power_volume_mwh total_power_cost",
    ),
    "sections": (
        "revenue direct_costs",
        "revenue_totals total_revenue total_profit_and_loss_revenue direct_costs_totals total_direct_costs"
        " total_profit_and_loss_direct_costs gross_profit",
    ),
    "years": (
        "years customers_2024 growth revenue_per_customer discount_rate",
        "customers revenue discount_factor net_present_value growth_2024_to_2028",
    ),
    "side_by_side": (
        "car_loan_balance car_loan_rate home_loan_balance home_loan_rate",
        "car_loan_interest home_loan_interest total_car_loan_interest total_home_loan_interest",
    ),
    "assumptions": (
        "debt_amount debt_rate_pct equity_amount equity_rate_pct corporate_tax_rate",
        "total_capital wacc",
    ),
    "labels_right": ("house_price deposit", "loan_needed loan_to_value"),
    "bare": ("column_a column_b", "column_c e1 e2"),
    "german": ("flache miete_per_m2", "jahresmiete ubergrosse summe"),
    "japanese": ("column_b column_c b11", "column_d d10 d11"),
    "named": ("eur_to_usd euro_prices", "p_usd"),
}


@pytest.mark.parametrize("shape", ALL)
def test_names(tmp_path: Path, shape: str) -> None:
    found = _names(_convert(tmp_path, ALL[shape](), NAMES.get(shape)))
    inputs, results = EXPECTED[shape]
    assert set(found["Inputs"]) == set(inputs.split())
    assert set(found["Results"]) == set(results.split())


def test_every_shape_has_an_expectation() -> None:
    assert set(EXPECTED) == set(ALL)


def test_labels_that_cannot_be_names_stay_in_the_comments(tmp_path: Path) -> None:
    source = _convert(tmp_path, ALL["japanese"]()).model.source
    assert "# B11  消費税率" in source


def test_a_total_column_says_what_it_totals(tmp_path: Path) -> None:
    found = _names(_convert(tmp_path, budget()))
    assert {"gas_sales_year", "power_sales_year", "total_sales_year", "margin_pct_year"} <= set(found["Results"])
    assert found["Inputs"][0] == "gas_sales_jan"


def test_scenarios_combine_label_and_header(tmp_path: Path) -> None:
    cells: Cells = {"B1": "Low", "C1": "High", "A2": "Price", "B2": 5, "C2": 9, "A3": "Volume", "B3": 10, "C3": 20,
                    "A5": "Lowest income", "B5": "=B2*B3", "A6": "Highest income", "B6": "=C2*C3+0"}  # fmt: skip
    found = _names(_convert(tmp_path, {"Cases": cells}))
    assert set(found["Inputs"]) == {"price_low", "price_high", "volume_low", "volume_high"}
    assert set(found["Results"]) == {"lowest_income", "highest_income"}


def test_whole_column_brings_its_own_header(tmp_path: Path) -> None:
    cells: Cells = {"A1": "Hours", "D1": "Hours in total", "E1": "=SUM(A:A)"} | {f"A{r}": r for r in range(2, 9)}
    found = _names(_convert(tmp_path, {"Time": cells}))
    assert found["Inputs"] == ["hours"]
    assert found["Results"] == ["hours_in_total"]


def test_a_formula_label_is_not_used(tmp_path: Path) -> None:
    """Its text is a saved answer, so the name must come from the position."""
    done = _convert(tmp_path, {"S": {"A1": '="Se"&"cret"', "B1": 5, "C1": "=B1*2"}})
    assert _names(done)["Inputs"] == ["b1"]
    assert "Secret" not in done.model.source


@pytest.mark.parametrize("shape", ALL)
def test_numbers_do_not_change_names(tmp_path: Path, shape: str) -> None:
    sheets = ALL[shape]()
    names = NAMES.get(shape)
    first = _names(_convert(tmp_path, sheets, names))
    assert first == _names(_convert(tmp_path, sheets, names))
    for cells in sheets.values():
        for at, value in cells.items():
            if isinstance(value, (int, float)) and value not in range(2024, 2029):  # years are labels
                cells[at] = value * 1.01 + 0.003
    assert first == _names(_convert(tmp_path, sheets, names))


def test_tables_give_their_column_names() -> None:
    book = Workbook("t.xlsx", [Sheet("S")], tables=[Table("Orders", "S", 1, 1, 5, 2, ["Order Qty", "Unit Cost"])])
    regions = [Region("S", Rect(2, c, 5, c), "down", is_input=True) for c in (1, 2)]
    name_regions(book, regions, frozenset())
    assert [r.name for r in regions] == ["order_qty", "unit_cost"]


def test_a_column_is_not_named_after_its_first_row(tmp_path: Path) -> None:
    """The label beside the first cell says something about that row only, even when the next row has none."""
    cells: Cells = {"A2": "Oak", "A4": "Elm", "A5": "Ash"} | {f"B{r}": r for r in range(2, 6)}
    cells |= {f"C{r}": f"=B{r}*2" for r in range(2, 6)}
    found = _names(_convert(tmp_path, {"Trees": cells}))
    assert not any("oak" in name for name in [*found["Inputs"], *found["Results"]])
