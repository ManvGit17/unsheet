"""Workbooks laid out the way companies lay them out. All names and numbers are invented."""

from __future__ import annotations

from ..workbooks import Cells

MONTHS = ("Jan", "Feb", "Mar", "Apr", "May", "Jun")


def _put(cells: Cells, row: int, first: str, *values: object) -> None:
    """Write values along a row, starting in a column. None leaves a gap."""
    for offset, value in enumerate(values):
        if value is not None:
            cells[f"{chr(ord(first) + offset)}{row}"] = value


def invoices() -> dict[str, Cells]:
    cells: Cells = {"A1": "Open invoices"}
    _put(cells, 3, "A", "Invoice #", "Customer", "Quantity", "Unit Price ($)", "Net amount", "VAT", "Gross amount")
    for r in range(4, 24):
        _put(cells, r, "A", f"INV-{r}", ["Ash Ltd", "Birch plc", "Cedar GmbH"][r % 3], r % 7 + 1, 10 + r * 1.5,
             f"=C{r}*D{r}", f"=E{r}*$J$3", f"=E{r}+F{r}")  # fmt: skip
    _put(cells, 24, "A", "Total", None, "=SUM(C4:C23)", None, "=SUM(E4:E23)", "=SUM(F4:F23)", "=SUM(G4:G23)")
    _put(cells, 3, "I", "VAT rate:", 0.2)
    _put(cells, 4, "I", "Largest invoice", "=MAX(G4:G23)")
    return {"Invoices": cells}


def headers() -> dict[str, Cells]:
    """Three header rows: a group, a name and a unit."""
    cells: Cells = {"A1": "Energy purchases 2024"}
    _put(cells, 3, "B", "Gas", None, None, "Power", None, None)
    _put(cells, 4, "A", "Month", "Volume", "Price", "Cost", "Volume", "Price", "Cost")
    _put(cells, 5, "B", "MWh", "(GBP/MWh)", "(GBP)", "MWh", "(GBP/MWh)", "(GBP)")
    for i, month in enumerate(MONTHS):
        r = 6 + i
        _put(cells, r, "A", month, 100 + i, 20 + i / 2, f"=B{r}*C{r}", 60 + i * 2, 70 - i, f"=E{r}*F{r}")
    _put(cells, 12, "A", "Total", "=SUM(B6:B11)", None, "=SUM(D6:D11)", "=SUM(E6:E11)", None, "=SUM(G6:G11)")
    return {"Energy": cells}


def sections() -> dict[str, Cells]:
    """The same row labels again and again under different section titles."""
    cells: Cells = {"A1": "Profit and loss"}
    _put(cells, 2, "B", *MONTHS, "Total")
    rows = {4: "Product", 5: "Services", 9: "Product", 10: "Services"}
    cells |= {"A3": "Revenue", "A6": "Total", "A8": "Direct costs", "A11": "Total", "A13": "Gross profit"}
    for r, label in rows.items():
        _put(cells, r, "A", label, *(r * 10 + i for i in range(6)), f"=SUM(B{r}:G{r})")
    for c in "BCDEFGH":
        cells[f"{c}6"] = f"={c}4+{c}5"
        cells[f"{c}11"] = f"={c}9+{c}10"
        cells[f"{c}13"] = f"={c}6-{c}11"
    return {"P&L": cells}


def years() -> dict[str, Cells]:
    """Years across the top, typed in as numbers."""
    cells: Cells = {"A1": "Five year plan"}
    _put(cells, 3, "A", None, *range(2024, 2029))
    _put(cells, 4, "A", "Customers", 1000, *(f"={c}4*(1+{d}5)" for c, d in zip("BCDE", "CDEF")))
    _put(cells, 5, "A", "Growth", None, 0.1, 0.08, 0.06, 0.05)
    _put(cells, 6, "A", "Revenue per customer", 12, 12.5, 13, 13.5, 14)
    _put(cells, 7, "A", "Revenue", *(f"={c}4*{c}6" for c in "BCDEF"))
    _put(cells, 8, "A", "Discount factor", *(f"=1/(1+$B$11)^({c}3-$B$3)" for c in "BCDEF"))
    _put(cells, 11, "A", "Discount rate", 0.09)
    _put(cells, 12, "A", "Net present value", "=SUMPRODUCT(B7:F7,B8:F8)")
    _put(cells, 13, "A", "Growth 2024 to 2028", "=F7/B7-1")
    return {"Plan": cells}


def side_by_side() -> dict[str, Cells]:
    """Two loans next to each other with the same headers."""
    cells: Cells = {"A1": "Car loan", "F1": "Home loan"}
    for first, balance in (("A", 9000), ("F", 200000)):
        a, b, c, d = (chr(ord(first) + n) for n in range(4))
        _put(cells, 2, first, "Month", "Balance", "Rate", "Interest")
        for i in range(8):
            r = 3 + i
            _put(cells, r, first, i + 1, balance - i * 500, 0.04 + i / 1000, f"={b}{r}*{c}{r}/12")
        _put(cells, 12, first, "Total", None, None, f"=SUM({d}3:{d}10)")
        assert a
    return {"Loans": cells}


def assumptions() -> dict[str, Cells]:
    """A key and value block with section titles, units, notes and one very long label."""
    cells: Cells = {"A1": "ASSUMPTIONS"}
    _put(cells, 3, "A", "Debt")
    _put(cells, 4, "A", "Amount", "USD", 50000)
    _put(cells, 5, "A", "Rate %", "%", 0.05)
    _put(cells, 7, "A", "Equity")
    _put(cells, 8, "A", "Amount", "USD", 30000)
    _put(cells, 9, "A", "Rate %", "%", 0.11)
    _put(cells, 11, "A", "Tax")
    _put(cells, 12, "A", "The corporate tax rate that we should apply to the profits of the group", "%", 0.25)
    _put(cells, 14, "A", "Results")
    _put(cells, 15, "A", "Total capital", "USD", "=C4+C8")
    _put(cells, 16, "A", "WACC (after tax):", "%", "=C4/C15*C5*(1-C12)+C8/C15*C9")
    return {"Assumptions": cells}


def labels_right() -> dict[str, Cells]:
    """Values first, their labels after them."""
    cells: Cells = {"A1": "Mortgage check"}
    _put(cells, 3, "A", 250000, "House price")
    _put(cells, 4, "A", 50000, "Deposit")
    _put(cells, 5, "A", "=A3-A4", "Loan needed")
    _put(cells, 6, "A", "=A5/A3", "Loan to value")
    return {"Check": cells}


def bare() -> dict[str, Cells]:
    """Numbers and formulas with no words at all."""
    cells: Cells = {}
    for r in range(1, 11):
        _put(cells, r, "A", r * 3, r + 0.5, f"=A{r}*B{r}")
    cells |= {"E1": "=SUM(C1:C10)", "E2": "=E1/10"}
    return {"Sheet1": cells}


def german() -> dict[str, Cells]:
    cells: Cells = {}
    _put(cells, 1, "A", "Straße", "Fläche (m²)", "Miete/m²", "Jahresmiete", "Übergröße")
    for r in range(2, 9):
        _put(cells, r, "A", f"Weg {r}", 40 + r * 3, 9.5 + r / 4, f"=B{r}*C{r}*12", f'=IF(B{r}>55,"ja","nein")')
    _put(cells, 10, "A", "Summe", None, None, "=SUM(D2:D8)")
    return {"Mietübersicht": cells}


def japanese() -> dict[str, Cells]:
    """No label can become a Python name, so the comments have to carry them."""
    cells: Cells = {}
    _put(cells, 1, "A", "商品", "数量", "単価", "売上")
    for r in range(2, 9):
        _put(cells, r, "A", "りんご", r, r * 100, f"=B{r}*C{r}")
    _put(cells, 10, "A", "合計", None, None, "=SUM(D2:D8)")
    _put(cells, 11, "A", "消費税率", 0.1, None, "=D10*B11")
    return {"売上表": cells}


def named() -> dict[str, Cells]:
    cells: Cells = {"A1": "FX", "B1": 1.17}
    _put(cells, 3, "A", "Item", "P (EUR)", "P (USD)")
    for r in range(4, 10):
        _put(cells, r, "A", f"Part {r}", r * 2.5, f"=B{r}*$B$1")
    return {"Price list": cells}


NAMES = {"named": {"EurToUsd": "'Price list'!$B$1", "EuroPrices": "'Price list'!$B$4:$B$9"}}
ALL = {f.__name__: f for f in (
    invoices, headers, sections, years, side_by_side, assumptions, labels_right, bare, german, japanese, named,
)}  # fmt: skip
