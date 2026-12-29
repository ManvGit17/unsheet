"""Three synthetic workbooks used across the tests. All names and numbers are invented."""

from __future__ import annotations

from .workbooks import Cells


def sales(rows: int = 200) -> dict[str, Cells]:
    cells: Cells = {"A1": "Region", "B1": "Units", "C1": "Unit price", "D1": "Revenue", "E1": "Size"}
    for r in range(2, rows + 2):
        cells[f"A{r}"] = ["North", "South", "East", "West"][r % 4]
        cells[f"B{r}"] = (r * 7) % 50 + 1
        cells[f"C{r}"] = round(3 + (r * 13 % 17) / 4, 2)
        cells[f"D{r}"] = f"=B{r}*C{r}"
        cells[f"E{r}"] = f'=IF(D{r}>150,"large","small")'
    end = rows + 1
    cells |= {"G1": "Total revenue", "H1": f"=SUM(D2:D{end})", "G2": "Total units", "H2": f"=SUM(B2:B{end})",
              "G3": "Average price", "H3": "=H1/H2"}  # fmt: skip
    return {"Sales": cells}


def loan(months: int = 24) -> dict[str, Cells]:
    inputs: Cells = {"A1": "Loan amount", "B1": 20000, "A2": "Annual rate", "B2": 0.06,
                     "A3": "Monthly payment", "B3": 900}  # fmt: skip
    table: Cells = {"A1": "Month", "B1": "Opening balance", "C1": "Interest", "D1": "Principal",
                    "E1": "Closing balance"}  # fmt: skip
    for m in range(1, months + 1):
        r = m + 1
        table[f"A{r}"] = m
        table[f"B{r}"] = "=Assumptions!$B$1" if m == 1 else f"=E{r - 1}"
        table[f"C{r}"] = f"=B{r}*Assumptions!$B$2/12"
        table[f"D{r}"] = f"=Assumptions!$B$3-C{r}"
        table[f"E{r}"] = f"=B{r}-D{r}"
    summary: Cells = {"A1": "Total interest", "B1": f"=SUM(Schedule!C2:C{months + 1})",
                      "A2": "Final balance", "B2": f"=Schedule!E{months + 1}",
                      "A3": "Paid off", "B3": '=IF(B2<=0,"yes","no")'}  # fmt: skip
    return {"Assumptions": inputs, "Schedule": table, "Summary": summary}


def budget() -> dict[str, Cells]:
    """Lines down the side, months across the top: the usual shape of a finance sheet."""
    cells: Cells = {"A1": "Budget", "A3": "Gas sales", "A4": "Power sales", "A5": "Total sales",
                    "A6": "Costs", "A7": "Margin", "A8": "Margin %", "A10": "Growth", "B10": 0.02,
                    "N2": "Year"}  # fmt: skip
    for i in range(12):
        c, prev = chr(66 + i), chr(65 + i)
        cells[f"{c}2"] = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"][i]
        cells[f"{c}3"] = 100 if i == 0 else f"={prev}3*(1+$B$10)"
        cells[f"{c}4"] = 80 + i * 3
        cells[f"{c}5"] = f"=SUM({c}3:{c}4)"
        cells[f"{c}6"] = 70 + (i * 5) % 9
        cells[f"{c}7"] = f"={c}5-{c}6"
        cells[f"{c}8"] = f"={c}7/{c}5"
    for r in range(3, 8):
        cells[f"N{r}"] = f"=SUM(B{r}:M{r})"
    cells["N8"] = "=N7/N5"
    return {"Budget": cells}


ALL = {"sales": sales, "loan": loan, "budget": budget}
