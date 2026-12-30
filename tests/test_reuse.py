"""The generated code is used again and again, so one calculation must not disturb the next."""

import copy
import importlib.util
import sys
from pathlib import Path
from types import ModuleType

from unsheet.project import project_files, write_project
from unsheet.reader import read_workbook
from unsheet.verify import convert

from .workbooks import Cells, build, disagreements


def load(tmp_path: Path, sheets: dict[str, Cells]) -> ModuleType:
    folder = tmp_path / "out"
    write_project(project_files(convert(read_workbook(build(tmp_path / "book.xlsx", sheets)))), folder)
    sys.path.insert(0, str(folder))
    try:
        sys.modules.pop("excel_functions", None)
        spec = importlib.util.spec_from_file_location("model", folder / "model.py")
        assert spec and spec.loader
        module = importlib.util.module_from_spec(spec)
        sys.modules["model"] = module
        spec.loader.exec_module(module)
        return module
    finally:
        sys.path.remove(str(folder))


def test_calculating_twice_gives_the_same_answer(tmp_path: Path) -> None:
    """The first months are typed in and the rest continue them, so the list starts as a copy of an input."""
    cells: Cells = {"A1": "Sales", "B1": 100, "C1": 110, "D1": 125, "A2": "Growth", "B2": 0.1}
    cells |= {f"{c}1": f"=SUM({a}1:{b}1)/3*(1+$B$2)" for a, b, c in ("BDE", "CEF", "DFG", "EGH")}
    model = load(tmp_path, {"Plan": cells})
    inputs = model.Inputs()
    before = copy.deepcopy(inputs)
    first = model.calculate(inputs)
    assert inputs == before
    assert model.calculate(inputs) == first == model.calculate(model.Inputs())


def test_every_inputs_object_has_its_own_tables(tmp_path: Path) -> None:
    cells: Cells = {f"{c}{r}": r * 10 + ord(c) for c in "ABCDEFGH" for r in range(1, 30)}
    cells |= {f"J{r}": f"=VLOOKUP(A{r},A1:H29,8,FALSE)*SUMPRODUCT($A$1:$H$29,$A$1:$H$29)" for r in range(1, 4)}
    model = load(tmp_path, {"Data": cells})
    changed, fresh = model.Inputs(), model.Inputs()
    tables = [v for v in vars(changed).values() if isinstance(v, list) and isinstance(v[0], list)]
    assert tables, "this test needs a table among the inputs"
    tables[0][0][0] = -1
    assert vars(model.Inputs()) == vars(fresh) != vars(changed)


def test_a_result_that_differs_from_excel_is_marked_in_the_code(tmp_path: Path) -> None:
    path = build(tmp_path / "book.xlsx", {"S": {"A1": 2, "A2": 3, "B1": "=A1*2", "B2": "=A2*2"}}, wrong={"S!B2": 7})
    source = project_files(convert(read_workbook(path)))["model.py"]
    assert "[1 of 2 differ from Excel, see REPORT.md]" in source


def test_a_loop_that_starts_in_a_table_leaves_the_table_alone(tmp_path: Path) -> None:
    cells: Cells = {"A1": 1, "B1": 2, "C1": 3, "D1": 4, "A2": 2, "B2": 3, "C2": 4, "D2": 5}
    cells |= {"E1": "=SUM(A1:D1)", "F1": "=SUM(B1:E1)", "G1": "=SUM(C1:F1)", "I1": "=SUM(A1:D2)", "I2": "=SUM(A1:D1)"}
    done = convert(read_workbook(build(tmp_path / "check.xlsx", {"S": cells})))
    assert done.check.counts["match"] == 5
    model = load(tmp_path, {"S": cells})
    inputs = model.Inputs()
    before = copy.deepcopy(inputs)
    assert model.calculate(inputs) == model.calculate(inputs)
    assert inputs == before


def shop(scale: int) -> Cells:
    cells: Cells = {"A1": "Item", "B1": "Units", "C1": "Price", "D1": "Sales", "F1": "Total", "F2": "Average", "F3": "Share"}
    cells |= {f"A{r}": f"item {r}" for r in range(2, 8)} | {f"B{r}": r * scale for r in range(2, 8)}
    cells |= {f"C{r}": r + 0.5 for r in range(2, 8)} | {f"D{r}": f"=B{r}*C{r}" for r in range(2, 8)}
    return cells | {"G1": "=SUM(D2:D7)", "G2": "=G1/COUNT(D2:D7)", "G3": "=D2/G1"}


def test_sheets_with_the_same_formulas_share_one_function(tmp_path: Path) -> None:
    sheets = {"North": shop(1), "South": shop(3), "West": shop(5), "All": {"A1": "=North!G1+South!G1+West!G1"}}
    done = convert(read_workbook(build(tmp_path / "check.xlsx", sheets)))
    assert done.check.counts["match"] == len(done.check.cells) == 28
    assert "return north(replace(inputs, north=inputs.south))" in done.model.source
    assert "class South:" not in done.model.source
    assert disagreements(done, sheets) == []
    model = load(tmp_path, sheets)
    inputs = model.Inputs()
    inputs.south.units[0] = 1000
    changed, plain = model.calculate(inputs), model.calculate(model.Inputs())
    assert changed.north == plain.north and changed.west == plain.west
    assert changed.south.total == plain.south.total + (1000 - 6) * 2.5


def test_a_sheet_with_one_other_formula_keeps_its_own_function(tmp_path: Path) -> None:
    sheets = {"North": shop(1), "South": shop(3) | {"G2": "=G1/6"}}
    done = convert(read_workbook(build(tmp_path / "check.xlsx", sheets)))
    assert "replace" not in done.model.source and "class South:" in done.model.source
