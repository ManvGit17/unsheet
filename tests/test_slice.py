"""End to end: convert, run, compare. Also the rules against cheating."""

from __future__ import annotations

import ast
import json
import re
import subprocess
import sys
from pathlib import Path

import pytest

from unsheet.cli import main
from unsheet.project import odd_cells, project_files
from unsheet.reader import ErrorValue, read_workbook
from unsheet.verify import STATUSES, convert, same
from unsheet.writer import write_model

from .samples import ALL, budget, loan, sales
from .workbooks import Cells, build, disagreements


@pytest.mark.parametrize("name", ALL)
def test_every_cell_matches(tmp_path: Path, name: str) -> None:
    done = convert(read_workbook(build(tmp_path / "book.xlsx", ALL[name]())))
    counts = done.check.counts
    assert counts["match"] == sum(counts.values()) > 0, done.check.cells


@pytest.mark.parametrize("name", ALL)
def test_changed_inputs_agree_with_another_engine(tmp_path: Path, name: str) -> None:
    sheets = ALL[name]()
    done = convert(read_workbook(build(tmp_path / "book.xlsx", sheets)))
    assert disagreements(done, sheets) == []


def test_copied_formulas_become_one_line(tmp_path: Path) -> None:
    done = convert(read_workbook(build(tmp_path / "book.xlsx", sales(500))))
    assert "revenue = [units * unit_price for units, unit_price in zip(inputs.units, inputs.unit_price, strict=True)]" in (
        done.model.source
    )
    assert done.model.logic_lines <= 6


def test_running_balance_becomes_one_loop(tmp_path: Path) -> None:
    source = convert(read_workbook(build(tmp_path / "book.xlsx", loan(360)))).model.source
    assert source.count("for i in range(") == 1
    assert "opening_balance = [inputs.assumptions.loan_amount]" in source.replace("inputs.loan_amount", (
        "inputs.assumptions.loan_amount"))  # fmt: skip


def test_verifier_catches_a_wrong_answer(tmp_path: Path) -> None:
    path = build(tmp_path / "book.xlsx", sales(20), wrong={"Sales!D5": 12345.0})
    done = convert(read_workbook(path))
    assert [c.address for c in done.check.cells if c.status == "mismatch"] == ["Sales!D5"]
    assert main([str(path), "--check"]) == 1


def test_verifier_catches_wrong_code(tmp_path: Path) -> None:
    from unsheet.verify import judge, run_model

    book = read_workbook(build(tmp_path / "book.xlsx", sales(20)))
    model = write_model(book)
    model.source = model.source.replace("units * unit_price", "units * unit_price + 1e-3")
    assert judge(book, model, run_model(model)).counts["mismatch"] >= 20


@pytest.mark.parametrize("name", ALL)
def test_saved_answers_never_reach_the_code(tmp_path: Path, name: str) -> None:
    """Change every saved answer: the code must not change by one character."""
    path = build(tmp_path / "book.xlsx", ALL[name]())
    honest, poisoned = read_workbook(path), read_workbook(path)
    for sheet in poisoned.sheets:
        for cell in sheet.cells.values():
            if cell.formula is not None:
                cell.saved = 987654.321
    first, second = write_model(honest), write_model(poisoned)
    assert (first.source, first.helpers, first.lists) == (second.source, second.helpers, second.lists)


@pytest.mark.parametrize("name", ALL)
def test_no_saved_answer_appears_as_a_literal(tmp_path: Path, name: str) -> None:
    book = read_workbook(build(tmp_path / "book.xlsx", ALL[name]()))
    done = convert(book)
    typed = {c.constant for s in book.sheets for c in s.cells.values() if c.formula is None}
    in_formulas = {float(n) for s in book.sheets for c in s.cells.values() if c.formula
                   for n in re.findall(r"\d+\.?\d*", c.formula)}  # fmt: skip
    answers = {c.saved for c in done.check.cells if isinstance(c.saved, float)} - typed - in_formulas
    literals = {n.value for n in ast.walk(ast.parse(done.model.source)) if isinstance(n, ast.Constant)}
    in_lists = set(re.findall(r"-?\d+\.\d+", json.dumps(done.model.lists)))
    assert answers
    assert not answers & literals
    assert not {repr(a) for a in answers} & in_lists


def test_statuses_add_up_to_every_formula(tmp_path: Path) -> None:
    sheets = budget()
    sheets["Budget"] |= {"A20": "=TODAY()", "A21": "=A20+1", "A22": "=NOSUCHFUNCTION(1)", "A23": "=A22*2"}
    path = build(tmp_path / "book.xlsx", sheets, answers={f"Budget!A{r}": 1 for r in range(20, 24)})
    book = read_workbook(path)
    counts = convert(book).check.counts
    formulas = sum(c.formula is not None for s in book.sheets for c in s.cells.values())
    assert sum(counts[s] for s in STATUSES) == formulas
    assert counts["unsupported"] == 2
    assert counts["volatile"] in (0, 2)


@pytest.mark.parametrize(
    ("saved", "got", "expected"),
    [
        (1.0, 1.0 + 1e-10, True), (1.0, 1.0 + 1e-8, False), (1e12, 1e12 + 100, True), (1e12, 1e12 + 2000, False),
        (0, 1e-10, True), (0, 1e-8, False), (1, True, False), (True, True, True), ("a", "A", False),
        ("1", 1, False), (ErrorValue("#N/A"), {"e": "#N/A"}, True), (ErrorValue("#N/A"), {"e": "#REF!"}, False),
        (0, None, False), ("", "", True),
    ],
)  # fmt: skip
def test_comparison_is_strict(saved: object, got: object, expected: bool) -> None:
    assert same(saved, got) is expected  # type: ignore[arg-type]


def test_output_folder_stands_alone(tmp_path: Path) -> None:
    path = build(tmp_path / "loan model.xlsx", loan())
    out = tmp_path / "out"
    assert main([str(path), "-o", str(out)]) == 0
    assert "unsheet" not in re.sub(r'""".*?"""', "", (out / "model.py").read_text("utf-8"), flags=re.S)
    done = subprocess.run([sys.executable, "-m", "pytest", "-q", "-p", "no:cacheprovider", str(out)],
                          capture_output=True, text=True, cwd=out, check=False)  # fmt: skip
    assert done.returncode == 0, done.stdout


def test_will_not_overwrite_someone_elses_model(tmp_path: Path) -> None:
    path = build(tmp_path / "book.xlsx", sales(5))
    (tmp_path / "out").mkdir()
    (tmp_path / "out" / "model.py").write_text("print('mine')")
    assert main([str(path), "-o", str(tmp_path / "out")]) == 2
    assert (tmp_path / "out" / "model.py").read_text() == "print('mine')"


def test_a_grid_whose_header_and_row_label_share_a_name(tmp_path: Path) -> None:
    """The loop over rows and the loop over columns must not use one variable name for two things."""
    sheet: Cells = {"B2": "Going", "D3": "Going"}
    for c in "CDEF":
        sheet[f"{c}2"] = "CDEF".index(c) * 2 + 1
    for r in range(3, 7):
        sheet[f"A{r}"] = r
        sheet[f"B{r}"] = f"=A{r}*2"
        for c in "CDEF":
            sheet[f"{c}{r}"] = f"=IF({c}$2<$B{r},$B{r}-{c}$2,{c}$2)"
    path = tmp_path / "grid.xlsx"
    build(path, {"S": sheet})
    assert convert(read_workbook(path)).check.counts["match"] == 20


def test_a_long_range_used_twice_gets_a_name(tmp_path: Path) -> None:
    cells: Cells = {f"{c}{r}": f"=ROW()*{n}+{r % 3}" if r % 4 else f"x{r}" for n, c in enumerate("ABC", 1) for r in range(1, 25)}
    cells |= {"F1": "=VLOOKUP(\"x8\",A1:C24,2,FALSE)", "F3": "=VLOOKUP(\"x12\",A1:C24,3,FALSE)&\"!\"", "F5": "=SUM(C1:C24)-COUNT(A1:C24)"}  # fmt: skip
    done = convert(read_workbook(build(tmp_path / "book.xlsx", {"S": cells})))
    assert done.check.counts["match"] == len(done.check.cells)
    assert done.model.source.count("a1_to_a24 = ") == 1
    assert "lookup_exact('x8', a1_to_a24, " in done.model.source and "lookup_exact('x12', a1_to_a24, " in done.model.source


def test_the_report_lists_cells_that_break_a_pattern(tmp_path: Path) -> None:
    cells: Cells = {f"A{r}": r for r in range(1, 25)} | {f"B{r}": f"=A{r}*2" for r in range(1, 25)}
    cells |= {"B6": 99, "B16": "=A16*3"}
    done = convert(read_workbook(build(tmp_path / "book.xlsx", {"S": cells})))
    assert odd_cells(done.book) == [("S!B6", "a typed-in number instead of the formula"), ("S!B16", "a different formula")]
    text = project_files(done)["REPORT.md"]
    assert "## Worth checking" in text and "S\\!B16 | a different formula" in text


def test_a_second_run_keeps_an_edited_model(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    book, folder = build(tmp_path / "book.xlsx", {"S": {"A1": 2, "B1": "=A1*2"}}), tmp_path / "out"
    assert main([str(book), "-o", str(folder)]) == 0
    assert main([str(book), "-o", str(folder)]) == 0
    assert not list(folder.glob("model_edited*"))
    model = folder / "model.py"
    model.write_text(model.read_text(encoding="utf-8") + "# mine\n", encoding="utf-8")
    assert main([str(book), "-o", str(folder)]) == 0
    assert (folder / "model_edited_1.py").read_text(encoding="utf-8").endswith("# mine\n")
    assert "# mine" not in model.read_text(encoding="utf-8") and "model_edited_1.py" in capsys.readouterr().err
