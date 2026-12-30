"""Damaged and hostile workbooks: a clear error or a correct answer, never a traceback or a wrong number."""

import re
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest
import xlsxwriter

from unsheet.project import project_files
from unsheet.reader import ErrorValue, WorkbookError, read_workbook
from unsheet.verify import MATCH, UNSUPPORTED, convert, same

from .workbooks import Cells, build

SHEET = "xl/worksheets/sheet1.xml"


def patched(tmp_path: Path, cells: Cells, changes: dict[str, tuple[str, str]]) -> Path:
    """A workbook with some of its XML replaced."""
    source = build(tmp_path / "good.xlsx", {"S": cells})
    path = tmp_path / "bad.xlsx"
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(path, "w") as new:
        for name in old.namelist():
            data = old.read(name).decode()
            if name in changes:
                before, after = changes[name]
                assert re.search(before, data), data[:2000]
                data = re.sub(before, after, data, count=1)
            new.writestr(name, data)
    return path


def test_defined_names_that_look_like_cells_are_not_copies(tmp_path: Path) -> None:
    cells: Cells = {"A1": 2, "A2": 3, "D1": 10, "D2": 100, "B1": "=YTD_1*A1", "B2": "=YTD_2*A2"}
    names = {"YTD_1": "S!$D$1", "YTD_2": "S!$D$2"}
    source = build(tmp_path / "good.xlsx", {"S": cells}, answers={"S!B1": 20, "S!B2": 300}, names=names)
    path = tmp_path / "names.xlsx"
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(path, "w") as new:  # the library refuses YTD1, Excel allows it
        for name in old.namelist():
            new.writestr(name, old.read(name).replace(b"YTD_", b"YTD"))
    done = convert(read_workbook(path))
    assert len(done.check.cells) == 2
    assert done.check.counts[MATCH] == 2


def test_typed_in_values_of_a_huge_range_are_kept(tmp_path: Path) -> None:
    cells: Cells = {"A1": 1, "B2": 2, "C3": 4, "D600000": 8, "F1": "=SUM(A1:D600000)"}
    done = convert(read_workbook(build(tmp_path / "b.xlsx", {"S": cells}, answers={"S!F1": 15})))
    assert done.check.counts[MATCH] == 1


@pytest.mark.parametrize("terms", [390, 1500])
def test_very_long_formulas(tmp_path: Path, terms: int) -> None:
    formula = "=" + "+".join(["A1"] * terms)
    done = convert(read_workbook(build(tmp_path / "b.xlsx", {"S": {"A1": 2, "B1": formula}}, answers={"S!B1": 2 * terms})))
    assert done.check.counts[MATCH if terms == 390 else UNSUPPORTED] == 1


def test_numbers_that_are_not_finite_never_match() -> None:
    assert not same(float("inf"), 5) and not same(5, float("inf")) and not same(float("nan"), float("nan"))


def test_a_shared_formula_number_used_twice(tmp_path: Path) -> None:
    cells: Cells = {"A1": 1, "A2": 2, "A3": 3, "A4": 4, "B1": "=A1*2", "B2": "=A2*2", "B3": "=A3*5", "B4": "=A4*5"}
    path = tmp_path / "shared.xlsx"
    source = build(tmp_path / "good.xlsx", {"S": cells})
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(path, "w") as new:
        for name in old.namelist():
            data = old.read(name).decode()
            if name == SHEET:
                data = data.replace("<f>A1*2</f>", '<f t="shared" ref="B1:B2" si="0">A1*2</f>')
                data = data.replace("<f>A2*2</f>", '<f t="shared" si="0"/>')
                data = data.replace("<f>A3*5</f>", '<f t="shared" ref="B3:B4" si="0">A3*5</f>')
                data = data.replace("<f>A4*5</f>", '<f t="shared" si="0"/>')
            new.writestr(name, data)
    assert convert(read_workbook(path)).check.counts[MATCH] == 4


@pytest.mark.parametrize(
    "change",
    [
        {SHEET: ('r="A1"', 'r="A99999999"')},
        {SHEET: ('r="A1"', 'r="ZZZ1"')},
        {SHEET: ('<row r="1"', '<row r="-4"')},
        {"xl/workbook.xml": ("<sheets>", '<sheets><sheet name="S" sheetId="9" r:id="rId1"/>')},
    ],
)  # fmt: skip
def test_impossible_files_give_a_clear_error(tmp_path: Path, change: dict[str, tuple[str, str]]) -> None:
    cells: Cells = {"A1": 5, "B1": "=A1+1"}
    if "<row" in str(change):
        change = {SHEET: ('<row r="1"[^>]*><c r="A1"', '<row r="-4"><c')}
    with pytest.raises(WorkbookError):
        read_workbook(patched(tmp_path, cells, change))


@pytest.mark.parametrize(
    "change",
    [
        {SHEET: ('r="A1"', 'r="A1" s="-5"')},
        {SHEET: ("<v>5</v>", "<v>1e999</v>")},
        {SHEET: ("<v>5</v>", "<v>nan</v>")},
        {"xl/workbook.xml": ("</sheets>", '</sheets><definedNames><definedName name="x" localSheetId="-9">S!A1</definedName></definedNames>')},
    ],
)  # fmt: skip
def test_odd_values_do_not_stop_the_conversion(tmp_path: Path, change: dict[str, tuple[str, str]]) -> None:
    done = convert(read_workbook(patched(tmp_path, {"A1": 5, "B1": "=A1+1"}, change)))
    assert not done.check.problem and sum(done.check.counts.values()) == 1


def test_half_a_character_can_be_written(tmp_path: Path) -> None:
    done = convert(read_workbook(build(tmp_path / "b.xlsx", {"S": {"A1": "x_xD800_", "B1": '=A1&"y"'}}, answers={"S!B1": "?"})))
    for text in project_files(done).values():
        text.encode()


def test_damaged_compression(tmp_path: Path) -> None:
    data = bytearray(build(tmp_path / "b.xlsx", {"S": {f"A{r}": r * 7919 for r in range(1, 400)}}).read_bytes())
    with zipfile.ZipFile(tmp_path / "b.xlsx") as archive:
        start = archive.getinfo(SHEET).header_offset + 80
    data[start : start + 60] = b"\xff" * 60
    with pytest.raises(WorkbookError):
        read_workbook(bytes(data))


def test_two_sheets_in_one_loop(tmp_path: Path) -> None:
    sheets: dict[str, Cells] = {"A": {"A1": 5}, "C": {"B1": 2, "B2": "=A!A1"}}
    sheets["A"] |= {f"B{r}": f"=C!B{r}+1" for r in range(2, 13)}
    sheets["C"] |= {f"B{r}": f"=A!B{r - 1}*0.5" for r in range(3, 13)}
    done = convert(read_workbook(build(tmp_path / "b.xlsx", sheets)))
    assert done.check.counts[MATCH] == 22


def test_two_sheets_in_a_circle_leave_other_cells_alone(tmp_path: Path) -> None:
    sheets: dict[str, Cells] = {"T": {"A1": "=U!A1", "B1": "=1+1"}, "U": {"A1": "=T!A1"}}
    answers = {"T!A1": 0, "U!A1": 0, "T!B1": 2}
    done = convert(read_workbook(build(tmp_path / "b.xlsx", sheets, answers=answers)))
    assert (done.check.counts[MATCH], done.check.counts[UNSUPPORTED]) == (1, 2)


def test_iso_dates_are_numbers(tmp_path: Path) -> None:
    change = {SHEET: ('<c r="A1"[^>]*><v>5</v>', '<c r="A1" t="d"><v>2020-01-02T12:00:00</v>')}
    assert read_workbook(patched(tmp_path, {"A1": 5}, change)).sheets[0].cells[1, 1].constant == 43832.5


@pytest.mark.parametrize("comment", ["", "<!--" + "x" * 5000 + "-->", "<!--" + "x" * (2**18 - 5) + "-->"])
def test_document_types_are_refused_wherever_they_hide(tmp_path: Path, comment: str) -> None:
    change = {SHEET: ("<worksheet", f'{comment}<!DOCTYPE w [<!ENTITY e "7">]><worksheet')}
    with pytest.raises(WorkbookError, match="document type"):
        read_workbook(patched(tmp_path, {"A1": 5}, change))


def test_a_file_in_the_folder_cannot_replace_a_library(tmp_path: Path) -> None:
    folder = tmp_path / "out"
    folder.mkdir()
    (folder / "dataclasses.py").write_text(f"open({str(tmp_path / 'ran')!r}, 'w')\nraise SystemExit\n")
    (folder / "model.py").write_text("from dataclasses import dataclass\nvalue = 3\n")
    code = "import sys, pathlib; from unsheet.runner import load; print(load(pathlib.Path(sys.argv[1]), 'model').value)"
    done = subprocess.run([sys.executable, "-c", code, str(folder)], capture_output=True, text=True, timeout=60)
    assert done.stdout.strip() == "3" and not (tmp_path / "ran").exists()


# -- other workbooks --------------------------------------------------------------------------------

LINK = '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{}</externalLink>'
RELATIONS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def linked(tmp_path: Path, cells: Cells, answers: dict[str, object], link: str) -> Path:
    """A workbook whose first external link holds `link`."""
    source = build(tmp_path / "plain.xlsx", {"S": cells}, answers=answers)
    path = tmp_path / "linked.xlsx"
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(path, "w") as new:
        for name in old.namelist():
            data = old.read(name).decode()
            if name == "xl/workbook.xml":
                data = data.replace("</sheets>", '</sheets><externalReferences><externalReference r:id="rId99"/></externalReferences>')
            if name == "xl/_rels/workbook.xml.rels":
                extra = f'<Relationship Id="rId99" Type="{RELATIONS}/externalLink" Target="externalLinks/externalLink1.xml"/>'
                data = data.replace("</Relationships>", extra + "</Relationships>")
            new.writestr(name, data)
        new.writestr("xl/externalLinks/externalLink1.xml", LINK.format(link))
    return path


def test_names_in_another_workbook(tmp_path: Path) -> None:
    link = (
        '<externalBook><sheetNames><sheetName val="Rate Card"/></sheetNames><definedNames>'
        "<definedName name=\"Rates\" refersTo=\"='Rate Card'!$A$1:$B$2\"/><definedName name=\"Tax\" refersTo=\"='Rate Card'!$D$1\"/>"
        "<definedName name=\"Gone\" refersTo=\"=#REF!\"/></definedNames>"
        '<sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1" t="str"><v>tea</v></cell><cell r="B1"><v>4</v></cell>'
        '<cell r="D1"><v>0.5</v></cell></row><row r="2"><cell r="A2" t="str"><v>jam</v></cell><cell r="B2"><v>6</v></cell></row>'
        "</sheetData></sheetDataSet></externalBook>"
    )
    cells: Cells = {"A1": "jam", "B1": "=VLOOKUP(A1,[1]!Rates,2,FALSE)*[1]!Tax", "B2": "=[1]!Gone+1", "B3": "=[1]!Other"}
    done = convert(read_workbook(linked(tmp_path, cells, {"S!B1": 3, "S!B2": 1, "S!B3": 1}, link)))
    assert (done.check.counts[MATCH], done.check.counts[UNSUPPORTED]) == (1, 2)


def test_last_values_of_a_live_data_link(tmp_path: Path) -> None:
    link = (
        '<ddeLink ddeService="FEED" ddeTopic="Prices"><ddeItems>'
        '<ddeItem name="GAS JAN"><values><value><val>2.5</val></value></values></ddeItem>'
        '<ddeItem name="PAIR"><values rows="1" cols="2"><value><val>3</val></value><value t="str"><val>up</val></value></values></ddeItem>'
        '<ddeItem name="EMPTY"/></ddeItems></ddeLink>'
    )
    cells: Cells = {"B1": "=[1]!'GAS JAN'*2", "B2": "=SUM([1]!PAIR)", "B3": "=[1]!EMPTY"}
    done = convert(read_workbook(linked(tmp_path, cells, {"S!B1": 5, "S!B2": 3, "S!B3": 1}, link)))
    assert (done.check.counts[MATCH], done.check.counts[UNSUPPORTED]) == (2, 1)
    assert "gas_jan" in done.model.source


def test_a_broken_range_is_an_error_and_not_a_table(tmp_path: Path) -> None:
    cells: Cells = {"A1": 3, "B1": '=IF(ISNA(VLOOKUP(A1,#REF!,1,FALSE)),"missing","broken")', "B2": "=MATCH(A1,#REF!,0)",
                    "B3": "=VLOOKUP(A1,[7]Elsewhere!$A$1:$B$9,2,FALSE)"}  # fmt: skip
    answers = {"S!B1": "broken", "S!B2": ErrorValue("#REF!"), "S!B3": 9}
    done = convert(read_workbook(build(tmp_path / "b.xlsx", {"S": cells}, answers=answers)))
    assert (done.check.counts[MATCH], done.check.counts[UNSUPPORTED]) == (2, 1)


def test_an_array_formula_is_never_cut(tmp_path: Path) -> None:
    """A row that turns a calculated column on its side looks like totals of different lines, but it is one formula."""
    cells: Cells = {f"A{r}": r for r in range(1, 13)} | {f"B{r}": f"=A{r}*2" for r in range(1, 6)}
    cells |= {f"B{r}": f"=A{r}+5" for r in range(6, 13)}
    path = tmp_path / "array.xlsx"
    book = xlsxwriter.Workbook(str(path))
    sheet = book.add_worksheet("S")
    values = [2 * r if r < 6 else r + 5 for r in range(1, 13)]
    for r in range(1, 13):
        sheet.write_number(r - 1, 0, r)
        sheet.write_formula(r - 1, 1, str(cells[f"B{r}"]), None, values[r - 1])
    sheet.write_array_formula(19, 0, 19, 11, "{=TRANSPOSE(B1:B12)}", None, values[0])
    for c in range(1, 12):
        sheet.write_number(19, c, values[c])
    book.close()
    assert convert(read_workbook(path)).check.counts[MATCH] == 24


# -- found in the full development run, rebuilt by hand -----------------------------------------------


@pytest.mark.parametrize("apart", [True, False])
def test_sumif_tables_stay_equally_wide_at_the_edge_of_the_sheet(tmp_path: Path, apart: bool) -> None:
    """The range to add starts in the last used column, so most of it lies outside the used part of the sheet."""
    cells: Cells = {"A1": "x", "B1": "k", "C1": "k", "D1": 1, "A2": "y", "B2": "k", "C2": "k", "D2": 2, "A3": "x", "D3": 4}
    cells |= {"F1": "x", "F2": "y", "G1": "=SUMIF($A$1:$D$3,$F1,$D$1:$D$3)", "G2": "=SUMIF($A$1:$D$3,$F2,$D$1:$D$3)"}
    cells |= {"K1": "x"} if apart else {}
    other: Cells = {"A1": "=SUMIF(S!$A$1:$D$3,\"x\",S!$D$1:$D$3)"}
    here = {k: v for k, v in cells.items() if not (apart and k in ("G1", "G2"))}
    path = build(tmp_path / "b.xlsx", {"S": here, "T": other}, answers={"S!G1": 5, "S!G2": 2, "T!A1": 5})
    done = convert(read_workbook(path))
    assert done.check.counts[MATCH] == len(done.check.cells) == (1 if apart else 3)


def test_an_empty_argument_of_npv_is_a_payment_of_zero(tmp_path: Path) -> None:
    cells: Cells = {"A1": 0.25, "B1": 125, "C1": "=NPV(A1,,B1)"}
    assert convert(read_workbook(build(tmp_path / "b.xlsx", {"S": cells}, answers={"S!C1": 80}))).check.counts[MATCH] == 1


def test_a_table_where_one_value_is_expected(tmp_path: Path) -> None:
    """The cell at the formula's own row and column counts, also when the table is on another sheet."""
    sheets: dict[str, Cells] = {"T": {f"{c}{r}": f"{c}{r}" for c in "ABCD" for r in (1, 2, 3)}}
    sheets["S"] = {"B2": "=Head", "C2": "=Head", "D2": "=Head", "B7": "=Head"}
    answers = {"S!B2": "B2", "S!C2": "C2", "S!D2": "D2", "S!B7": ErrorValue("#VALUE!")}
    path = build(tmp_path / "b.xlsx", sheets, answers=answers, names={"Head": "T!$A$1:$D$3"})
    assert convert(read_workbook(path)).check.counts[MATCH] == 4


def test_an_old_macro_is_not_mistaken_for_a_newer_function(tmp_path: Path) -> None:
    """Excel stores its own CONCAT as _xlfn.CONCAT, so a bare Concat belongs to the workbook's author."""
    source = build(tmp_path / "good.xlsx", {"S": {"A1": "a", "B1": "=CONCAT(A1,A1)"}}, answers={"S!B1": "aa"})
    assert convert(read_workbook(source)).check.counts[MATCH] == 1
    path = tmp_path / "macro.xlsx"
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(path, "w") as new:
        for name in old.namelist():
            new.writestr(name, old.read(name).replace(b"_xlfn.CONCAT", b"Concat"))
    assert convert(read_workbook(path)).check.counts[UNSUPPORTED] == 1


def test_an_error_from_an_array_function_travels_on(tmp_path: Path) -> None:
    """MMULT of tables that do not fit gives an error, which the function around it must accept."""
    cells: Cells = {"A1": 1, "B1": 2, "A2": 3, "B2": 4, "D1": "=SUM(TRANSPOSE(MMULT(A1:B2,TRANSPOSE(A1:A2))))"}
    cells["D2"] = '=IFERROR(INDEX(TRANSPOSE(MMULT(A1:B2,A1:B1)),1,1),"no")'
    path = build(tmp_path / "b.xlsx", {"S": cells}, answers={"S!D1": ErrorValue("#VALUE!"), "S!D2": "no"})
    done = convert(read_workbook(path))
    assert done.check.counts[MATCH] == 2, done.model.source


def test_a_lookup_searches_before_it_goes_to_the_column(tmp_path: Path) -> None:
    """Not found is #N/A, even when the table is too narrow; and an error in the wanted value beats a broken table."""
    cells: Cells = {"A1": 1, "A2": 2, "B1": 5, "B2": 6, "D1": 7, "D2": 1, "E1": 9}
    cells |= {"F1": "=VLOOKUP(D1,A1:B2,E1,FALSE)", "F2": "=VLOOKUP(D2,A1:B2,E1,FALSE)", "F3": "=HLOOKUP(D1,A1:B2,43,0)"}
    cells |= {"F4": "=VLOOKUP(VLOOKUP(D1,A1:B2,2,FALSE),#REF!,2,FALSE)", "F5": "=VLOOKUP(D1,#REF!,2,FALSE)"}
    codes = {"F1": "#N/A", "F2": "#REF!", "F3": "#N/A", "F4": "#N/A", "F5": "#REF!"}
    path = build(tmp_path / "b.xlsx", {"S": cells}, answers={f"S!{k}": ErrorValue(v) for k, v in codes.items()})
    done = convert(read_workbook(path))
    assert done.check.counts[MATCH] == 5, [(c.address, c.got) for c in done.check.cells]
