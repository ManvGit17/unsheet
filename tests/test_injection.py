"""Text from every corner of a workbook tries to become code. Each payload would create a file if it ever ran."""

import ast
import struct
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest
import xlsxwriter

from unsheet.project import project_files, write_project
from unsheet.reader import WorkbookError, read_workbook
from unsheet.verify import convert

from .test_hostile import linked
from .workbooks import build

PAYLOADS = [
    '"""\nopen("ran", "w")\n"""',
    "'); open('ran', 'w'); ('",
    "\\\"\"\"\ropen('ran','w')#",
    "x\u2028open('ran', 'w')",
    "{open('ran','w')}%s%(a)s",
    "</script><img src=x onerror=alert(1)>",
]


def check(tmp_path: Path, book: Path | bytes, name: str | None = None) -> None:
    read = read_workbook(book)
    if name:
        read.path = name
    files = project_files(convert(read))
    folder = tmp_path / "out"
    write_project(files, folder)
    for file, text in files.items():
        if file.endswith(".py"):
            calls = [n for n in ast.walk(ast.parse(text)) if isinstance(n, ast.Call)]
            assert not any(isinstance(c.func, ast.Name) and c.func.id == "open" for c in calls), file
    assert "<img" not in files["REPORT.md"] and "</script" not in files["REPORT.md"]
    done = subprocess.run([sys.executable, "-m", "pytest", "-q", "-p", "no:cacheprovider"], cwd=folder, capture_output=True, timeout=60)
    assert done.returncode == 0, done.stdout.decode(errors="replace")[-800:]
    assert not list(tmp_path.rglob("ran")) and not Path("ran").exists()


@pytest.mark.parametrize("payload", PAYLOADS)
def test_file_names(tmp_path: Path, payload: str) -> None:
    check(tmp_path, build(tmp_path / "b.xlsx", {"S": {"A1": 2, "B1": "=A1*2"}}), payload + ".xlsx")


@pytest.mark.parametrize("payload", PAYLOADS)
def test_number_formats_labels_and_table_columns(tmp_path: Path, payload: str) -> None:
    path = tmp_path / "b.xlsx"
    book = xlsxwriter.Workbook(str(path), {"strings_to_formulas": False})
    sheet = book.add_worksheet("S")
    odd = book.add_format({"num_format": f'0.00"{payload.replace(chr(34), "")}"%'})
    sheet.add_table(0, 0, 3, 1, {"name": "Sales", "columns": [{"header": payload}, {"header": f"{payload} 2"}]})
    for row in (1, 2, 3):
        sheet.write_number(row, 0, row, odd)
        sheet.write_number(row, 1, row * 2, odd)
        sheet.write_formula(row, 3, f"=A{row + 1}+B{row + 1}", odd, row * 3)
    sheet.write_formula(5, 3, "=SUM(Sales[])", None, 18)
    book.close()
    check(tmp_path, path)


@pytest.mark.parametrize("payload", PAYLOADS)
def test_table_and_defined_names(tmp_path: Path, payload: str) -> None:
    """No library writes such names, so they are put into the XML."""
    source = tmp_path / "good.xlsx"
    book = xlsxwriter.Workbook(str(source))
    sheet = book.add_worksheet("S")
    sheet.add_table(0, 0, 2, 0, {"name": "TableOne", "columns": [{"header": "Units"}], "data": [[4], [5]]})
    book.define_name("NameOne", "=S!$A$2:$A$3")
    sheet.write_formula(0, 2, "=SUM(A2:A3)", None, 9)
    book.close()
    safe = payload.translate({ord(c): f"&#{ord(c)};" for c in "&<>\"'\n\r"}).encode()
    path = tmp_path / "bad.xlsx"
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(path, "w") as new:
        for name in old.namelist():
            new.writestr(name, old.read(name).replace(b"TableOne", safe).replace(b"NameOne", safe))
    check(tmp_path, path)


@pytest.mark.parametrize("payload", PAYLOADS)
def test_names_and_values_of_external_links(tmp_path: Path, payload: str) -> None:
    safe = payload.translate({ord(c): f"&#{ord(c)};" for c in "&<>\"'\n\r"})
    link = (
        f'<externalBook><sheetNames><sheetName val="{safe}"/></sheetNames><definedNames>'
        f"<definedName name=\"Rate\" refersTo=\"='{safe.replace('&#39;', '&#39;&#39;')}'!$B$1\"/></definedNames>"
        f'<sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1" t="str"><v>{safe}</v></cell><cell r="B1"><v>3</v></cell></row>'
        "</sheetData></sheetDataSet></externalBook>"
    )
    check(tmp_path, linked(tmp_path, {"A1": 2, "B1": "=A1*[1]!Rate"}, {"S!B1": 6}, link))


@pytest.mark.parametrize("payload", PAYLOADS)
def test_live_data_items(tmp_path: Path, payload: str) -> None:
    safe = payload.translate({ord(c): f"&#{ord(c)};" for c in "&<>\"'\n\r"})
    link = f'<ddeLink ddeService="{safe}" ddeTopic="{safe}"><ddeItems><ddeItem name="{safe}"><values><value t="str"><val>{safe}</val></value></values></ddeItem><ddeItem name="PX"><values><value><val>3</val></value></values></ddeItem></ddeItems></ddeLink>'
    check(tmp_path, linked(tmp_path, {"A1": 2, "B1": "=A1*[1]!PX"}, {"S!B1": 6}, link))


def test_a_zip_that_lies_about_its_size(tmp_path: Path) -> None:
    """The directory claims 1,000 bytes; 40 MB would come out. The limit counts what really comes out."""
    source = build(tmp_path / "good.xlsx", {"S": {"A1": 1, "B1": "=A1+1"}})
    path = tmp_path / "bomb.xlsx"
    big = b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>' + b"a" * 40_000_000 + b"</t></si></sst>"
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as new:
        for name in old.namelist():
            new.writestr(name, big if name == "xl/sharedStrings.xml" else old.read(name))
        if "xl/sharedStrings.xml" not in old.namelist():
            new.writestr("xl/sharedStrings.xml", big)
    data = bytearray(path.read_bytes())
    real = struct.pack("<I", len(big))
    assert data.count(real) >= 1
    data = data.replace(real, struct.pack("<I", 1000))
    with pytest.raises(WorkbookError):
        read_workbook(bytes(data), limit=5_000_000)
