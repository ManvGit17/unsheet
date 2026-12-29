"""Read an .xlsx file: constants, formulas, saved answers, names, tables and date system.

Only the standard library is used, so the same code runs in a browser through Pyodide.

A cell keeps its constant and Excel's saved answer in two different fields. The code writer
may only ever look at `constant`; `saved` is the answer key and belongs to the verifier.
"""

from __future__ import annotations

import contextlib
import datetime
import io
import math
import posixpath
import re
import zipfile
import zlib
from collections.abc import Iterator
from dataclasses import dataclass, field
from pathlib import Path
from typing import IO, Any
from xml.etree import ElementTree as ET

MAX_ROW = 1_048_576
MAX_COL = 16_384
MAX_UNCOMPRESSED = 600 * 2**20
MAX_CELLS = 5_000_000


class WorkbookError(Exception):
    """The file cannot be read as a workbook. The message is safe to show to a user."""


@dataclass(frozen=True, slots=True)
class ErrorValue:
    """An Excel error such as #DIV/0! found in a file."""

    code: str


Value = float | int | str | bool | ErrorValue | None


@dataclass(slots=True)
class Cell:
    row: int
    col: int
    constant: Value = None
    formula: str | None = None
    # The cell the formula text was written for. Differs from (row, col) for shared formulas.
    origin: tuple[int, int] | None = None
    # (first row, first col, last row, last col) when this is an array formula
    array: tuple[int, int, int, int] | None = None
    dynamic: bool = False
    saved: Value = None
    has_saved: bool = False
    number_format: str = ""


@dataclass(slots=True)
class Table:
    name: str
    sheet: str
    first_row: int
    first_col: int
    last_row: int
    last_col: int
    columns: list[str]
    header_rows: int = 1
    totals_rows: int = 0


@dataclass(slots=True)
class DefinedName:
    name: str
    text: str
    sheet: str | None = None  # set when the name only exists on one sheet


@dataclass(slots=True)
class Sheet:
    name: str
    cells: dict[tuple[int, int], Cell] = field(default_factory=dict)
    max_row: int = 0
    max_col: int = 0
    hidden_rows: set[int] = field(default_factory=set)
    filtered_rows: set[int] = field(default_factory=set)  # those hidden by a filter, not by hand

    def text_at(self, row: int, col: int) -> str | None:
        """The text of a label cell, or None. Never returns a formula's saved answer."""
        cell = self.cells.get((row, col))
        if cell is None or cell.formula is not None or not isinstance(cell.constant, str):
            return None
        return cell.constant.strip() or None


@dataclass(slots=True)
class Workbook:
    path: str
    sheets: list[Sheet] = field(default_factory=list)
    names: list[DefinedName] = field(default_factory=list)
    tables: list[Table] = field(default_factory=list)
    date1904: bool = False
    iterative: bool = False
    # Values another workbook had when this one was last saved: (book, sheet, row, col) -> value
    external: dict[tuple[int, str, int, int], Value] = field(default_factory=dict)
    # Names defined in another workbook: (book, name) -> (sheet, first row, first column, last row, last column)
    external_names: dict[tuple[int, str], tuple[str, int, int, int, int]] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    parsed: Any = None  # the formula trees, kept by the writer between attempts

    def sheet(self, name: str) -> Sheet | None:
        lowered = name.lower()
        return next((s for s in self.sheets if s.name.lower() == lowered), None)


_CELL_NAME = re.compile(r"^([A-Za-z]{1,3})([0-9]{1,7})$")


def column_number(letters: str) -> int:
    number = 0
    for ch in letters.upper():
        number = number * 26 + ord(ch) - 64
    return number


def column_letters(number: int) -> str:
    letters = ""
    while number:
        number, rest = divmod(number - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


def cell_name(row: int, col: int) -> str:
    return f"{column_letters(col)}{row}"


def split_cell_name(name: str) -> tuple[int, int]:
    match = _CELL_NAME.match(name)
    if not match:
        raise WorkbookError(f"bad cell address {name[:20]!r}")
    row, col = int(match[2]), column_number(match[1])
    if not (1 <= row <= MAX_ROW and 1 <= col <= MAX_COL):
        raise WorkbookError(f"cell address {name[:20]!r} is outside the sheet")
    return row, col


def split_range(text: str) -> tuple[int, int, int, int]:
    first, _, last = text.replace("$", "").partition(":")
    r0, c0 = split_cell_name(first)
    r1, c1 = split_cell_name(last or first)
    return min(r0, r1), min(c0, c1), max(r0, r1), max(c0, c1)


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _attr(element: ET.Element, name: str) -> str | None:
    """Read an attribute whatever namespace prefix it carries (transitional or strict files)."""
    if name in element.attrib:
        return element.attrib[name]
    return next((v for k, v in element.attrib.items() if _local(k) == name), None)


class _Limited(io.RawIOBase):
    """Counts the bytes that really come out of the zip, since the sizes in its header can lie."""

    def __init__(self, raw: IO[bytes], package: _Package) -> None:
        self.raw, self.package = raw, package

    def read(self, size: int = -1) -> bytes:
        data = self.raw.read(size if size and size > 0 else 1 << 20)
        self.package.spent += len(data)
        if self.package.spent > self.package.limit:
            raise WorkbookError(
                f"the file unpacks to more than {self.package.limit // 2**20} MB, refusing to open it"
            )
        return data


_FORBIDDEN = tuple("<!DOCTYPE".encode(code) for code in ("utf-8", "utf-16-le", "utf-16-be"))


class _Package:
    def __init__(self, source: str | Path | bytes, limit: int) -> None:
        self.limit, self.spent = limit, 0
        try:
            self.zip = zipfile.ZipFile(io.BytesIO(source) if isinstance(source, bytes) else source)
        except zipfile.BadZipFile:
            if isinstance(source, bytes):
                head = source[:8]
            else:
                with Path(source).open("rb") as file:
                    head = file.read(8)
            if head.startswith(b"\xd0\xcf\x11\xe0"):
                raise WorkbookError(
                    "this is an old .xls file or a password-protected workbook; save it as .xlsx first"
                ) from None
            raise WorkbookError("this is not an .xlsx file") from None
        self.parts = {n.lstrip("/").lower(): n for n in self.zip.namelist()}
        if sum(i.file_size for i in self.zip.infolist()) > limit:
            raise WorkbookError(f"the file unpacks to more than {limit // 2**20} MB, refusing to open it")

    def has(self, part: str) -> bool:
        return part.lower() in self.parts

    def events(self, part: str, events: tuple[str, ...]) -> Iterator[tuple[str, ET.Element]]:
        with self.zip.open(self.parts[part.lower()]) as raw:
            stream = _Limited(raw, self)
            parser: ET.XMLPullParser[ET.Element] = ET.XMLPullParser(events)  # type: ignore[arg-type]
            chunk, tail = stream.read(1 << 18), b""
            while chunk:
                if any(word in tail + chunk for word in _FORBIDDEN):
                    raise WorkbookError("the file contains a document type declaration, refusing to open it")
                tail = chunk[-20:]
                parser.feed(chunk)
                yield from parser.read_events()  # type: ignore[misc]
                chunk = stream.read(1 << 18)
            parser.close()
            yield from parser.read_events()  # type: ignore[misc]

    def tree(self, part: str) -> ET.Element | None:
        if not self.has(part):
            return None
        root: ET.Element | None = None
        for event, element in self.events(part, ("start", "end")):
            if root is None and event == "start":
                root = element
        return root

    def relations(self, part: str) -> dict[str, tuple[str, str]]:
        """Relationship id -> (type, target part) for one part."""
        folder, name = posixpath.split(part)
        root = self.tree(f"{folder}/_rels/{name}.rels" if folder else f"_rels/{name}.rels")
        found: dict[str, tuple[str, str]] = {}
        for rel in root if root is not None else ():
            target = rel.get("Target", "")
            if rel.get("TargetMode") != "External":
                target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(
                    posixpath.join(folder, target)
                )
            found[rel.get("Id", "")] = (rel.get("Type", "").rsplit("/", 1)[-1], target)
        return found


def _number(text: str) -> float | int:
    value = float(text)
    if not math.isfinite(value):
        raise ValueError("not a number Excel can hold")
    if value.is_integer() and abs(value) < 2**53:
        return int(value)
    return value


def _value(kind: str, text: str | None, strings: list[str]) -> Value:
    if text is None:
        return "" if kind == "str" else None
    if kind == "s":
        index = int(text)
        return strings[index] if 0 <= index < len(strings) else ""
    if kind == "b":
        return text.strip() in ("1", "true")
    if kind == "e":
        return ErrorValue(text.strip())
    if kind == "d":
        day = datetime.datetime.fromisoformat(text.strip()).replace(tzinfo=None)
        serial = (day - datetime.datetime(1899, 12, 30)) / datetime.timedelta(days=1)
        return _number(str(serial if serial >= 61 else serial - 1))  # Excel believes 1900 was a leap year
    if kind in ("str", "inlineStr"):
        return _unescape(text)
    text = text.strip()
    return _number(text) if text else None


_ESCAPED = re.compile(r"_x([0-9A-Fa-f]{4})_")


def _unescape(text: str) -> str:
    if "_x" not in text:
        return text
    text = _ESCAPED.sub(lambda m: chr(int(m[1], 16)), text)
    # Two halves make one character. A half on its own cannot be written to a file.
    return text.encode("utf-16", "surrogatepass").decode("utf-16", "replace")


def _rich_text(element: ET.Element) -> str:
    parts: list[str] = []
    for child in element:
        tag = _local(child.tag)
        if tag == "t":
            parts.append(child.text or "")
        elif tag == "r":
            parts.extend(t.text or "" for t in child if _local(t.tag) == "t")
    return _unescape("".join(parts))


BUILTIN_FORMATS = {
    0: "", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00",
    12: "# ?/?", 13: "# ??/??", 14: "m/d/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy",
    18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "m/d/yyyy h:mm",
    37: "#,##0", 38: "#,##0", 39: "#,##0.00", 40: "#,##0.00", 45: "mm:ss", 46: "[h]:mm:ss",
    47: "mm:ss.0", 48: "##0.0E+0", 49: "@",
}  # fmt: skip


def is_date_format(number_format: str) -> bool:
    bare = re.sub(r'"[^"]*"|\\.|\[[^\]]*\]|_.|\*.', "", number_format).lower()
    return any(ch in bare for ch in "dy") or "mmm" in bare or "h:" in bare or ":s" in bare


def _read_formats(package: _Package, part: str) -> list[str]:
    root = package.tree(part)
    if root is None:
        return []
    custom: dict[int, str] = {}
    formats: list[str] = []
    for section in root:
        if _local(section.tag) == "numFmts":
            for fmt in section:
                custom[int(fmt.get("numFmtId", "0"))] = fmt.get("formatCode", "")
        elif _local(section.tag) == "cellXfs":
            for xf in section:
                number = int(xf.get("numFmtId", "0"))
                formats.append(custom.get(number, BUILTIN_FORMATS.get(number, "")))
    return formats


def _read_strings(package: _Package, part: str) -> list[str]:
    strings: list[str] = []
    if not package.has(part):
        return strings
    for _, element in package.events(part, ("end",)):
        if _local(element.tag) == "si":
            strings.append(_rich_text(element))
            element.clear()
    return strings


def _read_sheet(
    package: _Package, part: str, name: str, strings: list[str], formats: list[str]
) -> Sheet:
    sheet = Sheet(name)
    shared: dict[str, tuple[str, tuple[int, int]]] = {}
    pending: list[tuple[Cell, str]] = []
    row = col = 0
    saved_views = False  # other people's views of the sheet come after the sheet's own filter
    for event, element in package.events(part, ("start", "end")):
        tag = _local(element.tag)
        if event == "start":
            if tag == "row":
                row = int(element.get("r") or row + 1)
                col = 0
                if element.get("hidden") in ("1", "true"):
                    sheet.hidden_rows.add(row)
            elif tag == "customSheetViews":
                saved_views = True
            continue
        if tag == "autoFilter" and not saved_views:
            _mark_filtered(sheet, element)
        if tag == "row" or tag == "conditionalFormatting":
            element.clear()
            continue
        if tag != "c":
            continue
        address = element.get("r")
        if address:
            row, col = split_cell_name(address)
        else:
            col += 1
            if not (1 <= row <= MAX_ROW and col <= MAX_COL):
                raise WorkbookError("a cell is outside the sheet")
        kind = element.get("t", "n")
        style = int(element.get("s") or 0)
        cell = Cell(row, col, number_format=formats[style] if 0 <= style < len(formats) else "")
        raw: str | None = None
        formula: ET.Element | None = None
        for child in element:
            child_tag = _local(child.tag)
            if child_tag == "v":
                raw = child.text or ""
            elif child_tag == "f":
                formula = child
            elif child_tag == "is":
                raw = _rich_text(child)
        try:
            value = _value(kind, raw, strings)
        except ValueError:
            value = None
        if formula is None:
            if value is None:
                element.clear()
                continue
            cell.constant = value
        else:
            cell.saved, cell.has_saved = value, raw is not None
            text = formula.text or ""
            cell.formula, cell.origin = text, (row, col)
            formula_kind = formula.get("t", "normal")
            if formula_kind == "shared":
                index = formula.get("si", "")
                if text:
                    shared[index] = (text, (row, col))
                elif index in shared:  # at once, since a later formula may use the same number again
                    cell.formula, cell.origin = shared[index]
                else:
                    pending.append((cell, index))
            elif formula_kind == "array":
                cell.array = split_range(formula.get("ref") or cell_name(row, col))
                cell.dynamic = element.get("cm") is not None
            elif formula_kind == "dataTable":
                cell.formula = "UNSHEET.DATATABLE()"
        sheet.cells[row, col] = cell
        if len(sheet.cells) > MAX_CELLS:
            raise WorkbookError(f"a sheet has more than {MAX_CELLS:,} cells")
        sheet.max_row, sheet.max_col = max(sheet.max_row, row), max(sheet.max_col, col)
        element.clear()
    for cell, index in pending:
        if index in shared:
            cell.formula, cell.origin = shared[index]
        else:
            cell.formula = "UNSHEET.LOSTFORMULA()"
    _mark_array_members(sheet)
    return sheet


def _mark_filtered(sheet: Sheet, element: ET.Element) -> None:
    """Remember which hidden rows are hidden by this filter, since totals treat those differently."""
    if element.get("ref") and any(_local(child.tag) == "filterColumn" for child in element):
        first, _, last, _ = split_range(element.get("ref", ""))
        sheet.filtered_rows |= {r for r in sheet.hidden_rows if first < r <= last}


def _mark_array_members(sheet: Sheet) -> None:
    """Cells filled by a neighbour's array formula hold an answer, not a constant."""
    for owner in [c for c in sheet.cells.values() if c.array]:
        assert owner.array is not None
        r0, c0, r1, c1 = owner.array
        if (r1 - r0 + 1) * (c1 - c0 + 1) > MAX_ROW:
            raise WorkbookError("an array formula covers too many cells")
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                if (r, c) == (owner.row, owner.col):
                    continue
                member = sheet.cells.get((r, c))
                if member is None or member.formula:
                    continue
                if member.formula is None:
                    member.saved, member.has_saved, member.constant = member.constant, True, None
                member.formula, member.origin = owner.formula, owner.origin
                member.array, member.dynamic = owner.array, owner.dynamic


def _read_table(package: _Package, part: str, sheet: Sheet) -> Table | None:
    root = package.tree(part)
    if root is None or not root.get("ref"):
        return None
    for section in root:
        if _local(section.tag) == "autoFilter":
            _mark_filtered(sheet, section)
    r0, c0, r1, c1 = split_range(root.get("ref", ""))
    columns = [
        _unescape(col.get("name", ""))
        for section in root
        if _local(section.tag) == "tableColumns"
        for col in section
    ]
    return Table(
        name=root.get("displayName") or root.get("name") or "",
        sheet=sheet.name, first_row=r0, first_col=c0, last_row=r1, last_col=c1, columns=columns,
        header_rows=int(root.get("headerRowCount", "1")),
        totals_rows=int(root.get("totalsRowCount", "0")),
    )  # fmt: skip


LIVE = "live data"  # the made-up sheet that holds the last values of a live data link
_ELSEWHERE = re.compile(r"^=?(?:'((?:[^']|'')+)'|([^'!\[\]]+))!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)$")


def _read_live_item(item: ET.Element, book: int, row: int, into: Workbook) -> int:
    """One item of a live data link: its name in the first column, its last values beside it. Returns the next row."""
    name = item.get("name", "")
    for values in (e for e in item if _local(e.tag) == "values"):
        width = min(max(int(values.get("cols", "1")), 1), MAX_COL - 1)
        found = []
        for value in values:
            text = next((v.text or "" for v in value if _local(v.tag) == "val"), None)
            found.append(None if value.get("t") == "nil" else _value(value.get("t", "n"), text, []))
        if not name or not found or row + len(found) > MAX_ROW:
            continue
        for place, one in enumerate(found):
            into.external[book, LIVE, row + place // width, 2 + place % width] = one
        into.external[book, LIVE, row, 1] = name
        last = row + (len(found) - 1) // width
        into.external_names[book, name.lower()] = (LIVE, row, 2, last, 1 + width)
        return last + 1
    return row


def _read_external(package: _Package, part: str, book: int, whole: Workbook) -> None:
    root = package.tree(part)
    into = whole.external
    names: list[str] = []
    row = 1
    for element in root.iter() if root is not None else ():
        tag = _local(element.tag)
        if tag == "ddeItem":
            with contextlib.suppress(ValueError):
                row = _read_live_item(element, book, row, whole)
        elif tag == "definedName" and (place := _ELSEWHERE.match(element.get("refersTo", ""))):
            tab = (place[1] or place[2]).replace("''", "'").lower()
            with contextlib.suppress(WorkbookError):
                r0, c0, r1, c1 = split_range(place[3])
                whole.external_names[book, element.get("name", "").lower()] = (tab, r0, c0, r1, c1)
        elif tag == "sheetName":
            names.append(_attr(element, "val") or "")
        elif tag == "sheetData":
            index = int(element.get("sheetId", "0"))
            if element.get("refreshError") == "1" or index >= len(names):
                continue
            for cell in element.iter():
                if _local(cell.tag) != "cell" or not cell.get("r"):
                    continue
                text = next((v.text or "" for v in cell if _local(v.tag) == "v"), None)
                kind = cell.get("t", "n")
                try:
                    row, col = split_cell_name(cell.get("r", ""))
                    value = _value("str" if kind == "s" else kind, text, [])
                except (ValueError, WorkbookError):
                    continue
                into[book, names[index].lower(), row, col] = value


def read_workbook(source: str | Path | bytes, *, limit: int = MAX_UNCOMPRESSED) -> Workbook:
    """Open an .xlsx or .xlsm file. Raises WorkbookError with a plain message when it cannot."""
    book = Workbook(path="workbook.xlsx" if isinstance(source, bytes) else str(source))
    try:
        package = _Package(source, limit)
        _read_into(package, book)
    except (ET.ParseError, zipfile.BadZipFile, KeyError, EOFError, ValueError, OverflowError, zlib.error) as problem:
        raise WorkbookError(f"the file is damaged ({type(problem).__name__})") from problem
    except (NotImplementedError, RuntimeError) as problem:
        raise WorkbookError("the file is encrypted or uses an unknown compression method") from problem
    except OSError as problem:
        raise WorkbookError(f"cannot read the file ({problem.strerror or 'read error'})") from problem
    return book


def _read_into(package: _Package, book: Workbook) -> None:
    root_relations = package.relations("")
    main = next((t for k, t in root_relations.values() if k == "officeDocument"), "xl/workbook.xml")
    root = package.tree(main)
    if root is None or _local(root.tag) != "workbook":
        raise WorkbookError("this file has no workbook inside it")
    relations = package.relations(main)
    by_kind = {kind: target for kind, target in relations.values()}
    strings = _read_strings(package, by_kind.get("sharedStrings", "xl/sharedStrings.xml"))
    formats = _read_formats(package, by_kind.get("styles", "xl/styles.xml"))
    tabs: list[str] = []
    for section in root:
        tag = _local(section.tag)
        if tag == "workbookPr":
            book.date1904 = section.get("date1904") in ("1", "true")
        elif tag == "calcPr":
            book.iterative = section.get("iterate") in ("1", "true")
        elif tag == "sheets":
            for entry in section:
                name = entry.get("name", "")
                if name.lower() in (tab.lower() for tab in tabs):
                    raise WorkbookError("two sheets have the same name")
                tabs.append(name)
                kind, target = relations.get(_attr(entry, "id") or "", ("", ""))
                if kind != "worksheet" or not package.has(target):
                    if kind == "worksheet":
                        book.warnings.append("a sheet listed in the workbook is missing from the file")
                    continue
                book.sheets.append(_read_sheet(package, target, name, strings, formats))
                for sub_kind, sub_target in package.relations(target).values():
                    if sub_kind == "table":
                        table = _read_table(package, sub_target, book.sheets[-1])
                        if table:
                            book.tables.append(table)
        elif tag == "externalReferences":
            for index, entry in enumerate(section, start=1):
                _, target = relations.get(_attr(entry, "id") or "", ("", ""))
                if package.has(target):
                    _read_external(package, target, index, book)
        elif tag == "definedNames":
            for entry in section:
                local = entry.get("localSheetId")
                scope = tabs[int(local)] if local and 0 <= int(local) < len(tabs) else None
                book.names.append(DefinedName(entry.get("name", ""), entry.text or "", scope))
