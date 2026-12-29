"""Give every region a name: from the header above it, the label to its left, or a named range."""

from __future__ import annotations

import keyword
import re
import unicodedata
from collections import defaultdict
from collections.abc import Iterable
from typing import TYPE_CHECKING

from .patterns import ACROSS, DOWN, Rect
from .reader import Sheet, Workbook, WorkbookError, column_letters, split_range

if TYPE_CHECKING:
    from .layout import Region

BUILTINS = frozenset(
    ["abs", "all", "any", "bool", "dict", "enumerate", "filter", "float", "input", "int", "len", "list", "map", "max", "min", "next", "object", "open", "pow", "print", "range", "reversed", "round", "set", "slice", "sorted", "str", "sum", "super", "tuple", "type", "vars", "zip", "id", "iter", "hash", "format", "self", "isinstance", "divmod", "repr"]
)
_NO_SINGULAR = frozenset(
    ["sales", "gas", "units", "hours", "goods", "series", "species", "news", "savings", "earnings", "proceeds", "means"]
)


def snake(text: str, limit: int = 40) -> str:
    """A safe lower-case identifier made from any text, or "" when nothing usable is left."""
    plain = unicodedata.normalize("NFKD", text[:400]).encode("ascii", "ignore").decode()
    plain = plain.replace("%", " pct ").replace("#", " number ").replace("&", " and ").replace("'", "")
    name = ""
    for word in re.findall(r"[a-z0-9]+", plain.lower()):
        if name and len(name) + len(word) + 1 > limit:
            break
        name = f"{name}_{word}" if name else word[:limit]
    return f"n{name}" if name[:1].isdigit() else name


def one_line(text: str, limit: int = 60) -> str:
    """Text that is safe inside a comment or docstring."""
    clean = "".join(ch if ch.isprintable() else " " for ch in text)
    clean = re.sub(r"\s+", " ", clean).strip().replace("\\", "/").replace('"', "'")
    return clean if len(clean) <= limit else clean[: limit - 1].rstrip() + "…"


def _above(sheet: Sheet, row: int, col: int) -> str:
    """The nearest text above a cell, over at most a few empty cells."""
    empty = 0
    for r in range(row - 1, 0, -1):
        text = sheet.text_at(r, col)
        if text:
            return text
        empty += (r, col) not in sheet.cells
        if empty > 4:
            break
    return ""


def _left(sheet: Sheet, row: int, col: int) -> str:
    """The nearest text to the left of a cell."""
    return next((text for c in range(col - 1, max(col - 9, 0), -1) if (text := sheet.text_at(row, c))), "")


def _label(sheet: Sheet, region: Region) -> str:
    row, col = region.rect.r0, region.rect.c0
    if region.shape in (ACROSS, "cell"):
        return _left(sheet, row, col) or _above(sheet, row, col)
    return _above(sheet, row, col) or _left(sheet, row, col)


def _place(region: Region) -> str:
    """A name from the position, for want of anything better."""
    letters, row = column_letters(region.rect.c0).lower(), region.rect.r0
    named = {DOWN: f"column_{letters}", ACROSS: f"row_{row}", "cell": f"{letters}{row}"}
    return named.get(region.shape, f"table_{letters}{row}")


def _given_names(book: Workbook) -> dict[tuple[str, Rect], str]:
    """Names that the workbook's author gave to exactly one rectangle."""
    found: dict[tuple[str, Rect], str] = {}
    for defined in book.names:
        sheet, _, cells = defined.text.lstrip("=").rpartition("!")
        try:
            place = Rect(*split_range(cells))
        except WorkbookError:
            continue
        found.setdefault((sheet.strip("'").replace("''", "'").lower(), place), defined.name)
    return found


def name_regions(
    book: Workbook, regions: Iterable[Region], reserved: frozenset[str], outside: Iterable[Sheet] = ()
) -> None:
    """Fill in `label` and `name` for every region. Names are unique within (sheet, is_input)."""
    sheets = {s.name: s for s in [*book.sheets, *outside]}
    given = _given_names(book)
    taken: dict[tuple[str, bool], set[str]] = defaultdict(set)
    for region in regions:
        own = given.get((region.sheet.lower(), region.rect), "")
        label = own or _label(sheets.get(region.sheet) or Sheet(region.sheet), region)
        name = snake(label) or _place(region)
        if keyword.iskeyword(name) or name in reserved or name in BUILTINS:
            name += "_value" if region.shape == "cell" else "_values"
        base, count, used = name, 2, taken[region.sheet, region.is_input]
        while name in used or name in reserved:
            name, count = f"{base}_{count}", count + 1
        used.add(name)
        region.name, region.label = name, one_line(label)


def element_name(name: str, *, is_input: bool) -> str:
    """What to call one item of a list called `name` in a loop: `for price in prices`."""
    last = name.rpartition("_")[2]
    if last.endswith("s") and not last.endswith(("ss", "us", "is")) and len(last) > 3 and last not in _NO_SINGULAR:
        single = name[:-3] + "y" if last.endswith("ies") and len(last) > 5 else name[:-1]
        if not (keyword.iskeyword(single) or single in BUILTINS or single in ("row", "column", "i")):
            return single
    return name if is_input else f"each_{name}"


def sheet_names(names: list[str], reserved: frozenset[str]) -> dict[str, str]:
    """A unique identifier for every sheet, whose class and result names are unique as well."""

    def family(name: str) -> set[str]:
        return {name, class_name(name), f"{name}_results", f"{class_name(name)}Inputs"}

    found: dict[str, str] = {}
    used: set[str] = set(reserved) | BUILTINS
    for number, sheet in enumerate(names, start=1):
        base = snake(sheet, 30) or f"sheet_{number}"
        if keyword.iskeyword(base) or family(base) & (reserved | BUILTINS):
            base += "_sheet"
        name, count = base, 2
        while family(name) & used:
            name, count = f"{base}_{count}", count + 1
        used |= family(name)
        found[sheet] = name
    return found


def class_name(name: str) -> str:
    return "".join(part[:1].upper() + part[1:] for part in name.split("_"))
