"""Give every region a name a person would have picked: from headers, labels and named ranges.

`_Page` answers questions about one sheet: what is the header above this cell, the label to its
left, the section it is in? `_draft` turns the answers into a first name. Names that clash are
then made longer with the most telling difference (`_separate`), and only numbered if nothing helps.

Names depend on text and on where cells are, never on the numbers in them. The one exception is a
row or column of years or dates, which are labels. A formula's saved answer is never used.
"""

from __future__ import annotations

import keyword
import re
import unicodedata
from bisect import bisect_left, bisect_right
from collections import defaultdict
from collections.abc import Iterable
from dataclasses import dataclass, field
from datetime import date, timedelta
from functools import lru_cache
from itertools import pairwise
from typing import TYPE_CHECKING

from .patterns import ACROSS, DOWN, Rect
from .reader import Cell, Sheet, Workbook, WorkbookError, column_letters, is_date_format, split_range

if TYPE_CHECKING:
    from .layout import Region


def _list(text: str) -> list[str]:
    return text.split()


BUILTINS = frozenset(_list(
    "abs all any bool dict enumerate filter float input int len list map max min next object open pow print "
    "range reversed round set slice sorted str sum super tuple type vars zip id iter hash format self "
    "isinstance divmod repr"
))  # fmt: skip
MONTHS = _list("jan feb mar apr may jun jul aug sep oct nov dec")

# -- text to identifiers -------------------------------------------------------------------------

_LETTERS = str.maketrans({
    "ß": "ss", "æ": "ae", "Æ": "AE", "œ": "oe", "Œ": "OE", "ø": "o", "Ø": "O", "ł": "l", "Ł": "L",
    "đ": "d", "Đ": "D", "ð": "d", "Ð": "D", "þ": "th", "Þ": "Th", "ı": "i",
    "'": None, "\u2018": None, "\u2019": None, "™": " ", "®": " ", "©": " ",
})  # fmt: skip
_PER = re.compile(
    r"\s*/\s*(?=(?:unit|kg|g|t|ton|tonne|lb|oz|[kmgt]wh|[km]w|gj|mmbtu|therm|bbl|barrel|gal|gallon|l|litre|liter|"
    r"m2|m3|m|km|mile|sq ?ft|sqm|hr|hour|day|week|month|year|yr|person|head|employee|customer|share|item|piece)\b)",
    re.I,
)
_SIGNS = (
    (re.compile(r">="), " at least "), (re.compile(r"<="), " up to "), (re.compile(r">"), " over "),
    (re.compile(r"<"), " under "), (re.compile(r"%"), " pct "), (re.compile(r"#"), " number "),
    (re.compile(r"(?<=\d)\+"), " plus "), (re.compile(r"[&+]"), " and "), (re.compile(r"@"), " at "),
    (_PER, " per "),
)  # fmt: skip
# unitPrice and GDPGrowth are two words, kWh and MWh are one
_CAMEL = re.compile(r"(?<=[a-z][a-z])(?=[A-Z])|(?<=[a-z0-9])(?=[A-Z][a-z]{2})|(?<=[A-Z])(?=[A-Z][a-z]{2})")
_NUMBER_WORDS = {
    **{str(n): w for n, w in enumerate(_list("one two three four five six seven eight nine ten eleven twelve"), 1)},
    **{o: w for o, w in zip(
        _list("1st 2nd 3rd 4th 5th 6th 7th 8th 9th 10th"),
        _list("first second third fourth fifth sixth seventh eighth ninth tenth"),
    )},
}  # fmt: skip
_BRACKETS = re.compile(r"\([^()]*\)|\[[^\[\]]*\]|\{[^{}]*\}")
_CLAUSE = re.compile(r"[;:,.!?](?=\s|$)|\s[-\u2013\u2014]\s")
_ASIDE = re.compile(r"\s(?:that|which|where|when|because|if|assuming|used|so|to be)\s", re.I)
_SMALL_WORDS = frozenset(_list(
    "a an and are as at be been by for from has have if in into is it its of on or our please should that the "
    "their then there these this those to was we were which will with you your"
))


def _ascii(text: str) -> str:
    """Latin letters without accents. Other scripts are dropped, and if they are most of it, everything is."""
    plain, lost, kept = [], 0, 0
    for ch in unicodedata.normalize("NFKD", text.translate(_LETTERS)):
        if ch.isascii():
            plain.append(ch)
            kept += ch.isalpha()
        elif ch.isalpha():
            lost += 1
            plain.append(" ")
        elif unicodedata.category(ch) not in ("Mn", "Cf"):
            plain.append(" ")
    return "" if lost > kept else "".join(plain)


@lru_cache(maxsize=20_000)
def _words(text: str, limit: int = 40) -> str:
    """Lower-case words joined by underscores. May still start with a digit."""
    plain = _CAMEL.sub("_", _ascii(text[:400]))
    for sign, word in _SIGNS:
        plain = sign.sub(word, plain)
    name = ""
    for word in re.findall(r"[a-z0-9]+", plain.lower()):
        if name and len(name) + len(word) + 1 > limit:
            break
        name = f"{name}_{word}" if name else word[:limit]
    return name


def _identifier(words: str) -> str:
    """Words that do not start with a digit: 2024 becomes y2024, 12_month becomes twelve_month."""
    if not words[:1].isdigit():
        return words
    first, _, rest = words.partition("_")
    if rest and rest[0].isalpha() and first in _NUMBER_WORDS:
        return f"{_NUMBER_WORDS[first]}_{rest}"
    return ("y" if re.fullmatch(r"(19|20)\d\d", first) else "n") + words


def snake(text: str, limit: int = 40) -> str:
    """A safe lower-case identifier made from any text, or "" when nothing usable is left."""
    return _identifier(_words(text, limit))


def one_line(text: str, limit: int = 60) -> str:
    """Text that is safe inside a comment or docstring."""
    # Control characters, line breaks of any kind and text-direction marks are not printable
    clean = "".join(ch if ch.isprintable() else " " for ch in text)
    clean = re.sub(r"\s+", " ", clean).strip().replace("\\", "/").replace('"', "'")
    return clean if len(clean) <= limit else clean[: limit - 1].rstrip() + "…"


def _in_brackets(text: str) -> str:
    return " ".join(part[1:-1] for part in _BRACKETS.findall(text[:400]))


@lru_cache(maxsize=20_000)
def _label_words(text: str, limit: int = 40) -> str:
    """The telling words of a label: no units or notes in brackets, and no whole sentences."""
    text = text[:400]
    outside = _BRACKETS.sub(" ", text)
    if not _words(outside):
        outside = _in_brackets(text) or text
    elif len(_words(outside)) == 1:  # P (EUR) says more than P
        outside = text
    if len(outside.split()) > 6:
        outside = next((part for part in _CLAUSE.split(outside) if _words(part)), outside)
    if len(outside.split()) > 6:
        start = _ASIDE.split(outside)[0]
        outside = start if len(start.split()) > 1 else outside
        telling = [w for w in outside.split() if w.lower().strip(".,") not in _SMALL_WORDS]
        outside = " ".join((telling or outside.split())[:5])
    return _words(outside, limit)


def _join(*parts: str) -> str:
    """Put words together without saying anything twice."""
    done: list[str] = []
    for part in parts:
        words = part.split("_") if part else []
        if not words or set(words) <= set(done):
            continue
        if set(done) <= set(words):
            done = words
            continue
        overlap = next((n for n in range(min(len(done), len(words)), 0, -1) if done[-n:] == words[:n]), 0)
        done += words[overlap:]
    return "_".join(done)


# -- what a sheet says about its cells -----------------------------------------------------------

_UNITS = frozenset(_list(
    "% pct $ £ € usd eur gbp chf jpy inr aud cad $m £m €m $k £k €k $000 £000 usdm eurm gbpm $bn £bn €bn "
    "g kg t ton tons tonne tonnes lb lbs kwh mwh gwh twh kw mw gw gj mmbtu therm therms bbl m m2 m3 km mi ft "
    "sqft sqm l h hr hrs hour hours day days week weeks month months yr yrs year years p.a. pa x ea each pcs "
    "unit units no number bps ratio"
))
_VAGUE_HEADERS = frozenset(_list(
    "value values input inputs amount figure figures number data assumption assumptions result results answer output "
    "unit units note notes comment comments source"
))
_VAGUE_SECTIONS = frozenset(_list(
    "item items description name category line label account particulars details"
)) | _VAGUE_HEADERS  # fmt: skip
_TIME_WORDS = frozenset(_list("year years month months date dates quarter quarters period periods week weeks day days"))
_TOTALS = frozenset(("total", "totals", "subtotal", "sub_total", "sum", "average"))


def _is_unit(text: str) -> bool:
    bare = text.strip("()[] .").lower()
    return bare in _UNITS or bare.startswith("per ") or (
        "/" in bare and all(p.strip() in _UNITS or not p.strip() for p in bare.split("/"))
    )  # fmt: skip


def _count(sorted_items: list[int], first: int, last: int) -> int:
    """How many items lie between first and last, both included."""
    return max(0, bisect_right(sorted_items, last) - bisect_left(sorted_items, first))


def _before(sorted_items: list[int], at: int) -> int:
    """The largest item below `at`, or 0."""
    place = bisect_left(sorted_items, at)
    return sorted_items[place - 1] if place else 0


def _time_label(cell: Cell, date1904: bool) -> tuple[str, float] | None:
    """A typed-in year or date as words, with the number behind it."""
    value = cell.constant
    if cell.formula is not None or isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    if is_date_format(cell.number_format):
        if not 366 <= value < 2_900_000:
            return None
        day = (date(1904, 1, 1) if date1904 else date(1899, 12, 30)) + timedelta(days=int(value))
        month = MONTHS[day.month - 1]
        whole_month = day.day == 1 or (day + timedelta(days=1)).day == 1
        return (f"{month}_{day.year}" if whole_month else f"{month}_{day.day}_{day.year}"), value
    if value == int(value) and 1900 <= value <= 2100:
        return str(int(value)), value
    return None


def _in_step(labels: list[tuple[int, str, float]]) -> list[tuple[int, str]]:
    """Keep years and dates only when they form a sequence: a lone 2000 is probably an amount."""
    if len(labels) < 2:
        return []
    steps = [b[2] - a[2] for a, b in pairwise(labels)]
    dates = not labels[0][1].isdigit()
    if dates:
        good = len(labels) > 2 and (min(steps) > 0 or max(steps) < 0)
    else:
        good = steps[0] in (1, -1) or (len(labels) > 2 and steps[0] != 0)
        good = good and len(set(steps)) == 1
    return [(at, text) for at, text, _ in labels] if good else []


class _Page:
    """One sheet as a reader sees it. Every question costs a few binary searches."""

    def __init__(self, sheet: Sheet, regions: Iterable[Region] = (), date1904: bool = False) -> None:
        self.sheet = sheet
        self.in_row: dict[int, list[int]] = defaultdict(list)  # filled columns of a row
        self.in_col: dict[int, list[int]] = defaultdict(list)
        self.text: dict[tuple[int, int], str] = {}
        by_row: dict[int, list[tuple[int, str, float]]] = defaultdict(list)
        by_col: dict[int, list[tuple[int, str, float]]] = defaultdict(list)
        for row, col in sorted(sheet.cells):
            cell = sheet.cells[row, col]
            if cell.formula is None and cell.constant is None:
                continue
            self.in_row[row].append(col)
            self.in_col[col].append(row)
            text = sheet.text_at(row, col)
            if text and any(ch.isalnum() or ch in "%#" for ch in text[:400]):
                self.text[row, col] = text
            time = _time_label(cell, date1904)
            if time:
                by_row[row].append((col, *time))
                by_col[col].append((row, *time))
        # Words in the middle of a list are data. Its first word can be the header.
        down: set[tuple[int, int]] = set()
        across: set[tuple[int, int]] = set()
        for region in regions:
            if not region.is_input or region.rect.size == 1:
                continue
            for at in region.rect.cells():
                if at[0] > region.rect.r0 or (region.shape == DOWN and (at[0] - 1, at[1]) in sheet.cells):
                    down.add(at)
                if at[1] > region.rect.c0 or (region.shape == ACROSS and (at[0], at[1] - 1) in sheet.cells):
                    across.add(at)
        self.headers = {at: text for at, text in self.text.items() if at not in down}
        self.headers |= {(r, c): t for r, found in by_row.items() for c, t in _in_step(found) if (r, c) not in down}
        self.labels = {at: text for at, text in self.text.items() if at not in across}
        self.times = {(r, c): t for c, found in by_col.items() for r, t in _in_step(found) if (r, c) not in across}
        self.header_rows: dict[int, list[int]] = defaultdict(list)  # column -> rows
        self.header_cols: dict[int, list[int]] = defaultdict(list)  # row -> columns
        for row, col in sorted(self.headers):
            self.header_rows[col].append(row)
            self.header_cols[row].append(col)
        self.label_cols: dict[int, list[int]] = defaultdict(list)  # row -> columns
        self.section_rows: dict[int, list[int]] = defaultdict(list)  # column -> rows
        for row, col in sorted(self.labels):
            self.label_cols[row].append(col)
            if self._is_section(row, col):
                self.section_rows[col].append(row)
        self.time_cols: dict[int, list[int]] = defaultdict(list)
        for row, col in sorted(self.times):
            self.time_cols[row].append(col)
        self._runs: dict[int, tuple[list[int], list[int]]] = {}

    def _is_section(self, row: int, col: int) -> bool:
        """A title has no values next to it, only more titles."""
        filled = self.in_row[row]
        place = bisect_right(filled, col)
        previous = col
        for at in filled[place : place + 4]:
            words = (row, at) in self.headers
            if at - previous > 2 or (words and at - previous == 2):
                return True
            if not words:
                return False
            previous = at
        return True

    def run(self, row: int, col: int) -> tuple[int, int]:
        """The first and last column of the unbroken stretch of filled cells around a cell."""
        if row not in self._runs:
            starts: list[int] = []
            ends: list[int] = []
            for at in self.in_row[row]:
                if ends and at == ends[-1] + 1:
                    ends[-1] = at
                else:
                    starts.append(at)
                    ends.append(at)
            self._runs[row] = starts, ends
        starts, ends = self._runs[row]
        place = bisect_right(starts, col) - 1
        return (starts[place], ends[place]) if place >= 0 and ends[place] >= col else (col, col)

    # -- above

    def header_row(self, row: int, col: int) -> int:
        """The row of the nearest header above a cell, or 0."""
        found = _before(self.header_rows[col], row)
        if not found:
            return 0
        filled = _count(self.in_col[col], found + 1, row - 1)
        blank = row - found - 1 - filled
        return found if blank <= max(4, filled) else 0

    def header(self, found: int, col: int) -> list[str]:
        """The header in row `found`, with the group headers above it: ["Gas", "Volume"]."""
        texts = [self.headers[found, col]]
        first, last = self.run(found, col)
        for row in range(found - 1, max(found - 3, 0), -1):
            group = col if (row, col) in self.sheet.cells else _before(self.in_row[row], col)
            text = self.headers.get((row, group)) if group >= first else None
            if text is None or len(text) > 40:
                break
            if group == first and _count(self.header_cols[row], first, last) < 2:
                break  # the only text over the table is its title
            texts.insert(0, text)
        if len(texts) > 1 and _BRACKETS.fullmatch(texts[-1]):
            texts.pop()  # a row of units such as (USD)
        return texts

    def header_words(self, texts: list[str]) -> str:
        return _join(*(_label_words(text, 30) for text in texts))

    def title(self, row: int, col: int) -> str:
        """The title of the table that has its header in this row."""
        first, last = self.run(row, col)
        first = max(1, first - 1)  # the header over the row labels is often left out
        for above in range(row - 1, max(row - 4, 0), -1):
            cols = self.header_cols[above]
            if _count(cols, first, last) == 1 and _count(self.in_row[above], first, last) == 1:
                return self.headers[above, cols[bisect_left(cols, first)]]
            if _count(self.in_row[above], first, last):
                return ""
        return ""

    # -- to the left

    def label_col(self, row: int, col: int) -> int:
        """The column of the label that belongs to a cell, or 0."""
        found = _before(self.label_cols[row], col)
        if not found:
            return 0
        between = _count(self.in_row[row], found + 1, col - 1)
        if (col - found > 8) if not between else (col - found - 1 - between > 3):
            return 0
        text = self.labels[row, found]
        before = _before(self.label_cols[row], found)
        if before and found - before <= 3:
            other = self.labels[row, before]
            weak = _is_unit(text) or not any(ch.isalpha() for ch in text) or len(text.split()) > 6 >= len(other.split())
            if weak and not _is_unit(other):
                return before
        return found

    def time_label(self, row: int, col: int) -> str:
        found = _before(self.time_cols[row], col)
        return self.times[row, found] if found else ""

    def values_in_row(self, row: int, label: int) -> int:
        """How many cells share a label."""
        cols, filled = self.label_cols[row], self.in_row[row]
        first = bisect_right(filled, label)
        while first < len(filled) and (row, filled[first]) in self.labels and filled[first] == label + 1:
            label, first = label + 1, first + 1  # units between the label and its values
        following = bisect_right(cols, label)
        return (bisect_left(filled, cols[following]) if following < len(cols) else len(filled)) - first

    def section(self, row: int, col: int, after: int = 0) -> str:
        """The nearest title above a label, in its own column or up to two columns further left."""
        best, text = after, ""
        for at in range(col, max(col - 3, 0), -1):
            reach = row if at == col else row + 1
            found = _before(self.section_rows[at], reach)
            while found and _label_words(self.labels[found, at]) in _VAGUE_SECTIONS:
                found = _before(self.section_rows[at], found)
            if found > best:
                best, text = found, self.labels[found, at]
        return text

    def right_label(self, row: int, col: int) -> str:
        """A label written after its value: 5% | interest rate."""
        text = self.labels.get((row, col + 1), "")
        follows = (row, col + 2) in self.sheet.cells and (row, col + 2) not in self.labels
        return "" if follows or _is_unit(text) else text


# -- a first name for every region ---------------------------------------------------------------


@dataclass(eq=False, slots=True)
class _Draft:
    region: Region
    base: str = ""
    texts: list[str] = field(default_factory=list)
    row: int = 0  # where the header is
    col: int = 0  # where the label is
    placed: bool = False  # named after its position, for want of anything better
    fixed: bool = False  # a name the workbook's author gave
    before: list[str] = field(default_factory=list)
    after: list[str] = field(default_factory=list)
    tried: set[str] = field(default_factory=set)
    name: str = ""


def _draft(page: _Page, region: Region) -> _Draft:
    draft = _Draft(region)
    rect = region.rect
    {DOWN: _draft_column, ACROSS: _draft_row, "cell": _draft_cell}.get(region.shape, _draft_table)(page, rect, draft)
    if not draft.base:
        draft.placed = True
        letters = column_letters(rect.c0).lower()
        draft.base = {
            DOWN: f"column_{letters}", ACROSS: f"row_{rect.r0}", "cell": f"{letters}{rect.r0}",
        }.get(region.shape, f"table_{letters}{rect.r0}")  # fmt: skip
    return draft


def _header_inside(page: _Page, rect: Rect) -> bool:
    """A whole column such as A:A brings its own header along as the first item."""
    if (rect.r0, rect.c0) not in page.headers or (rect.r0 - 1, rect.c0) in page.sheet.cells:
        return False
    if (rect.r0 + 1, rect.c0) not in page.text:
        return True
    first, last = page.run(rect.r0, rect.c0)
    if _count(page.header_cols[rect.r0], first, last) < last - first + 1:
        return False
    return any((rect.r0 + 1, c) in page.sheet.cells and (rect.r0 + 1, c) not in page.text
               for c in page.in_row[rect.r0 + 1] if first <= c <= last)  # fmt: skip


def _draft_column(page: _Page, rect: Rect, draft: _Draft) -> None:
    draft.col = page.label_col(rect.r0, rect.c0)
    draft.row = rect.r0 if _header_inside(page, rect) else page.header_row(rect.r0, rect.c0)
    if draft.row:
        draft.texts = page.header(draft.row, rect.c0)
        draft.base = page.header_words(draft.texts)
        if draft.base == "total":  # one total for each row, unlike the total of the column
            draft.base = "totals"
    elif draft.col and not any((r, draft.col) in page.sheet.cells for r in range(rect.r0 + 1, min(rect.r1, rect.r0 + 200) + 1)):
        draft.texts = [page.labels[rect.r0, draft.col]]  # one label for the whole list
        draft.base = _label_words(draft.texts[0])
    elif draft.col and (section := page.section(rect.r0, draft.col)):
        draft.texts, draft.base = [section], _label_words(section)


def _draft_row(page: _Page, rect: Rect, draft: _Draft) -> None:
    draft.col = page.label_col(rect.r0, rect.c0)
    draft.row = page.header_row(rect.r0, rect.c0)
    cells = list(rect.cells())[:50]
    if draft.region.is_input and all(at in page.headers for at in cells):  # a row of headers, used as data
        words = _label_words(page.labels[rect.r0, draft.col]) if draft.col else ""
        if words not in _TIME_WORDS and (not words or (rect.r0 + 1, draft.col) in page.text):
            draft.texts = [page.headers[at] for at in cells[:3]]
            draft.base = "headers" if any(at in page.text for at in cells) else (
                "years" if all(page.headers[at].isdigit() for at in cells) else "dates"
            )
            return
    if not draft.col and draft.region.is_input and cells[0] in page.labels and cells[1] not in page.labels:
        draft.col = rect.c0  # a whole row such as 3:3 brings its own label along
    if draft.col:
        draft.texts = [page.labels[rect.r0, draft.col]]
    elif right := page.right_label(rect.r0, rect.c1):
        draft.texts = [right]
    elif time := page.time_label(rect.r0, rect.c0):
        draft.texts = [time]
    elif draft.row and rect.r0 - draft.row <= 3 and (draft.row, rect.c0 + 1) not in page.sheet.cells:
        draft.texts = [page.headers[draft.row, rect.c0]]
    draft.base = page.header_words(draft.texts)


def _draft_cell(page: _Page, rect: Rect, draft: _Draft) -> None:
    row, col = rect.r0, rect.c0
    draft.col, draft.row = page.label_col(row, col), page.header_row(row, col)
    header = page.header(draft.row, col) if draft.row else []
    if draft.col:
        label = page.labels[row, draft.col]
        draft.base = _label_words(label)
        draft.texts = [label]
        if header and draft.base and _header_belongs(page, draft, header):
            draft.texts += header
            draft.base = _join(draft.base, page.header_words(header))
        return
    table = draft.row == row - 1 and (draft.row, col + 1) in page.headers
    right = page.right_label(row, col)
    if right and not table:
        draft.texts, draft.base = [right], _label_words(right)
        return
    time = page.time_label(row, col)
    draft.texts = header + ([time] if time else [])
    draft.base = _join(page.header_words(header), time)


def _header_belongs(page: _Page, draft: _Draft, header: list[str]) -> bool:
    """Does the header above say something that the label on the left does not?"""
    rect = draft.region.rect
    first, last = page.run(draft.row, rect.c0)
    cols = page.header_cols[draft.row]
    if any(page.headers[draft.row, c].rstrip().endswith(":") for c in {first, _before(cols, rect.c0) or first, rect.c0}
           if (draft.row, c) in page.headers):  # fmt: skip
        return False
    if page.values_in_row(rect.r0, draft.col) > 1:
        return _count(cols, draft.col + 1, last) > 1 or (draft.row, draft.col) not in page.sheet.cells
    blank = rect.r0 - draft.row + 1 - _count(page.in_col[rect.c0], draft.row, rect.r0)
    unbroken = blank <= (draft.base in _TOTALS)  # totals often stand one row apart
    plain = page.header_words(header) not in _VAGUE_HEADERS and (draft.row, rect.c0) in page.text
    return unbroken and plain and _count(cols, first, last) >= 3


def _draft_table(page: _Page, rect: Rect, draft: _Draft) -> None:
    draft.col = page.label_col(rect.r0, rect.c0)
    draft.row = page.header_row(rect.r0, rect.c0)
    text = page.section(rect.r0, draft.col, draft.row) if draft.col else ""
    if text or not draft.row:
        pass
    elif (draft.row, rect.c0 + 1) not in page.sheet.cells:
        text = page.headers[draft.row, rect.c0]  # one text above the table is its title
    else:
        above = page.header(draft.row, rect.c0)
        same = page.header(draft.row, rect.c1) if (draft.row, rect.c1) in page.headers else []
        text = above[0] if len(above) > 1 and len(same) > 1 and above[0] == same[0] else page.title(draft.row, rect.c0)
    draft.texts = [text] if text else []
    draft.base = _label_words(text)


# -- telling equal names apart -------------------------------------------------------------------


def _ask(page: _Page, draft: _Draft, question: str) -> str:
    """One more fact about a region, as words, or ""."""
    rect, shape = draft.region.rect, draft.region.shape
    if question == "note":
        return _words(" ".join(_in_brackets(text) for text in draft.texts), 24)
    if question == "section":
        return _label_words(page.section(rect.r0, draft.col or rect.c0), 24)
    if question == "title":
        return _label_words(page.title(draft.row, rect.c0), 24) if draft.row else ""
    if question == "parent":
        text = page.labels.get((rect.r0, draft.col - 1), "") if draft.col else ""
        return "" if _is_unit(text) else _label_words(text, 24)
    if question == "header":
        if not draft.row or shape in (DOWN, "grid"):
            return ""
        first = page.header(draft.row, rect.c0)
        if shape == "cell":
            return page.header_words(first)
        end = page.header_row(rect.r0, rect.c1)
        last = page.header(end, rect.c1) if end else []
        if len(first) > 1 and first[:-1] == last[:-1]:
            return page.header_words(first[:-1])
        return f"{page.header_words(first)}_to_{page.header_words(last)}" if last and first != last else ""
    if question == "time":
        first_time, last_time = page.time_label(rect.r0, rect.c0), page.time_label(rect.r1, rect.c0)
        return first_time if first_time == last_time else f"{first_time}_to_{last_time}" if last_time else ""
    letters = column_letters(rect.c0).lower()  # "place"
    if shape in (DOWN, "grid"):
        return f"from_row_{rect.r0}"
    if shape == ACROSS:
        return f"from_column_{letters}" if draft.placed else f"row_{rect.r0}"
    return "" if draft.placed else f"column_{letters}" if draft.col else f"row_{rect.r0}"


_QUESTIONS = ("note", "section", "title", "parent", "header", "time")


def _spell(draft: _Draft, reserved: frozenset[str], before: list[str], after: list[str]) -> str:
    """The full name with extra words put where they read best."""
    base = draft.base
    if before and draft.texts and base != "totals" and _label_words(draft.texts[0]) in _TOTALS:  # total_revenue, not revenue_total
        first = _label_words(draft.texts[0])
        base = _join(first, *before, base.removeprefix(first).strip("_"))
    elif before:
        base = _join(*before, base)
    name = _identifier(_join(base, *after))
    if keyword.iskeyword(name) or name in reserved or name in BUILTINS:
        single = draft.region.shape == "cell"
        if name == "value":
            return "cell_value" if single else "values"
        name += "_value" if single else "_values"
    return name


def _separate(pages: dict[str, _Page], group: list[_Draft], reserved: frozenset[str]) -> None:
    """Add the fact that best tells regions with the same name apart."""
    lines = [d for d in group if d.region.shape != "cell"]
    keeper = next((d for d in group if d.fixed), lines[0] if len(lines) == 1 else None)
    movers = [d for d in group if d is not keeper]
    best: tuple[int, str, list[str]] = (1, "", [])
    for question in _QUESTIONS:
        if movers[0].placed or any(question in d.tried for d in movers):
            continue
        words = [_ask(pages[d.region.sheet], d, question) for d in movers]
        names = {_spell(d, reserved, *_with(d, question, w)) for d, w in zip(movers, words)}
        if keeper:
            names.add(keeper.name)
        if len(names) > best[0]:
            best = (len(names), question, words)
        if len(names) == len(group):
            break
    question = best[1]
    words = best[2]
    if not question:
        question = "place"
        if any("place" in d.tried for d in movers):
            return
        words = [_ask(pages[d.region.sheet], d, question) for d in movers]
    for draft, word in zip(movers, words):
        draft.before, draft.after = _with(draft, question, word)
        draft.tried.add(question)
        draft.name = _spell(draft, reserved, draft.before, draft.after)


def _with(draft: _Draft, question: str, words: str) -> tuple[list[str], list[str]]:
    if not words:
        return draft.before, draft.after
    if question in ("section", "title", "parent"):
        return [words, *draft.before], draft.after
    return draft.before, [*draft.after, words]


def _given_names(book: Workbook) -> dict[tuple[str, Rect], str]:
    """Names that the workbook's author gave to exactly one rectangle."""
    found: dict[tuple[str, Rect], str] = {}
    for defined in book.names:
        match = re.fullmatch(r"=?(?:'((?:[^']|'')+)'|([^'!:,()\[\]]+))!(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)",
                             defined.text.strip())  # fmt: skip
        if not match or defined.name.startswith("_") or defined.name in ("Print_Area", "Print_Titles"):
            continue
        sheet = (match[1] or "").replace("''", "'") or match[2]
        try:
            found.setdefault((sheet.lower(), Rect(*split_range(match[3]))), defined.name)
        except WorkbookError:
            continue
    for table in book.tables:
        top, bottom = table.first_row + table.header_rows, table.last_row - table.totals_rows
        for number, column in enumerate(table.columns):
            col = table.first_col + number
            found.setdefault((table.sheet.lower(), Rect(top, col, bottom, col)), column)
    return found


def find_label(sheet: Sheet, rect: Rect, shape: str) -> str:
    """The text that a reader of the sheet would take as this rectangle's title."""
    from .layout import Region

    return ", ".join(_draft(_Page(sheet), Region(sheet.name, rect, shape, is_input=False)).texts)


def name_regions(
    book: Workbook, regions: Iterable[Region], reserved: frozenset[str], outside: Iterable[Sheet] = ()
) -> None:
    """Fill in `label` and `name` for every region. Names are unique within (sheet, is_input)."""
    sheets = {s.name: s for s in [*book.sheets, *outside]}
    by_sheet: dict[str, list[Region]] = defaultdict(list)
    for region in regions:
        by_sheet[region.sheet].append(region)
    given = _given_names(book)
    pages = {
        name: _Page(sheets.get(name) or Sheet(name), found, book.date1904) for name, found in by_sheet.items()
    }  # fmt: skip
    for sheet, found in by_sheet.items():
        for is_input in (True, False):
            drafts = []
            for region in found:
                if region.is_input != is_input:
                    continue
                draft = _draft(pages[sheet], region)
                own = given.get((sheet.lower(), region.rect), "")
                if words := _label_words(own):
                    draft.base, draft.fixed, draft.placed = words, True, False
                    draft.texts = draft.texts or [own]
                draft.name = _spell(draft, reserved, [], [])
                drafts.append(draft)
            _settle(pages, drafts, reserved)
            for draft in drafts:
                draft.region.name = draft.name
                draft.region.label = one_line(", ".join(draft.texts))


def _settle(pages: dict[str, _Page], drafts: list[_Draft], reserved: frozenset[str]) -> None:
    """Make the names of one group of regions unique."""
    for _ in range(len(_QUESTIONS) + 2):
        groups: dict[str, list[_Draft]] = defaultdict(list)
        for draft in drafts:
            groups[draft.name].append(draft)
        clashes = [group for group in groups.values() if len(group) > 1]
        if not clashes:
            return
        for group in clashes:
            _separate(pages, group, reserved)
    taken = {draft.name for draft in drafts}
    seen: set[str] = set()
    following: dict[str, int] = defaultdict(lambda: 2)
    for draft in drafts:
        base = draft.name
        if base in seen:
            while draft.name in taken or draft.name in reserved:
                draft.name = f"{base}_{following[base]}"
                following[base] += 1
            taken.add(draft.name)
        seen.add(draft.name)


# -- other names ---------------------------------------------------------------------------------

_NO_SINGULAR = frozenset(_list(
    "sales gas units hours goods series species news lens shares savings earnings proceeds means cogs ebits always "
    "yes plus minus canvas atlas bias alias perhaps headquarters logistics economics analytics statistics physics "
    "electronics operations overheads arrears odds receivables payables opex capex"
))
_ES = ("sses", "shes", "tches", "xes", "zzes", "nches", "uses")


def _singular(word: str) -> str:
    """One of several: prices -> price. Returns "" unless it is safe."""
    if word in _NO_SINGULAR or len(word) < 4 or not word.endswith("s") or word.endswith(("ss", "us", "is", "ous")):
        return ""
    if word.endswith("ies"):
        return word[:-3] + "y" if len(word) > 5 else word[:-1]
    if word.endswith(_ES) and not word.endswith(("ouses", "auses")) and word not in ("uses", "axes"):
        return word[:-2]
    return word[:-1]


def element_name(name: str, *, is_input: bool) -> str:
    """What to call one item of a list called `name` in a loop.

    A plural gives its singular: `for price in prices`. Otherwise an input lends its own name, as in
    `for units in inputs.units`, and a local list needs another: `for each_revenue in revenue`.
    """
    if re.fullmatch(r"(column_[a-z]{1,3}|row_\d+|table_[a-z]{1,3}\d+)", name):
        return name if is_input else f"{name}_value"
    front, _, last = name.rpartition("_")
    one = _singular(last)
    if one:
        single = f"{front}_{one}" if front else one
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
        linked = re.match(r"\[\d+\]", sheet)  # a sheet of another workbook
        base = _label_words(sheet[linked.end() :], 30) if linked else _words(sheet, 30)
        base = _identifier(f"linked_{base}".rstrip("_") if linked else base) or f"sheet_{number}"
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
