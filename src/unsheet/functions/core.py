"""How Excel treats values. Pieces of this file are copied into generated code when needed.

Every function here and in the other files of this folder follows the same rules:

* it never raises: an Excel error is returned as an `ExcelError` value;
* it takes plain Python values: numbers, text, True/False, None for an empty cell, `ExcelError`,
  and lists (or lists of rows) for ranges;
* it depends only on the standard library and on other functions in this folder.
"""

from __future__ import annotations

import datetime
import json
import math
import re
from collections.abc import Callable, Iterable, Iterator
from typing import Any


class ExcelError:
    """An error such as #DIV/0!. Arithmetic with one gives the same error back, as in Excel."""

    def __init__(self, code: str) -> None:
        self.code = code

    def __repr__(self) -> str:
        return self.code

    def _same(self, *_: object) -> ExcelError:
        return self

    __add__ = __radd__ = __sub__ = __rsub__ = __mul__ = __rmul__ = _same
    __truediv__ = __rtruediv__ = __pow__ = __rpow__ = __neg__ = __abs__ = _same
    __lt__ = __le__ = __gt__ = __ge__ = _same

    def _refuse(self, *_: object) -> Any:
        raise ValueError(f"this value is the Excel error {self.code}")

    __bool__ = __float__ = __int__ = __round__ = _refuse


class NotAvailable(ExcelError):
    """A value unsheet could not work out. It spreads like an error; using it raises an exception."""

    def __init__(self, reason: str) -> None:
        super().__init__("not available")
        self.reason = reason

    def __repr__(self) -> str:
        return f"<not available: {self.reason}>"

    def _refuse(self, *_: object) -> Any:
        raise NotImplementedError(f"this value is not available: {self.reason}")

    __bool__ = __float__ = __int__ = __round__ = __format__ = _refuse


NULL = ExcelError("#NULL!")
DIV0 = ExcelError("#DIV/0!")
VALUE = ExcelError("#VALUE!")
REF = ExcelError("#REF!")
NAME = ExcelError("#NAME?")
NUM = ExcelError("#NUM!")
NA = ExcelError("#N/A")
GETTING_DATA = ExcelError("#GETTING_DATA")
SPILL = ExcelError("#SPILL!")
CALC = ExcelError("#CALC!")

NUMBER_TEXT = re.compile(r"\s*([+-]?)\s*[$]?\s*([+-]?)((?:\d+(?:,\d{3})*|\d*)(?:\.\d*)?(?:[eE][+-]?\d+)?)\s*(%?)\s*")


def text_to_number(value: str) -> Any:
    """The number a text stands for, or #VALUE!. Accepts 1,234.5 and 12% and (5) as Excel does."""
    text = value.strip()
    if text.startswith("(") and text.endswith(")") and len(text) > 2 and text[1] not in "+-(":
        inner = text_to_number(text[1:-1])
        return inner if isinstance(inner, ExcelError) else -inner
    match = NUMBER_TEXT.fullmatch(text)
    if not match or not re.match(r"\.?\d", match[3]) or (match[1] and match[2]):
        return VALUE
    number = float(match[3].replace(",", ""))
    if not math.isfinite(number):
        return VALUE
    if match[4]:
        number /= 100
    return -number if "-" in (match[1], match[2]) else number


def num(value: Any) -> Any:
    """Read a cell as a number: empty is 0, TRUE is 1, "12" is 12, other text is #VALUE!."""
    if isinstance(value, (int, float)):
        return value + 0
    if value is None:
        return 0
    if isinstance(value, str):
        number = text_to_number(value)
        if isinstance(number, ExcelError):
            return date_text_to_number(value)
        return number
    if isinstance(value, list):
        return num(first(value))
    return value


DATE_TEXTS = ("%m/%d/%Y", "%m/%d/%y", "%Y/%m/%d", "%d/%b/%Y", "%d/%b/%y", "%d %b %Y", "%d %B %Y",
              "%B %d, %Y", "%b %d, %Y", "%b/%y", "%b/%Y")  # fmt: skip
MONTH = "(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]{0,6}"
DATE_SHAPE = re.compile(
    rf"\d{{1,4}}[-/ ](?:\d{{1,2}}|{MONTH})[-/ ]\d{{1,4}}|{MONTH}[-/ ]\d{{1,4}}(?:, ?\d{{4}})?"
    r"|\d{1,2}(?::\d\d){1,2}(?: ?[ap]m)?",
    re.IGNORECASE,
)
TIME_TEXTS = ("%H:%M", "%H:%M:%S", "%I:%M %p", "%I:%M:%S %p")


def date_text_to_number(value: str) -> Any:
    """Excel also reads texts such as "1/31/2001" and "14:30" as numbers when it calculates with them."""
    words = value.strip()
    if not DATE_SHAPE.fullmatch(words):
        return VALUE
    for form in DATE_TEXTS:
        try:
            day = datetime.datetime.strptime(words.replace("-", "/"), form)
        except ValueError:
            continue
        year = day.year + (100 if "%y" in form and 1900 < day.year < 1930 else 0)
        year -= 100 if "%y" in form and year >= 2030 else 0
        serial = (day.replace(year=year) - datetime.datetime(1899, 12, 30)).days if year >= 1900 else 0
        return VALUE if serial < 2 else serial if serial > 60 else serial - 1
    for form in TIME_TEXTS:
        try:
            time = datetime.datetime.strptime(words.upper(), form)
        except ValueError:
            continue
        return (time.hour * 3600 + time.minute * 60 + time.second) / 86400
    return VALUE


def text(value: Any) -> Any:
    """Read a cell as text, writing numbers the way Excel does when it joins them to text."""
    if isinstance(value, (str, ExcelError)):
        return value
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, list):
        return text(first(value))
    return general(value)


def general(number: float) -> str:
    """Write a number in Excel's General format, with up to 15 significant digits."""
    if number == 0:
        return "0"
    if not math.isfinite(number):
        return "#NUM!"
    digits, _, power_text = f"{abs(number):.14e}".partition("e")
    exponent = int(power_text)
    digits = digits.replace(".", "").rstrip("0") or "0"
    sign = "-" if number < 0 else ""
    if -5 <= exponent < 0 and len(digits) - exponent <= 20:
        return f"{sign}0.{'0' * (-exponent - 1)}{digits}"
    if 0 <= exponent < 21:
        whole = digits[: exponent + 1].ljust(exponent + 1, "0")
        rest = digits[exponent + 1 :]
        return f"{sign}{whole}.{rest}" if rest else f"{sign}{whole}"
    mantissa = digits[0] + ("." + digits[1:] if len(digits) > 1 else "")
    return f"{sign}{mantissa}E{'+' if exponent > 0 else '-'}{abs(exponent):02d}"


def truth(value: Any) -> Any:
    """Read a cell as a condition: 0 and empty are false, other numbers are true."""
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value != 0
    if value is None:
        return False
    if isinstance(value, str):
        return {"true": True, "false": False}.get(value.strip().lower(), VALUE)
    if isinstance(value, list):
        return truth(first(value))
    return value


def first(value: Any) -> Any:
    """The top-left value of a range."""
    while isinstance(value, list):
        if not value:
            return VALUE
        value = value[0]
    return value


def first_error(*values: Any) -> Any:
    """The first of the values that is an error, which is the one Excel shows."""
    return next(value for value in values if isinstance(value, ExcelError))


def as_table(value: Any) -> Any:
    """A list of rows. An error in its place becomes a table that holds that error."""
    return value if isinstance(value, list) else [[value]]


def or_zero(value: Any) -> Any:
    """A formula that points at an empty cell shows 0."""
    return 0 if value is None else value


def div(a: Any, b: Any) -> Any:
    """a / b, giving #DIV/0! instead of an exception."""
    a, b = num(a), num(b)
    if isinstance(a, ExcelError):
        return a
    if isinstance(b, ExcelError):
        return b
    return DIV0 if b == 0 else a / b


def power(a: Any, b: Any) -> Any:
    """a to the power b, giving #NUM! where Excel does."""
    a, b = num(a), num(b)
    if isinstance(a, ExcelError):
        return a
    if isinstance(b, ExcelError):
        return b
    if a == 0 and b <= 0:
        return NUM if b == 0 else DIV0
    try:
        result = float(a) ** b
    except OverflowError:
        return NUM
    return NUM if isinstance(result, complex) or not math.isfinite(result) else result


def settle(result: Any, a: Any) -> Any:
    """Excel shows 0 when adding or subtracting leaves only a rounding remainder of `a`."""
    if isinstance(result, ExcelError) or not isinstance(a, (int, float)):
        return result
    return 0 if abs(result) < abs(a) * 2**-48 else result


def fifteen_digits(number: float) -> float:
    """Excel compares numbers by their first 15 significant digits."""
    return float(f"{number:.14e}")


def compare(a: Any, b: Any) -> Any:
    """-1, 0 or 1 in Excel's order: numbers, then text (ignoring case), then FALSE and TRUE."""
    a, b = first(a), first(b)
    if isinstance(a, ExcelError):
        return a
    if isinstance(b, ExcelError):
        return b
    if a is None:
        a = {str: "", bool: False}.get(type(b), 0)
    if b is None:
        b = {str: "", bool: False}.get(type(a), 0)
    rank_a = 2 if isinstance(a, bool) else 1 if isinstance(a, str) else 0
    rank_b = 2 if isinstance(b, bool) else 1 if isinstance(b, str) else 0
    if rank_a != rank_b:
        return -1 if rank_a < rank_b else 1
    if rank_a == 1:
        a, b = a.lower(), b.lower()
    elif rank_a == 0 and a != b:
        a, b = fifteen_digits(a), fifteen_digits(b)
    return 0 if a == b else -1 if a < b else 1


def equal(a: Any, b: Any) -> Any:
    """a = b the way Excel decides it: ignoring case, and to 15 digits."""
    order = compare(a, b)
    return order if isinstance(order, ExcelError) else order == 0


def differs(a: Any, b: Any) -> Any:
    """a <> b the way Excel decides it."""
    order = compare(a, b)
    return order if isinstance(order, ExcelError) else order != 0


def less(a: Any, b: Any) -> Any:
    """a < b in Excel's order."""
    order = compare(a, b)
    return order if isinstance(order, ExcelError) else order < 0


def at_most(a: Any, b: Any) -> Any:
    """a <= b in Excel's order."""
    order = compare(a, b)
    return order if isinstance(order, ExcelError) else order <= 0


def greater(a: Any, b: Any) -> Any:
    """a > b in Excel's order."""
    order = compare(a, b)
    return order if isinstance(order, ExcelError) else order > 0


def at_least(a: Any, b: Any) -> Any:
    """a >= b in Excel's order."""
    order = compare(a, b)
    return order if isinstance(order, ExcelError) else order >= 0


def when(condition: Any, yes: Any, no: Any = False) -> Any:
    """IF for a condition that may be an error or text."""
    condition = truth(condition)
    if isinstance(condition, ExcelError):
        return condition
    return yes if condition else no


def flatten(values: Iterable[Any]) -> Iterator[Any]:
    """Every value in a mix of single values, lists and lists of rows."""
    for value in values:
        if isinstance(value, (list, tuple)):
            yield from flatten(value)
        else:
            yield value


def numbers_in(values: Iterable[Any]) -> Any:
    """The numbers Excel would use in SUM, MAX and so on, or the first error found.

    Inside a range only real numbers count. A value written directly as an argument is
    converted instead, so SUM("3", TRUE) is 4.
    """
    found: list[float] = []
    for value in values:
        if isinstance(value, (list, tuple)):
            for item in flatten(value):
                if isinstance(item, ExcelError):
                    return item
                if isinstance(item, (int, float)) and not isinstance(item, bool):
                    found.append(item)
        elif value is not None:
            number = num(value)
            if isinstance(number, ExcelError):
                return number
            found.append(number)
    return found


def unavailable_in(values: Iterable[Any]) -> Any:
    """The first NotAvailable value, or None. Functions that ignore errors must check this first."""
    return next((v for v in flatten(values) if isinstance(v, NotAvailable)), None)


def elementwise(function: Callable[..., Any], *arrays: Any) -> Any:
    """Apply a function cell by cell, stretching single values, rows and columns to fit."""
    grids = [a if a and isinstance(a[0], list) else [a] if isinstance(a, list) else [[a]] for a in arrays]
    height, width = max(len(g) for g in grids), max(len(g[0]) for g in grids)

    def pick(grid: list[list[Any]], r: int, c: int) -> Any:
        r, c = 0 if len(grid) == 1 else r, 0 if len(grid[0]) == 1 else c
        return grid[r][c] if r < len(grid) and c < len(grid[r]) else NA

    return [[function(*(pick(g, r, c) for g in grids)) for c in range(width)] for r in range(height)]


def side_by_side(*columns: list[Any]) -> list[list[Any]]:
    """Put columns next to each other and return the rows."""
    return [list(row) for row in zip(*columns)]


def fit(value: Any, rows: int, columns: int) -> list[list[Any]]:
    """Spread an array result over the cells its formula was entered in."""
    if not isinstance(value, list):
        return [[value] * columns for _ in range(rows)]
    grid = value if value and isinstance(value[0], list) else [value]

    def pick(r: int, c: int) -> Any:
        r, c = 0 if len(grid) == 1 else r, 0 if len(grid[0]) == 1 else c
        return or_zero(grid[r][c]) if r < len(grid) and c < len(grid[r]) else NA

    return [[pick(r, c) for c in range(columns)] for r in range(rows)]


def load_lists(source: str) -> Any:
    """Read inputs.json, turning {"error": "#N/A"} back into an error value."""
    return json.loads(source, object_hook=lambda d: ExcelError(d["error"]) if list(d) == ["error"] else d)


EXCEL: dict[str, Any] = {}
