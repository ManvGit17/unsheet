"""Logical and information functions."""

from __future__ import annotations

import math
from typing import Any

from .core import NA, NUM, VALUE, ExcelError, NotAvailable, equal, first, flatten, num, truth
from .spec import spec


def if_error(value: Any, fallback: Any) -> Any:
    """`value`, or `fallback` when it is an error."""
    if isinstance(value, ExcelError) and not isinstance(value, NotAvailable):
        return fallback
    return value


def if_na(value: Any, fallback: Any) -> Any:
    """`value`, or `fallback` when it is #N/A."""
    return fallback if isinstance(value, ExcelError) and value.code == "#N/A" else value


def is_error(value: Any) -> Any:
    """Is this any error?"""
    return value if isinstance(value, NotAvailable) else isinstance(value, ExcelError)


def is_na(value: Any) -> Any:
    """Is this #N/A?"""
    if isinstance(value, NotAvailable):
        return value
    return isinstance(value, ExcelError) and value.code == "#N/A"


def truths(values: Any) -> Any:
    """The TRUE/FALSE values AND and OR look at, or the first error."""
    found = []
    for value in values:
        if isinstance(value, (list, tuple)):
            for item in flatten(value):
                if isinstance(item, ExcelError):
                    return item
                if isinstance(item, (bool, int, float)):
                    found.append(item != 0)
        elif value is not None:
            item = truth(value)
            if isinstance(item, ExcelError):
                return item
            found.append(item)
    return found or VALUE


def all_true(*values: Any) -> Any:
    """AND for values that may be errors, text or ranges."""
    found = truths(values)
    return found if isinstance(found, ExcelError) else all(found)


def any_true(*values: Any) -> Any:
    """OR for values that may be errors, text or ranges."""
    found = truths(values)
    return found if isinstance(found, ExcelError) else any(found)


def negate(value: Any) -> Any:
    """NOT for a value that may be an error or text."""
    value = truth(value)
    return value if isinstance(value, ExcelError) else not value


def problem_in(*values: Any) -> Any:
    """The first of these values that is an error, or None when there is none."""
    return next((v for v in values if isinstance(v, ExcelError)), None)


def whole_number(value: Any) -> Any:
    """Read a cell as a number and drop its decimals, as Excel does for counts and positions."""
    number = num(value)
    if isinstance(number, ExcelError):
        return number
    return math.trunc(number) if math.isfinite(number) else NUM


def odd_count_true(*values: Any) -> Any:
    """XOR: is an odd number of these true?"""
    found = truths(values)
    return found if isinstance(found, ExcelError) else sum(found) % 2 == 1


def first_true(*pairs: Any) -> Any:
    """IFS: condition, result, condition, result... gives the result after the first true condition."""
    for i in range(0, len(pairs) - 1, 2):
        condition = truth(pairs[i])
        if isinstance(condition, ExcelError):
            return condition
        if condition:
            return pairs[i + 1]
    return NA


def match_case(subject: Any, *choices: Any) -> Any:
    """SWITCH: the result paired with the first equal choice. A choice left over at the end is the default."""
    if isinstance(subject, ExcelError):
        return subject
    for i in range(0, len(choices) - 1, 2):
        found = equal(subject, choices[i])
        if isinstance(found, ExcelError):
            return found
        if found:
            return choices[i + 1]
    return choices[-1] if len(choices) % 2 else NA


def is_error_except_na(value: Any) -> Any:
    """ISERR: is this an error other than #N/A?"""
    if isinstance(value, NotAvailable):
        return value
    return isinstance(value, ExcelError) and value.code != "#N/A"


def is_number(value: Any) -> Any:
    """ISNUMBER: is this a number? Text that looks like a number is not, and neither is TRUE."""
    value = first(value)
    if isinstance(value, NotAvailable):
        return value
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def is_text(value: Any) -> Any:
    """ISTEXT: is this text? An empty cell is not."""
    value = first(value)
    return value if isinstance(value, NotAvailable) else isinstance(value, str)


def is_not_text(value: Any) -> Any:
    """ISNONTEXT: is this anything but text? True for an empty cell."""
    value = first(value)
    return value if isinstance(value, NotAvailable) else not isinstance(value, str)


def is_logical(value: Any) -> Any:
    """ISLOGICAL: is this TRUE or FALSE?"""
    value = first(value)
    return value if isinstance(value, NotAvailable) else isinstance(value, bool)


def is_blank(value: Any) -> Any:
    """ISBLANK: is this cell empty? A cell holding "" is not."""
    value = first(value)
    return value if isinstance(value, NotAvailable) else value is None


def is_even(value: Any) -> Any:
    """ISEVEN: is this number even, ignoring its decimals?"""
    if isinstance(value, bool):
        return VALUE
    number = whole_number(value)
    return number if isinstance(number, ExcelError) else number % 2 == 0


def is_odd(value: Any) -> Any:
    """ISODD: is this number odd, ignoring its decimals?"""
    even = is_even(value)
    return even if isinstance(even, ExcelError) else not even


def number_or_zero(value: Any) -> Any:
    """N: numbers stay, TRUE is 1, text and empty cells are 0."""
    value = first(value)
    if isinstance(value, (int, float)):
        return value + 0
    return value if isinstance(value, ExcelError) else 0


ERROR_NUMBERS = {
    "#NULL!": 1, "#DIV/0!": 2, "#VALUE!": 3, "#REF!": 4, "#NAME?": 5, "#NUM!": 6, "#N/A": 7,
    "#GETTING_DATA": 8, "#SPILL!": 9, "#CALC!": 14,
}  # fmt: skip


def error_number(value: Any) -> Any:
    """ERROR.TYPE: which error this is, as a number, or #N/A when it is not an error."""
    value = first(value)
    if isinstance(value, NotAvailable):
        return value
    return ERROR_NUMBERS.get(value.code, NA) if isinstance(value, ExcelError) else NA


def type_number(value: Any) -> Any:
    """TYPE: 1 for a number or empty cell, 2 text, 4 TRUE/FALSE, 16 an error, 64 several cells."""
    if isinstance(value, NotAvailable):
        return value
    if isinstance(value, list):
        return 64
    if isinstance(value, bool):
        return 4
    return 2 if isinstance(value, str) else 16 if isinstance(value, ExcelError) else 1


EXCEL = {
    "IFERROR": spec("if_error", "value value", returns="NTBK"),
    "IFNA": spec("if_na", "value value", returns="NTBK"),
    "ISERROR": spec("is_error", "value", returns="B", safe=True, takes_text=True),
    "ISNA": spec("is_na", "value", returns="B", safe=True, takes_text=True),
    "AND": spec("all_true", "values", repeat=1, returns="B"),
    "OR": spec("any_true", "values", repeat=1, returns="B"),
    "NOT": spec("negate", "value", returns="B", safe=True),
    "XOR": spec("odd_count_true", "values", repeat=1, returns="B"),
    "IFS": spec("first_true", "value value", repeat=2, least=2, returns="NTBK"),
    "SWITCH": spec("match_case", "value value value", repeat=1, least=3, returns="NTBK"),
    "ISERR": spec("is_error_except_na", "value", returns="B", safe=True, takes_text=True),
    "ISNUMBER": spec("is_number", "value", returns="B", safe=True, takes_text=True),
    "ISTEXT": spec("is_text", "value", returns="B", safe=True, takes_text=True),
    "ISNONTEXT": spec("is_not_text", "value", returns="B", safe=True, takes_text=True),
    "ISLOGICAL": spec("is_logical", "value", returns="B", safe=True, takes_text=True),
    "ISBLANK": spec("is_blank", "value", returns="B", safe=True, takes_text=True),
    "ISEVEN": spec("is_even", "value", returns="B"),
    "ISODD": spec("is_odd", "value", returns="B"),
    "N": spec("number_or_zero", "value", safe=True, takes_text=True),
    "ERROR.TYPE": spec("error_number", "value"),
    "TYPE": spec("type_number", "value", safe=True, takes_text=True),
}
