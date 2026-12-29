"""Text functions, with Excel's number formats for TEXT.

Excel counts text in UTF-16 units, so an emoji has length 2 there and length 1 here.
"""

from __future__ import annotations

import math
import re
from fractions import Fraction
from typing import Any

from .core import CALC, NA, NUM, VALUE, ExcelError, first, general, num, text, text_to_number, truth
from .dates import LAST_DAY, MONTH_NAMES, calendar_day, moment_from_text
from .logic import problem_in, whole_number
from .spec import spec

LONGEST_TEXT = 32767

# -- parts of a text -------------------------------------------------------------------------------


def first_letters(value: Any, length: Any = 1) -> Any:
    """LEFT: the first characters of a text."""
    words, length = text(value), whole_number(length)
    if (problem := problem_in(words, length)) is not None:
        return problem
    return VALUE if length < 0 else words[:length]


def last_letters(value: Any, length: Any = 1) -> Any:
    """RIGHT: the last characters of a text."""
    words, length = text(value), whole_number(length)
    if (problem := problem_in(words, length)) is not None:
        return problem
    return VALUE if length < 0 else words[max(len(words) - length, 0) :]


def middle_letters(value: Any, start: Any, length: Any) -> Any:
    """MID: `length` characters from position `start`, where 1 is the first character."""
    words, start, length = text(value), whole_number(start), whole_number(length)
    if (problem := problem_in(words, start, length)) is not None:
        return problem
    return VALUE if start < 1 or length < 0 else words[start - 1 : start - 1 + length]


def text_length(value: Any) -> Any:
    """LEN: how many characters a text has."""
    words = text(value)
    return words if isinstance(words, ExcelError) else len(words)


def find_text(wanted: Any, within: Any, start: Any = 1) -> Any:
    """FIND: the position of one text in another, matching capitals. 1 is the first character."""
    wanted, within, start = text(wanted), text(within), whole_number(start)
    if (problem := problem_in(wanted, within, start)) is not None:
        return problem
    at = within.find(wanted, start - 1) if start >= 1 else -1
    return VALUE if at < 0 else at + 1


def search_text(wanted: Any, within: Any, start: Any = 1) -> Any:
    """SEARCH: like FIND, but ignores capitals and allows the wildcards ? and *."""
    wanted, within, start = text(wanted), text(within), whole_number(start)
    if (problem := problem_in(wanted, within, start)) is not None:
        return problem
    if not 1 <= start <= len(within) + 1:
        return VALUE
    pieces = {"?": ".", "*": ".*?"}
    pattern = "".join(pieces.get(p) or re.escape(p[-1]) for p in re.findall(r"~[?*~]|.", wanted, re.DOTALL))
    match = re.compile(pattern, re.IGNORECASE | re.DOTALL).search(within, start - 1)
    return match.start() + 1 if match else VALUE


def replace_text(value: Any, old: Any, new: Any, which: Any = None) -> Any:
    """SUBSTITUTE: put `new` in place of every `old`, or only of the occurrence numbered `which`."""
    words, old, new = text(value), text(old), text(new)
    number = None if which is None else whole_number(which)
    if (problem := problem_in(words, old, new, number)) is not None:
        return problem
    if number is not None and number < 1:
        return VALUE
    if not old:
        return words
    if number is None:
        return words.replace(old, new)
    parts = words.split(old)
    if number >= len(parts):
        return words
    return old.join(parts[:number]) + new + old.join(parts[number:])


def replace_letters(value: Any, start: Any, length: Any, new: Any) -> Any:
    """REPLACE: put `new` in place of `length` characters from position `start`."""
    words, start, length, new = text(value), whole_number(start), whole_number(length), text(new)
    if (problem := problem_in(words, start, length, new)) is not None:
        return problem
    if start < 1 or length < 0:
        return VALUE
    return words[: start - 1] + new + words[start - 1 + length :]


def delimiter_spans(words: str, delimiters: Any, ignore_case: bool) -> Any:
    """Where any of the delimiters occurs, as (start, end) pairs, or the first error among them."""
    wanted = [text(d) for d in delimiters]
    if (problem := problem_in(*wanted)) is not None:
        return problem
    choices = "|".join(re.escape(d) for d in sorted(wanted, key=len, reverse=True) if d)
    if not choices:
        return []
    return [m.span() for m in re.finditer(choices, words, re.IGNORECASE if ignore_case else 0)]


def nth_delimiter(value: Any, delimiters: Any, nth: Any, ignore_case: Any, to_end: Any) -> Any:
    """The (start, end) of the delimiter numbered `nth`, counting from the end when negative."""
    words, nth = text(value), whole_number(1 if nth is None else nth)
    ignore_case, to_end = truth(ignore_case), truth(to_end)
    if (problem := problem_in(words, nth, ignore_case, to_end)) is not None:
        return problem
    if nth == 0 or (words and abs(nth) > len(words)):
        return VALUE
    if "" in [text(d) for d in delimiters]:
        return (0, 0) if nth > 0 else (len(words), len(words))
    spans = delimiter_spans(words, delimiters, ignore_case)
    if isinstance(spans, ExcelError):
        return spans
    if to_end:
        spans = [*spans, (len(words), len(words))] if nth > 0 else [(0, 0), *spans]
    index = nth - 1 if nth > 0 else len(spans) + nth
    return spans[index] if 0 <= index < len(spans) else NA


def text_before(
    value: Any, delimiters: Any, nth: Any = 1, ignore_case: Any = 0, to_end: Any = 0, otherwise: Any = NA
) -> Any:
    """TEXTBEFORE: the text before a delimiter, or before the one numbered `nth`."""
    span = nth_delimiter(value, delimiters, nth, ignore_case, to_end)
    if isinstance(span, ExcelError):
        return otherwise if span is NA else span
    return text(value)[: span[0]]


def text_after(
    value: Any, delimiters: Any, nth: Any = 1, ignore_case: Any = 0, to_end: Any = 0, otherwise: Any = NA
) -> Any:
    """TEXTAFTER: the text after a delimiter, or after the one numbered `nth`."""
    span = nth_delimiter(value, delimiters, nth, ignore_case, to_end)
    if isinstance(span, ExcelError):
        return otherwise if span is NA else span
    return text(value)[span[1] :]


def split_at(words: str, delimiters: Any, skip_empty: bool, ignore_case: bool) -> Any:
    """The pieces of a text between delimiters."""
    spans = delimiter_spans(words, delimiters, ignore_case)
    if isinstance(spans, ExcelError):
        return spans
    starts, ends = [0, *(end for _, end in spans)], [*(start for start, _ in spans), len(words)]
    pieces = [words[a:b] for a, b in zip(starts, ends)]
    return [p for p in pieces if p] if skip_empty else pieces


def split_text(
    value: Any, across: Any, down: Any = (), skip_empty: Any = False, ignore_case: Any = 0, filler: Any = NA
) -> Any:
    """TEXTSPLIT: cut a text into columns at the `across` delimiters and into rows at the `down` ones."""
    words, skip_empty, ignore_case = text(value), truth(skip_empty), truth(ignore_case)
    if (problem := problem_in(words, skip_empty, ignore_case)) is not None:
        return problem
    lines = split_at(words, down, skip_empty, ignore_case)
    if isinstance(lines, ExcelError):
        return lines
    rows = [split_at(line, across, skip_empty, ignore_case) for line in lines]
    if (problem := problem_in(*rows)) is not None:
        return problem
    width = max((len(row) for row in rows), default=0)
    return [row + [filler] * (width - len(row)) for row in rows] if width else CALC


# -- joining and cleaning --------------------------------------------------------------------------


def join_text(*values: Any) -> Any:
    """CONCAT and CONCATENATE: every value and every cell of every range, written one after another."""
    return join_with([""], False, *values)


def join_with(delimiters: Any, skip_empty: Any, *values: Any) -> Any:
    """TEXTJOIN: all texts with a delimiter between them. Several delimiters take turns."""
    skip_empty = truth(skip_empty)
    between = [text(d) for d in delimiters] if isinstance(delimiters, list) else [text(delimiters)]
    parts = [text(v) for value in values for v in (value if isinstance(value, list) else [value])]
    if (problem := problem_in(*between, skip_empty, *parts)) is not None:
        return problem
    if skip_empty:
        parts = [part for part in parts if part]
    pieces = []
    for i, part in enumerate(parts):
        pieces += [between[(i - 1) % len(between)], part] if i else [part]
    joined = "".join(pieces)
    return VALUE if len(joined) > LONGEST_TEXT else joined


def repeat_text(value: Any, times: Any) -> Any:
    """REPT: a text repeated a number of times."""
    words, times = text(value), whole_number(times)
    if (problem := problem_in(words, times)) is not None:
        return problem
    if times < 0 or len(words) * times > LONGEST_TEXT:
        return VALUE
    return words * times if words else ""


def upper_case(value: Any) -> Any:
    """UPPER: all capitals."""
    words = text(value)
    if isinstance(words, ExcelError):
        return words
    return "".join(ch.upper() if len(ch.upper()) == 1 else ch for ch in words)


def lower_case(value: Any) -> Any:
    """LOWER: no capitals."""
    words = text(value)
    if isinstance(words, ExcelError):
        return words
    return "".join(ch.lower() if len(ch.lower()) == 1 else ch for ch in words)


def title_case(value: Any) -> Any:
    """PROPER: a capital for each letter that does not follow another letter, the rest small."""
    words = lower_case(value)
    if isinstance(words, ExcelError):
        return words
    before = [" ", *words]
    return "".join(ch if prev.isalpha() else upper_case(ch) for prev, ch in zip(before, words))


def trim_spaces(value: Any) -> Any:
    """TRIM: no spaces at the ends and single spaces between words."""
    words = text(value)
    return words if isinstance(words, ExcelError) else " ".join(w for w in words.split(" ") if w)


def remove_control_characters(value: Any) -> Any:
    """CLEAN: drops line breaks and the other characters below code 32."""
    words = text(value)
    return words if isinstance(words, ExcelError) else "".join(ch for ch in words if ord(ch) >= 32)


def text_only(value: Any) -> Any:
    """T: the value if it is text, else empty text."""
    value = first(value)
    return value if isinstance(value, (str, ExcelError)) else ""


def exactly_same(a: Any, b: Any) -> Any:
    """EXACT: are two texts the same, capitals included?"""
    a, b = text(a), text(b)
    problem = problem_in(a, b)
    return a == b if problem is None else problem


# -- characters ------------------------------------------------------------------------------------


def character_from_code(code: Any) -> Any:
    """CHAR: the character with this Windows code, 1 to 255."""
    code = whole_number(code)
    if isinstance(code, ExcelError):
        return code
    if not 1 <= code <= 255:
        return VALUE
    try:
        return bytes([code]).decode("cp1252")
    except UnicodeDecodeError:
        return chr(code)


def character_code(value: Any) -> Any:
    """CODE: the Windows code of a text's first character."""
    words = text(value)
    if isinstance(words, ExcelError):
        return words
    if not words:
        return VALUE
    try:
        return words[0].encode("cp1252")[0]
    except UnicodeEncodeError:
        return ord(words[0]) if ord(words[0]) < 256 else 63  # 63 is "?"


def unicode_character(code: Any) -> Any:
    """UNICHAR: the character with this Unicode number."""
    code = whole_number(code)
    if isinstance(code, ExcelError):
        return code
    if not 1 <= code <= 0x10FFFF:
        return VALUE
    return NA if 0xD800 <= code <= 0xDFFF else chr(code)


def unicode_number(value: Any) -> Any:
    """UNICODE: the Unicode number of a text's first character."""
    words = text(value)
    if isinstance(words, ExcelError):
        return words
    return ord(words[0]) if words else VALUE


# -- text to number --------------------------------------------------------------------------------


def number_in_text(value: Any) -> Any:
    """VALUE: the number, date or time that a text stands for."""
    value = first(value)
    if isinstance(value, bool):
        return VALUE
    if not isinstance(value, str):
        return num(value)
    number = text_to_number(value)
    if not isinstance(number, ExcelError):
        return number
    if m := re.fullmatch(r"\s*(-?)(\d+) (\d+)/(\d+)\s*", value):
        if int(m[4]) == 0:
            return VALUE
        amount = int(m[2]) + int(m[3]) / int(m[4])
        return -amount if m[1] else amount
    return moment_from_text(value)


def number_in_local_text(value: Any, decimal_mark: Any = ".", group_mark: Any = ",") -> Any:
    """NUMBERVALUE: a number written with the decimal and thousands marks you name."""
    words, decimal_mark, group_mark = text(value), text(decimal_mark), text(group_mark)
    if (problem := problem_in(words, decimal_mark, group_mark)) is not None:
        return problem
    if not decimal_mark or not group_mark or decimal_mark[0] == group_mark[0]:
        return VALUE
    words = re.sub(r"\s", "", words)
    if not words:
        return 0
    whole, mark, rest = words.partition(decimal_mark[0])
    if group_mark[0] in rest:
        return VALUE
    plain = whole.replace(group_mark[0], "") + ("." if mark else "") + rest
    digits = plain.rstrip("%")
    if not re.fullmatch(r"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?", digits):
        return VALUE
    number = float(digits) / 100 ** (len(plain) - len(digits))
    return number if math.isfinite(number) else VALUE


# -- TEXT and its number formats -------------------------------------------------------------------

FORMAT_PIECES = re.compile(
    r"""
    (?P<literal> "[^"]*"? | \\. | _. )      # "text", one escaped character, or a space as wide as one
  | (?P<fill> \*. )                         # repeat a character to fill the cell: nothing in TEXT
  | (?P<elapsed> \[(?:h+|m+|s+)\] )         # hours, minutes or seconds that do not start again
  | \[\$(?P<currency>[^\]-]*)[^\]]*\]       # [$€-407]
  | \[(?P<condition>[<>=]+\s*-?(?:\d+\.?\d*|\.\d+))\s*\]
  | (?P<setting> \[[^\]]*\] )               # [Red]
  | (?P<general> General )
  | (?P<noon> AM/PM | A/P )
  | (?P<part_seconds> \.0+ (?=[^0\#?]|$) )  # only after seconds; otherwise a decimal point
  | (?P<date> y+ | m+ | d+ | h+ | s+ | e(?![+-]) )
  | (?P<power> E[+-] )
  | (?P<digit> [0\#?] )
  | (?P<point> \. )
  | (?P<comma> , )
  | (?P<percent> % )
  | (?P<at> @ )
  | (?P<other> . )
    """,
    re.VERBOSE | re.IGNORECASE | re.DOTALL,
)


def format_pieces(code: str) -> list[list[tuple[str, str]]]:
    """Cut a number format into sections, each a list of (kind, text) pieces."""
    sections: list[list[tuple[str, str]]] = [[]]
    for match in FORMAT_PIECES.finditer(code):
        kind = match.lastgroup or "other"
        piece = match[kind]
        if kind == "other" and piece == ";":
            sections.append([])
        elif kind == "literal":
            shown = piece.strip('"') if piece[0] == '"' else " " if piece[0] == "_" else piece[1:]
            sections[-1].append(("literal", shown))
        elif kind == "currency" or kind == "other":
            sections[-1].append(("literal", piece))
        elif kind not in ("setting", "fill"):
            sections[-1].append((kind, piece))
    return sections


def format_value(value: Any, code: Any) -> Any:
    """TEXT: write a value using an Excel number format such as "#,##0.00" or "d mmm yyyy"."""
    value, code = first(value), text(code)
    if (problem := problem_in(value, code)) is not None:
        return problem
    if isinstance(value, bool):
        return text(value)
    sections = format_pieces(code)
    if isinstance(value, str):
        number = number_in_text(value)
        if isinstance(number, ExcelError):
            return format_text(value, sections)
        value = number
    number = num(value)
    if not math.isfinite(number):
        return NUM
    if not code:
        return ""
    if len(sections) > 1 and any(kind == "at" for kind, _ in sections[-1]):
        sections = sections[:-1]
    chosen, show_minus = choose_section(number, sections[:3])
    if chosen is None:
        return "#" * 8
    return format_number(number, chosen, show_minus)


def format_text(words: str, sections: list[list[tuple[str, str]]]) -> str:
    """Text uses the fourth section, or a last section that holds an @."""
    has_at = any(kind == "at" for kind, _ in sections[-1])
    if len(sections) < 4 and not has_at:
        return words
    return "".join(words if kind == "at" else piece for kind, piece in sections[-1] if kind in ("at", "literal"))


def choose_section(number: float, sections: list[list[tuple[str, str]]]) -> tuple[Any, bool]:
    """The section for this number, and whether a minus sign goes in front of it."""
    limits = [next((piece for kind, piece in s if kind == "condition"), "") for s in sections]
    if not any(limits):
        if len(sections) == 1 or number > 0 or (number == 0 and len(sections) == 2):
            return sections[0], number < 0
        return sections[1 if number < 0 else 2], False
    if len(sections) == 3 and not limits[1]:
        limits[1] = "<0"
    for section, limit in zip(sections, limits):
        if not limit:
            return section, number < 0
        sign, bound = re.findall(r"[<>=]+|[^<>=\s]+", limit)[:2]
        limit_number = float(bound)
        holds = {
            "<": number < limit_number, "<=": number <= limit_number, ">": number > limit_number,
            ">=": number >= limit_number, "=": number == limit_number, "<>": number != limit_number,
        }.get(sign, False)  # fmt: skip
        if holds:
            only_negative = (sign in ("<", "<=") and limit_number <= 0) or (sign == "=" and limit_number < 0)
            return section, number < 0 and not only_negative
    return None, False


def format_number(number: float, pieces: list[tuple[str, str]], show_minus: bool) -> Any:
    """Write a number with the pieces of one format section."""
    if {"date", "elapsed", "noon"} & {kind for kind, _ in pieces}:
        return format_moment(number, pieces)
    # Without a date, ".00" is a decimal point and two digits.
    pieces = [
        part
        for kind, piece in pieces
        for part in (
            [("point", "."), *[("digit", "0")] * (len(piece) - 1)] if kind == "part_seconds" else [(kind, piece)]
        )
    ]
    kinds = {kind for kind, _ in pieces}
    minus = "-" if show_minus else ""
    size = abs(number)
    if "general" in kinds:
        return minus + "".join(general(size) if kind == "general" else p for kind, p in pieces if kind != "condition")
    if "digit" not in kinds:
        shown = "".join(general(size) if kind == "at" else p for kind, p in pieces if kind != "condition")
        return minus + shown if shown else ""
    pieces = [(kind, p) for kind, p in pieces if kind != "condition"]
    if "power" in kinds:
        return minus + format_power(size, pieces)
    for i in range(1, len(pieces) - 1):
        after_slash = pieces[i + 1][0] == "digit" or pieces[i + 1][1].isdigit()
        if pieces[i] == ("literal", "/") and pieces[i - 1][0] == "digit" and after_slash:
            return minus + format_fraction(size, pieces, i)
    return minus + format_decimal(size, pieces)


def rounded_digits(size: float, decimals: int, shift: int = 0) -> tuple[str, str]:
    """The digits before and after the point of size * 10**shift, rounded half up from 15 digits."""
    digits, _, exponent = f"{size:.14e}".partition("e")
    places = int(exponent) - 14 + shift + decimals
    whole = int(digits.replace(".", ""))
    if places >= 0:
        whole *= 10**places
    else:
        whole = (whole + 5 * 10 ** (-places - 1)) // 10**-places
    shown = str(whole).rjust(decimals + 1, "0")
    cut = len(shown) - decimals
    return shown[:cut].lstrip("0"), shown[cut:]


def fill_whole(digits: str, pieces: list[tuple[str, str]], grouped: bool) -> str:
    """Put digits into the 0 # ? places from right to left; the first place takes all that are left."""
    places = [i for i, (kind, _) in enumerate(pieces) if kind == "digit"]
    shown: list[str] = []
    used = 0

    def add(digit: str) -> None:
        nonlocal used
        if grouped and used and used % 3 == 0:
            shown.append("," if digit != " " else " ")
        shown.append(digit)
        used += 1

    left = digits
    for i in range(len(pieces) - 1, -1, -1):
        kind, piece = pieces[i]
        if kind != "digit":
            shown.append(piece[::-1])
            continue
        if left:
            add(left[-1])
            left = left[:-1]
        elif piece != "#":
            add("0" if piece == "0" else " ")
        if i == places[0]:
            while left:
                add(left[-1])
                left = left[:-1]
    return "".join(shown)[::-1]


def fill_decimals(digits: str, pieces: list[tuple[str, str]]) -> str:
    """Put digits after the point from left to right. # drops trailing zeros and ? makes them spaces."""
    needed = len(digits.rstrip("0"))
    shown, at = "", 0
    for kind, piece in pieces:
        if kind == "digit":
            shown += digits[at] if at < needed or piece == "0" else " " if piece == "?" else ""
            at += 1
        else:
            shown += piece
    return shown


def format_decimal(size: float, pieces: list[tuple[str, str]]) -> str:
    """Formats such as #,##0.00 and 0.0% and 000-0000 and #,##0, (thousands)."""
    digit_at = [i for i, (kind, _) in enumerate(pieces) if kind == "digit"]
    point = next((i for i, (kind, _) in enumerate(pieces) if kind == "point"), None)
    shift, grouped = 0, False
    kept = []
    for i, (kind, piece) in enumerate(pieces):
        if kind == "percent":
            shift += 2
        if kind != "comma":
            kept.append((kind, piece))
            continue
        before = next((k for k, _ in reversed(pieces[:i]) if k != "comma"), "")
        after = next((k for k, _ in pieces[i + 1 :] if k != "comma"), "")
        if before == "digit" and (i > digit_at[-1] or after == "point"):
            shift -= 3
        elif before == "digit" and (point is None or i < point):
            grouped = True
        elif i < digit_at[0] or i > digit_at[-1]:
            kept.append(("literal", ","))
    at = next((i for i, (kind, _) in enumerate(kept) if kind == "point"), None)
    if at is None:
        whole, _ = rounded_digits(size, 0, shift)
        return fill_whole(whole, kept, grouped)
    decimals = sum(kind == "digit" for kind, _ in kept[at:])
    whole, rest = rounded_digits(size, decimals, shift)
    front = kept[:at]
    if not any(kind == "digit" for kind, _ in front):
        front.append(("digit", "#"))
    return fill_whole(whole, front, grouped) + "." + fill_decimals(rest, kept[at + 1 :])


def format_power(size: float, pieces: list[tuple[str, str]]) -> str:
    """Formats such as 0.00E+00 and ##0.0E+0, where the exponent moves in steps of three."""
    pieces = [(kind, piece) for kind, piece in pieces if kind != "comma"]
    cut = next(i for i, (kind, _) in enumerate(pieces) if kind == "power")
    front, back = pieces[:cut], pieces[cut + 1 :]
    point = next((i for i, (kind, _) in enumerate(front) if kind == "point"), len(front))
    step = max(sum(kind == "digit" for kind, _ in front[:point]), 1)
    decimals = sum(kind == "digit" for kind, _ in front[point:])
    exponent = int(f"{size:.14e}".partition("e")[2]) if size else 0
    exponent = exponent // step * step
    whole, rest = rounded_digits(size, decimals, -exponent)
    if len(whole) > step:
        exponent += step
        whole, rest = rounded_digits(size, decimals, -exponent)
    shown = fill_whole(whole, front[:point], False)
    if point < len(front):
        shown += "." + fill_decimals(rest, front[point + 1 :])
    sign = "-" if exponent < 0 else "+" if pieces[cut][1][1] == "+" else ""
    return f"{shown}E{sign}{fill_whole(str(abs(exponent)).lstrip('0'), back, False)}"


def format_fraction(size: float, pieces: list[tuple[str, str]], slash: int) -> str:
    """Formats such as # ?/? and # ??/16."""
    top = slash
    while top and pieces[top - 1][0] == "digit":
        top -= 1
    end = slash + 1
    while end < len(pieces) and (pieces[end][0] == "digit" or pieces[end][1].isdigit()):
        end += 1
    below = pieces[slash + 1 : end]
    has_whole = any(kind == "digit" for kind, _ in pieces[:top])
    fixed = "".join(piece for _, piece in below)
    exact = Fraction(general(size))
    whole = math.floor(exact) if has_whole else 0
    if fixed.strip("0").isdigit() and any(ch in "123456789" for ch in fixed):
        bottom = int(fixed)
        above = math.floor((exact - whole) * bottom + Fraction(1, 2))
    else:
        nearest = (exact - whole).limit_denominator(10 ** len(below) - 1)
        above, bottom = nearest.numerator, nearest.denominator
    if has_whole and above == bottom:
        whole, above = whole + 1, 0
    tail = "".join(piece for _, piece in pieces[end:])
    if has_whole:
        front = fill_whole(str(whole) if whole or not above else "", pieces[:top], False)
    else:
        front = "".join(piece for _, piece in pieces[:top])
    if has_whole and above == 0 and "0" not in (piece for _, piece in pieces[top:slash]):
        return front + " " * (slash - top + 1 + len(below)) + tail
    numerator = fill_whole(str(above), pieces[top:slash], False)
    return f"{front}{numerator}/{str(bottom).ljust(len(below))}{tail}"


WEEKDAY_NAMES = ("Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday")


def format_moment(number: float, pieces: list[tuple[str, str]]) -> Any:
    """Write a date or time, such as d mmm yyyy, hh:mm AM/PM or [h]:mm:ss.00."""
    if not 0 <= number < LAST_DAY + 1:
        return VALUE
    codes = [(kind, piece.lower().strip("[]")) for kind, piece in pieces]
    order = [i for i, (kind, _) in enumerate(codes) if kind in ("date", "elapsed")]
    minutes = {
        i
        for at, i in enumerate(order)
        if codes[i][1] in ("m", "mm")
        and ((at and codes[order[at - 1]][1][0] == "h") or (at + 1 < len(order) and codes[order[at + 1]][1][0] == "s"))
    }
    decimals = max((len(p) - 1 for kind, p in codes if kind == "part_seconds"), default=0)
    shows_seconds = any(codes[i][1][0] == "s" for i in order)
    ticks = 10**decimals
    # Seconds are rounded when they are shown; otherwise the time is cut off.
    elapsed = math.floor(round(number * 86400 * ticks, 3) + (0.5 if shows_seconds else 0))
    seconds, part = divmod(elapsed, ticks)
    day, clock = divmod(seconds, 86400)
    if day > LAST_DAY:
        return VALUE
    year, month, day_in_month = calendar_day(day)
    hour = clock // 3600
    if any(kind == "noon" for kind, _ in codes):
        hour = (hour - 1) % 12 + 1
    shown = ""
    for i, (kind, code) in enumerate(codes):
        if kind == "digit":
            return VALUE
        if kind == "elapsed":
            amount = seconds // {"h": 3600, "m": 60, "s": 1}[code[0]]
            shown += str(amount).rjust(len(code), "0")
        elif kind == "noon":
            half = "PM" if clock >= 43200 else "AM"
            shown += half if code == "am/pm" else half[0] if pieces[i][1][0] == "A" else half[0].lower()
        elif kind == "part_seconds":
            shown += "." + str(part).rjust(decimals, "0")[: len(code) - 1]
        elif kind != "date":
            shown += "" if kind == "condition" else pieces[i][1]
        elif code[0] in "ye":
            shown += str(year) if code[0] == "e" or len(code) > 2 else f"{year % 100:02d}"
        elif code[0] == "m" and i not in minutes and len(code) > 2:
            name = MONTH_NAMES[month - 1]
            shown += name[:3] if len(code) == 3 else name[0] if len(code) == 5 else name
        elif code[0] == "d" and len(code) > 2:
            name = WEEKDAY_NAMES[(day - 1) % 7]
            shown += name[:3] if len(code) == 3 else name
        else:
            amount = {"m": month, "d": day_in_month, "h": hour, "s": clock % 60}[code[0]]
            if i in minutes:
                amount = clock // 60 % 60
            shown += str(amount).rjust(min(len(code), 2), "0")
    return shown


def fixed_decimals(value: Any, decimals: Any = 2, no_commas: Any = False) -> Any:
    """FIXED: a number as text with a set number of decimals."""
    number, decimals, no_commas = num(value), whole_number(decimals), truth(no_commas)
    if (problem := problem_in(number, decimals, no_commas)) is not None:
        return problem
    if decimals > 127:
        return VALUE
    if not math.isfinite(number):
        return NUM
    decimals = max(decimals, -400)  # already past the largest number there is
    whole, rest = rounded_digits(abs(number), max(decimals, 0), min(decimals, 0))
    whole = (whole + "0" * -decimals if whole else "") or "0"
    minus = "-" if number < 0 and (whole + rest).strip("0") else ""
    return minus + (whole if no_commas else f"{int(whole):,}") + ("." + rest if rest else "")


def in_dollars(value: Any, decimals: Any = 2) -> Any:
    """DOLLAR: a number as text in dollars, with brackets around negative amounts."""
    number = num(value)
    if isinstance(number, ExcelError):
        return number
    shown = fixed_decimals(abs(number), decimals)
    if isinstance(shown, ExcelError):
        return shown
    return f"(${shown})" if number < 0 and shown.strip("0.,") else f"${shown}"


# -- number systems --------------------------------------------------------------------------------

DIGITS = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"


def digits_in_base(number: int, base: int) -> str:
    """A whole number of 0 or more, written in another base."""
    shown = ""
    while number:
        number, digit = divmod(number, base)
        shown = DIGITS[digit] + shown
    return shown or "0"


def number_to_base(number: Any, base: Any, least_length: Any = 0) -> Any:
    """BASE: a whole number written in base 2 to 36, with zeros in front up to a length."""
    number, base, least_length = whole_number(number), whole_number(base), whole_number(least_length)
    if (problem := problem_in(number, base, least_length)) is not None:
        return problem
    if not (0 <= number < 2**53 and 2 <= base <= 36 and 0 <= least_length <= 255):
        return NUM
    return digits_in_base(number, base).rjust(least_length, "0")


def number_from_base(value: Any, base: Any) -> Any:
    """DECIMAL: the number that a text stands for in base 2 to 36."""
    words, base = text(value), whole_number(base)
    if (problem := problem_in(words, base)) is not None:
        return problem
    if len(words) > 255:
        return VALUE
    digits = [DIGITS.find(ch) for ch in words.strip().upper()]
    if not 2 <= base <= 36 or any(not 0 <= digit < base for digit in digits):
        return NUM
    found = 0
    for digit in digits:
        found = found * base + digit
    return found


def read_signed(value: Any, base: int) -> Any:
    """Up to ten digits in base 2, 8 or 16, where the top half of the ten-digit numbers is negative."""
    if isinstance(value, bool):
        return VALUE
    words = text(value)
    if isinstance(words, ExcelError):
        return words
    digits = [DIGITS.find(ch) for ch in words.upper()]
    if len(digits) > 10 or any(not 0 <= digit < base for digit in digits):
        return NUM
    found = 0
    for digit in digits:
        found = found * base + digit
    return found - base**10 if found >= base**10 // 2 else found


def write_signed(value: Any, base: int, length: Any) -> Any:
    """A whole number in base 2, 8 or 16; negative numbers use all ten digits."""
    if isinstance(value, bool) or isinstance(length, bool):
        return VALUE
    number, places = whole_number(value), None if length is None else whole_number(length)
    if (problem := problem_in(number, places)) is not None:
        return problem
    limit = base**10 // 2
    if not -limit <= number < limit:
        return NUM
    if number < 0:
        return digits_in_base(number + base**10, base)
    shown = digits_in_base(number, base)
    if places is None:
        return shown
    return shown.rjust(places, "0") if len(shown) <= places <= 10 else NUM


def decimal_to_binary(value: Any, length: Any = None) -> Any:
    """DEC2BIN."""
    return write_signed(value, 2, length)


def decimal_to_octal(value: Any, length: Any = None) -> Any:
    """DEC2OCT."""
    return write_signed(value, 8, length)


def decimal_to_hex(value: Any, length: Any = None) -> Any:
    """DEC2HEX."""
    return write_signed(value, 16, length)


def binary_to_decimal(value: Any) -> Any:
    """BIN2DEC."""
    return read_signed(value, 2)


def octal_to_decimal(value: Any) -> Any:
    """OCT2DEC."""
    return read_signed(value, 8)


def hex_to_decimal(value: Any) -> Any:
    """HEX2DEC."""
    return read_signed(value, 16)


def binary_to_octal(value: Any, length: Any = None) -> Any:
    """BIN2OCT."""
    return write_signed(read_signed(value, 2), 8, length)


def binary_to_hex(value: Any, length: Any = None) -> Any:
    """BIN2HEX."""
    return write_signed(read_signed(value, 2), 16, length)


def octal_to_binary(value: Any, length: Any = None) -> Any:
    """OCT2BIN."""
    return write_signed(read_signed(value, 8), 2, length)


def octal_to_hex(value: Any, length: Any = None) -> Any:
    """OCT2HEX."""
    return write_signed(read_signed(value, 8), 16, length)


def hex_to_binary(value: Any, length: Any = None) -> Any:
    """HEX2BIN."""
    return write_signed(read_signed(value, 16), 2, length)


def hex_to_octal(value: Any, length: Any = None) -> Any:
    """HEX2OCT."""
    return write_signed(read_signed(value, 16), 8, length)


# Each row adds the shorter forms that ROMAN allows at that level.
ROMAN_PARTS = (
    ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
     (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")),
    ((950, "LM"), (450, "LD"), (95, "VC"), (45, "VL")),
    ((990, "XM"), (490, "XD"), (99, "IC"), (49, "IL")),
    ((995, "VM"), (495, "VD")),
    ((999, "IM"), (499, "ID")),
)  # fmt: skip


def roman_numeral(value: Any, form: Any = 0) -> Any:
    """ROMAN: 499 is CDXCIX, or shorter with a form from 1 to 4 (ID)."""
    if isinstance(form, bool):
        form = 0 if form else 4
    number, form = whole_number(value), whole_number(form)
    if (problem := problem_in(number, form)) is not None:
        return problem
    if not (0 <= number <= 3999 and 0 <= form <= 4):
        return VALUE
    shown = ""
    for amount, letters in sorted((part for row in ROMAN_PARTS[: form + 1] for part in row), reverse=True):
        shown += letters * (number // amount)
        number %= amount
    return shown


def number_from_roman(value: Any) -> Any:
    """ARABIC: the number a Roman numeral stands for."""
    words = text(value)
    if isinstance(words, ExcelError):
        return words
    letters = words.strip().upper()
    minus = letters.startswith("-")
    amounts = [{"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}.get(ch) for ch in letters[minus:]]
    if None in amounts or len(letters) > 255:
        return VALUE
    found = sum(-a if a < b else a for a, b in zip(amounts, [*amounts[1:], 0]))  # type: ignore[operator, misc]
    return -found if minus else found


EXCEL = {
    "LEFT": spec("first_letters", "value value", least=1, returns="T"),
    "LEFTB": spec("first_letters", "value value", least=1, returns="T"),
    "RIGHT": spec("last_letters", "value value", least=1, returns="T"),
    "RIGHTB": spec("last_letters", "value value", least=1, returns="T"),
    "MID": spec("middle_letters", "value value value", returns="T"),
    "MIDB": spec("middle_letters", "value value value", returns="T"),
    "LEN": spec("text_length", "value", safe=True, takes_text=True),
    "LENB": spec("text_length", "value", safe=True, takes_text=True),
    "FIND": spec("find_text", "value value value", least=2),
    "FINDB": spec("find_text", "value value value", least=2),
    "SEARCH": spec("search_text", "value value value", least=2),
    "SEARCHB": spec("search_text", "value value value", least=2),
    "SUBSTITUTE": spec("replace_text", "value value value value", least=3, returns="T"),
    "REPLACE": spec("replace_letters", "value value value value", returns="T"),
    "REPLACEB": spec("replace_letters", "value value value value", returns="T"),
    "TEXTBEFORE": spec("text_before", "value line value value value value", least=2, returns="NTB"),
    "TEXTAFTER": spec("text_after", "value line value value value value", least=2, returns="NTB"),
    "TEXTSPLIT": spec("split_text", "value line line value value value", least=2, returns="NTBA"),
    "CONCATENATE": spec("join_text", "value", repeat=1, least=1, returns="T"),
    "CONCAT": spec("join_text", "line", repeat=1, least=1, returns="T"),
    "TEXTJOIN": spec("join_with", "line value line", repeat=1, least=3, returns="T"),
    "REPT": spec("repeat_text", "value value", returns="T"),
    "UPPER": spec("upper_case", "value", returns="T", safe=True, takes_text=True),
    "LOWER": spec("lower_case", "value", returns="T", safe=True, takes_text=True),
    "PROPER": spec("title_case", "value", returns="T", safe=True, takes_text=True),
    "TRIM": spec("trim_spaces", "value", returns="T", safe=True, takes_text=True),
    "CLEAN": spec("remove_control_characters", "value", returns="T", safe=True, takes_text=True),
    "T": spec("text_only", "value", returns="T", safe=True, takes_text=True),
    "EXACT": spec("exactly_same", "value value", returns="B", safe=True, takes_text=True),
    "CHAR": spec("character_from_code", "value", returns="T"),
    "CODE": spec("character_code", "value"),
    "UNICHAR": spec("unicode_character", "value", returns="T"),
    "UNICODE": spec("unicode_number", "value"),
    "VALUE": spec("number_in_text", "value"),
    "NUMBERVALUE": spec("number_in_local_text", "value value value", least=1),
    "TEXT": spec("format_value", "value value", returns="T"),
    "FIXED": spec("fixed_decimals", "value value value", least=1, returns="T"),
    "DOLLAR": spec("in_dollars", "value value", least=1, returns="T"),
    "BASE": spec("number_to_base", "value value value", least=2, returns="T"),
    "DECIMAL": spec("number_from_base", "value value"),
    "DEC2BIN": spec("decimal_to_binary", "value value", least=1, returns="T"),
    "DEC2OCT": spec("decimal_to_octal", "value value", least=1, returns="T"),
    "DEC2HEX": spec("decimal_to_hex", "value value", least=1, returns="T"),
    "BIN2DEC": spec("binary_to_decimal", "value"),
    "OCT2DEC": spec("octal_to_decimal", "value"),
    "HEX2DEC": spec("hex_to_decimal", "value"),
    "BIN2OCT": spec("binary_to_octal", "value value", least=1, returns="T"),
    "BIN2HEX": spec("binary_to_hex", "value value", least=1, returns="T"),
    "OCT2BIN": spec("octal_to_binary", "value value", least=1, returns="T"),
    "OCT2HEX": spec("octal_to_hex", "value value", least=1, returns="T"),
    "HEX2BIN": spec("hex_to_binary", "value value", least=1, returns="T"),
    "HEX2OCT": spec("hex_to_octal", "value value", least=1, returns="T"),
    "ROMAN": spec("roman_numeral", "value value", least=1, returns="T"),
    "ARABIC": spec("number_from_roman", "value"),
}
