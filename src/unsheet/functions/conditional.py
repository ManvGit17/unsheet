"""Totals over the cells that meet a condition: SUMIF, COUNTIFS and the database functions."""

from __future__ import annotations

import math
import re
from collections.abc import Callable
from typing import Any

from .core import (
    DIV0,
    NUM,
    VALUE,
    ExcelError,
    NotAvailable,
    compare,
    fifteen_digits,
    first,
    num,
    text,
)
from .spec import spec
from .stats import deviation_of_all, deviation_of_sample, variance_of_all, variance_of_sample

ERROR_CODES = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A")


def read_criterion(criterion: Any) -> Any:
    """Split a criterion such as ">=5" into its operator and the value to compare with."""
    criterion = first(criterion)
    if criterion is None:
        return "=", 0
    if not isinstance(criterion, str):
        return "=", criterion
    operator = next((sign for sign in ("<=", ">=", "<>", "=", "<", ">") if criterion.startswith(sign)), "")
    wanted = criterion[len(operator) :]
    if wanted.upper() in ("TRUE", "FALSE"):
        return operator or "=", wanted.upper() == "TRUE"
    if wanted.upper() in ERROR_CODES:
        return operator or "=", ExcelError(wanted.upper())
    number = num(wanted)
    if not isinstance(number, ExcelError):
        return operator or "=", number
    return operator if wanted == "" else operator or "=", wanted


def number_in_cell(cell: Any) -> Any:
    """The number in a cell, also when it was typed as text, or None. TRUE and FALSE are not numbers."""
    if isinstance(cell, str):
        if not cell or not (cell[0] in "0123456789.+-$( " or cell[-1].isdigit()):
            return None
        number = num(cell)
        return None if isinstance(number, ExcelError) else number
    return cell if isinstance(cell, (int, float)) and not isinstance(cell, bool) else None


def wildcard_pattern(wanted: str) -> re.Pattern[str]:
    """Turn Excel's * and ? into a regular expression. A ~ makes the next one ordinary."""
    pieces = re.findall(r"~[*?~]|.", wanted, re.DOTALL)
    signs = {"*": ".*", "?": "."}
    return re.compile("".join(signs.get(p) or re.escape(p[-1]) for p in pieces), re.IGNORECASE | re.DOTALL)


def criterion_test(operator: str, wanted: Any) -> Callable[[Any], bool]:
    """A function that says whether one cell meets the criterion."""
    if operator == "<>" and wanted != "":
        equals = criterion_test("=", wanted)
        return lambda cell: not equals(cell)
    if isinstance(wanted, ExcelError):
        return lambda cell: operator == "=" and isinstance(cell, ExcelError) and cell.code == wanted.code
    if wanted == "":
        if operator == "":
            return lambda cell: cell is None or cell == ""
        return lambda cell: operator in ("=", "<>") and (cell is None) == (operator == "=")
    if operator == "=" and isinstance(wanted, str):
        if any(sign in wanted for sign in "*?~"):
            pattern = wildcard_pattern(wanted)
            return lambda cell: isinstance(cell, str) and pattern.fullmatch(cell) is not None
        lowered = wanted.lower()
        return lambda cell: isinstance(cell, str) and cell.lower() == lowered
    if operator == "=" and not isinstance(wanted, bool):
        rounded = fifteen_digits(wanted)

        def same_number(cell: Any) -> bool:
            number = number_in_cell(cell)
            return number is not None and (number == wanted or fifteen_digits(number) == rounded)

        return same_number
    orders = {"=": (0,), "<": (-1,), "<=": (-1, 0), ">": (1,), ">=": (1, 0)}[operator]
    kinds = bool if isinstance(wanted, bool) else str if isinstance(wanted, str) else (int, float)
    return lambda cell: (
        isinstance(cell, kinds)
        and isinstance(cell, bool) == isinstance(wanted, bool)
        and compare(cell, wanted) in orders
    )


# Ranges searched lately, as [copy of the cells, first unavailable cell, positions by value].
# An entry is used only after comparing its copy with the cells at hand, so it cannot be out of date.
RECENT_RANGES: list[list[Any]] = []


def remember_range(cells: list[Any]) -> list[Any]:
    """The entry for these cells in RECENT_RANGES. From the second search on it has an index."""
    for entry in RECENT_RANGES:
        seen, _, index = entry
        if len(seen) <= len(cells) and seen == cells[: len(seen)]:
            if index is None:
                index = entry[2] = {}
                index_cells(index, seen, 0)
            added = cells[len(seen) :]
            if added:
                index_cells(index, added, len(seen))
                seen.extend(added)
                if entry[1] is None:
                    entry[1] = next((cell for cell in added if isinstance(cell, NotAvailable)), None)
            return entry
    missing = next((cell for cell in cells if isinstance(cell, NotAvailable)), None)
    RECENT_RANGES.append([list(cells), missing, None])
    if len(RECENT_RANGES) > 6:
        del RECENT_RANGES[0]
    return RECENT_RANGES[-1]


def index_cells(index: dict[Any, list[int]], cells: list[Any], start: int) -> None:
    """Note under each number or lower-case text the positions where it occurs."""
    for position, cell in enumerate(cells, start):
        if isinstance(cell, (int, float, str)):
            number = cell if isinstance(cell, bool) else number_in_cell(cell)
            key = str(cell).lower() if number is None else fifteen_digits(number)
            index.setdefault(key, []).append(position)


def positions_where(cells: Any, criterion: Any) -> Any:
    """The positions of the cells that meet a criterion, or the unavailable value in the way."""
    cells = cells if isinstance(cells, list) else list(cells)
    operator, wanted = read_criterion(criterion)
    if isinstance(wanted, NotAvailable):
        return wanted
    _, missing, index = remember_range(cells)
    if missing is not None:
        return missing
    if index is not None and operator == "=" and not isinstance(wanted, (bool, ExcelError)):
        if not isinstance(wanted, str):
            # 1 and TRUE are equal in Python but not in Excel.
            return [i for i in index.get(fifteen_digits(wanted), ()) if not isinstance(cells[i], bool)]
        if wanted and not any(sign in wanted for sign in "*?~"):
            return index.get(wanted.lower(), [])
    meets = criterion_test(operator, wanted)
    return [i for i, cell in enumerate(cells) if meets(cell)]


def positions_where_all(tests: tuple[Any, ...], size: int) -> Any:
    """The positions that meet every criterion. `tests` is range, criterion, range, criterion..."""
    if any(len(cells) != size for cells in tests[::2]):
        return VALUE
    kept: Any = None
    for cells, criterion in zip(tests[::2], tests[1::2]):
        found = positions_where(cells, criterion)
        if isinstance(found, ExcelError):
            return found
        if kept is None:
            kept = found
        else:
            allowed = set(found)
            kept = [i for i in kept if i in allowed]
    return kept


def numbers_at(cells: Any, positions: Any) -> Any:
    """The numbers at these positions, or the first error there. Positions past the end are empty."""
    if isinstance(positions, ExcelError):
        return positions
    found: list[float] = []
    error = None
    for position in positions:
        cell = cells[position] if position < len(cells) else None
        if isinstance(cell, (int, float)) and not isinstance(cell, bool):
            found.append(cell)
        elif isinstance(cell, NotAvailable):
            return cell
        elif isinstance(cell, ExcelError) and error is None:
            error = cell
    return found if error is None else error


def average_of(numbers: Any) -> Any:
    """The mean, #DIV/0! when there are no numbers, or the error passed in."""
    if isinstance(numbers, ExcelError):
        return numbers
    return sum(numbers) / len(numbers) if numbers else DIV0


def sum_where(cells: Any, criterion: Any, amounts: Any = None) -> Any:
    """SUMIF: adds the amounts whose cell meets the criterion."""
    numbers = numbers_at(cells if amounts is None else amounts, positions_where(cells, criterion))
    return numbers if isinstance(numbers, ExcelError) else sum(numbers)


def count_where(cells: Any, criterion: Any) -> Any:
    """COUNTIF: how many cells meet the criterion."""
    found = positions_where(cells, criterion)
    return found if isinstance(found, ExcelError) else len(found)


def average_where(cells: Any, criterion: Any, amounts: Any = None) -> Any:
    """AVERAGEIF: the mean of the amounts whose cell meets the criterion."""
    return average_of(numbers_at(cells if amounts is None else amounts, positions_where(cells, criterion)))


def sum_where_all(amounts: Any, *tests: Any) -> Any:
    """SUMIFS: adds the amounts for which every (range, criterion) pair holds."""
    numbers = numbers_at(amounts, positions_where_all(tests, len(amounts)))
    return numbers if isinstance(numbers, ExcelError) else sum(numbers)


def count_where_all(*tests: Any) -> Any:
    """COUNTIFS: how many positions meet every (range, criterion) pair."""
    found = positions_where_all(tests, len(tests[0]))
    return found if isinstance(found, ExcelError) else len(found)


def average_where_all(amounts: Any, *tests: Any) -> Any:
    """AVERAGEIFS: the mean of the amounts for which every (range, criterion) pair holds."""
    return average_of(numbers_at(amounts, positions_where_all(tests, len(amounts))))


def largest_where_all(amounts: Any, *tests: Any) -> Any:
    """MAXIFS: the largest amount for which every (range, criterion) pair holds, or 0."""
    numbers = numbers_at(amounts, positions_where_all(tests, len(amounts)))
    return numbers if isinstance(numbers, ExcelError) else max(numbers, default=0)


def smallest_where_all(amounts: Any, *tests: Any) -> Any:
    """MINIFS: the smallest amount for which every (range, criterion) pair holds, or 0."""
    numbers = numbers_at(amounts, positions_where_all(tests, len(amounts)))
    return numbers if isinstance(numbers, ExcelError) else min(numbers, default=0)


def heading_position(headings: list[Any], wanted: Any) -> Any:
    """Which column has this heading (ignoring case), or None."""
    name = text(wanted)
    if isinstance(name, ExcelError) or not name.strip():
        return None
    names = [str(text(heading)).strip().lower() for heading in headings]
    return names.index(name.strip().lower()) if name.strip().lower() in names else None


def database_rows(table: Any, criteria: Any) -> Any:
    """The rows of a table with headings that meet a criteria table, or an error.

    A row must meet every criterion on one line of the criteria table; any line will do.
    """
    chosen: set[int] = set()
    for line in criteria[1:]:
        rows = set(range(len(table) - 1))
        for heading, criterion in zip(criteria[0], line):
            if criterion is None:
                continue
            column = heading_position(table[0], heading)
            if column is None:
                if isinstance(criterion, NotAvailable):
                    return criterion
                return NotAvailable("a database criterion that is a formula")
            wanted = read_criterion(criterion)[1]
            if isinstance(criterion, str) and isinstance(wanted, str) and wanted and criterion == wanted:
                criterion += "*"  # here a plain text means "starts with"
            found = positions_where([row[column] for row in table[1:]], criterion)
            if isinstance(found, ExcelError):
                return found
            rows &= set(found)
        chosen |= rows
    return [table[i + 1] for i in sorted(chosen)]


def database_cells(table: Any, field: Any, criteria: Any) -> Any:
    """One column of the rows that meet a criteria table. `field` is a heading or a column number."""
    field = first(field)
    if isinstance(field, ExcelError):
        return field
    if isinstance(field, str):
        column = heading_position(table[0], field)
    else:
        column = math.trunc(num(field)) - 1
    if column is None or not 0 <= column < len(table[0]):
        return VALUE
    rows = database_rows(table, criteria)
    return rows if isinstance(rows, ExcelError) else [row[column] for row in rows]


def database_numbers(table: Any, field: Any, criteria: Any) -> Any:
    """The numbers in one column of the rows that meet a criteria table, or the first error."""
    cells = database_cells(table, field, criteria)
    return cells if isinstance(cells, ExcelError) else numbers_at(cells, range(len(cells)))


def database_sum(table: Any, field: Any, criteria: Any) -> Any:
    """DSUM: adds a column over the rows that meet a criteria table."""
    numbers = database_numbers(table, field, criteria)
    return numbers if isinstance(numbers, ExcelError) else sum(numbers)


def database_average(table: Any, field: Any, criteria: Any) -> Any:
    """DAVERAGE: the mean of a column over the rows that meet a criteria table."""
    return average_of(database_numbers(table, field, criteria))


def database_largest(table: Any, field: Any, criteria: Any) -> Any:
    """DMAX: the largest number in a column over the rows that meet a criteria table."""
    numbers = database_numbers(table, field, criteria)
    return numbers if isinstance(numbers, ExcelError) else max(numbers, default=0)


def database_smallest(table: Any, field: Any, criteria: Any) -> Any:
    """DMIN: the smallest number in a column over the rows that meet a criteria table."""
    numbers = database_numbers(table, field, criteria)
    return numbers if isinstance(numbers, ExcelError) else min(numbers, default=0)


def database_product(table: Any, field: Any, criteria: Any) -> Any:
    """DPRODUCT: multiplies a column over the rows that meet a criteria table."""
    numbers = database_numbers(table, field, criteria)
    if isinstance(numbers, ExcelError):
        return numbers
    return math.prod(numbers, start=1.0) if numbers else 0


def database_count(table: Any, field: Any, criteria: Any) -> Any:
    """DCOUNT: how many rows that meet a criteria table have a number in the column."""
    if first(field) is None:
        rows = database_rows(table, criteria)
        return rows if isinstance(rows, ExcelError) else len(rows)
    cells = database_cells(table, field, criteria)
    if isinstance(cells, ExcelError):
        return cells
    missing = next((cell for cell in cells if isinstance(cell, NotAvailable)), None)
    if missing is not None:
        return missing
    return sum(isinstance(cell, (int, float)) and not isinstance(cell, bool) for cell in cells)


def database_count_filled(table: Any, field: Any, criteria: Any) -> Any:
    """DCOUNTA: how many rows that meet a criteria table have anything in the column."""
    if first(field) is None:
        return database_count(table, field, criteria)
    cells = database_cells(table, field, criteria)
    if isinstance(cells, ExcelError):
        return cells
    missing = next((cell for cell in cells if isinstance(cell, NotAvailable)), None)
    return sum(cell is not None for cell in cells) if missing is None else missing


def database_spread(table: Any, field: Any, criteria: Any, measure: Callable[..., Any]) -> Any:
    """Apply a measure of spread to the numbers in one column of the rows that meet a criteria table."""
    cells = database_cells(table, field, criteria)
    return cells if isinstance(cells, ExcelError) else measure(cells)


def database_deviation_of_sample(table: Any, field: Any, criteria: Any) -> Any:
    """DSTDEV: the standard deviation, taking the rows as a sample."""
    return database_spread(table, field, criteria, deviation_of_sample)


def database_deviation_of_all(table: Any, field: Any, criteria: Any) -> Any:
    """DSTDEVP: the standard deviation, taking the rows as everything there is."""
    return database_spread(table, field, criteria, deviation_of_all)


def database_variance_of_sample(table: Any, field: Any, criteria: Any) -> Any:
    """DVAR: the variance, taking the rows as a sample."""
    return database_spread(table, field, criteria, variance_of_sample)


def database_variance_of_all(table: Any, field: Any, criteria: Any) -> Any:
    """DVARP: the variance, taking the rows as everything there is."""
    return database_spread(table, field, criteria, variance_of_all)


def database_single(table: Any, field: Any, criteria: Any) -> Any:
    """DGET: the value in the only row that meets a criteria table."""
    cells = database_cells(table, field, criteria)
    if isinstance(cells, ExcelError):
        return cells
    if len(cells) != 1:
        return NUM if cells else VALUE
    return cells[0]


EXCEL = {
    "SUMIF": spec("sum_where", "line value line", least=2),
    "COUNTIF": spec("count_where", "line value"),
    "SUMIFS": spec("sum_where_all", "line line value", repeat=2, least=3),
    "COUNTIFS": spec("count_where_all", "line value", repeat=2, least=2),
    "AVERAGEIF": spec("average_where", "line value line", least=2),
    "AVERAGEIFS": spec("average_where_all", "line line value", repeat=2, least=3),
    "MAXIFS": spec("largest_where_all", "line line value", repeat=2, least=3),
    "MINIFS": spec("smallest_where_all", "line line value", repeat=2, least=3),
    "DSUM": spec("database_sum", "table value table"),
    "DAVERAGE": spec("database_average", "table value table"),
    "DCOUNT": spec("database_count", "table value table"),
    "DCOUNTA": spec("database_count_filled", "table value table"),
    "DMAX": spec("database_largest", "table value table"),
    "DMIN": spec("database_smallest", "table value table"),
    "DGET": spec("database_single", "table value table", returns="NTBK"),
    "DSTDEV": spec("database_deviation_of_sample", "table value table"),
    "DSTDEVP": spec("database_deviation_of_all", "table value table"),
    "DVAR": spec("database_variance_of_sample", "table value table"),
    "DVARP": spec("database_variance_of_all", "table value table"),
    "DPRODUCT": spec("database_product", "table value table"),
}
