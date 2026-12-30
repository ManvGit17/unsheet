"""Lookup and reference functions.

A "line" is one row or column as a flat list; a "table" is a list of rows.
"""

from __future__ import annotations

import re
from typing import Any

from .core import CALC, NA, NUM, REF, VALUE, ExcelError, NotAvailable, num, text, truth, unavailable_in
from .spec import spec

# -- finding a value in a line -------------------------------------------------------------------


class LineIndex:
    """Where the values of a list are, so that many lookups in it do not each read all of it."""

    def __init__(self) -> None:
        self.items: list[Any] = []  # a copy of the list, to notice when it has changed
        self.first: dict[str, dict[Any, int]] = {"number": {}, "text": {}, "truth": {}}
        self.values: dict[str, list[Any]] = {"number": [], "text": [], "truth": []}
        self.places: dict[str, list[int]] = {"number": [], "text": [], "truth": []}
        self.missing: int | None = None  # the first value that is not available

    def extend(self, items: list[Any]) -> None:
        for place, item in enumerate(items, len(self.items)):
            kind, key = kind_and_key(item)
            if kind:
                self.first[kind].setdefault(key, place)
                self.values[kind].append(key)
                self.places[kind].append(place)
            elif self.missing is None and isinstance(item, NotAvailable):
                self.missing = place
        self.items += items


LINE_INDEXES: dict[int, LineIndex] = {}


def kind_and_key(value: Any) -> tuple[str, Any]:
    """Numbers, text and TRUE/FALSE never match each other. Text matches whatever its case."""
    if isinstance(value, bool):
        return "truth", value
    if isinstance(value, (int, float)):
        return "number", value
    if isinstance(value, str):
        return "text", value.lower()
    return "", None


def line_index(line: list[Any]) -> LineIndex:
    """The index of a list. It is used again only while the list still holds the same values."""
    index = LINE_INDEXES.get(id(line))
    known = len(index.items) if index else 0
    if index is None or index.items != (line if known == len(line) else line[:known]):
        if len(LINE_INDEXES) >= 32:
            del LINE_INDEXES[next(iter(LINE_INDEXES))]
        LINE_INDEXES.pop(id(line), None)
        index, known = LineIndex(), 0
        LINE_INDEXES[id(line)] = index
    if known < len(line):
        index.extend(line[known:])
    return index


def wildcard_search(wanted: str) -> Any:
    """Text with * or ? as a compiled pattern, other text as it is. ~ makes the next sign ordinary."""
    parts = re.findall(r"~.|.", wanted.lower(), re.DOTALL)
    plain = [part[-1] for part in parts]
    if "*" not in parts and "?" not in parts:
        return "".join(plain)
    signs = {"*": ".*", "?": "."}
    return re.compile("".join(signs.get(p) or re.escape(c) for p, c in zip(parts, plain)), re.DOTALL)


def find_equal(wanted: Any, keys: list[Any], wildcards: bool = True) -> Any:
    """The list position of the first key equal to `wanted`, or #N/A."""
    if isinstance(wanted, ExcelError):
        return wanted
    kind, key = kind_and_key(0 if wanted is None else wanted)
    index = line_index(keys)
    place = None
    if wildcards and kind == "text":
        if len(key) > 255:
            return VALUE
        key = wildcard_search(key)
    if isinstance(key, re.Pattern):
        texts = zip(index.values["text"], index.places["text"])
        place = next((at for item, at in texts if key.fullmatch(item)), None)
    elif kind:
        place = index.first[kind].get(key)
    if index.missing is not None and (place is None or place > index.missing):
        return keys[index.missing]
    return NA if place is None else place


def find_nearest(wanted: Any, keys: list[Any]) -> Any:
    """The list position of the last key that is not above `wanted`, in keys sorted upwards."""
    if isinstance(wanted, ExcelError):
        return wanted
    kind, key = kind_and_key(0 if wanted is None else wanted)
    index = line_index(keys)
    if index.missing is not None:
        return keys[index.missing]
    if not kind:
        return NA
    values = index.values[kind]
    low, high = 0, len(values) - 1
    while low <= high:
        middle = (low + high) // 2
        if values[middle] <= key:
            low = middle + 1
        else:
            high = middle - 1
    return NA if high < 0 else index.places[kind][high]


def find_nearest_above(wanted: Any, keys: list[Any]) -> Any:
    """The list position of the last key that is not below `wanted`, in keys sorted downwards."""
    if isinstance(wanted, ExcelError):
        return wanted
    kind, key = kind_and_key(0 if wanted is None else wanted)
    index = line_index(keys)
    if index.missing is not None:
        return keys[index.missing]
    found: Any = NA
    for item, place in zip(index.values.get(kind, []), index.places.get(kind, [])):
        if item < key:
            break
        found = place
        if item == key:
            break
    return found


def find_flexible(wanted: Any, keys: list[Any], match: Any = 0, search: Any = 1) -> Any:
    """The search of XLOOKUP and XMATCH.

    match: 0 equal, -1 equal or the next smaller, 1 equal or the next larger, 2 with * and ?.
    search: 1 from the start, -1 from the end, 2 and -2 for sorted keys.
    """
    match, search = whole_argument(match), whole_argument(search)
    for value in (wanted, match, search):
        if isinstance(value, ExcelError):
            return value
    if match not in (-1, 0, 1, 2) or search not in (-2, -1, 1, 2):
        return VALUE
    if wanted is None:
        missing = unavailable_in(keys)
        blanks = [place for place, key in enumerate(keys) if key is None]
        return missing if missing is not None else blanks[0 if search > 0 else -1] if blanks else NA
    if match in (0, 2) and search > 0:
        return find_equal(wanted, keys, wildcards=match == 2)
    index = line_index(keys)
    if index.missing is not None:
        return keys[index.missing]
    kind, key = kind_and_key(wanted)
    pattern = wildcard_search(key) if match == 2 and kind == "text" else key
    pairs = list(zip(index.values.get(kind, []), index.places.get(kind, [])))
    if search < 0:
        pairs.reverse()
    if isinstance(pattern, re.Pattern):
        return next((place for item, place in pairs if pattern.fullmatch(item)), NA)
    if not any(item == pattern for item, _ in pairs) and match in (-1, 1):
        near = [item for item, _ in pairs if (item < key if match == -1 else item > key)]
        if not near:
            return NA
        pattern = max(near) if match == -1 else min(near)
    return next((place for item, place in pairs if item == pattern), NA)


def whole_argument(value: Any) -> Any:
    """Read an argument as a whole number, dropping any decimals."""
    value = num(value)
    return value if isinstance(value, ExcelError) else int(value)


# -- lookups -------------------------------------------------------------------------------------


def lookup_exact(wanted: Any, keys: list[Any], results: list[Any]) -> Any:
    """The result next to the first key equal to `wanted`, or #N/A. VLOOKUP and HLOOKUP with FALSE."""
    place = find_equal(wanted, keys)
    if isinstance(place, ExcelError):
        return place
    return results[place] if place < len(results) else REF


def lookup_nearest(wanted: Any, keys: list[Any], results: list[Any]) -> Any:
    """The result next to the largest key up to `wanted`; keys must be sorted. VLOOKUP with TRUE, LOOKUP."""
    place = find_nearest(wanted, keys)
    if isinstance(place, ExcelError):
        return place
    return results[place] if place < len(results) else REF


def lookup_in_lines(wanted: Any, lines: list[list[Any]], number: Any, nearest: Any = True) -> Any:
    """Look in the first line and answer from line `number`. VLOOKUP and HLOOKUP on a list of lines."""
    number, nearest = whole_argument(number), truth(nearest)
    for value in (wanted, number, nearest):
        if isinstance(value, ExcelError):
            return value
    if number < 1:
        return VALUE
    if number > len(lines):
        place = (find_nearest if nearest else find_equal)(wanted, lines[0])
        return place if isinstance(place, ExcelError) else REF  # Excel looks first and then goes to the line
    return (lookup_nearest if nearest else lookup_exact)(wanted, lines[0], lines[number - 1])


def lookup_down(wanted: Any, table: list[list[Any]], number: Any, nearest: Any = True) -> Any:
    """VLOOKUP: look down the first column and answer from column `number`."""
    return lookup_in_lines(wanted, transpose(table), number, nearest)


def lookup_in_array(wanted: Any, keys: list[list[Any]], results: Any = None) -> Any:
    """LOOKUP. Without results, the answer comes from the last column (or row) of a table."""
    if results is None:
        lines = keys if len(keys[0]) > len(keys) else transpose(keys)
        return lookup_nearest(wanted, lines[0], lines[-1])
    return lookup_nearest(
        wanted, [key for row in keys for key in row], [value for row in results for value in row]
    )


def lookup_flexible(
    wanted: Any, keys: list[Any], results: list[Any], if_missing: Any = NA, match: Any = 0, search: Any = 1
) -> Any:
    """XLOOKUP in one row or column. `match` and `search` are explained in find_flexible."""
    if len(keys) != len(results):
        return VALUE
    place = find_flexible(wanted, keys, match, search)
    return if_missing if place is NA and wanted is not NA else place if isinstance(place, ExcelError) else results[place]


def lookup_whole_line(
    wanted: Any, keys: list[list[Any]], table: list[list[Any]],
    if_missing: Any = NA, match: Any = 0, search: Any = 1,
) -> Any:  # fmt: skip
    """XLOOKUP that answers with a whole row or column of a table."""
    if len(keys) > 1 and len(keys[0]) > 1:
        return VALUE
    across = len(keys) == 1 and len(keys[0]) > 1
    line = keys[0] if across else [row[0] for row in keys]
    if len(line) != (len(table[0]) if across else len(table)):
        return VALUE
    place = find_flexible(wanted, line, match, search)
    if place is NA and wanted is not NA:
        return if_missing
    if isinstance(place, ExcelError):
        return place
    return [[row[place]] for row in table] if across else [table[place]]


def position_exact(wanted: Any, keys: list[Any]) -> Any:
    """The place, counted from 1, of the first key equal to `wanted`. MATCH with 0."""
    place = find_equal(wanted, keys)
    return place if isinstance(place, ExcelError) else place + 1


def position_nearest(wanted: Any, keys: list[Any]) -> Any:
    """The place, counted from 1, of the largest key up to `wanted`; keys must be sorted. MATCH with 1."""
    place = find_nearest(wanted, keys)
    return place if isinstance(place, ExcelError) else place + 1


def position_nearest_above(wanted: Any, keys: list[Any]) -> Any:
    """The place of the smallest key from `wanted` up; keys must be sorted downwards. MATCH with -1."""
    place = find_nearest_above(wanted, keys)
    return place if isinstance(place, ExcelError) else place + 1


def position_of(wanted: Any, keys: list[Any], how: Any = 1) -> Any:
    """MATCH: 0 finds an equal key, 1 the largest up to `wanted`, -1 the smallest from `wanted` up."""
    how = num(how)
    if isinstance(wanted, ExcelError) or isinstance(how, ExcelError):
        return wanted if isinstance(wanted, ExcelError) else how
    if how == 0:
        return position_exact(wanted, keys)
    return position_nearest(wanted, keys) if how > 0 else position_nearest_above(wanted, keys)


def position_flexible(wanted: Any, keys: list[Any], match: Any = 0, search: Any = 1) -> Any:
    """XMATCH: the place, counted from 1. `match` and `search` are explained in find_flexible."""
    place = find_flexible(wanted, keys, match, search)
    return place if isinstance(place, ExcelError) else place + 1


# -- picking cells by position -------------------------------------------------------------------


def item_at(line: list[Any], position: Any, size: int = 0) -> Any:
    """The cell at a place counted from 1. INDEX in one row or column.

    size: how many cells the range has when the empty ones at its end were left out.
    """
    position = whole_argument(position)
    if isinstance(position, ExcelError):
        return position
    if position < 0:
        return VALUE
    if position == 0:
        return NotAvailable("INDEX with position 0 gives a whole range")
    if position <= len(line):
        return line[position - 1]
    return None if position <= size else REF


def cell_at(table: list[list[Any]], down: Any, across: Any = None, height: int = 0, width: int = 0) -> Any:
    """The cell at a row and column counted from 1. INDEX in a table.

    height, width: the size of the range when the empty cells at its end were left out.
    """
    if across is None and len(table) == 1:
        down, across = 1, down
    elif across is None and len(table[0]) == 1:
        across = 1
    down, across = whole_argument(down), whole_argument(across)
    if isinstance(down, ExcelError):
        return down
    if isinstance(across, ExcelError):
        return across
    if down < 0 or across < 0:
        return VALUE
    if down == 0 or across == 0:
        return NotAvailable("INDEX with position 0 gives a whole range")
    if down <= len(table) and across <= len(table[0]):
        return table[down - 1][across - 1]
    return None if down <= max(height, len(table)) and across <= max(width, len(table[0])) else REF


def whole_row(table: list[list[Any]], number: Any) -> Any:
    """One row of a table, or all of it for 0. INDEX(table, number, 0)."""
    number = whole_argument(number)
    if isinstance(number, ExcelError):
        return number
    if not 0 <= number <= len(table):
        return VALUE if number < 0 else REF
    return [table[number - 1]] if number else table


def whole_column(table: list[list[Any]], number: Any) -> Any:
    """One column of a table, or all of it for 0. INDEX(table, 0, number)."""
    number = whole_argument(number)
    if isinstance(number, ExcelError):
        return number
    if not 0 <= number <= len(table[0]):
        return VALUE if number < 0 else REF
    return [[row[number - 1]] for row in table] if number else table


def first_cells(line: list[Any], count: Any, size: int = 0) -> Any:
    """The first `count` cells of a line. A range such as A1:INDEX(A1:A9, count)."""
    count = whole_argument(count)
    if isinstance(count, ExcelError):
        return count
    if count < 1:
        return NotAvailable("a range whose end comes before its start")
    if count > max(size, len(line)):
        return REF
    return [[line[place] if place < len(line) else None] for place in range(count)]


def offset_item(line: list[Any], places: Any, to_the_end: Any = True) -> Any:
    """The cell some places after the first one. OFFSET along a row or column.

    to_the_end: nothing but empty cells follows after the line.
    """
    places = whole_argument(places)
    if isinstance(places, ExcelError):
        return places
    if places < 0:
        return NotAvailable("OFFSET goes back past the cells it was expected to read")
    if places < len(line):
        return line[places]
    return None if to_the_end else NotAvailable("OFFSET goes past the cells it was expected to read")


def offset_cell(table: list[list[Any]], down: Any, across: Any) -> Any:
    """The cell some rows and columns after the top-left one. OFFSET."""
    block = offset_block(table, down, across, 1, 1)
    return block if isinstance(block, ExcelError) else block[0][0]


def offset_block(
    table: list[list[Any]], down: Any, across: Any, height: Any, width: Any, to_the_end: Any = True
) -> Any:
    """The block of cells that starts some rows and columns after the top-left one. OFFSET.

    to_the_end: nothing but empty cells follows below the table.
    """
    numbers = [whole_argument(value) for value in (down, across, height, width)]
    for number in numbers:
        if isinstance(number, ExcelError):
            return number
    down, across, height, width = numbers
    if height == 0 or width == 0:
        return REF
    if height < 0:  # a negative size counts upwards from the starting cell
        down, height = down + height + 1, -height
    if width < 0:
        across, width = across + width + 1, -width
    if down < 0 or across < 0:
        return NotAvailable("OFFSET goes back past the cells it was expected to read")
    if down + height > len(table) and not to_the_end:
        return NotAvailable("OFFSET goes past the cells it was expected to read")
    if height * width > 2_000_000:
        return NotAvailable("OFFSET asks for millions of cells")
    rows = [row[across : across + width] for row in table[down : down + height]]
    rows = [row + [None] * (width - len(row)) for row in rows]
    return rows + [[None] * width for _ in range(height - len(rows))]


def choose_value(number: Any, *options: Any) -> Any:
    """CHOOSE: the option at place `number`, counted from 1."""
    number = whole_argument(number)
    if isinstance(number, ExcelError):
        return number
    return options[number - 1] if 1 <= number <= len(options) else VALUE


def cell_address(row: Any, column: Any, style: Any = 1, letters: Any = True, sheet: Any = None) -> Any:
    """ADDRESS: a cell's name, such as $C$2."""
    row, column, style = whole_argument(row), whole_argument(column), whole_argument(style)
    letters = truth(letters)
    for value in (row, column, style, letters, sheet):
        if isinstance(value, ExcelError):
            return value
    if not (1 <= row <= 1_048_576 and 1 <= column <= 16_384 and 1 <= style <= 4):
        return VALUE
    fixed_row, fixed_column = style in (1, 2), style in (1, 3)
    if letters:
        name, rest = "", column
        while rest:
            rest, letter = divmod(rest - 1, 26)
            name = chr(65 + letter) + name
        address = f"{'$' * fixed_column}{name}{'$' * fixed_row}{row}"
    else:
        address = f"R{row}" if fixed_row else f"R[{row}]"
        address += f"C{column}" if fixed_column else f"C[{column}]"
    if sheet is None:
        return address
    sheet = text(sheet)
    if not re.fullmatch(r"[^\W\d][\w.]*|", sheet):
        sheet = "'" + sheet.replace("'", "''") + "'"
    return f"{sheet}!{address}"


def link_text(link: Any, *name: Any) -> Any:
    """HYPERLINK: the text the cell shows."""
    return name[0] if name else link


# -- reshaping tables ----------------------------------------------------------------------------


def transpose(table: list[list[Any]]) -> list[list[Any]]:
    """TRANSPOSE: turn rows into columns."""
    return [list(column) for column in zip(*table)]


def as_given(table: list[list[Any]]) -> list[list[Any]]:
    """INDEX(cells, 0): all of the cells, worked out one by one."""
    return table


def rows_where(table: list[list[Any]], keep: list[list[Any]], if_empty: Any = CALC) -> Any:
    """FILTER: the rows (or columns) whose condition is true."""
    if len(keep) == len(table) and len(keep[0]) == 1:
        across, conditions = False, [truth(row[0]) for row in keep]
    elif len(keep) == 1 and len(keep[0]) == len(table[0]):
        across, conditions = True, [truth(value) for value in keep[0]]
    else:
        return VALUE
    for condition in conditions:
        if isinstance(condition, ExcelError):
            return condition
    lines = transpose(table) if across else table
    found = [line for line, condition in zip(lines, conditions) if condition]
    if not found:
        return if_empty
    return transpose(found) if across else found


def sort_key(value: Any) -> tuple[int, Any]:
    """Excel sorts numbers first, then text, FALSE, TRUE and errors."""
    kind, key = kind_and_key(value)
    return {"number": 0, "text": 1, "truth": 2, "": 3}[kind], key or 0 if kind != "text" else key


def sorted_places(keys: list[list[Any]], orders: list[Any]) -> Any:
    """The order that sorts by the first list of keys, then the second... Empty cells go last."""
    places = list(range(len(keys[0])))
    for line, order in reversed(list(zip(keys, orders))):
        order = 1 if order is None else whole_argument(order)
        missing = unavailable_in(line)
        if missing is not None or isinstance(order, ExcelError):
            return order if missing is None else missing
        if order not in (1, -1):
            return VALUE
        filled = [place for place in places if line[place] is not None]
        filled.sort(key=lambda place: sort_key(line[place]), reverse=order == -1)
        places = filled + [place for place in places if line[place] is None]
    return places


def sort_table(table: list[list[Any]], by: Any = (1,), orders: Any = (1,), by_column: Any = False) -> Any:
    """SORT: sort the rows by one or more columns, counted from 1. -1 sorts downwards."""
    by_column = truth(by_column)
    if isinstance(by_column, ExcelError):
        return by_column
    lines = table if by_column else transpose(table)
    numbers = [1 if number is None else whole_argument(number) for number in by]
    for number in numbers:
        if isinstance(number, ExcelError):
            return number
        if not 1 <= number <= len(lines):
            return VALUE
    if len(orders) not in (1, len(numbers)):
        return VALUE
    orders = list(orders) * len(numbers) if len(orders) == 1 else orders
    places = sorted_places([lines[number - 1] for number in numbers], orders)
    if isinstance(places, ExcelError):
        return places
    return [[row[place] for place in places] for row in table] if by_column else [table[place] for place in places]


def sort_table_by(table: list[list[Any]], *keys_and_orders: Any) -> Any:
    """SORTBY: sort the rows (or columns) by other lists of the same length."""
    keys = list(keys_and_orders[::2])
    orders = list(keys_and_orders[1::2]) + [1] * (len(keys_and_orders) % 2)
    sizes = {len(line) for line in keys}
    if sizes != {len(table)} and sizes != {len(table[0])}:
        return VALUE
    places = sorted_places(keys, orders)
    if isinstance(places, ExcelError):
        return places
    if sizes == {len(table)}:
        return [table[place] for place in places]
    return [[row[place] for place in places] for row in table]


def unique_rows(table: list[list[Any]], by_column: Any = False, only_once: Any = False) -> Any:
    """UNIQUE: each different row once, or only the rows that appear exactly once."""
    by_column, only_once = truth(by_column), truth(only_once)
    for value in (by_column, only_once, unavailable_in(table)):
        if isinstance(value, ExcelError):
            return value
    lines = transpose(table) if by_column else table
    counts: dict[Any, int] = {}
    first: dict[Any, list[Any]] = {}
    for line in lines:
        key = tuple((*kind_and_key(value), repr(value) if isinstance(value, ExcelError) else "") for value in line)
        counts[key] = counts.get(key, 0) + 1
        first.setdefault(key, line)
    found = [line for key, line in first.items() if counts[key] == 1 or not only_once]
    if not found:
        return CALC
    return transpose(found) if by_column else found


def pick_rows(table: list[list[Any]], *numbers: Any) -> Any:
    """CHOOSEROWS: rows by number, counted from 1, or from the end when negative."""
    found = []
    for number in (item for line in numbers for item in line):
        number = whole_argument(number)
        if isinstance(number, ExcelError):
            return number
        if number == 0 or abs(number) > len(table):
            return VALUE
        found.append(table[number - 1 if number > 0 else number])
    return found


def pick_columns(table: list[list[Any]], *numbers: Any) -> Any:
    """CHOOSECOLS: columns by number, counted from 1, or from the end when negative."""
    found = pick_rows(transpose(table), *numbers)
    return found if isinstance(found, ExcelError) else transpose(found)


def take_cells(table: list[list[Any]], rows: Any = None, columns: Any = None) -> Any:
    """TAKE: the first rows and columns, or the last ones for negative numbers."""
    for down, count in ((True, rows), (False, columns)):
        if count is None:
            continue
        count = whole_argument(count)
        if isinstance(count, ExcelError):
            return count
        if count == 0:
            return CALC
        part = slice(None, count) if count > 0 else slice(count, None)
        table = table[part] if down else [row[part] for row in table]
    return table


def drop_cells(table: list[list[Any]], rows: Any = None, columns: Any = None) -> Any:
    """DROP: leave out the first rows and columns, or the last ones for negative numbers."""
    for down, count in ((True, rows), (False, columns)):
        count = whole_argument(count)
        if isinstance(count, ExcelError):
            return count
        if abs(count) >= (len(table) if down else len(table[0])):
            return CALC
        part = slice(count, None) if count >= 0 else slice(None, count)
        table = table[part] if down else [row[part] for row in table]
    return table


def stack_down(*tables: list[list[Any]]) -> list[list[Any]]:
    """VSTACK: put tables under each other. Narrow ones are filled up with #N/A."""
    width = max(len(table[0]) for table in tables)
    return [row + [NA] * (width - len(row)) for table in tables for row in table]


def stack_across(*tables: list[list[Any]]) -> list[list[Any]]:
    """HSTACK: put tables next to each other. Short ones are filled up with #N/A."""
    return transpose(stack_down(*(transpose(table) for table in tables)))


def cells_kept(table: list[list[Any]], ignore: Any, by_column: Any) -> Any:
    """The cells TOCOL and TOROW keep. ignore: 1 empty cells, 2 errors, 3 both."""
    ignore, by_column = whole_argument(ignore), truth(by_column)
    for value in (ignore, by_column, unavailable_in(table)):
        if isinstance(value, ExcelError):
            return value
    if ignore not in (0, 1, 2, 3):
        return VALUE
    found = [
        value
        for line in (transpose(table) if by_column else table)
        for value in line
        if not (value is None and ignore in (1, 3)) and not (isinstance(value, ExcelError) and ignore in (2, 3))
    ]
    return found or CALC


def into_one_column(table: list[list[Any]], ignore: Any = 0, by_column: Any = False) -> Any:
    """TOCOL: every cell in one column, reading row by row."""
    found = cells_kept(table, ignore, by_column)
    return found if isinstance(found, ExcelError) else [[value] for value in found]


def into_one_row(table: list[list[Any]], ignore: Any = 0, by_column: Any = False) -> Any:
    """TOROW: every cell in one row, reading row by row."""
    found = cells_kept(table, ignore, by_column)
    return found if isinstance(found, ExcelError) else [found]


def wrap_into_rows(table: list[list[Any]], length: Any, filler: Any = NA) -> Any:
    """WRAPROWS: cut a line into rows of `length` cells."""
    if len(table) > 1 and len(table[0]) > 1:
        return VALUE
    length = whole_argument(length)
    if isinstance(length, ExcelError):
        return length
    if length < 1:
        return NUM
    line = [value for row in table for value in row]
    rows = [line[start : start + length] for start in range(0, len(line), length)]
    if len(rows) > 1:
        rows[-1] += [filler] * (length - len(rows[-1]))
    return rows


def wrap_into_columns(table: list[list[Any]], length: Any, filler: Any = NA) -> Any:
    """WRAPCOLS: cut a line into columns of `length` cells."""
    rows = wrap_into_rows(table, length, filler)
    return rows if isinstance(rows, ExcelError) else transpose(rows)


def expand_table(table: list[list[Any]], rows: Any = None, columns: Any = None, filler: Any = NA) -> Any:
    """EXPAND: make a table larger, filling the new cells."""
    height = len(table) if rows is None else whole_argument(rows)
    width = len(table[0]) if columns is None else whole_argument(columns)
    if isinstance(height, ExcelError):
        return height
    if isinstance(width, ExcelError):
        return width
    if height < len(table) or width < len(table[0]):
        return VALUE
    if height * width > 2_000_000:
        return NUM
    wide = [row + [filler] * (width - len(row)) for row in table]
    return wide + [[filler] * width for _ in range(height - len(wide))]


# Names that start with UNSHEET are made by lookups.resolve_references and never stand in a workbook.
EXCEL = {
    "VLOOKUP": spec("lookup_down", "value table value value", least=3, returns="NTBK"),
    "HLOOKUP": spec("lookup_in_lines", "value table value value", least=3, returns="NTBK"),
    "UNSHEET.LOOKUP": spec("lookup_exact", "value line line", returns="NTBK"),
    "UNSHEET.NEAREST": spec("lookup_nearest", "value line line", returns="NTBK"),
    "LOOKUP": spec("lookup_in_array", "value table table", least=2, returns="NTBK"),
    "XLOOKUP": spec("lookup_whole_line", "value table table value value value", least=3, returns="NTBKA"),
    "UNSHEET.XLOOKUP": spec("lookup_flexible", "value line line value value value", least=3, returns="NTBK"),
    "MATCH": spec("position_of", "value line value", least=2),
    "XMATCH": spec("position_flexible", "value line value value", least=2),
    "INDEX": spec("cell_at", "table value value", least=2, returns="NTBK"),
    "UNSHEET.WHOLEROW": spec("whole_row", "table value", returns="NTBKA"),
    "UNSHEET.WHOLECOLUMN": spec("whole_column", "table value", returns="NTBKA"),
    "UNSHEET.ARRAY": spec("as_given", "table", returns="NTBKA"),
    "UNSHEET.FIRST": spec("first_cells", "line value", returns="NTBKA"),
    "UNSHEET.OFFSETITEM": spec("offset_item", "line value value", least=2, returns="NTBK"),
    "UNSHEET.OFFSETCELL": spec("offset_cell", "table value value", returns="NTBK"),
    "UNSHEET.OFFSETBLOCK": spec("offset_block", "table value value value value value", least=5, returns="NTBKA"),
    "CHOOSE": spec("choose_value", "value value", repeat=1, least=2, returns="NTBK"),
    "ADDRESS": spec("cell_address", "value value value value value", least=2, returns="T"),
    "HYPERLINK": spec("link_text", "value value", least=1, returns="NTBK"),
    "TRANSPOSE": spec("transpose", "table", returns="NTBKA"),
    "FILTER": spec("rows_where", "table table value", least=2, returns="NTBKA"),
    "SORT": spec("sort_table", "table line line value", least=1, returns="NTBKA"),
    "SORTBY": spec("sort_table_by", "table line value", repeat=2, least=2, returns="NTBKA"),
    "UNIQUE": spec("unique_rows", "table value value", least=1, returns="NTBKA"),
    "CHOOSEROWS": spec("pick_rows", "table line", repeat=1, least=2, returns="NTBKA"),
    "CHOOSECOLS": spec("pick_columns", "table line", repeat=1, least=2, returns="NTBKA"),
    "TAKE": spec("take_cells", "table value value", least=2, returns="NTBKA"),
    "DROP": spec("drop_cells", "table value value", least=2, returns="NTBKA"),
    "VSTACK": spec("stack_down", "table", repeat=1, least=1, returns="NTBKA"),
    "HSTACK": spec("stack_across", "table", repeat=1, least=1, returns="NTBKA"),
    "TOCOL": spec("into_one_column", "table value value", least=1, returns="NTBKA"),
    "TOROW": spec("into_one_row", "table value value", least=1, returns="NTBKA"),
    "WRAPROWS": spec("wrap_into_rows", "table value value", least=2, returns="NTBKA"),
    "WRAPCOLS": spec("wrap_into_columns", "table value value", least=2, returns="NTBKA"),
    "EXPAND": spec("expand_table", "table value value value", least=2, returns="NTBKA"),
}
