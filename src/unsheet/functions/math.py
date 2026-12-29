"""Arithmetic, rounding, trigonometry, counting combinations and matrices."""

from __future__ import annotations

import math
import random
from typing import Any

from .core import (
    CALC,
    DIV0,
    NA,
    NUM,
    VALUE,
    ExcelError,
    fifteen_digits,
    flatten,
    num,
    numbers_in,
    power,
    truth,
)
from .spec import spec


def finite(number: Any) -> Any:
    """The number, or #NUM! when it is too large for Excel."""
    return number if isinstance(number, ExcelError) or math.isfinite(number) else NUM


def finite_number(value: Any) -> Any:
    """Read a cell as a number that is not infinite."""
    return finite(num(value))


def all_numbers(*values: Any) -> Any:
    """Read several cells as a list of numbers, or give the first error."""
    found = []
    for value in values:
        number = finite_number(value)
        if isinstance(number, ExcelError):
            return number
        found.append(number)
    return found


def sum_numbers(*values: Any) -> Any:
    """SUM: adds the numbers and skips text, TRUE/FALSE and empty cells inside ranges."""
    numbers = numbers_in(values)
    return numbers if isinstance(numbers, ExcelError) else sum(numbers)


def sum_squares(*values: Any) -> Any:
    """SUMSQ: the sum of the squares."""
    numbers = numbers_in(values)
    return numbers if isinstance(numbers, ExcelError) else finite(sum(n * n for n in numbers))


def multiply_numbers(*values: Any) -> Any:
    """PRODUCT: multiplies the numbers; 0 when there are none."""
    numbers = numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    return finite(math.prod(numbers, start=1.0)) if numbers else 0


def sum_of_products(*tables: Any) -> Any:
    """SUMPRODUCT: multiplies matching cells and adds the results. Text and TRUE/FALSE count as 0."""
    shapes = {(len(table), len(row)) for table in tables for row in table}
    cells = [list(flatten(table)) for table in tables]
    for item in flatten(cells):
        if isinstance(item, ExcelError):
            return item
    if len(shapes) > 1:
        return VALUE
    result = 0.0
    for row in zip(*cells):
        if all(isinstance(item, (int, float)) and not isinstance(item, bool) for item in row):
            result += math.prod(row)
    return finite(result)


def round_half_up(value: Any, digits: Any = 0) -> Any:
    """ROUND: halves go away from zero, unlike Python's round()."""
    value, digits = num(value), num(digits)
    if isinstance(value, ExcelError):
        return value
    if isinstance(digits, ExcelError):
        return digits
    digits = math.trunc(digits)
    if value == 0 or digits > 300:
        return value
    if digits < -300:
        return 0
    scaled = abs(value) * 10.0**digits
    if not math.isfinite(scaled):
        return value
    # Nudge by the 15 digits Excel works with, so 2.675 rounds to 2.68.
    whole = math.floor(float(f"{scaled:.14e}") + 0.5)
    return math.copysign(whole / 10.0**digits if digits >= 0 else whole * 10.0**-digits, value)


def round_with(rounding: Any, value: Any, digits: Any) -> Any:
    """Round the size of a number with math.ceil or math.floor, keeping its sign."""
    numbers = all_numbers(value, digits)
    if isinstance(numbers, ExcelError):
        return numbers
    value, digits = numbers[0], math.trunc(numbers[1])
    if value == 0 or digits > 300:
        return value
    if digits < -300:
        return 0 if rounding is math.floor else NUM
    scaled = abs(value) * 10.0**digits
    if not math.isfinite(scaled):
        return value
    # Excel works with 15 digits, so 1.15 * 100 counts as 115 and not as 114.99999999999999.
    whole = rounding(fifteen_digits(scaled))
    return finite(math.copysign(whole / 10.0**digits if digits >= 0 else whole * 10.0**-digits, value))


def round_away_from_zero(value: Any, digits: Any = 0) -> Any:
    """ROUNDUP."""
    return round_with(math.ceil, value, digits)


def round_toward_zero(value: Any, digits: Any = 0) -> Any:
    """ROUNDDOWN and TRUNC."""
    return round_with(math.floor, value, digits)


def whole_number_below(value: Any) -> Any:
    """INT: rounds down, so -1.5 becomes -2."""
    value = finite_number(value)
    return value if isinstance(value, ExcelError) else math.floor(fifteen_digits(value))


def modulo(value: Any, divisor: Any) -> Any:
    """MOD: the remainder, with the sign of the divisor."""
    numbers = all_numbers(value, divisor)
    if isinstance(numbers, ExcelError):
        return numbers
    value, divisor = numbers
    if divisor == 0:
        return DIV0
    return NUM if abs(value / divisor) >= 1125900000000 else value % divisor


def whole_quotient(value: Any, divisor: Any) -> Any:
    """QUOTIENT: the whole part of a division."""
    numbers = all_numbers(value, divisor)
    if isinstance(numbers, ExcelError):
        return numbers
    if numbers[1] == 0:
        return DIV0
    result = finite(numbers[0] / numbers[1])
    return result if isinstance(result, ExcelError) else math.trunc(result)


def multiple_with(rounding: Any, value: Any, step: Any) -> Any:
    """The multiple of `step` that math.ceil or math.floor picks."""
    ratio = value / step
    return finite(rounding(fifteen_digits(ratio)) * step) if math.isfinite(ratio) else NUM


def round_up_to_multiple(value: Any, step: Any) -> Any:
    """CEILING: the next multiple of `step`, away from zero when both are negative."""
    numbers = all_numbers(value, step)
    if isinstance(numbers, ExcelError):
        return numbers
    value, step = numbers
    if value == 0 or step == 0:
        return 0
    return NUM if value > 0 > step else multiple_with(math.ceil, value, step)


def round_down_to_multiple(value: Any, step: Any) -> Any:
    """FLOOR: the multiple of `step` below, toward zero when both are negative."""
    numbers = all_numbers(value, step)
    if isinstance(numbers, ExcelError):
        return numbers
    value, step = numbers
    if value == 0:
        return 0
    if step == 0:
        return DIV0
    return NUM if value > 0 > step else multiple_with(math.floor, value, step)


def ceiling_multiple(value: Any, step: Any = 1, away: Any = 0) -> Any:
    """CEILING.MATH: rounds up to a multiple; negative numbers go away from zero if `away` is not 0."""
    numbers = all_numbers(value, 1 if step is None else step, away)
    if isinstance(numbers, ExcelError):
        return numbers
    value, step, away = numbers
    if value == 0 or step == 0:
        return 0
    return multiple_with(math.floor if value < 0 and away else math.ceil, value, abs(step))


def floor_multiple(value: Any, step: Any = 1, toward: Any = 0) -> Any:
    """FLOOR.MATH: rounds down to a multiple; negative numbers go toward zero if `toward` is not 0."""
    numbers = all_numbers(value, 1 if step is None else step, toward)
    if isinstance(numbers, ExcelError):
        return numbers
    value, step, toward = numbers
    if value == 0 or step == 0:
        return 0
    return multiple_with(math.ceil if value < 0 and toward else math.floor, value, abs(step))


def round_to_multiple(value: Any, step: Any) -> Any:
    """MROUND: the nearest multiple, halves away from zero."""
    numbers = all_numbers(value, step)
    if isinstance(numbers, ExcelError):
        return numbers
    value, step = numbers
    if value == 0 or step == 0:
        return 0
    if (value < 0) != (step < 0):
        return NUM
    return multiple_with(lambda ratio: math.floor(ratio + 0.5), value, step)


def next_even(value: Any) -> Any:
    """EVEN: rounds away from zero to an even whole number."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    size = 2 * math.ceil(abs(value) / 2)
    return -size if value < 0 else size


def next_odd(value: Any) -> Any:
    """ODD: rounds away from zero to an odd whole number."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    size = 2 * math.ceil((max(abs(value), 1) - 1) / 2) + 1
    return -size if value < 0 else size


def absolute(value: Any) -> Any:
    """ABS."""
    value = num(value)
    return value if isinstance(value, ExcelError) else abs(value)


def sign_of(value: Any) -> Any:
    """SIGN: 1, 0 or -1."""
    value = num(value)
    return value if isinstance(value, ExcelError) else (value > 0) - (value < 0)


def square_root(value: Any) -> Any:
    """SQRT: #NUM! for a negative number."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    return NUM if value < 0 else math.sqrt(value)


def square_root_of_pi_times(value: Any) -> Any:
    """SQRTPI."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    return NUM if value < 0 else math.sqrt(value * math.pi)


def exponential(value: Any) -> Any:
    """EXP: e to a power."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    return NUM if value > 709.782712893384 else math.exp(value)


def natural_log(value: Any) -> Any:
    """LN: #NUM! unless the number is positive."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    return NUM if value <= 0 else math.log(value)


def log_base_10(value: Any) -> Any:
    """LOG10."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    return NUM if value <= 0 else math.log10(value)


def logarithm(value: Any, base: Any = 10) -> Any:
    """LOG: the logarithm to any base, 10 unless given."""
    numbers = all_numbers(value, base)
    if isinstance(numbers, ExcelError):
        return numbers
    value, base = numbers
    if value <= 0 or base <= 0:
        return NUM
    if base == 1:
        return DIV0
    if base == 10:
        return math.log10(value)
    result = math.log(value) / math.log(base)
    whole = round(result)
    return whole if power(base, whole) == value else result  # LOG(125, 5) is exactly 3


def sine(angle: Any) -> Any:
    """SIN of an angle in radians."""
    angle = finite_number(angle)
    if isinstance(angle, ExcelError):
        return angle
    return NUM if abs(angle) >= 2**27 else math.sin(angle)


def cosine(angle: Any) -> Any:
    """COS of an angle in radians."""
    angle = finite_number(angle)
    if isinstance(angle, ExcelError):
        return angle
    return NUM if abs(angle) >= 2**27 else math.cos(angle)


def tangent(angle: Any) -> Any:
    """TAN of an angle in radians."""
    angle = finite_number(angle)
    if isinstance(angle, ExcelError):
        return angle
    return NUM if abs(angle) >= 2**27 else math.tan(angle)


def arcsine(value: Any) -> Any:
    """ASIN, in radians."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    return NUM if abs(value) > 1 else math.asin(value)


def arccosine(value: Any) -> Any:
    """ACOS, in radians."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    return NUM if abs(value) > 1 else math.acos(value)


def arctangent(value: Any) -> Any:
    """ATAN, in radians."""
    value = num(value)
    return value if isinstance(value, ExcelError) else math.atan(value)


def angle_to_point(x: Any, y: Any) -> Any:
    """ATAN2: the angle to the point (x, y). Excel takes x first, Python takes y first."""
    numbers = all_numbers(x, y)
    if isinstance(numbers, ExcelError):
        return numbers
    return DIV0 if numbers == [0, 0] else math.atan2(numbers[1], numbers[0])


def hyperbolic_sine(value: Any) -> Any:
    """SINH."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    return NUM if abs(value) > 710 else math.sinh(value)


def hyperbolic_cosine(value: Any) -> Any:
    """COSH."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    return NUM if abs(value) > 710 else math.cosh(value)


def hyperbolic_tangent(value: Any) -> Any:
    """TANH."""
    value = num(value)
    return value if isinstance(value, ExcelError) else math.tanh(value)


def inverse_hyperbolic_sine(value: Any) -> Any:
    """ASINH."""
    value = finite_number(value)
    return value if isinstance(value, ExcelError) else math.asinh(value)


def inverse_hyperbolic_cosine(value: Any) -> Any:
    """ACOSH."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    return NUM if value < 1 else math.acosh(value)


def inverse_hyperbolic_tangent(value: Any) -> Any:
    """ATANH."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    return NUM if abs(value) >= 1 else math.atanh(value)


def to_radians(degrees: Any) -> Any:
    """RADIANS."""
    degrees = num(degrees)
    return degrees if isinstance(degrees, ExcelError) else math.radians(degrees)


def to_degrees(radians: Any) -> Any:
    """DEGREES."""
    radians = num(radians)
    return radians if isinstance(radians, ExcelError) else finite(math.degrees(radians))


def factorial_of(value: Any) -> Any:
    """FACT: 1 * 2 * ... * n."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    return float(math.factorial(math.trunc(value))) if 0 <= value < 171 else NUM


def double_factorial(value: Any) -> Any:
    """FACTDOUBLE: n * (n - 2) * (n - 4) * ..."""
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    return finite(math.prod(range(math.trunc(value), 0, -2), start=1.0)) if -1 <= value < 301 else NUM


def combinations_of(items: Any, chosen: Any) -> Any:
    """COMBIN: ways to choose some items when their order does not matter."""
    numbers = all_numbers(items, chosen)
    if isinstance(numbers, ExcelError):
        return numbers
    items, chosen = (math.trunc(n) for n in numbers)
    if min(numbers) < 0 or items < chosen:
        return NUM
    result = 1.0
    for i in range(1, min(chosen, items - chosen) + 1):
        result = result * (items - i + 1) / i
        if math.isinf(result):
            return NUM
    return float(round(result)) if result < 2**53 else result


def combinations_with_repeats(items: Any, chosen: Any) -> Any:
    """COMBINA: like COMBIN, but an item may be chosen more than once."""
    numbers = all_numbers(items, chosen)
    if isinstance(numbers, ExcelError):
        return numbers
    items, chosen = (math.trunc(n) for n in numbers)
    if min(numbers) < 0 or (items == 0 and chosen > 0):
        return NUM
    return combinations_of(items + chosen - 1, chosen) if items else 1


def arrangements_of(items: Any, chosen: Any) -> Any:
    """PERMUT: ways to choose some items when their order matters."""
    numbers = all_numbers(items, chosen)
    if isinstance(numbers, ExcelError):
        return numbers
    items, chosen = (math.trunc(n) for n in numbers)
    if min(numbers) < 0 or items < chosen:
        return NUM
    result = 1.0
    for i in range(chosen):
        result *= items - i
        if math.isinf(result):
            return NUM
    return result


def whole_numbers_in(values: Any) -> Any:
    """The numbers GCD, LCM and MULTINOMIAL use, cut to whole numbers; #NUM! if one is negative."""
    numbers = numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    return [math.trunc(n) for n in numbers] if all(0 <= n < 2**53 for n in numbers) else NUM


def greatest_common_divisor(*values: Any) -> Any:
    """GCD."""
    numbers = whole_numbers_in(values)
    return numbers if isinstance(numbers, ExcelError) else math.gcd(*numbers)


def least_common_multiple(*values: Any) -> Any:
    """LCM."""
    numbers = whole_numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    result = math.lcm(*numbers)
    return result if result < 2**53 else NUM


def multinomial(*values: Any) -> Any:
    """MULTINOMIAL: the factorial of the sum divided by the product of the factorials."""
    numbers = whole_numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    result, items = 1.0, 0
    for number in numbers:
        items += number
        ways = combinations_of(items, number)
        if isinstance(ways, ExcelError):
            return ways
        result *= ways
    return finite(result)


def power_series(x: Any, start: Any, step: Any, coefficients: Any) -> Any:
    """SERIESSUM: c1 * x^start + c2 * x^(start + step) + ..."""
    numbers = all_numbers(x, start, step)
    if isinstance(numbers, ExcelError):
        return numbers
    factors = all_numbers(*coefficients)
    if isinstance(factors, ExcelError):
        return factors
    x, start, step = numbers
    result = 0.0
    for i, factor in enumerate(factors):
        exponent = start + i * step
        term = 1 if exponent == 0 else power(x, exponent)
        if isinstance(term, ExcelError):
            return term
        result += factor * term
    return finite(result)


def number_pairs(xs: Any, ys: Any) -> Any:
    """Matching numbers of two ranges as [(x, y), ...], leaving out pairs that are not both numbers."""
    for item in [*xs, *ys]:
        if isinstance(item, ExcelError):
            return item
    if len(xs) != len(ys):
        return NA
    return [
        (x, y)
        for x, y in zip(xs, ys)
        if isinstance(x, (int, float)) and isinstance(y, (int, float))
        and not isinstance(x, bool) and not isinstance(y, bool)
    ]  # fmt: skip


def sum_squares_minus_squares(xs: Any, ys: Any) -> Any:
    """SUMX2MY2: the sum of x² - y²."""
    pairs = number_pairs(xs, ys)
    return pairs if isinstance(pairs, ExcelError) else finite(sum(x * x - y * y for x, y in pairs))


def sum_squares_plus_squares(xs: Any, ys: Any) -> Any:
    """SUMX2PY2: the sum of x² + y²."""
    pairs = number_pairs(xs, ys)
    return pairs if isinstance(pairs, ExcelError) else finite(sum(x * x + y * y for x, y in pairs))


def sum_squared_differences(xs: Any, ys: Any) -> Any:
    """SUMXMY2: the sum of (x - y)²."""
    pairs = number_pairs(xs, ys)
    return pairs if isinstance(pairs, ExcelError) else finite(sum((x - y) * (x - y) for x, y in pairs))


def matrix_problem(table: Any) -> Any:
    """The error a matrix function gives for this table, or None when every cell is a number."""
    for item in flatten(table):
        if isinstance(item, ExcelError):
            return item
    for item in flatten(table):
        if isinstance(item, bool) or not isinstance(item, (int, float)):
            return VALUE
    return None


def matrix_product(left: Any, right: Any) -> Any:
    """MMULT: the matrix product of two tables."""
    problem = matrix_problem([left, right])
    if problem is not None:
        return problem
    if len(left[0]) != len(right):
        return VALUE
    columns = list(zip(*right))
    return [[finite(sum(a * b for a, b in zip(row, column))) for column in columns] for row in left]


def matrix_inverse(table: Any) -> Any:
    """MINVERSE: #NUM! when the table has no inverse."""
    problem = matrix_problem(table)
    if problem is not None:
        return problem
    size = len(table)
    if size != len(table[0]):
        return VALUE
    # Gauss-Jordan: turn the left half into the identity and the right half becomes the inverse.
    work = [[float(v) for v in row] + [float(i == j) for j in range(size)] for i, row in enumerate(table)]
    for i in range(size):
        best = max(range(i, size), key=lambda r: abs(work[r][i]))
        work[i], work[best] = work[best], work[i]
        pivot = work[i][i]
        if pivot == 0:
            return NUM
        work[i] = [v / pivot for v in work[i]]
        for r in range(size):
            if r != i and work[r][i] != 0:
                factor = work[r][i]
                work[r] = [v - factor * p for v, p in zip(work[r], work[i])]
    return [[finite(v) for v in row[size:]] for row in work]


def matrix_determinant(table: Any) -> Any:
    """MDETERM."""
    problem = matrix_problem(table)
    if problem is not None:
        return problem
    size = len(table)
    if size != len(table[0]):
        return VALUE
    work = [[float(v) for v in row] for row in table]
    result = 1.0
    for i in range(size):
        best = max(range(i, size), key=lambda r: abs(work[r][i]))
        if work[best][i] == 0:
            return 0
        if best != i:
            work[i], work[best] = work[best], work[i]
            result = -result
        result *= work[i][i]
        for r in range(i + 1, size):
            factor = work[r][i] / work[i][i]
            work[r] = [v - factor * p for v, p in zip(work[r], work[i])]
    return finite(result)


def identity_matrix(size: Any) -> Any:
    """MUNIT: a square table with 1 on the diagonal and 0 elsewhere."""
    size = finite_number(size)
    if isinstance(size, ExcelError):
        return size
    if not 1 <= size <= 1024:
        return VALUE
    return [[int(r == c) for c in range(int(size))] for r in range(int(size))]


def table_size(rows: Any, columns: Any) -> Any:
    """The size asked for in SEQUENCE and RANDARRAY as [rows, columns], 1 when left out."""
    numbers = all_numbers(1 if rows is None else rows, 1 if columns is None else columns)
    if isinstance(numbers, ExcelError):
        return numbers
    if min(numbers) < 0:
        return VALUE
    size = [math.trunc(n) for n in numbers]
    if 0 in size:
        return CALC
    return size if size[0] * size[1] <= 2**21 else NUM


def number_sequence(rows: Any = 1, columns: Any = 1, start: Any = 1, step: Any = 1) -> Any:
    """SEQUENCE: a table of evenly spaced numbers, filled row by row."""
    size = table_size(rows, columns)
    if isinstance(size, ExcelError):
        return size
    numbers = all_numbers(1 if start is None else start, 1 if step is None else step)
    if isinstance(numbers, ExcelError):
        return numbers
    return [[numbers[0] + (r * size[1] + c) * numbers[1] for c in range(size[1])] for r in range(size[0])]


def random_number() -> Any:
    """RAND: a new random number from 0 up to 1 on every calculation."""
    return random.random()


def random_between(low: Any, high: Any) -> Any:
    """RANDBETWEEN: a new random whole number on every calculation, both ends included."""
    numbers = all_numbers(low, high)
    if isinstance(numbers, ExcelError):
        return numbers
    low, high = math.ceil(numbers[0]), math.floor(numbers[1])
    return NUM if low > high else random.randint(low, high)


def random_array(rows: Any = 1, columns: Any = 1, low: Any = 0, high: Any = 1, whole: Any = False) -> Any:
    """RANDARRAY: a table of new random numbers on every calculation."""
    size = table_size(rows, columns)
    if isinstance(size, ExcelError):
        return size
    numbers = all_numbers(low, 1 if high is None else high)
    if isinstance(numbers, ExcelError):
        return numbers
    whole = truth(whole)
    if isinstance(whole, ExcelError):
        return whole
    low, high = numbers
    if low > high or (whole and (low != int(low) or high != int(high))):
        return VALUE
    if whole:
        return [[random.randint(int(low), int(high)) for _ in range(size[1])] for _ in range(size[0])]
    return [[random.uniform(low, high) for _ in range(size[1])] for _ in range(size[0])]


EXCEL = {
    "SUM": spec("sum_numbers", "values", repeat=1),
    "SUMSQ": spec("sum_squares", "values", repeat=1),
    "PRODUCT": spec("multiply_numbers", "values", repeat=1),
    "SUMPRODUCT": spec("sum_of_products", "table", repeat=1),
    "ROUND": spec("round_half_up", "value value", safe=True),
    "ROUNDUP": spec("round_away_from_zero", "value value", least=1),
    "ROUNDDOWN": spec("round_toward_zero", "value value", least=1, safe=True),
    "TRUNC": spec("round_toward_zero", "value value", least=1, safe=True),
    "INT": spec("whole_number_below", "value", safe=True),
    "MOD": spec("modulo", "value value"),
    "QUOTIENT": spec("whole_quotient", "value value"),
    "CEILING": spec("round_up_to_multiple", "value value"),
    "FLOOR": spec("round_down_to_multiple", "value value"),
    "CEILING.MATH": spec("ceiling_multiple", "value value value", least=1),
    "CEILING.PRECISE": spec("ceiling_multiple", "value value", least=1),
    "ISO.CEILING": spec("ceiling_multiple", "value value", least=1),
    "FLOOR.MATH": spec("floor_multiple", "value value value", least=1),
    "FLOOR.PRECISE": spec("floor_multiple", "value value", least=1),
    "MROUND": spec("round_to_multiple", "value value"),
    "EVEN": spec("next_even", "value", safe=True),
    "ODD": spec("next_odd", "value", safe=True),
    "ABS": spec("absolute", "value", safe=True),
    "SIGN": spec("sign_of", "value", safe=True),
    "POWER": spec("power", "value value"),
    "SQRT": spec("square_root", "value"),
    "SQRTPI": spec("square_root_of_pi_times", "value"),
    "EXP": spec("exponential", "value"),
    "LN": spec("natural_log", "value"),
    "LOG10": spec("log_base_10", "value"),
    "LOG": spec("logarithm", "value value", least=1),
    "SIN": spec("sine", "value"),
    "COS": spec("cosine", "value"),
    "TAN": spec("tangent", "value"),
    "ASIN": spec("arcsine", "value"),
    "ACOS": spec("arccosine", "value"),
    "ATAN": spec("arctangent", "value", safe=True),
    "ATAN2": spec("angle_to_point", "value value"),
    "SINH": spec("hyperbolic_sine", "value"),
    "COSH": spec("hyperbolic_cosine", "value"),
    "TANH": spec("hyperbolic_tangent", "value", safe=True),
    "ASINH": spec("inverse_hyperbolic_sine", "value", safe=True),
    "ACOSH": spec("inverse_hyperbolic_cosine", "value"),
    "ATANH": spec("inverse_hyperbolic_tangent", "value"),
    "RADIANS": spec("to_radians", "value", safe=True),
    "DEGREES": spec("to_degrees", "value"),
    "FACT": spec("factorial_of", "value"),
    "FACTDOUBLE": spec("double_factorial", "value"),
    "COMBIN": spec("combinations_of", "value value"),
    "COMBINA": spec("combinations_with_repeats", "value value"),
    "PERMUT": spec("arrangements_of", "value value"),
    "GCD": spec("greatest_common_divisor", "values", repeat=1),
    "LCM": spec("least_common_multiple", "values", repeat=1),
    "MULTINOMIAL": spec("multinomial", "values", repeat=1),
    "SERIESSUM": spec("power_series", "value value value line"),
    "SUMX2MY2": spec("sum_squares_minus_squares", "line line"),
    "SUMX2PY2": spec("sum_squares_plus_squares", "line line"),
    "SUMXMY2": spec("sum_squared_differences", "line line"),
    "MMULT": spec("matrix_product", "table table", returns="NA"),
    "MINVERSE": spec("matrix_inverse", "table", returns="NA"),
    "MDETERM": spec("matrix_determinant", "table"),
    "MUNIT": spec("identity_matrix", "value", returns="NA"),
    "SEQUENCE": spec("number_sequence", "value value value value", least=1, returns="NA"),
    "RAND": spec("random_number", volatile=True, safe=True),
    "RANDBETWEEN": spec("random_between", "value value", volatile=True),
    "RANDARRAY": spec("random_array", "value value value value value", least=0, returns="NA", volatile=True),
}
