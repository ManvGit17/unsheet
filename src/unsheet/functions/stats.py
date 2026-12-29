"""Averages, spread, ranking, probability distributions and regression."""

from __future__ import annotations

import math
from statistics import NormalDist
from typing import Any

from .core import (
    DIV0,
    NA,
    NUM,
    REF,
    VALUE,
    ExcelError,
    first,
    flatten,
    num,
    numbers_in,
    truth,
    unavailable_in,
)  # fmt: skip
from .math import all_numbers, exponential, finite, finite_number, multiply_numbers, number_pairs, sum_numbers
from .spec import spec

# -- counting and averages ---------------------------------------------------------------------------


def count_numbers(*values: Any) -> Any:
    """COUNT: how many cells hold a number. Errors are skipped."""
    missing = unavailable_in(values)
    if missing is not None:
        return missing
    found = 0
    for value in values:
        if isinstance(value, (list, tuple)):
            found += sum(isinstance(v, (int, float)) and not isinstance(v, bool) for v in flatten(value))
        elif value is not None:
            found += not isinstance(num(value), ExcelError)
    return found


def count_filled(*values: Any) -> Any:
    """COUNTA: how many cells are not empty. Errors and empty texts count."""
    missing = unavailable_in(values)
    return sum(v is not None for v in flatten(values)) if missing is None else missing


def count_blank(cells: Any) -> Any:
    """COUNTBLANK: how many cells are empty or hold an empty text."""
    missing = unavailable_in(cells)
    return sum(v is None or (isinstance(v, str) and v == "") for v in cells) if missing is None else missing


def average_numbers(*values: Any) -> Any:
    """AVERAGE: the mean, skipping text, TRUE/FALSE and empty cells inside ranges."""
    numbers = numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    return finite(sum(numbers) / len(numbers)) if numbers else DIV0


def max_number(*values: Any) -> Any:
    """MAX: 0 when there are no numbers."""
    numbers = numbers_in(values)
    return numbers if isinstance(numbers, ExcelError) else max(numbers, default=0)


def min_number(*values: Any) -> Any:
    """MIN: 0 when there are no numbers."""
    numbers = numbers_in(values)
    return numbers if isinstance(numbers, ExcelError) else min(numbers, default=0)


def numbers_and_text_in(values: Any) -> Any:
    """What AVERAGEA and the other functions ending in A use: text in cells is 0 and TRUE is 1."""
    found = []
    for value in values:
        if isinstance(value, (list, tuple)):
            for item in flatten(value):
                if isinstance(item, ExcelError):
                    return item
                if item is not None:
                    found.append(0 if isinstance(item, str) else item + 0)
        elif value is not None:
            number = num(value)
            if isinstance(number, ExcelError):
                return number
            found.append(number)
    return found


def average_with_text(*values: Any) -> Any:
    """AVERAGEA: the mean, counting text as 0 and TRUE as 1."""
    numbers = numbers_and_text_in(values)
    return numbers if isinstance(numbers, ExcelError) else average_numbers(numbers)


def max_with_text(*values: Any) -> Any:
    """MAXA: the largest value, counting text as 0 and TRUE as 1."""
    numbers = numbers_and_text_in(values)
    return numbers if isinstance(numbers, ExcelError) else max(numbers, default=0)


def min_with_text(*values: Any) -> Any:
    """MINA: the smallest value, counting text as 0 and TRUE as 1."""
    numbers = numbers_and_text_in(values)
    return numbers if isinstance(numbers, ExcelError) else min(numbers, default=0)


def median_of(*values: Any) -> Any:
    """MEDIAN: the middle number, or the mean of the middle two."""
    numbers = numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    if not numbers:
        return NUM
    numbers.sort()
    middle = len(numbers) // 2
    return numbers[middle] if len(numbers) % 2 else finite((numbers[middle - 1] + numbers[middle]) / 2)


def repeated_most(lines: Any) -> Any:
    """The numbers that appear most often, in the order they first appear; #N/A if none repeats."""
    numbers = numbers_in(lines)
    if isinstance(numbers, ExcelError):
        return numbers
    times: dict[float, int] = {}
    for number in numbers:
        times[number] = times.get(number, 0) + 1
    most = max(times.values(), default=0)
    return [number for number, seen in times.items() if seen == most] if most > 1 else NA


def most_common(*lines: Any) -> Any:
    """MODE: the number that appears most often, the earliest one if several do."""
    found = repeated_most(lines)
    return found if isinstance(found, ExcelError) else found[0]


def all_most_common(*lines: Any) -> Any:
    """MODE.MULT: every number that appears most often, as a column."""
    found = repeated_most(lines)
    return found if isinstance(found, ExcelError) else [[number] for number in found]


def geometric_mean(*values: Any) -> Any:
    """GEOMEAN: #NUM! unless every number is positive."""
    numbers = numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    if not numbers or min(numbers) <= 0:
        return NUM
    return math.exp(sum(math.log(n) for n in numbers) / len(numbers))


def harmonic_mean(*values: Any) -> Any:
    """HARMEAN: #NUM! unless every number is positive."""
    numbers = numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    if not numbers or min(numbers) <= 0:
        return NUM
    return finite(len(numbers) / sum(1 / n for n in numbers))


def trimmed_mean(cells: Any, share: Any) -> Any:
    """TRIMMEAN: the mean without the given share of extreme values, half from each end."""
    numbers = numbers_in([cells])
    if isinstance(numbers, ExcelError):
        return numbers
    share = finite_number(share)
    if isinstance(share, ExcelError):
        return share
    if not numbers or not 0 <= share < 1:
        return NUM
    cut = math.floor(len(numbers) * share / 2 + 1e-12)
    return average_numbers(sorted(numbers)[cut : len(numbers) - cut])


# -- spread ------------------------------------------------------------------------------------------


def deviations_from_mean(numbers: Any) -> Any:
    """Each number minus the mean of them all."""
    low, high = min(numbers), max(numbers)
    middle = low if low == high else sum(numbers) / len(numbers)
    gaps = [n - middle for n in numbers]
    slip = sum(gaps) / len(gaps)  # what rounding left behind
    return [gap - slip for gap in gaps]


def sum_of_squared_deviations(*values: Any) -> Any:
    """DEVSQ: the sum of squared distances from the mean."""
    numbers = numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    return finite(sum(d * d for d in deviations_from_mean(numbers))) if numbers else NUM


def average_deviation(*values: Any) -> Any:
    """AVEDEV: the mean distance from the mean."""
    numbers = numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    return finite(sum(abs(d) for d in deviations_from_mean(numbers)) / len(numbers)) if numbers else NUM


def variance_of_sample(*values: Any) -> Any:
    """VAR: the variance estimated from a sample (divides by n - 1)."""
    numbers = numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    if len(numbers) < 2:
        return DIV0
    return finite(sum(d * d for d in deviations_from_mean(numbers)) / (len(numbers) - 1))


def variance_of_all(*values: Any) -> Any:
    """VARP: the variance of a whole population (divides by n)."""
    numbers = numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    return finite(sum(d * d for d in deviations_from_mean(numbers)) / len(numbers)) if numbers else DIV0


def deviation_of_sample(*values: Any) -> Any:
    """STDEV: the standard deviation estimated from a sample (divides by n - 1)."""
    variance = variance_of_sample(*values)
    return variance if isinstance(variance, ExcelError) else math.sqrt(variance)


def deviation_of_all(*values: Any) -> Any:
    """STDEVP: the standard deviation of a whole population (divides by n)."""
    variance = variance_of_all(*values)
    return variance if isinstance(variance, ExcelError) else math.sqrt(variance)


def variance_of_sample_with_text(*values: Any) -> Any:
    """VARA: like VAR, counting text as 0 and TRUE as 1."""
    numbers = numbers_and_text_in(values)
    return numbers if isinstance(numbers, ExcelError) else variance_of_sample(numbers)


def variance_of_all_with_text(*values: Any) -> Any:
    """VARPA: like VARP, counting text as 0 and TRUE as 1."""
    numbers = numbers_and_text_in(values)
    return numbers if isinstance(numbers, ExcelError) else variance_of_all(numbers)


def deviation_of_sample_with_text(*values: Any) -> Any:
    """STDEVA: like STDEV, counting text as 0 and TRUE as 1."""
    numbers = numbers_and_text_in(values)
    return numbers if isinstance(numbers, ExcelError) else deviation_of_sample(numbers)


def deviation_of_all_with_text(*values: Any) -> Any:
    """STDEVPA: like STDEVP, counting text as 0 and TRUE as 1."""
    numbers = numbers_and_text_in(values)
    return numbers if isinstance(numbers, ExcelError) else deviation_of_all(numbers)


def skewness_of(*values: Any) -> Any:
    """SKEW: how lopsided the numbers are around their mean."""
    numbers = numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    n = len(numbers)
    if n < 3:
        return DIV0
    gaps = deviations_from_mean(numbers)
    spread = math.sqrt(sum(d * d for d in gaps) / (n - 1))
    return DIV0 if spread == 0 else finite(n / (n - 1) / (n - 2) * sum((d / spread) ** 3 for d in gaps))


def skewness_of_all(*values: Any) -> Any:
    """SKEW.P: the skewness of a whole population."""
    numbers = numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    n = len(numbers)
    if n < 3:
        return DIV0
    gaps = deviations_from_mean(numbers)
    spread = math.sqrt(sum(d * d for d in gaps) / n)
    return DIV0 if spread == 0 else finite(sum((d / spread) ** 3 for d in gaps) / n)


def excess_kurtosis(*values: Any) -> Any:
    """KURT: how heavy the tails are, compared with a normal distribution."""
    numbers = numbers_in(values)
    if isinstance(numbers, ExcelError):
        return numbers
    n = len(numbers)
    if n < 4:
        return DIV0
    gaps = deviations_from_mean(numbers)
    spread = math.sqrt(sum(d * d for d in gaps) / (n - 1))
    if spread == 0:
        return DIV0
    fourth = sum((d / spread) ** 4 for d in gaps)
    return finite(n * (n + 1) / (n - 1) / (n - 2) / (n - 3) * fourth - 3 * (n - 1) ** 2 / (n - 2) / (n - 3))


# -- order and rank ----------------------------------------------------------------------------------


def numbers_in_line(cells: Any) -> Any:
    """The numbers in one list of cells, or the first error."""
    error = next((v for v in cells if isinstance(v, ExcelError)), None)
    if error is not None:
        return error
    return [v for v in cells if isinstance(v, (int, float)) and not isinstance(v, bool)]


def nth_largest(cells: Any, position: Any) -> Any:
    """LARGE: the number at a position counted from the largest."""
    numbers = numbers_in_line(cells)
    if isinstance(numbers, ExcelError):
        return numbers
    position = finite_number(position)
    if isinstance(position, ExcelError):
        return position
    position = math.ceil(position)
    return sorted(numbers, reverse=True)[position - 1] if 1 <= position <= len(numbers) else NUM


def nth_smallest(cells: Any, position: Any) -> Any:
    """SMALL: the number at a position counted from the smallest."""
    numbers = numbers_in_line(cells)
    if isinstance(numbers, ExcelError):
        return numbers
    position = finite_number(position)
    if isinstance(position, ExcelError):
        return position
    position = math.floor(position)
    return sorted(numbers)[position - 1] if 1 <= position <= len(numbers) else NUM


def between_neighbours(ordered: Any, position: Any) -> Any:
    """The value at a fractional position (from 0) of a sorted list."""
    below = min(max(math.floor(position), 0), len(ordered) - 1)
    above = min(below + 1, len(ordered) - 1)
    return finite(ordered[below] + (position - below) * (ordered[above] - ordered[below]))


def percentile_of(cells: Any, share: Any) -> Any:
    """PERCENTILE: the value below which a share (0 to 1) of the numbers lies."""
    numbers = numbers_in_line(cells)
    if isinstance(numbers, ExcelError):
        return numbers
    share = finite_number(share)
    if isinstance(share, ExcelError):
        return share
    if not numbers or not 0 <= share <= 1:
        return NUM
    return between_neighbours(sorted(numbers), share * (len(numbers) - 1))


def percentile_inside(cells: Any, share: Any) -> Any:
    """PERCENTILE.EXC: like PERCENTILE, but the share may not reach the ends."""
    numbers = numbers_in_line(cells)
    if isinstance(numbers, ExcelError):
        return numbers
    share = finite_number(share)
    if isinstance(share, ExcelError):
        return share
    position = share * (len(numbers) + 1)
    if not numbers or not 0 < share < 1 or not 1 - 1e-12 <= position <= len(numbers) + 1e-12:
        return NUM
    return between_neighbours(sorted(numbers), position - 1)


def quartile_of(cells: Any, quarter: Any) -> Any:
    """QUARTILE: 0 is the minimum, 2 the median, 4 the maximum."""
    quarter = finite_number(quarter)
    if isinstance(quarter, ExcelError):
        return quarter
    return percentile_of(cells, math.trunc(quarter) / 4)


def quartile_inside(cells: Any, quarter: Any) -> Any:
    """QUARTILE.EXC: quarters 1 to 3, leaving out the ends."""
    quarter = finite_number(quarter)
    if isinstance(quarter, ExcelError):
        return quarter
    return percentile_inside(cells, math.trunc(quarter) / 4)


def rank_in(value: Any, cells: Any, ascending: Any = 0) -> Any:
    """RANK: the position of a number in a list, largest first unless `ascending` is not 0."""
    value, ascending = finite_number(value), truth(ascending)
    if isinstance(value, ExcelError):
        return value
    numbers = numbers_in_line(cells)
    if isinstance(numbers, ExcelError):
        return numbers
    if isinstance(ascending, ExcelError):
        return ascending
    if value not in numbers:
        return NA
    return 1 + (sum(n < value for n in numbers) if ascending else sum(n > value for n in numbers))


def average_rank_in(value: Any, cells: Any, ascending: Any = 0) -> Any:
    """RANK.AVG: like RANK, but equal numbers share the average of their positions."""
    best = rank_in(value, cells, ascending)
    return best if isinstance(best, ExcelError) else best + (cells.count(num(value)) - 1) / 2


def cut_digits(share: Any, digits: Any) -> Any:
    """Cut a share to some digits after the point, without rounding up."""
    digits = finite_number(digits)
    if isinstance(digits, ExcelError):
        return digits
    if digits < 1:
        return NUM
    scale = 10.0 ** min(math.trunc(digits), 15)
    return math.floor(float(f"{share * scale:.12e}")) / scale


def position_among(numbers: Any, value: Any) -> Any:
    """Where a value falls in a list of numbers: 0 at the smallest, n - 1 at the largest."""
    below = sum(n < value for n in numbers)
    if value in numbers:
        return below
    low, high = max(n for n in numbers if n < value), min(n for n in numbers if n > value)
    return below - 1 + (value - low) / (high - low)


def percent_rank(cells: Any, value: Any, digits: Any = 3) -> Any:
    """PERCENTRANK: the share of the numbers below a value, from 0 to 1."""
    numbers = numbers_in_line(cells)
    if isinstance(numbers, ExcelError):
        return numbers
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    if not numbers:
        return NUM
    if not min(numbers) <= value <= max(numbers):
        return NA
    share = position_among(numbers, value) / (len(numbers) - 1) if len(numbers) > 1 else 1
    return cut_digits(share, digits)


def percent_rank_inside(cells: Any, value: Any, digits: Any = 3) -> Any:
    """PERCENTRANK.EXC: like PERCENTRANK, but never exactly 0 or 1."""
    numbers = numbers_in_line(cells)
    if isinstance(numbers, ExcelError):
        return numbers
    value = finite_number(value)
    if isinstance(value, ExcelError):
        return value
    if not numbers:
        return NUM
    if not min(numbers) <= value <= max(numbers):
        return NA
    return cut_digits((position_among(numbers, value) + 1) / (len(numbers) + 1), digits)


def frequency_table(cells: Any, limits: Any) -> Any:
    """FREQUENCY: how many numbers fall at or below each limit and above the one before."""
    numbers = numbers_in_line(cells)
    if isinstance(numbers, ExcelError):
        return numbers
    bounds = numbers_in_line(limits)
    if isinstance(bounds, ExcelError):
        return bounds
    counts = [0] * (len(bounds) + 1)
    order = sorted(range(len(bounds)), key=lambda i: bounds[i])
    for number in numbers:
        # The first limit, in rising order, that the number does not pass. The last box is "above all".
        low, high = 0, len(order)
        while low < high:
            middle = (low + high) // 2
            if number <= bounds[order[middle]]:
                high = middle
            else:
                low = middle + 1
        counts[order[low] if low < len(order) else -1] += 1
    return [[n] for n in counts]


# -- two ranges --------------------------------------------------------------------------------------


def paired_deviations(xs: Any, ys: Any) -> Any:
    """For matching cells: the count, both means, and the sums of dx·dx, dy·dy and dx·dy."""
    pairs = number_pairs(xs, ys)
    if isinstance(pairs, ExcelError):
        return pairs
    if not pairs:
        return DIV0
    left, right = [x for x, _ in pairs], [y for _, y in pairs]
    dx, dy = deviations_from_mean(left), deviations_from_mean(right)
    n = len(pairs)
    return (
        n, sum(left) / n, sum(right) / n,
        sum(a * a for a in dx), sum(b * b for b in dy), sum(a * b for a, b in zip(dx, dy)),
    )  # fmt: skip


def correlation(xs: Any, ys: Any) -> Any:
    """CORREL: from -1 to 1, how closely two ranges move together."""
    found = paired_deviations(xs, ys)
    if isinstance(found, ExcelError):
        return found
    _, _, _, xx, yy, xy = found
    return DIV0 if xx == 0 or yy == 0 else finite(xy / math.sqrt(xx) / math.sqrt(yy))


def r_squared(ys: Any, xs: Any) -> Any:
    """RSQ: the square of the correlation."""
    found = correlation(xs, ys)
    return found if isinstance(found, ExcelError) else found * found


def covariance_of_all(xs: Any, ys: Any) -> Any:
    """COVAR: the mean product of the deviations (divides by n)."""
    found = paired_deviations(xs, ys)
    return found if isinstance(found, ExcelError) else finite(found[5] / found[0])


def covariance_of_sample(xs: Any, ys: Any) -> Any:
    """COVARIANCE.S: the covariance estimated from a sample (divides by n - 1)."""
    found = paired_deviations(xs, ys)
    if isinstance(found, ExcelError):
        return found
    return finite(found[5] / (found[0] - 1)) if found[0] > 1 else DIV0


def slope_of_line(ys: Any, xs: Any) -> Any:
    """SLOPE of the straight line that fits best."""
    found = paired_deviations(xs, ys)
    if isinstance(found, ExcelError):
        return found
    _, _, _, xx, _, xy = found
    return DIV0 if xx == 0 else finite(xy / xx)


def predict_from_line(x: Any, ys: Any, xs: Any) -> Any:
    """FORECAST: the value at x on the straight line that fits best."""
    x = finite_number(x)
    if isinstance(x, ExcelError):
        return x
    found = paired_deviations(xs, ys)
    if isinstance(found, ExcelError):
        return found
    _, x_mean, y_mean, xx, _, xy = found
    return DIV0 if xx == 0 else finite(y_mean + xy / xx * (x - x_mean))


def intercept_of_line(ys: Any, xs: Any) -> Any:
    """INTERCEPT: where the straight line that fits best crosses x = 0."""
    return predict_from_line(0, ys, xs)


def error_of_line(ys: Any, xs: Any) -> Any:
    """STEYX: the standard error of the values predicted by the best straight line."""
    found = paired_deviations(xs, ys)
    if isinstance(found, ExcelError):
        return found
    n, _, _, xx, yy, xy = found
    if n < 3 or xx == 0:
        return DIV0
    return finite(math.sqrt(max(yy - xy * xy / xx, 0) / (n - 2)))


# -- regression --------------------------------------------------------------------------------------


def regression_data(ys: Any, xs: Any) -> Any:
    """The y values, and one list of values per x variable. Without xs, x is 1, 2, 3..."""
    y = list(flatten(ys))
    if xs in (None, [[None]]):
        columns = [list(range(1, len(y) + 1))]
    elif len(xs) == len(ys) and len(xs[0]) == len(ys[0]):
        columns = [list(flatten(xs))]
    elif len(ys[0]) == 1 and len(xs) == len(ys):
        columns = [list(column) for column in zip(*xs)]
    elif len(ys) == 1 and len(xs[0]) == len(ys[0]):
        columns = [list(row) for row in xs]
    else:
        columns = []
    for item in flatten([y, columns if columns else xs]):
        if isinstance(item, ExcelError):
            return item
        if isinstance(item, bool) or not isinstance(item, (int, float)):
            return VALUE
    return (y, columns) if columns else REF


def least_squares(y: Any, columns: Any, constant: Any) -> Any:
    """Fit y = b + m1·x1 + m2·x2 + ...

    Gives the slopes, b, their standard errors divided by the error of y (b last), the sums of
    squares explained and left over, and the number of columns used. Each x column is first made
    independent of the ones before it; a column that adds nothing new gets slope 0, as in Excel.
    """
    n, size = len(y), len(columns)
    means = [sum(column) / n if constant else 0.0 for column in columns]
    y_mean = sum(y) / n if constant else 0.0
    left = [v - y_mean for v in y]
    slopes, spreads = [0.0] * size, [0.0] * size
    b_spread = 1 / n if constant else 0.0
    explained = 0.0
    basis: list[tuple[list[float], list[float], float]] = []
    for j, column in enumerate(columns):
        part = [v - means[j] for v in column]
        mix = [float(i == j) for i in range(size)]  # how `part` is made from the x columns
        whole = sum(p * p for p in part)
        for direction, recipe, length in basis * 2:  # twice, to remove rounding errors
            share = sum(p * d for p, d in zip(part, direction)) / length
            part = [p - share * d for p, d in zip(part, direction)]
            mix = [m - share * r for m, r in zip(mix, recipe)]
        length = sum(p * p for p in part)
        if length <= whole * 1e-20:
            continue
        basis.append((part, mix, length))
        weight = sum(v * p for v, p in zip(left, part)) / length
        left = [v - weight * p for v, p in zip(left, part)]
        explained += weight * weight * length
        slopes = [s + weight * m for s, m in zip(slopes, mix)]
        spreads = [s + m * m / length for s, m in zip(spreads, mix)]
        b_spread += sum(m * x for m, x in zip(mix, means)) ** 2 / length if constant else 0
    b = y_mean - sum(s * x for s, x in zip(slopes, means)) if constant else 0.0
    errors = [math.sqrt(s) for s in [*spreads, b_spread]]
    return slopes, b, errors, explained, sum(v * v for v in left), len(basis)


def linear_fit(ys: Any, xs: Any = None, constant: Any = True, statistics: Any = False) -> Any:
    """LINEST: the slopes (last x first) and the constant of the line that fits best, with statistics."""
    constant, statistics = True if constant is None else truth(constant), truth(statistics)
    data = regression_data(ys, xs)
    for item in (data, constant, statistics):
        if isinstance(item, ExcelError):
            return item
    slopes, b, errors, explained, left_over, used = least_squares(data[0], data[1], constant)
    if not math.isfinite(sum(slopes) + b + explained + left_over):
        return NUM
    result: list[list[Any]] = [[*reversed(slopes), b]]
    if not statistics:
        return result
    freedom = len(data[0]) - used - bool(constant)
    y_error = math.sqrt(left_over / freedom) if freedom > 0 else 0.0
    total = explained + left_over
    f_value = explained / used / (left_over / freedom) if used and freedom > 0 and left_over > 0 else NUM
    blanks = [NA] * (len(slopes) - 1)
    result.append([e * y_error for e in reversed(errors[:-1])] + [errors[-1] * y_error if constant else NA])
    result.append([explained / total if total else 1.0, y_error, *blanks])
    result.append([f_value, max(freedom, 0), *blanks])
    result.append([explained, left_over, *blanks])
    return result


def logs_of(table: Any) -> Any:
    """The natural logarithm of every cell, for fitting a growth curve."""
    logs: list[list[float]] = []
    for row in table:
        logs.append([])
        for item in row:
            if isinstance(item, ExcelError):
                return item
            if isinstance(item, bool) or not isinstance(item, (int, float)):
                return VALUE
            if item <= 0:
                return NUM
            logs[-1].append(math.log(item))
    return logs


def growth_fit(ys: Any, xs: Any = None, constant: Any = True, statistics: Any = False) -> Any:
    """LOGEST: like LINEST for the curve y = b · m1^x1 · m2^x2 · ..."""
    logs = logs_of(ys)
    if isinstance(logs, ExcelError):
        return logs
    found = linear_fit(logs, xs, constant, statistics)
    if isinstance(found, ExcelError):
        return found
    return [[exponential(v) for v in found[0]], *found[1:]]


def line_values(ys: Any, xs: Any = None, new_xs: Any = None, constant: Any = True) -> Any:
    """TREND: values on the line that fits best, at new_xs or else at xs."""
    constant = True if constant is None else truth(constant)
    data = regression_data(ys, xs)
    for item in (data, constant):
        if isinstance(item, ExcelError):
            return item
    if new_xs in (None, [[None]]):
        new_xs = xs
        if xs in (None, [[None]]):
            upright = len(ys[0]) == 1
            new_xs = [[i + 1] for i in range(len(ys))] if upright else [list(range(1, len(data[0]) + 1))]
    for item in flatten(new_xs):
        if isinstance(item, ExcelError):
            return item
        if isinstance(item, bool) or not isinstance(item, (int, float)):
            return VALUE
    slopes, b, *_ = least_squares(data[0], data[1], constant)
    if len(slopes) == 1:
        return [[finite(b + slopes[0] * x) for x in row] for row in new_xs]
    upright = len(ys[0]) == 1
    points = new_xs if upright else list(zip(*new_xs))
    if len(points[0]) != len(slopes):
        return REF
    found = [finite(b + sum(m * x for m, x in zip(slopes, point))) for point in points]
    return [[v] for v in found] if upright else [found]


def growth_values(ys: Any, xs: Any = None, new_xs: Any = None, constant: Any = True) -> Any:
    """GROWTH: values on the exponential curve that fits best, at new_xs or else at xs."""
    logs = logs_of(ys)
    if isinstance(logs, ExcelError):
        return logs
    found = line_values(logs, xs, new_xs, constant)
    return found if isinstance(found, ExcelError) else [[exponential(v) for v in row] for row in found]


# -- the normal distribution -------------------------------------------------------------------------


def normal_share_below(z: Any) -> Any:
    """NORMSDIST: the share of a standard normal distribution below z."""
    z = num(z)
    return z if isinstance(z, ExcelError) else 0.5 * math.erfc(-z / math.sqrt(2))


def normal_density(z: Any) -> Any:
    """PHI: the height of the standard normal curve at z."""
    z = num(z)
    return z if isinstance(z, ExcelError) else math.exp(-z * z / 2) / math.sqrt(2 * math.pi)


def standard_normal(z: Any, cumulative: Any) -> Any:
    """NORM.S.DIST: the share below z, or the height of the curve at z."""
    cumulative = truth(cumulative)
    if isinstance(num(z), ExcelError) or not isinstance(cumulative, ExcelError):
        return normal_share_below(z) if cumulative is True else normal_density(z)
    return cumulative


def normal_share_from_zero(z: Any) -> Any:
    """GAUSS: the share of a standard normal distribution between 0 and z."""
    z = num(z)
    return z if isinstance(z, ExcelError) else 0.5 * math.erf(z / math.sqrt(2))


def normal_point(share: Any) -> Any:
    """NORMSINV: the z that has this share of a standard normal distribution below it."""
    share = num(share)
    if isinstance(share, ExcelError):
        return share
    return NormalDist().inv_cdf(share) if 0 < share < 1 else NUM


def normal_distribution(x: Any, mean: Any, deviation: Any, cumulative: Any) -> Any:
    """NORMDIST: the share below x, or the height of the curve at x."""
    numbers, cumulative = all_numbers(x, mean, deviation), truth(cumulative)
    for item in (numbers, cumulative):
        if isinstance(item, ExcelError):
            return item
    x, mean, deviation = numbers
    if deviation <= 0:
        return NUM
    z = (x - mean) / deviation
    return normal_share_below(z) if cumulative else finite(normal_density(z) / deviation)


def normal_value(share: Any, mean: Any, deviation: Any) -> Any:
    """NORMINV: the value that has this share of a normal distribution below it."""
    numbers = all_numbers(share, mean, deviation)
    if isinstance(numbers, ExcelError):
        return numbers
    share, mean, deviation = numbers
    if deviation <= 0 or not 0 < share < 1:
        return NUM
    return finite(mean + deviation * normal_point(share))


def lognormal_share_below(x: Any, mean: Any, deviation: Any) -> Any:
    """LOGNORMDIST: the share below x when ln(x) is normally distributed."""
    numbers = all_numbers(x, mean, deviation)
    if isinstance(numbers, ExcelError):
        return numbers
    x, mean, deviation = numbers
    return NUM if x <= 0 or deviation <= 0 else normal_share_below((math.log(x) - mean) / deviation)


def lognormal_distribution(x: Any, mean: Any, deviation: Any, cumulative: Any) -> Any:
    """LOGNORM.DIST: the share below x, or the height of the curve at x."""
    below, cumulative = lognormal_share_below(x, mean, deviation), truth(cumulative)
    if isinstance(below, ExcelError) or isinstance(cumulative, ExcelError):
        return below if isinstance(below, ExcelError) else cumulative
    if cumulative:
        return below
    x, mean, deviation = all_numbers(x, mean, deviation)
    return finite(normal_density((math.log(x) - mean) / deviation) / deviation / x)


def lognormal_value(share: Any, mean: Any, deviation: Any) -> Any:
    """LOGINV: the value that has this share of a lognormal distribution below it."""
    return exponential(normal_value(share, mean, deviation))


def standard_score(x: Any, mean: Any, deviation: Any) -> Any:
    """STANDARDIZE: how many standard deviations x is from the mean."""
    numbers = all_numbers(x, mean, deviation)
    if isinstance(numbers, ExcelError):
        return numbers
    x, mean, deviation = numbers
    return finite((x - mean) / deviation) if deviation > 0 else NUM


def normal_margin(risk: Any, deviation: Any, size: Any) -> Any:
    """CONFIDENCE: the margin around a sample mean, when the standard deviation is known."""
    numbers = all_numbers(risk, deviation, size)
    if isinstance(numbers, ExcelError):
        return numbers
    risk, deviation, size = numbers
    if not 0 < risk < 1 or deviation <= 0 or size < 1:
        return NUM
    return finite(-normal_point(risk / 2) * deviation / math.sqrt(math.trunc(size)))


def fisher_transform(x: Any) -> Any:
    """FISHER."""
    x = num(x)
    if isinstance(x, ExcelError):
        return x
    return math.atanh(x) if -1 < x < 1 else NUM


def fisher_inverse(y: Any) -> Any:
    """FISHERINV."""
    y = num(y)
    return y if isinstance(y, ExcelError) else math.tanh(y)


# -- the building blocks of the other distributions --------------------------------------------------


def stirling_error(n: float) -> float:
    """ln(n!) minus Stirling's formula. Keeps densities exact when n is large."""
    if n < 16:
        return math.lgamma(n + 1) - (n + 0.5) * math.log(n) + n - 0.5 * math.log(2 * math.pi)
    s = 1 / (n * n)
    return (1 / 12 - s * (1 / 360 - s * (1 / 1260 - s * (1 / 1680 - s / 1188)))) / n


def surprise(seen: float, expected: float) -> float:
    """seen * ln(seen / expected) + expected - seen, without losing digits when they are close."""
    if expected == 0:
        return math.inf
    gap = seen - expected
    ratio = gap / expected
    if not math.isfinite(ratio):
        return math.inf
    if seen / expected == 0:
        return -gap
    return seen * (math.log1p(ratio) if abs(ratio) < 0.5 else math.log(seen / expected)) - gap


def poisson_density(k: float, mean: float) -> float:
    """mean^k · e^-mean / k!, also for a k that is not whole."""
    if mean <= 0:
        return float(k == 0)
    if k == 0:
        return math.exp(-mean)
    return math.exp(-stirling_error(k) - surprise(k, mean)) / math.sqrt(2 * math.pi * k)


def binomial_density(k: float, n: float, p: float, q: float) -> float:
    """n! / k! / (n - k)! · p^k · q^(n - k) with q = 1 - p, also for numbers that are not whole."""
    if p <= 0 or q <= 0:
        return float(k == 0 if p <= 0 else k == n)
    if k == 0:
        return math.exp(n * (math.log1p(-p) if p < 0.5 else math.log(q)))
    if k == n:
        return math.exp(n * (math.log1p(-q) if q < 0.5 else math.log(p)))
    size = stirling_error(n) - stirling_error(k) - stirling_error(n - k)
    size -= surprise(k, n * p) + surprise(n - k, n * q)
    return math.exp(size) * math.sqrt(n / k / (n - k) / (2 * math.pi))


def gamma_shares(shape: float, x: float) -> tuple[float, float]:
    """The shares of a gamma distribution below and above x. The smaller one is worked out directly."""
    if x <= 0:
        return 0.0, 1.0
    if shape > 1e9:  # so close to normal that the Wilson-Hilferty formula is enough
        z = 3 * math.sqrt(shape) * ((x / shape) ** (1 / 3) - 1 + 1 / (9 * shape))
        return normal_share_below(z), normal_share_below(-z)
    density = poisson_density(shape, x)
    if x < shape + 1:
        term = below = 1.0
        for i in range(1, 100000):
            term *= x / (shape + i)
            below += term
            if term <= below * 1e-17:
                break
        below = min(below * density, 1.0)
        return below, 1 - below
    # Lentz's method for the continued fraction 1 / (x + 1 - a - 1(1 - a) / (x + 3 - a - ...)).
    b = x + 1 - shape
    c, d = 1e300, 1 / b
    fraction = d
    for i in range(1, 100000):
        a = i * (shape - i)
        b += 2
        d = 1 / (a * d + b or 1e-300)
        c = b + a / c or 1e-300
        fraction *= c * d
        if abs(c * d - 1) < 1e-16:
            break
    above = min(fraction * density * shape, 1.0)
    return 1 - above, above


def beta_shares(a: float, b: float, x: float, y: float) -> tuple[float, float]:
    """The shares of a beta distribution below and above x, given y = 1 - x."""
    if x <= 0 or y <= 0:
        return (0.0, 1.0) if x <= 0 else (1.0, 0.0)
    huge = max(a, b) > min(1e9, 1e6 * max(min(a, b), 1) ** 1.5 if min(a, b) < 1e9 else 1e9)
    if b > a if huge else x > (a + 1) / (a + b + 2):
        below, above = beta_shares(b, a, y, x)
        return above, below
    if min(a, b) > 1e9:  # so close to normal that the normal distribution is enough
        z = (x - a / (a + b)) / math.sqrt(a / (a + b)) / math.sqrt(b / (a + b)) * math.sqrt(a + b)
        return normal_share_below(z), normal_share_below(-z)
    if huge:  # -ln(x) then follows a gamma distribution
        above, below = gamma_shares(b, -(a + b / 2 - 0.5) * (math.log1p(-y) if y < 0.5 else math.log(x)))
        return below, above
    # Lentz's method for the continued fraction of the incomplete beta function.
    c, d = 1.0, 1 / (1 - (a + b) * x / (a + 1) or 1e-300)
    fraction = d
    for i in range(1, 100000):
        for step in (
            i * (b - i) * x / ((a + 2 * i - 1) * (a + 2 * i)),
            -(a + i) * (a + b + i) * x / ((a + 2 * i) * (a + 2 * i + 1)),
        ):
            d = 1 / (1 + step * d or 1e-300)
            c = 1 + step / c or 1e-300
            fraction *= c * d
        if abs(c * d - 1) < 1e-16:
            break
    below = min(binomial_density(a, a + b, x, y) * b / (a + b) * fraction, 1.0)
    return below, 1 - below


def solve_for_share(shares: Any, below: float, above: float, highest: float = math.inf) -> Any:
    """The x where shares(x) gives this (below, above). Searches by halving, on the smaller share."""
    side = 0 if below <= above else 1
    goal = (below, above)[side]

    def too_low(x: float) -> bool:
        found: float = shares(x)[side]
        return found < goal if side == 0 else found > goal

    low, high = 0.0, min(1.0, highest)
    while high < highest and too_low(high):
        low, high = high, high * 4
        if high > 1e300:
            return NUM
    while low == 0 and high > 1e-300 and not too_low(high / 16):
        high /= 16
    for _ in range(200):
        middle = (low + high) / 2
        if middle in (low, high):
            break
        low, high = (middle, high) if too_low(middle) else (low, middle)
    return (low + high) / 2


# -- gamma, chi-squared, beta, t and F ---------------------------------------------------------------


def gamma_distribution(x: Any, shape: Any, scale: Any, cumulative: Any) -> Any:
    """GAMMADIST: the share below x, or the height of the curve at x."""
    numbers, cumulative = all_numbers(x, shape, scale), truth(cumulative)
    for item in (numbers, cumulative):
        if isinstance(item, ExcelError):
            return item
    x, shape, scale = numbers
    if x < 0 or shape <= 0 or scale <= 0:
        return NUM
    if not math.isfinite(x / scale):
        return 1.0 if cumulative else 0.0
    if cumulative:
        return gamma_shares(shape, x / scale)[0]
    if x == 0:
        return NUM if shape < 1 else 1 / scale if shape == 1 else 0.0
    return finite(poisson_density(shape, x / scale) * shape / x)


def gamma_value(share: Any, shape: Any, scale: Any) -> Any:
    """GAMMAINV: the value that has this share of a gamma distribution below it."""
    numbers = all_numbers(share, shape, scale)
    if isinstance(numbers, ExcelError):
        return numbers
    share, shape, scale = numbers
    if not 0 <= share < 1 or shape <= 0 or scale <= 0:
        return NUM
    if share == 0:
        return 0
    found = solve_for_share(lambda x: gamma_shares(shape, x), share, 1 - share)
    return found if isinstance(found, ExcelError) else finite(found * scale)


def log_of_gamma(x: Any) -> Any:
    """GAMMALN: the natural logarithm of the gamma function."""
    x = finite_number(x)
    if isinstance(x, ExcelError):
        return x
    return finite(math.lgamma(x)) if x > 0 else NUM


def gamma_function(x: Any) -> Any:
    """GAMMA: extends the factorial to all numbers; GAMMA(n) is (n - 1)!."""
    x = finite_number(x)
    if isinstance(x, ExcelError):
        return x
    if x > 171.7 or abs(x) < 1e-307 or (x < 0 and x == math.floor(x)):
        return NUM
    return math.gamma(x)


def degrees_of_freedom(*values: Any) -> Any:
    """Degrees of freedom cut to whole numbers; #NUM! below 1."""
    numbers = all_numbers(*values)
    if isinstance(numbers, ExcelError):
        return numbers
    return [math.trunc(n) for n in numbers] if min(numbers) >= 1 and max(numbers) <= 1e10 else NUM


def chi_squared_share_above(x: Any, freedom: Any) -> Any:
    """CHIDIST: the share of a chi-squared distribution above x."""
    x, freedom = finite_number(x), degrees_of_freedom(freedom)
    for item in (x, freedom):
        if isinstance(item, ExcelError):
            return item
    return NUM if x < 0 else gamma_shares(freedom[0] / 2, x / 2)[1]


def chi_squared_distribution(x: Any, freedom: Any, cumulative: Any) -> Any:
    """CHISQ.DIST: the share below x, or the height of the curve at x."""
    x, freedom = finite_number(x), degrees_of_freedom(freedom)
    for item in (x, freedom):
        if isinstance(item, ExcelError):
            return item
    return gamma_distribution(x, freedom[0] / 2, 2, cumulative)


def chi_squared_value(share: Any, freedom: Any) -> Any:
    """CHISQ.INV: the value that has this share of a chi-squared distribution below it."""
    share, freedom = finite_number(share), degrees_of_freedom(freedom)
    for item in (share, freedom):
        if isinstance(item, ExcelError):
            return item
    return gamma_value(share, freedom[0] / 2, 2)


def chi_squared_value_above(share: Any, freedom: Any) -> Any:
    """CHIINV: the value that has this share of a chi-squared distribution above it."""
    share, freedom = finite_number(share), degrees_of_freedom(freedom)
    for item in (share, freedom):
        if isinstance(item, ExcelError):
            return item
    if not 0 < share <= 1:
        return NUM
    if share == 1:
        return 0
    found = solve_for_share(lambda x: gamma_shares(freedom[0] / 2, x), 1 - share, share)
    return found if isinstance(found, ExcelError) else 2 * found


def chi_squared_test(actual: Any, expected: Any) -> Any:
    """CHITEST: the probability that differences this large between two tables are chance."""
    if len(actual) != len(expected) or len(actual[0]) != len(expected[0]):
        return NA
    rows, columns = len(actual), len(actual[0])
    freedom = (rows - 1) * (columns - 1) if rows > 1 and columns > 1 else rows * columns - 1
    pairs = number_pairs(list(flatten(actual)), list(flatten(expected)))
    if isinstance(pairs, ExcelError):
        return pairs
    if freedom < 1:
        return NA
    if any(e == 0 for _, e in pairs):
        return DIV0
    distance = sum((a - e) * (a - e) / e for a, e in pairs)
    return chi_squared_share_above(distance, freedom)


def beta_share_below(x: Any, a: Any, b: Any, low: Any = 0, high: Any = 1) -> Any:
    """BETADIST: the share of a beta distribution between low and high that lies below x."""
    return beta_distribution(x, a, b, True, low, high)


def beta_distribution(x: Any, a: Any, b: Any, cumulative: Any, low: Any = 0, high: Any = 1) -> Any:
    """BETA.DIST: the share below x, or the height of the curve at x."""
    numbers, cumulative = all_numbers(x, a, b, low, 1 if high is None else high), truth(cumulative)
    for item in (numbers, cumulative):
        if isinstance(item, ExcelError):
            return item
    x, a, b, low, high = numbers
    if min(a, b) < 1e-300 or not low <= x <= high or low == high:
        return NUM
    below, above = (x - low) / (high - low), (high - x) / (high - low)
    if cumulative:
        return beta_shares(a, b, below, above)[0]
    if below == 0 or above == 0:
        edge = a if below == 0 else b
        return NUM if edge < 1 else 0.0 if edge > 1 else (b if below == 0 else a) / (high - low)
    density = binomial_density(a, a + b, below, above) * a * b / (a + b)
    return finite(density / below / above / (high - low))


def beta_value(share: Any, a: Any, b: Any, low: Any = 0, high: Any = 1) -> Any:
    """BETAINV: the value that has this share of a beta distribution below it."""
    numbers = all_numbers(share, a, b, low, 1 if high is None else high)
    if isinstance(numbers, ExcelError):
        return numbers
    share, a, b, low, high = numbers
    if min(a, b) < 1e-300 or not 0 < share <= 1 or low >= high:
        return NUM
    if share == 1:
        return high
    found = solve_for_share(lambda x: beta_shares(a, b, x, 1 - x), share, 1 - share, 1.0)
    return found if isinstance(found, ExcelError) else low + found * (high - low)


def student_shares(t: float, freedom: float) -> tuple[float, float]:
    """The shares of Student's t distribution between -t and t, and outside, for a positive t."""
    whole = freedom + t * t
    outside, inside = beta_shares(freedom / 2, 0.5, freedom / whole, t * t / whole)
    return inside, outside


def student_tails(x: Any, freedom: Any, tails: Any) -> Any:
    """TDIST: the share of Student's t distribution beyond x, on one or both sides."""
    numbers, freedom = all_numbers(x, tails), degrees_of_freedom(freedom)
    for item in (numbers, freedom):
        if isinstance(item, ExcelError):
            return item
    x, tails = numbers[0], math.trunc(numbers[1])
    if x < 0 or tails not in (1, 2):
        return NUM
    return student_shares(x, freedom[0])[1] * tails / 2


def student_both_tails(x: Any, freedom: Any) -> Any:
    """T.DIST.2T: the share of Student's t distribution beyond x on both sides."""
    return student_tails(x, freedom, 2)


def student_share_above(x: Any, freedom: Any) -> Any:
    """T.DIST.RT: the share of Student's t distribution above x."""
    x = finite_number(x)
    if isinstance(x, ExcelError):
        return x
    tail = student_tails(abs(x), freedom, 1)
    return tail if isinstance(tail, ExcelError) or x >= 0 else 1 - tail


def student_distribution(x: Any, freedom: Any, cumulative: Any) -> Any:
    """T.DIST: the share below x, or the height of the curve at x."""
    x, freedom, cumulative = finite_number(x), degrees_of_freedom(freedom), truth(cumulative)
    for item in (x, freedom, cumulative):
        if isinstance(item, ExcelError):
            return item
    n = freedom[0]
    if cumulative:
        return student_share_above(-x, n)
    return student_peak(n) * math.exp(-(n + 1) / 2 * math.log1p(x * x / n))


def student_peak(n: float) -> float:
    """The height of Student's t distribution at 0."""
    if n < 100:
        return math.exp(math.lgamma((n + 1) / 2) - math.lgamma(n / 2)) / math.sqrt(n * math.pi)
    s = 1 / n
    return (1 - s / 4 + s * s / 32 + 5 * s**3 / 128 - 21 * s**4 / 2048) / math.sqrt(2 * math.pi)


def student_value_both_tails(share: Any, freedom: Any) -> Any:
    """TINV: the t that leaves this share of Student's t distribution outside -t to t."""
    share, freedom = finite_number(share), degrees_of_freedom(freedom)
    for item in (share, freedom):
        if isinstance(item, ExcelError):
            return item
    if not 0 < share <= 1:
        return NUM
    if share == 1:
        return 0
    return solve_for_share(lambda t: student_shares(t, freedom[0]), 1 - share, share)


def student_value(share: Any, freedom: Any) -> Any:
    """T.INV: the value that has this share of Student's t distribution below it."""
    share = finite_number(share)
    if isinstance(share, ExcelError):
        return share
    if not 0 < share < 1:
        return NUM
    found = student_value_both_tails(2 * min(share, 1 - share), freedom)
    return -found if share < 0.5 and not isinstance(found, ExcelError) else found


def student_margin(risk: Any, deviation: Any, size: Any) -> Any:
    """CONFIDENCE.T: the margin around a sample mean, when the standard deviation is estimated."""
    numbers = all_numbers(risk, deviation, size)
    if isinstance(numbers, ExcelError):
        return numbers
    risk, deviation, size = numbers
    size = math.trunc(size)
    if not 0 < risk < 1 or deviation <= 0 or size < 1:
        return NUM
    if size == 1:
        return DIV0
    found = student_value_both_tails(risk, size - 1)
    return found if isinstance(found, ExcelError) else finite(found * deviation / math.sqrt(size))


def f_shares(x: float, top: float, bottom: float) -> tuple[float, float]:
    """The shares of an F distribution below and above x."""
    whole = bottom + top * x
    return beta_shares(top / 2, bottom / 2, top * x / whole, bottom / whole)


def f_share_above(x: Any, top: Any, bottom: Any) -> Any:
    """FDIST: the share of an F distribution above x."""
    x, freedom = finite_number(x), degrees_of_freedom(top, bottom)
    for item in (x, freedom):
        if isinstance(item, ExcelError):
            return item
    return NUM if x < 0 else f_shares(x, *freedom)[1]


def f_distribution(x: Any, top: Any, bottom: Any, cumulative: Any) -> Any:
    """F.DIST: the share below x, or the height of the curve at x."""
    x, freedom, cumulative = finite_number(x), degrees_of_freedom(top, bottom), truth(cumulative)
    for item in (x, freedom, cumulative):
        if isinstance(item, ExcelError):
            return item
    if x < 0:
        return NUM
    if cumulative:
        return f_shares(x, *freedom)[0]
    a, b = freedom[0] / 2, freedom[1] / 2
    if x == 0:
        return NUM if a < 1 else 1.0 if a == 1 else 0.0
    whole = freedom[1] + freedom[0] * x
    return finite(binomial_density(a, a + b, freedom[0] * x / whole, freedom[1] / whole) * a * b / (a + b) / x)


def f_value(share: Any, top: Any, bottom: Any) -> Any:
    """F.INV: the value that has this share of an F distribution below it."""
    share, freedom = finite_number(share), degrees_of_freedom(top, bottom)
    for item in (share, freedom):
        if isinstance(item, ExcelError):
            return item
    if not 0 <= share < 1:
        return NUM
    return solve_for_share(lambda x: f_shares(x, *freedom), share, 1 - share) if share else 0


def f_value_above(share: Any, top: Any, bottom: Any) -> Any:
    """FINV: the value that has this share of an F distribution above it."""
    share, freedom = finite_number(share), degrees_of_freedom(top, bottom)
    for item in (share, freedom):
        if isinstance(item, ExcelError):
            return item
    if not 0 < share <= 1:
        return NUM
    return solve_for_share(lambda x: f_shares(x, *freedom), 1 - share, share) if share < 1 else 0


# -- tests on samples --------------------------------------------------------------------------------


def student_test(xs: Any, ys: Any, tails: Any, kind: Any) -> Any:
    """TTEST: the probability that two samples have the same mean. Kind 1 is paired, 3 unequal spread."""
    choice = all_numbers(tails, kind)
    if isinstance(choice, ExcelError):
        return choice
    tails, kind = (math.trunc(n) for n in choice)
    if tails not in (1, 2) or kind not in (1, 2, 3):
        return NUM
    if kind == 1:
        pairs = number_pairs(xs, ys)
        if isinstance(pairs, ExcelError):
            return pairs
        gaps = [x - y for x, y in pairs]
        variance = variance_of_sample(gaps)
        if isinstance(variance, ExcelError) or variance == 0:
            return DIV0
        t = abs(sum(gaps) / len(gaps)) / math.sqrt(variance / len(gaps))
        return student_shares(t, len(gaps) - 1)[1] * tails / 2
    left, right = numbers_in_line(xs), numbers_in_line(ys)
    for item in (left, right):
        if isinstance(item, ExcelError):
            return item
    if len(left) < 2 or len(right) < 2:
        return DIV0
    n, m = len(left), len(right)
    a, b = variance_of_sample(left) / n, variance_of_sample(right) / m
    if isinstance(a, ExcelError) or isinstance(b, ExcelError):
        return NUM
    if kind == 2:
        freedom: float = n + m - 2
        spread = (a * n * (n - 1) + b * m * (m - 1)) / freedom * (1 / n + 1 / m)
    else:
        spread = a + b
        freedom = spread * spread / (a * a / (n - 1) + b * b / (m - 1)) if spread else 1
    if spread == 0:
        return DIV0
    t = abs(sum(left) / n - sum(right) / m) / math.sqrt(spread)
    return student_shares(t, freedom)[1] * tails / 2


def f_test(xs: Any, ys: Any) -> Any:
    """FTEST: the probability that two samples have the same variance."""
    left, right = numbers_in_line(xs), numbers_in_line(ys)
    for item in (left, right):
        if isinstance(item, ExcelError):
            return item
    if len(left) < 2 or len(right) < 2:
        return DIV0
    a, b = variance_of_sample(left), variance_of_sample(right)
    if isinstance(a, ExcelError) or isinstance(b, ExcelError):
        return NUM
    return 2 * min(f_shares(a / b, len(left) - 1, len(right) - 1)) if a and b else DIV0


def normal_test(cells: Any, mean: Any, deviation: Any = None) -> Any:
    """ZTEST: the probability that a sample mean is above the one seen, if the true mean is `mean`."""
    numbers, mean = numbers_in_line(cells), finite_number(mean)
    for item in (numbers, mean):
        if isinstance(item, ExcelError):
            return item
    if not numbers:
        return NA
    deviation = deviation_of_sample(numbers) if deviation is None else finite_number(deviation)
    if isinstance(deviation, ExcelError):
        return deviation
    if deviation <= 0:
        return DIV0 if deviation == 0 else NUM
    return normal_share_below((mean - sum(numbers) / len(numbers)) / deviation * math.sqrt(len(numbers)))


# -- counting distributions --------------------------------------------------------------------------


def binomial_distribution(successes: Any, trials: Any, chance: Any, cumulative: Any) -> Any:
    """BINOMDIST: the probability of exactly, or at most, this many successes."""
    numbers, cumulative = all_numbers(successes, trials, chance), truth(cumulative)
    for item in (numbers, cumulative):
        if isinstance(item, ExcelError):
            return item
    k, n, p = math.trunc(numbers[0]), math.trunc(numbers[1]), numbers[2]
    if not 0 <= k <= n or not 0 <= p <= 1:
        return NUM
    if not cumulative:
        return binomial_density(k, n, p, 1 - p)
    return 1.0 if k == n else beta_shares(k + 1, n - k, p, 1 - p)[1]


def binomial_value(trials: Any, chance: Any, share: Any) -> Any:
    """CRITBINOM: the fewest successes whose cumulative probability reaches a share."""
    numbers = all_numbers(trials, chance, share)
    if isinstance(numbers, ExcelError):
        return numbers
    n, p, share = math.trunc(numbers[0]), numbers[1], numbers[2]
    if n < 0 or not 0 <= p <= 1 or not 0 <= share <= 1:
        return NUM
    low, high = 0, n
    while low < high:
        middle = (low + high) // 2
        if binomial_distribution(middle, n, p, True) >= share:
            high = middle
        else:
            low = middle + 1
    return low


def negative_binomial_density(failures: Any, successes: Any, chance: Any) -> Any:
    """NEGBINOMDIST: the probability of this many failures before the given number of successes."""
    return negative_binomial_distribution(failures, successes, chance, False)


def negative_binomial_distribution(failures: Any, successes: Any, chance: Any, cumulative: Any) -> Any:
    """NEGBINOM.DIST: the probability of exactly, or at most, this many failures."""
    numbers, cumulative = all_numbers(failures, successes, chance), truth(cumulative)
    for item in (numbers, cumulative):
        if isinstance(item, ExcelError):
            return item
    k, r, p = math.trunc(numbers[0]), math.trunc(numbers[1]), numbers[2]
    if k < 0 or r < 1 or not 0 <= p <= 1:
        return NUM
    if cumulative:
        return beta_shares(r, k + 1, p, 1 - p)[0]
    return binomial_density(r, k + r, p, 1 - p) * r / (k + r)


def draw_density(k: int, drawn: int, marked: int, items: int) -> float:
    """The probability of k marked items among those drawn."""
    if not max(0, drawn - items + marked) <= k <= min(drawn, marked):
        return 0.0
    if drawn in (0, items):
        return 1.0
    p, q = drawn / items, (items - drawn) / items
    chosen = binomial_density(k, marked, p, q) if marked else 1.0
    others = binomial_density(drawn - k, items - marked, p, q) if items > marked else 1.0
    return chosen * others / binomial_density(drawn, items, p, q)


def draw_probability(k: Any, drawn: Any, marked: Any, items: Any) -> Any:
    """HYPGEOMDIST: the probability of k marked items when drawing without putting back."""
    return draw_distribution(k, drawn, marked, items, False)


def draw_distribution(k: Any, drawn: Any, marked: Any, items: Any, cumulative: Any) -> Any:
    """HYPGEOM.DIST: the probability of exactly, or at most, k marked items."""
    numbers, cumulative = all_numbers(k, drawn, marked, items), truth(cumulative)
    for item in (numbers, cumulative):
        if isinstance(item, ExcelError):
            return item
    k, drawn, marked, items = (math.trunc(n) for n in numbers)
    if k < 0 or not 0 < items < 2**31 or not 0 <= drawn <= items or not 0 <= marked <= items or k > min(drawn, marked):
        return NUM
    if not cumulative:
        return draw_density(k, drawn, marked, items)
    # Add up the shorter tail, from its largest term outwards, until the terms stop mattering.
    lower = k <= drawn * marked / items
    tail = 0.0
    for i in range(k, -1, -1) if lower else range(k + 1, min(drawn, marked) + 1):
        term = draw_density(i, drawn, marked, items)
        tail += term
        if term <= tail * 1e-17:
            break
    return tail if lower else 1 - tail


def poisson_distribution(events: Any, mean: Any, cumulative: Any) -> Any:
    """POISSON: the probability of exactly, or at most, this many events."""
    numbers, cumulative = all_numbers(events, mean), truth(cumulative)
    for item in (numbers, cumulative):
        if isinstance(item, ExcelError):
            return item
    events, mean = math.trunc(numbers[0]), numbers[1]
    if events < 0 or mean < 0:
        return NUM
    return gamma_shares(events + 1, mean)[1] if cumulative else poisson_density(events, mean)


def exponential_distribution(x: Any, speed: Any, cumulative: Any) -> Any:
    """EXPONDIST: the share below x, or the height of the curve at x."""
    numbers, cumulative = all_numbers(x, speed), truth(cumulative)
    for item in (numbers, cumulative):
        if isinstance(item, ExcelError):
            return item
    x, speed = numbers
    if x < 0 or speed <= 0:
        return NUM
    return -math.expm1(-speed * x) if cumulative else speed * math.exp(-speed * x)


def weibull_distribution(x: Any, shape: Any, scale: Any, cumulative: Any) -> Any:
    """WEIBULL: the share below x, or the height of the curve at x."""
    numbers, cumulative = all_numbers(x, shape, scale), truth(cumulative)
    for item in (numbers, cumulative):
        if isinstance(item, ExcelError):
            return item
    x, shape, scale = numbers
    if x < 0 or shape <= 0 or scale <= 0:
        return NUM
    if x == 0:
        return 0.0 if cumulative or shape > 1 else 1 / scale if shape == 1 else NUM
    size = shape * (math.log(x) - math.log(scale))  # the logarithm of (x / scale) ^ shape
    if size > 700:
        return 1.0 if cumulative else 0.0
    if cumulative:
        return -math.expm1(-math.exp(size))
    return finite(shape / x * math.exp(size - math.exp(size)))


def probability_between(cells: Any, chances: Any, low: Any, high: Any = None) -> Any:
    """PROB: the total chance of the values from low to high, or of low alone."""
    pairs = number_pairs(cells, chances)
    if isinstance(pairs, ExcelError):
        return pairs
    limits = all_numbers(low, low if high is None else high)
    if isinstance(limits, ExcelError):
        return limits
    if any(not 0 <= p <= 1 for _, p in pairs) or abs(sum(p for _, p in pairs) - 1) > 1e-9:
        return NUM
    return sum(p for x, p in pairs if limits[0] <= x <= limits[1])


# -- one function chosen by number -------------------------------------------------------------------

BY_NUMBER: tuple[Any, ...] = (
    average_numbers, count_numbers, count_filled, max_number, min_number, multiply_numbers, deviation_of_sample,
    deviation_of_all, sum_numbers, variance_of_sample, variance_of_all, median_of, most_common, nth_largest,
    nth_smallest, percentile_of, quartile_of, percentile_inside, quartile_inside,
)  # fmt: skip


def subtotal_by_number(function: Any, *values: Any) -> Any:
    """SUBTOTAL: 1 AVERAGE, 2 COUNT, 3 COUNTA, 4 MAX, 5 MIN, 6 PRODUCT, 7 STDEV, 8 STDEVP, 9 SUM, 10 VAR, 11 VARP."""
    function = finite_number(function)
    if isinstance(function, ExcelError):
        return function
    number = math.trunc(function) % 100 if 101 <= function < 112 else math.trunc(function)
    return BY_NUMBER[number - 1](*values) if 1 <= number <= 11 else VALUE


def aggregate_by_number(function: Any, option: Any, *values: Any) -> Any:
    """AGGREGATE: like SUBTOTAL up to 19 functions, and options 2, 3, 6 and 7 skip errors."""
    numbers = all_numbers(function, option)
    if isinstance(numbers, ExcelError):
        return numbers
    number, option = (math.trunc(n) for n in numbers)
    if not 1 <= number <= 19 or not 0 <= option <= 7:
        return VALUE
    missing = unavailable_in(values)
    if missing is not None:
        return missing
    position = None
    if number >= 14:
        if len(values) < 2:
            return VALUE
        values, position = values[:-1], first(values[-1])
    cells = list(flatten(values))
    if option in (2, 3, 6, 7):
        cells = [cell for cell in cells if not isinstance(cell, ExcelError)]
    return BY_NUMBER[number - 1](cells, position) if number >= 14 else BY_NUMBER[number - 1](cells)


def error_function(low: Any, high: Any = None) -> Any:
    """ERF: the error function from 0 to `low`, or between two limits."""
    numbers = all_numbers(low, high)
    if isinstance(numbers, ExcelError):
        return numbers
    return math.erf(numbers[0]) if high is None else math.erf(numbers[1]) - math.erf(numbers[0])


def error_function_above(low: Any) -> Any:
    """ERFC: the error function from `low` to infinity."""
    number = finite_number(low)
    return number if isinstance(number, ExcelError) else math.erfc(number)


EXCEL = {
    "ERF": spec("error_function", "value value", least=1),
    "ERF.PRECISE": spec("error_function", "value"),
    "ERFC": spec("error_function_above", "value"),
    "ERFC.PRECISE": spec("error_function_above", "value"),
    "COUNT": spec("count_numbers", "values", repeat=1, safe=True),
    "COUNTA": spec("count_filled", "values", repeat=1, safe=True),
    "COUNTBLANK": spec("count_blank", "line"),
    "AVERAGE": spec("average_numbers", "values", repeat=1),
    "MAX": spec("max_number", "values", repeat=1, safe=True),
    "MIN": spec("min_number", "values", repeat=1, safe=True),
    "AVERAGEA": spec("average_with_text", "values", repeat=1),
    "MAXA": spec("max_with_text", "values", repeat=1, safe=True),
    "MINA": spec("min_with_text", "values", repeat=1, safe=True),
    "MEDIAN": spec("median_of", "values", repeat=1),
    "MODE": spec("most_common", "line", repeat=1),
    "MODE.SNGL": spec("most_common", "line", repeat=1),
    "MODE.MULT": spec("all_most_common", "line", repeat=1, returns="NA"),
    "GEOMEAN": spec("geometric_mean", "values", repeat=1),
    "HARMEAN": spec("harmonic_mean", "values", repeat=1),
    "TRIMMEAN": spec("trimmed_mean", "line value"),
    "DEVSQ": spec("sum_of_squared_deviations", "values", repeat=1),
    "AVEDEV": spec("average_deviation", "values", repeat=1),
    "VAR": spec("variance_of_sample", "values", repeat=1),
    "VAR.S": spec("variance_of_sample", "values", repeat=1),
    "VARP": spec("variance_of_all", "values", repeat=1),
    "VAR.P": spec("variance_of_all", "values", repeat=1),
    "STDEV": spec("deviation_of_sample", "values", repeat=1),
    "STDEV.S": spec("deviation_of_sample", "values", repeat=1),
    "STDEVP": spec("deviation_of_all", "values", repeat=1),
    "STDEV.P": spec("deviation_of_all", "values", repeat=1),
    "VARA": spec("variance_of_sample_with_text", "values", repeat=1),
    "VARPA": spec("variance_of_all_with_text", "values", repeat=1),
    "STDEVA": spec("deviation_of_sample_with_text", "values", repeat=1),
    "STDEVPA": spec("deviation_of_all_with_text", "values", repeat=1),
    "SKEW": spec("skewness_of", "values", repeat=1),
    "SKEW.P": spec("skewness_of_all", "values", repeat=1),
    "KURT": spec("excess_kurtosis", "values", repeat=1),
    "LARGE": spec("nth_largest", "line value"),
    "SMALL": spec("nth_smallest", "line value"),
    "PERCENTILE": spec("percentile_of", "line value"),
    "PERCENTILE.INC": spec("percentile_of", "line value"),
    "PERCENTILE.EXC": spec("percentile_inside", "line value"),
    "QUARTILE": spec("quartile_of", "line value"),
    "QUARTILE.INC": spec("quartile_of", "line value"),
    "QUARTILE.EXC": spec("quartile_inside", "line value"),
    "RANK": spec("rank_in", "value line value", least=2),
    "RANK.EQ": spec("rank_in", "value line value", least=2),
    "RANK.AVG": spec("average_rank_in", "value line value", least=2),
    "PERCENTRANK": spec("percent_rank", "line value value", least=2),
    "PERCENTRANK.INC": spec("percent_rank", "line value value", least=2),
    "PERCENTRANK.EXC": spec("percent_rank_inside", "line value value", least=2),
    "FREQUENCY": spec("frequency_table", "line line", returns="NA"),
    "CORREL": spec("correlation", "line line"),
    "PEARSON": spec("correlation", "line line"),
    "RSQ": spec("r_squared", "line line"),
    "COVAR": spec("covariance_of_all", "line line"),
    "COVARIANCE.P": spec("covariance_of_all", "line line"),
    "COVARIANCE.S": spec("covariance_of_sample", "line line"),
    "SLOPE": spec("slope_of_line", "line line"),
    "INTERCEPT": spec("intercept_of_line", "line line"),
    "FORECAST": spec("predict_from_line", "value line line"),
    "FORECAST.LINEAR": spec("predict_from_line", "value line line"),
    "STEYX": spec("error_of_line", "line line"),
    "LINEST": spec("linear_fit", "table table value value", least=1, returns="NA"),
    "LOGEST": spec("growth_fit", "table table value value", least=1, returns="NA"),
    "TREND": spec("line_values", "table table table value", least=1, returns="NA"),
    "GROWTH": spec("growth_values", "table table table value", least=1, returns="NA"),
    "NORMSDIST": spec("normal_share_below", "value", safe=True),
    "NORM.S.DIST": spec("standard_normal", "value value", safe=True),
    "PHI": spec("normal_density", "value", safe=True),
    "GAUSS": spec("normal_share_from_zero", "value", safe=True),
    "NORMSINV": spec("normal_point", "value"),
    "NORM.S.INV": spec("normal_point", "value"),
    "NORMDIST": spec("normal_distribution", "value value value value"),
    "NORM.DIST": spec("normal_distribution", "value value value value"),
    "NORMINV": spec("normal_value", "value value value"),
    "NORM.INV": spec("normal_value", "value value value"),
    "LOGNORMDIST": spec("lognormal_share_below", "value value value"),
    "LOGNORM.DIST": spec("lognormal_distribution", "value value value value"),
    "LOGINV": spec("lognormal_value", "value value value"),
    "LOGNORM.INV": spec("lognormal_value", "value value value"),
    "STANDARDIZE": spec("standard_score", "value value value"),
    "CONFIDENCE": spec("normal_margin", "value value value"),
    "CONFIDENCE.NORM": spec("normal_margin", "value value value"),
    "CONFIDENCE.T": spec("student_margin", "value value value"),
    "FISHER": spec("fisher_transform", "value"),
    "FISHERINV": spec("fisher_inverse", "value", safe=True),
    "GAMMADIST": spec("gamma_distribution", "value value value value"),
    "GAMMA.DIST": spec("gamma_distribution", "value value value value"),
    "GAMMAINV": spec("gamma_value", "value value value"),
    "GAMMA.INV": spec("gamma_value", "value value value"),
    "GAMMALN": spec("log_of_gamma", "value"),
    "GAMMALN.PRECISE": spec("log_of_gamma", "value"),
    "GAMMA": spec("gamma_function", "value"),
    "CHIDIST": spec("chi_squared_share_above", "value value"),
    "CHISQ.DIST.RT": spec("chi_squared_share_above", "value value"),
    "CHISQ.DIST": spec("chi_squared_distribution", "value value value"),
    "CHIINV": spec("chi_squared_value_above", "value value"),
    "CHISQ.INV.RT": spec("chi_squared_value_above", "value value"),
    "CHISQ.INV": spec("chi_squared_value", "value value"),
    "CHITEST": spec("chi_squared_test", "table table"),
    "CHISQ.TEST": spec("chi_squared_test", "table table"),
    "BETADIST": spec("beta_share_below", "value value value value value", least=3),
    "BETA.DIST": spec("beta_distribution", "value value value value value value", least=4),
    "BETAINV": spec("beta_value", "value value value value value", least=3),
    "BETA.INV": spec("beta_value", "value value value value value", least=3),
    "TDIST": spec("student_tails", "value value value"),
    "T.DIST": spec("student_distribution", "value value value"),
    "T.DIST.2T": spec("student_both_tails", "value value"),
    "T.DIST.RT": spec("student_share_above", "value value"),
    "TINV": spec("student_value_both_tails", "value value"),
    "T.INV.2T": spec("student_value_both_tails", "value value"),
    "T.INV": spec("student_value", "value value"),
    "TTEST": spec("student_test", "line line value value"),
    "T.TEST": spec("student_test", "line line value value"),
    "FDIST": spec("f_share_above", "value value value"),
    "F.DIST.RT": spec("f_share_above", "value value value"),
    "F.DIST": spec("f_distribution", "value value value value"),
    "FINV": spec("f_value_above", "value value value"),
    "F.INV.RT": spec("f_value_above", "value value value"),
    "F.INV": spec("f_value", "value value value"),
    "FTEST": spec("f_test", "line line"),
    "F.TEST": spec("f_test", "line line"),
    "ZTEST": spec("normal_test", "line value value", least=2),
    "Z.TEST": spec("normal_test", "line value value", least=2),
    "BINOMDIST": spec("binomial_distribution", "value value value value"),
    "BINOM.DIST": spec("binomial_distribution", "value value value value"),
    "CRITBINOM": spec("binomial_value", "value value value"),
    "BINOM.INV": spec("binomial_value", "value value value"),
    "NEGBINOMDIST": spec("negative_binomial_density", "value value value"),
    "NEGBINOM.DIST": spec("negative_binomial_distribution", "value value value value"),
    "HYPGEOMDIST": spec("draw_probability", "value value value value"),
    "HYPGEOM.DIST": spec("draw_distribution", "value value value value value"),
    "POISSON": spec("poisson_distribution", "value value value"),
    "POISSON.DIST": spec("poisson_distribution", "value value value"),
    "EXPONDIST": spec("exponential_distribution", "value value value"),
    "EXPON.DIST": spec("exponential_distribution", "value value value"),
    "WEIBULL": spec("weibull_distribution", "value value value value"),
    "WEIBULL.DIST": spec("weibull_distribution", "value value value value"),
    "PROB": spec("probability_between", "line line value value", least=3),
    "SUBTOTAL": spec("subtotal_by_number", "value values", repeat=1),
    "AGGREGATE": spec("aggregate_by_number", "value value values", repeat=1),
}
