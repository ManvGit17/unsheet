"""Loans, investments, depreciation and bonds. A date is Excel's serial number: 1 is 1 January 1900."""

from __future__ import annotations

import datetime
import itertools
import math
from collections.abc import Callable
from typing import Any, NamedTuple

from .core import DIV0, NUM, VALUE, ExcelError, num, numbers_in, power
from .spec import spec


def finance_numbers(*values: Any) -> Any:
    """Read several cells as numbers. Gives a list, or the first error."""
    numbers = [num(value) for value in values]
    return next((n for n in numbers if isinstance(n, ExcelError)), numbers)


MOST_PERIODS = 1_000_000  # more than this is refused instead of calculated one by one


def finite_or_error(result: float) -> Any:
    """The number itself, or #NUM! when it is too large for Excel."""
    return result if math.isfinite(result) else NUM


# Loans and savings: money received is positive, money paid is negative.


def loan_payment(rate: Any, periods: Any, present: Any, future: Any = 0, due: Any = 0) -> Any:
    """PMT: the level payment per period that pays off a loan. `due` is 1 when paid at the start."""
    given = finance_numbers(rate, periods, present, future, due)
    if isinstance(given, ExcelError):
        return given
    rate, periods, present, future, due = given
    if periods == 0 or rate <= -1:
        return NUM
    growth = power(1 + rate, periods)
    if isinstance(growth, ExcelError):
        return NUM
    if rate == 0 or growth == 1:
        return -(present + future) / periods
    timing = 1 + rate if due else 1
    return finite_or_error(-(present * growth + future) * rate / (timing * (growth - 1)))


def future_value_of(rate: Any, periods: Any, payment: Any, present: Any = 0, due: Any = 0) -> Any:
    """FV: what a starting amount and level payments grow to."""
    given = finance_numbers(rate, periods, payment, present, due)
    if isinstance(given, ExcelError):
        return given
    rate, periods, payment, present, due = given
    if rate == 0 or periods == 0:
        return -(present + payment * periods)
    growth = power(1 + rate, periods)
    if isinstance(growth, ExcelError):
        return growth
    timing = 1 + rate if due else 1
    return finite_or_error(-(present * growth + payment * timing * (growth - 1) / rate))


def present_value_of(rate: Any, periods: Any, payment: Any, future: Any = 0, due: Any = 0) -> Any:
    """PV: what level payments and a final amount are worth today."""
    given = finance_numbers(rate, periods, payment, future, due)
    if isinstance(given, ExcelError):
        return given
    rate, periods, payment, future, due = given
    if rate == 0 or periods == 0:
        return -(future + payment * periods)
    growth = power(1 + rate, periods)
    if isinstance(growth, ExcelError):
        return growth
    if growth == 0:
        return DIV0
    timing = 1 + rate if due else 1
    return finite_or_error(-(future + payment * timing * (growth - 1) / rate) / growth)


def interest_in_payment(
    rate: Any, period: Any, periods: Any, present: Any, future: Any = 0, due: Any = 0
) -> Any:
    """IPMT: the interest part of one payment on a loan."""
    given = finance_numbers(rate, period, periods, present, future, due)
    if isinstance(given, ExcelError):
        return given
    rate, period, periods, present, future, due = given
    if not 1 <= period < periods + 1:
        return NUM
    level = loan_payment(rate, periods, present, future, due)
    if isinstance(level, ExcelError):
        return level
    if due and period == 1:
        return 0
    owed = future_value_of(rate, period - 1, level, present, due)
    if isinstance(owed, ExcelError):
        return owed
    return owed * rate / (1 + rate) if due else owed * rate


def principal_in_payment(
    rate: Any, period: Any, periods: Any, present: Any, future: Any = 0, due: Any = 0
) -> Any:
    """PPMT: the part of one payment that reduces the loan."""
    interest = interest_in_payment(rate, period, periods, present, future, due)
    if isinstance(interest, ExcelError):
        return interest
    return loan_payment(rate, periods, present, future, due) - interest


def periods_to_repay(rate: Any, payment: Any, present: Any, future: Any = 0, due: Any = 0) -> Any:
    """NPER: how many level payments it takes to reach the final amount."""
    given = finance_numbers(rate, payment, present, future, due)
    if isinstance(given, ExcelError):
        return given
    rate, payment, present, future, due = given
    if rate == 0:
        return DIV0 if payment == 0 else -(present + future) / payment
    if rate <= -1:
        return NUM
    level = payment * (1 + rate if due else 1)
    start, end = level + present * rate, level - future * rate
    if start == 0 or end / start <= 0:
        return NUM
    return math.log(end / start) / math.log1p(rate)


def find_rate(balance: Callable[[float], float], guess: float) -> Any:
    """The rate above -100% at which `balance` is zero: Newton's method, then bisection. #NUM! if none."""

    def at(rate: float) -> float:
        try:
            return balance(rate)
        except (OverflowError, ZeroDivisionError):
            return math.nan

    rate, last_step = float(guess), math.inf
    for _ in range(100):
        here, nudge = at(rate), 1e-6 * (1 + rate)
        if here == 0:
            return rate
        slope = (at(rate + nudge) - at(rate - nudge)) / (2 * nudge)
        if slope == 0 or not math.isfinite(slope) or not math.isfinite(here):
            break
        better = rate - here / slope
        if better <= -1:
            better = (rate - 1) / 2
        step = abs(better - rate) / (1 + rate)
        if step < 1e-15 or last_step <= step < 1e-9:  # rounding is all that is left
            return better
        rate, last_step = better, step

    # Look for a change of sign, nearest to the guess, between -99.99% and 100,000,000%.
    points = [math.exp(k / 20) - 1 for k in range(-184, 277)]
    brackets = [(a, b) for a, b in itertools.pairwise(points) if at(a) * at(b) <= 0]
    if not brackets:
        return NUM
    low, high = min(brackets, key=lambda pair: abs(pair[0] - guess))
    rising = at(low) < at(high)
    for _ in range(100):
        middle = (low + high) / 2
        if (at(middle) < 0) == rising:
            low = middle
        else:
            high = middle
    return (low + high) / 2


def solve_loan_rate(
    periods: Any, payment: Any, present: Any, future: Any = 0, due: Any = 0, guess: Any = 0.1
) -> Any:
    """RATE: the interest rate per period of a loan or savings plan, found step by step."""
    given = finance_numbers(periods, payment, present, future, due, guess)
    if isinstance(given, ExcelError):
        return given
    periods, payment, present, future, due, guess = given
    if periods <= 0 or guess <= -1:
        return NUM

    def balance(rate: float) -> float:
        shrink = math.exp(-periods * math.log1p(rate))
        payments = -math.expm1(-periods * math.log1p(rate)) / rate if rate else periods
        return float(present + payment * (1 + rate if due else 1) * payments + future * shrink)

    return find_rate(balance, guess)


def cumulative_parts(rate: Any, periods: Any, present: Any, start: Any, end: Any, due: Any) -> Any:
    """Interest and principal paid from one period to another, as a pair, or an error."""
    given = finance_numbers(rate, periods, present, start, end, due)
    if isinstance(given, ExcelError):
        return given
    rate, periods, present, start, end, due = given
    start, end = math.ceil(start), math.trunc(end)
    if rate <= 0 or periods <= 0 or present <= 0 or due not in (0, 1) or not 1 <= start <= end <= periods:
        return NUM
    if end > MOST_PERIODS:
        return NUM
    level = loan_payment(rate, periods, present, 0, due)
    if isinstance(level, ExcelError):
        return level
    interest, owed = 0.0, float(present)
    for period in range(1, end + 1):
        charge = 0 if due and period == 1 else -owed * rate
        owed += level - charge
        if period >= start:
            interest += charge
    return interest, level * (end - start + 1) - interest


def interest_between(rate: Any, periods: Any, present: Any, start: Any, end: Any, due: Any) -> Any:
    """CUMIPMT: the interest paid on a loan from one period to another."""
    parts = cumulative_parts(rate, periods, present, start, end, due)
    return parts if isinstance(parts, ExcelError) else parts[0]


def principal_between(rate: Any, periods: Any, present: Any, start: Any, end: Any, due: Any) -> Any:
    """CUMPRINC: how much of a loan is paid back from one period to another."""
    parts = cumulative_parts(rate, periods, present, start, end, due)
    return parts if isinstance(parts, ExcelError) else parts[1]


def interest_with_level_principal(rate: Any, period: Any, periods: Any, present: Any) -> Any:
    """ISPMT: the interest in one period of a loan repaid in equal parts of principal."""
    given = finance_numbers(rate, period, periods, present)
    if isinstance(given, ExcelError):
        return given
    rate, period, periods, present = given
    return DIV0 if periods == 0 else present * rate * (period / periods - 1)


# Cash flows.


def discount_cash_flows(rate: Any, *flows: Any) -> Any:
    """NPV: today's worth of cash flows at the end of each period. Blanks and text are skipped."""
    rate = num(rate)
    if isinstance(rate, ExcelError):
        return rate
    amounts = numbers_in(flows)
    if isinstance(amounts, ExcelError):
        return amounts
    if rate == -1:
        return NUM
    worth = 0.0
    for amount in reversed(amounts):
        worth = (worth + amount) / (1 + rate)
    return finite_or_error(worth)


def solve_rate_of_return(flows: Any, guess: Any = 0.1) -> Any:
    """IRR: the rate at which cash flows, one per period, are worth nothing today."""
    amounts = numbers_in([flows])
    if isinstance(amounts, ExcelError):
        return amounts
    guess = 0.1 if guess is None else num(guess)
    if isinstance(guess, ExcelError):
        return guess
    if guess <= -1 or not amounts or min(amounts) >= 0 or max(amounts) <= 0:
        return NUM

    def balance(rate: float) -> float:
        worth = 0.0
        for amount in reversed(amounts):
            worth = worth / (1 + rate) + amount
        return worth

    return find_rate(balance, guess)


def rate_of_return_with_reinvestment(flows: Any, finance_rate: Any, reinvest_rate: Any) -> Any:
    """MIRR: the rate of return when borrowing and reinvesting have their own rates."""
    amounts = numbers_in([flows])
    if isinstance(amounts, ExcelError):
        return amounts
    given = finance_numbers(finance_rate, reinvest_rate)
    if isinstance(given, ExcelError):
        return given
    finance_rate, reinvest_rate = given
    if not amounts or min(amounts) >= 0 or max(amounts) <= 0:
        return DIV0
    if finance_rate <= -1 or reinvest_rate <= -1:
        return NUM
    last = len(amounts) - 1
    paid = sum(a * power(1 + finance_rate, -i) for i, a in enumerate(amounts) if a < 0)
    earned = sum(a * power(1 + reinvest_rate, last - i) for i, a in enumerate(amounts) if a > 0)
    if isinstance(paid, ExcelError) or isinstance(earned, ExcelError) or paid == 0:
        return NUM
    return finite_or_error((earned / -paid) ** (1 / last) - 1)


def dated_flows(amounts: Any, dates: Any) -> Any:
    """Pairs of (amount, years since the first date), or an error. Rows that are empty are skipped."""
    if len(amounts) != len(dates):
        return NUM
    for cell in [*amounts, *dates]:
        if isinstance(cell, ExcelError):
            return cell
    pairs = [(a, d) for a, d in zip(amounts, dates) if a is not None or d is not None]
    if any(isinstance(cell, (str, bool)) for pair in pairs for cell in pair):
        return VALUE
    if not pairs:
        return NUM
    start = math.floor(pairs[0][1] or 0)
    flows = [(amount or 0, (math.floor(day or 0) - start) / 365) for amount, day in pairs]
    return NUM if start < 0 or any(years < 0 for _, years in flows) else flows


def discount_dated_cash_flows(rate: Any, amounts: Any, dates: Any) -> Any:
    """XNPV: the worth, on the first date, of cash flows on given dates."""
    rate = num(rate)
    if isinstance(rate, ExcelError):
        return rate
    flows = dated_flows(amounts, dates)
    if isinstance(flows, ExcelError):
        return flows
    if rate <= 0:  # Excel refuses these although the sum exists
        return NUM
    return finite_or_error(sum(amount * (1 + rate) ** -years for amount, years in flows))


def solve_dated_rate_of_return(amounts: Any, dates: Any, guess: Any = 0.1) -> Any:
    """XIRR: the yearly rate at which cash flows on given dates are worth nothing."""
    flows = dated_flows(amounts, dates)
    if isinstance(flows, ExcelError):
        return flows
    guess = 0.1 if guess is None else num(guess)
    if isinstance(guess, ExcelError):
        return guess
    if guess <= -1 or min(a for a, _ in flows) >= 0 or max(a for a, _ in flows) <= 0:
        return NUM
    return find_rate(lambda rate: float(sum(a * (1 + rate) ** -years for a, years in flows)), guess)


def grow_by_schedule(principal: Any, rates: Any) -> Any:
    """FVSCHEDULE: an amount after a list of growth rates, one after the other."""
    principal = num(principal)
    if isinstance(principal, ExcelError):
        return principal
    grown = float(principal)
    for rate in rates:
        if isinstance(rate, ExcelError):
            return rate
        if isinstance(rate, (str, bool)):
            return VALUE
        grown *= 1 + (rate or 0)
    return finite_or_error(grown)


def growth_rate_between(periods: Any, present: Any, future: Any) -> Any:
    """RRI: the steady growth rate that takes one amount to another."""
    given = finance_numbers(periods, present, future)
    if isinstance(given, ExcelError):
        return given
    periods, present, future = given
    if periods <= 0 or present == 0:
        return NUM
    ratio = future / present
    if ratio < 0:
        return NUM
    grown = power(ratio, 1 / periods) if ratio else 0
    return grown if isinstance(grown, ExcelError) else grown - 1


def periods_to_grow(rate: Any, present: Any, future: Any) -> Any:
    """PDURATION: how many periods one amount needs to reach another at a steady rate."""
    given = finance_numbers(rate, present, future)
    if isinstance(given, ExcelError):
        return given
    rate, present, future = given
    if rate <= 0 or present <= 0 or future <= 0:
        return NUM
    return (math.log(future) - math.log(present)) / math.log1p(rate)


def effective_from_nominal(nominal: Any, times: Any) -> Any:
    """EFFECT: the yearly rate after compounding a nominal rate several times a year."""
    given = finance_numbers(nominal, times)
    if isinstance(given, ExcelError):
        return given
    nominal, times = given[0], math.trunc(given[1])
    if nominal <= 0 or times < 1:
        return NUM
    grown = power(1 + nominal / times, times)
    return grown if isinstance(grown, ExcelError) else grown - 1


def nominal_from_effective(effective: Any, times: Any) -> Any:
    """NOMINAL: the yearly rate before compounding several times a year."""
    given = finance_numbers(effective, times)
    if isinstance(given, ExcelError):
        return given
    effective, times = given[0], math.trunc(given[1])
    if effective <= 0 or times < 1:
        return NUM
    return times * ((1 + effective) ** (1 / times) - 1)


# Depreciation.


def depreciate_straight_line(cost: Any, salvage: Any, life: Any) -> Any:
    """SLN: the same depreciation in every period."""
    given = finance_numbers(cost, salvage, life)
    if isinstance(given, ExcelError):
        return given
    cost, salvage, life = given
    return DIV0 if life == 0 else (cost - salvage) / life


def depreciate_by_year_digits(cost: Any, salvage: Any, life: Any, period: Any) -> Any:
    """SYD: depreciation in one period by the sum of the years' digits."""
    given = finance_numbers(cost, salvage, life, period)
    if isinstance(given, ExcelError):
        return given
    cost, salvage, life, period = given
    if life <= 0 or not 0 < period <= life:
        return NUM
    return (cost - salvage) * (life - period + 1) * 2 / (life * (life + 1))


def depreciate_fixed_rate(cost: Any, salvage: Any, life: Any, period: Any, months: Any = 12) -> Any:
    """DB: depreciation in one period at a fixed rate. `months` is the length of the first year."""
    given = finance_numbers(cost, salvage, life, period, months)
    if isinstance(given, ExcelError):
        return given
    cost, salvage, life = given[:3]
    period, months = math.trunc(given[3]), math.trunc(given[4])
    if cost < 0 or salvage < 0 or life <= 0 or period < 1 or not 1 <= months <= 12:
        return NUM
    if period > min(life if months == 12 else life + 1, MOST_PERIODS):
        return NUM
    if cost == 0:
        return 0
    share = salvage / cost
    kept = power(share, 1 / life) if 0 < share < math.inf else share
    if isinstance(kept, ExcelError) or kept == math.inf:
        return NUM
    rate = math.floor((1 - kept) * 1000 + 0.5) / 1000
    amount = cost * rate * months / 12
    written_off = amount
    for _ in range(2, period + 1):
        amount = (cost - written_off) * rate
        written_off += amount
    return amount * (12 - months) / 12 if period > life else amount


def depreciate_double_declining(cost: Any, salvage: Any, life: Any, period: Any, factor: Any = 2) -> Any:
    """DDB: depreciation in one period at a multiple of the straight-line rate."""
    given = finance_numbers(cost, salvage, life, period, factor)
    if isinstance(given, ExcelError):
        return given
    cost, salvage, life, period, factor = given
    if cost < 0 or salvage < 0 or life <= 0 or factor <= 0 or not 0 < period <= life:
        return NUM
    kept = 1 - min(factor / life, 1)
    before = cost * kept ** max(period - 1, 0)
    return max(before - max(before * kept, salvage), 0)


def depreciate_between(
    cost: Any, salvage: Any, life: Any, start: Any, end: Any, factor: Any = 2, no_switch: Any = False
) -> Any:
    """VDB: declining-balance depreciation from one moment to another.

    It moves to straight line once that gives more, unless `no_switch` is true.
    """
    given = finance_numbers(cost, salvage, life, start, end, factor, no_switch)
    if isinstance(given, ExcelError):
        return given
    cost, salvage, life, start, end, factor, no_switch = given
    if cost < 0 or salvage < 0 or life <= 0 or factor < 0 or not 0 <= start <= end <= life:
        return NUM
    if end > MOST_PERIODS:
        return NUM
    total, left = 0.0, float(cost)
    for period in range(math.ceil(end)):
        amount = min(left * factor / life, left - salvage)
        if not no_switch:
            amount = max(amount, (left - salvage) / max(life - period, 1))
        amount = max(amount, 0)
        left -= amount
        total += amount * max(min(end, period + 1) - max(start, period), 0)
    return total


# Dates and day counts for bonds. `basis`: 0 US 30/360, 1 actual, 2 actual/360, 3 actual/365, 4 European 30/360.


def bond_date_parts(serial: int) -> tuple[int, int, int]:
    """Year, month and day of a date number, including Excel's 29 February 1900."""
    if serial == 60:
        return 1900, 2, 29
    day = datetime.date.fromordinal(serial + (693594 if serial > 60 else 693595))
    return day.year, day.month, day.day


def bond_month_length(year: int, month: int) -> int:
    """Days in a month."""
    leap = year % 4 == 0 and (year % 100 != 0 or year % 400 == 0)
    return (31, 29 if leap else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31)[month - 1]


def shift_coupon_date(serial: int, months: int) -> int:
    """The same day some months away. The last day of a month stays the last day of its month."""
    year, month, day = bond_date_parts(serial)
    at_end = day >= bond_month_length(year, month)
    year, month = divmod(year * 12 + month - 1 + months, 12)
    length = bond_month_length(year, month + 1)
    ordinal = datetime.date(year, month + 1, length if at_end else min(day, length)).toordinal()
    return ordinal - 693594 if ordinal > 693654 else ordinal - 693595


def bond_days_between(start: int, end: int, basis: int) -> int:
    """Days from one date to another under a day-count basis."""
    if basis in (1, 2, 3):
        return end - start
    (year1, month1, day1), (year2, month2, day2) = bond_date_parts(start), bond_date_parts(end)
    if basis == 4:
        day1, day2 = min(day1, 30), min(day2, 30)
    else:
        if month1 == 2 and day1 == bond_month_length(year1, 2):
            if month2 == 2 and day2 == bond_month_length(year2, 2):
                day2 = 30
            day1 = 30
        day1 = min(day1, 30)
        if day2 == 31 and day1 == 30:
            day2 = 30
    return 360 * (year2 - year1) + 30 * (month2 - month1) + day2 - day1


def bond_days_in_year(start: int, end: int, basis: int) -> float:
    """The length of a year under a day-count basis. Basis 1 looks at the years the dates touch."""
    if basis != 1:
        return 365 if basis == 3 else 360
    (year1, month1, day1), (year2, month2, day2) = bond_date_parts(start), bond_date_parts(end)
    if year1 == year2:
        return 337 + bond_month_length(year1, 2)
    if year2 == year1 + 1 and (month2, day2) <= (month1, day1):
        leap_day = (bond_month_length(year1, 2) == 29 and month1 <= 2) or (
            bond_month_length(year2, 2) == 29 and (month2, day2) >= (2, 29)
        )
        return 366 if leap_day else 365
    lengths = [337 + bond_month_length(year, 2) for year in range(year1, year2 + 1)]
    return sum(lengths) / len(lengths)


def day_fraction(start: Any, end: Any, basis: Any) -> Any:
    """The part of a year between two dates, or #NUM! unless start < end and the basis is 0 to 4."""
    start, end, basis = math.floor(start), math.floor(end), math.trunc(basis)
    if not 0 <= start < end <= 2958465 or not 0 <= basis <= 4:
        return NUM
    return bond_days_between(start, end, basis) / bond_days_in_year(start, end, basis)


class CouponPeriod(NamedTuple):
    """The coupon period of a bond in which it is bought. Fields named `days` depend on the basis."""

    coupons_left: int
    previous: int
    following: int
    days: float
    days_before: int
    days_after: float


def coupon_period(settlement: Any, maturity: Any, frequency: Any, basis: Any) -> Any:
    """Where a purchase date falls between the coupons of a bond, or an error."""
    given = finance_numbers(settlement, maturity, frequency, basis)
    if isinstance(given, ExcelError):
        return given
    settlement, maturity = math.floor(given[0]), math.floor(given[1])
    frequency, basis = math.trunc(given[2]), math.trunc(given[3])
    if frequency not in (1, 2, 4) or not 0 <= basis <= 4 or not 0 <= settlement < maturity <= 2958465:
        return NUM
    (year1, month1, _), (year2, month2, _) = bond_date_parts(settlement), bond_date_parts(maturity)
    step = 12 // frequency
    left = ((year2 - year1) * 12 + month2 - month1) // step
    if shift_coupon_date(maturity, -left * step) > settlement:
        left += 1
    previous = shift_coupon_date(maturity, -left * step)
    following = shift_coupon_date(maturity, -(left - 1) * step)
    days = following - previous if basis == 1 else (365 if basis == 3 else 360) / frequency
    before = bond_days_between(previous, settlement, basis)
    after = days - before if basis == 0 else bond_days_between(settlement, following, basis)
    return CouponPeriod(left, previous, following, days, before, after)


def coupons_left(settlement: Any, maturity: Any, frequency: Any, basis: Any = 0) -> Any:
    """COUPNUM: how many coupons are still to be paid."""
    period = coupon_period(settlement, maturity, frequency, basis)
    return period if isinstance(period, ExcelError) else period.coupons_left


def coupon_date_before(settlement: Any, maturity: Any, frequency: Any, basis: Any = 0) -> Any:
    """COUPPCD: the last coupon date on or before the purchase, as a date number."""
    period = coupon_period(settlement, maturity, frequency, basis)
    if isinstance(period, ExcelError):
        return period
    return period.previous if period.previous >= 0 else NUM


def coupon_date_after(settlement: Any, maturity: Any, frequency: Any, basis: Any = 0) -> Any:
    """COUPNCD: the first coupon date after the purchase, as a date number."""
    period = coupon_period(settlement, maturity, frequency, basis)
    return period if isinstance(period, ExcelError) else period.following


def coupon_days(settlement: Any, maturity: Any, frequency: Any, basis: Any = 0) -> Any:
    """COUPDAYS: the length of the coupon period that contains the purchase."""
    period = coupon_period(settlement, maturity, frequency, basis)
    return period if isinstance(period, ExcelError) else period.days


def coupon_days_before(settlement: Any, maturity: Any, frequency: Any, basis: Any = 0) -> Any:
    """COUPDAYBS: days from the start of the coupon period to the purchase."""
    period = coupon_period(settlement, maturity, frequency, basis)
    return period if isinstance(period, ExcelError) else period.days_before


def coupon_days_after(settlement: Any, maturity: Any, frequency: Any, basis: Any = 0) -> Any:
    """COUPDAYSNC: days from the purchase to the next coupon."""
    period = coupon_period(settlement, maturity, frequency, basis)
    return period if isinstance(period, ExcelError) else period.days_after


# Bonds. Prices are per 100 of face value and leave out the interest already earned.


def discounted_bond(
    period: CouponPeriod, coupon: float, yield_per_period: float, redemption: float
) -> tuple[float, float]:
    """What a bond's payments are worth, and the same with each weighted by its wait in periods."""
    wait = 1 - period.days_before / period.days
    worth = weighted = 0.0
    for k in range(period.coupons_left):
        paid = coupon + (redemption if k == period.coupons_left - 1 else 0)
        value = paid * (1 + yield_per_period) ** -(k + wait)
        worth += value
        weighted += value * (k + wait)
    return worth, weighted


def clean_bond_price(
    period: CouponPeriod, coupon: float, yield_per_period: float, redemption: float
) -> float:
    """The price of a bond without earned interest. The last period uses simple interest."""
    held = period.days_before / period.days
    if period.coupons_left == 1:
        return (redemption + coupon) / (1 + yield_per_period * (1 - held)) - coupon * held
    return discounted_bond(period, coupon, yield_per_period, redemption)[0] - coupon * held


def bond_price_from_yield(
    settlement: Any, maturity: Any, rate: Any, yearly_yield: Any, redemption: Any, frequency: Any,
    basis: Any = 0,
) -> Any:  # fmt: skip
    """PRICE: the price of a bond that pays regular interest."""
    given = finance_numbers(settlement, maturity, rate, yearly_yield, redemption, frequency, basis)
    if isinstance(given, ExcelError):
        return given
    settlement, maturity, rate, yearly_yield, redemption, frequency, basis = given
    period = coupon_period(settlement, maturity, frequency, basis)
    if isinstance(period, ExcelError):
        return period
    if rate < 0 or yearly_yield < 0 or redemption <= 0:
        return NUM
    times = math.trunc(frequency)
    return clean_bond_price(period, 100 * rate / times, yearly_yield / times, redemption)


def bond_yield_from_price(
    settlement: Any, maturity: Any, rate: Any, bond_price: Any, redemption: Any, frequency: Any,
    basis: Any = 0,
) -> Any:  # fmt: skip
    """YIELD: the yearly yield of a bond that pays regular interest, found step by step."""
    given = finance_numbers(settlement, maturity, rate, bond_price, redemption, frequency, basis)
    if isinstance(given, ExcelError):
        return given
    settlement, maturity, rate, bond_price, redemption, frequency, basis = given
    period = coupon_period(settlement, maturity, frequency, basis)
    if isinstance(period, ExcelError):
        return period
    if rate < 0 or bond_price <= 0 or redemption <= 0:
        return NUM
    times = math.trunc(frequency)
    coupon = 100 * rate / times
    if period.coupons_left == 1:
        held = period.days_before / period.days
        if held >= 1:
            return DIV0
        return ((redemption + coupon) / (bond_price + coupon * held) - 1) * times / (1 - held)
    found = find_rate(lambda y: clean_bond_price(period, coupon, y, redemption) - bond_price, rate / times)
    return found if isinstance(found, ExcelError) else found * times


def bond_duration(
    settlement: Any, maturity: Any, coupon: Any, yearly_yield: Any, frequency: Any, basis: Any = 0
) -> Any:
    """DURATION: the average wait in years for a bond's payments, weighted by what they are worth."""
    given = finance_numbers(settlement, maturity, coupon, yearly_yield, frequency, basis)
    if isinstance(given, ExcelError):
        return given
    settlement, maturity, coupon, yearly_yield, frequency, basis = given
    period = coupon_period(settlement, maturity, frequency, basis)
    if isinstance(period, ExcelError):
        return period
    if coupon < 0 or yearly_yield < 0:
        return NUM
    times = math.trunc(frequency)
    worth, weighted = discounted_bond(period, 100 * coupon / times, yearly_yield / times, 100)
    return weighted / worth / times


def modified_bond_duration(
    settlement: Any, maturity: Any, coupon: Any, yearly_yield: Any, frequency: Any, basis: Any = 0
) -> Any:
    """MDURATION: how much a bond's price moves, in relation to its size, when the yield changes."""
    duration = bond_duration(settlement, maturity, coupon, yearly_yield, frequency, basis)
    if isinstance(duration, ExcelError):
        return duration
    return duration / (1 + num(yearly_yield) / math.trunc(num(frequency)))


def interest_accrued(
    issue: Any, first_interest: Any, settlement: Any, rate: Any, par: Any, frequency: Any,
    basis: Any = 0, from_issue: Any = True,
) -> Any:  # fmt: skip
    """ACCRINT: the interest earned so far on a bond that pays regular interest."""
    par = 1000 if par is None else par
    given = finance_numbers(issue, first_interest, settlement, rate, par, frequency, basis, from_issue)
    if isinstance(given, ExcelError):
        return given
    issue, first_interest, settlement = (math.floor(day) for day in given[:3])
    rate, par, frequency, basis, from_issue = given[3:]
    times, basis = math.trunc(frequency), math.trunc(basis)
    if rate <= 0 or par <= 0 or times not in (1, 2, 4) or not 0 <= basis <= 4:
        return NUM
    if not 0 <= issue < settlement <= 2958465 or not 0 <= first_interest <= 2958465:
        return NUM
    start = first_interest if not from_issue and settlement > first_interest else issue
    if basis != 1:
        return (
            par
            * rate
            * bond_days_between(start, settlement, basis)
            / bond_days_in_year(start, settlement, basis)
        )
    # With actual days, add up the part of every coupon period the bond was held.
    step = 12 // times
    number = 0
    while shift_coupon_date(first_interest, number * step) < settlement:
        number += 1
    periods = 0.0
    end = settlement
    while end > start:
        number -= 1
        opens = shift_coupon_date(first_interest, number * step)
        closes = shift_coupon_date(first_interest, (number + 1) * step)
        periods += (min(end, closes) - max(start, opens)) / (closes - opens) if opens < end else 0
        end = min(end, max(start, opens))
    return par * rate / times * periods


def interest_accrued_at_maturity(
    issue: Any, maturity: Any, rate: Any, par: Any = 1000, basis: Any = 0
) -> Any:
    """ACCRINTM: the interest earned on a bond that pays it all at the end."""
    par = 1000 if par is None else par
    given = finance_numbers(issue, maturity, rate, par, basis)
    if isinstance(given, ExcelError):
        return given
    issue, maturity, rate, par, basis = given
    years = day_fraction(issue, maturity, basis)
    if isinstance(years, ExcelError) or rate <= 0 or par <= 0:
        return NUM
    return par * rate * years


def discount_rate_of(settlement: Any, maturity: Any, bond_price: Any, redemption: Any, basis: Any = 0) -> Any:
    """DISC: the yearly discount rate of a security sold below its redemption value."""
    given = finance_numbers(settlement, maturity, bond_price, redemption, basis)
    if isinstance(given, ExcelError):
        return given
    settlement, maturity, bond_price, redemption, basis = given
    years = day_fraction(settlement, maturity, basis)
    if isinstance(years, ExcelError) or bond_price <= 0 or redemption <= 0:
        return NUM
    return (redemption - bond_price) / redemption / years if years else DIV0


def simple_interest_rate(
    settlement: Any, maturity: Any, invested: Any, redemption: Any, basis: Any = 0
) -> Any:
    """INTRATE and YIELDDISC: the yearly simple interest earned on an amount held to maturity."""
    given = finance_numbers(settlement, maturity, invested, redemption, basis)
    if isinstance(given, ExcelError):
        return given
    settlement, maturity, invested, redemption, basis = given
    years = day_fraction(settlement, maturity, basis)
    if isinstance(years, ExcelError) or invested <= 0 or redemption <= 0:
        return NUM
    return (redemption - invested) / invested / years if years else DIV0


def received_at_maturity(settlement: Any, maturity: Any, invested: Any, discount: Any, basis: Any = 0) -> Any:
    """RECEIVED: what a fully invested security pays at maturity."""
    given = finance_numbers(settlement, maturity, invested, discount, basis)
    if isinstance(given, ExcelError):
        return given
    settlement, maturity, invested, discount, basis = given
    years = day_fraction(settlement, maturity, basis)
    if isinstance(years, ExcelError) or invested <= 0 or discount <= 0 or discount * years >= 1:
        return NUM
    return invested / (1 - discount * years)


def price_with_discount(
    settlement: Any, maturity: Any, discount: Any, redemption: Any, basis: Any = 0
) -> Any:
    """PRICEDISC: the price of a security that pays no interest and is sold at a discount."""
    given = finance_numbers(settlement, maturity, discount, redemption, basis)
    if isinstance(given, ExcelError):
        return given
    settlement, maturity, discount, redemption, basis = given
    years = day_fraction(settlement, maturity, basis)
    if isinstance(years, ExcelError) or discount <= 0 or redemption <= 0:
        return NUM
    return redemption * (1 - discount * years)


def years_to_maturity(settlement: Any, maturity: Any, issue: Any, basis: Any) -> Any:
    """Years from issue to maturity, issue to purchase and purchase to maturity, or #NUM!."""
    settlement, maturity, issue, basis = (math.floor(n) for n in (settlement, maturity, issue, basis))
    if not 0 <= issue <= settlement < maturity <= 2958465 or not 0 <= basis <= 4:
        return NUM
    year = bond_days_in_year(issue, settlement, basis)
    pairs = ((issue, maturity), (issue, settlement), (settlement, maturity))
    return tuple(bond_days_between(start, end, basis) / year for start, end in pairs)


def price_with_interest_at_maturity(
    settlement: Any, maturity: Any, issue: Any, rate: Any, yearly_yield: Any, basis: Any = 0
) -> Any:
    """PRICEMAT: the price of a security that pays all its interest at maturity."""
    given = finance_numbers(settlement, maturity, issue, rate, yearly_yield, basis)
    if isinstance(given, ExcelError):
        return given
    settlement, maturity, issue, rate, yearly_yield, basis = given
    years = years_to_maturity(settlement, maturity, issue, basis)
    if isinstance(years, ExcelError) or rate < 0 or yearly_yield < 0:
        return NUM
    whole, earned, ahead = years
    return 100 * ((1 + whole * rate) / (1 + ahead * yearly_yield) - earned * rate)


def yield_with_interest_at_maturity(
    settlement: Any, maturity: Any, issue: Any, rate: Any, bond_price: Any, basis: Any = 0
) -> Any:
    """YIELDMAT: the yearly yield of a security that pays all its interest at maturity."""
    given = finance_numbers(settlement, maturity, issue, rate, bond_price, basis)
    if isinstance(given, ExcelError):
        return given
    settlement, maturity, issue, rate, bond_price, basis = given
    years = years_to_maturity(settlement, maturity, issue, basis)
    if isinstance(years, ExcelError) or rate < 0 or bond_price <= 0:
        return NUM
    whole, earned, ahead = years
    return ((1 + whole * rate) / (bond_price / 100 + earned * rate) - 1) / ahead if ahead else DIV0


# Treasury bills, quoted on a year of 360 days.


def treasury_bill_days(settlement: Any, maturity: Any) -> Any:
    """Days a treasury bill still runs, or #NUM! unless that is from one day to one year."""
    settlement, maturity = math.floor(settlement), math.floor(maturity)
    if not 0 <= settlement < maturity <= 2958465 or maturity > shift_coupon_date(settlement, 12):
        return NUM
    return maturity - settlement


def treasury_bill_price(settlement: Any, maturity: Any, discount: Any) -> Any:
    """TBILLPRICE: the price of a treasury bill per 100 of face value."""
    given = finance_numbers(settlement, maturity, discount)
    if isinstance(given, ExcelError):
        return given
    settlement, maturity, discount = given
    days = treasury_bill_days(settlement, maturity)
    if isinstance(days, ExcelError) or discount <= 0:
        return NUM
    worth = 100 * (1 - discount * days / 360)
    return worth if worth >= 0 else NUM


def treasury_bill_yield(settlement: Any, maturity: Any, bill_price: Any) -> Any:
    """TBILLYIELD: the yield of a treasury bill bought at a price."""
    given = finance_numbers(settlement, maturity, bill_price)
    if isinstance(given, ExcelError):
        return given
    settlement, maturity, bill_price = given
    days = treasury_bill_days(settlement, maturity)
    if isinstance(days, ExcelError) or bill_price <= 0:
        return NUM
    return (100 - bill_price) / bill_price * 360 / days


def treasury_bill_bond_yield(settlement: Any, maturity: Any, discount: Any) -> Any:
    """TBILLEQ: a treasury bill's yield stated as that of a bond paying interest twice a year."""
    given = finance_numbers(settlement, maturity, discount)
    if isinstance(given, ExcelError):
        return given
    settlement, maturity, discount = given
    days = treasury_bill_days(settlement, maturity)
    if isinstance(days, ExcelError) or discount <= 0 or discount * days >= 360:
        return NUM
    if days <= 182:
        return 365 * discount / (360 - discount * days)
    # A bond would pay interest once before the bill ends, so that interest is reinvested.
    years = days / (366 if days > 365 else 365)
    bill_price = 1 - discount * days / 360
    root = math.sqrt(years**2 - (2 * years - 1) * (1 - 1 / bill_price))
    return 2 * (root - years) / (2 * years - 1)


# Prices written in fractions: 1.02 means 1 and 2/16 when the fraction is 16.


def fraction_scale(fraction: float) -> Any:
    """The denominator, and the power of ten its numerator is written with, or an error."""
    if fraction < 0:
        return NUM
    denominator = math.trunc(fraction)
    return DIV0 if denominator == 0 else (denominator, 10 ** math.ceil(math.log10(denominator)))


def fraction_price_to_decimal(quoted: Any, fraction: Any) -> Any:
    """DOLLARDE: 1.02 in sixteenths becomes 1.125."""
    given = finance_numbers(quoted, fraction)
    if isinstance(given, ExcelError):
        return given
    scale = fraction_scale(given[1])
    if isinstance(scale, ExcelError):
        return scale
    part, whole = math.modf(given[0])
    return whole + part * scale[1] / scale[0]


def decimal_price_to_fraction(decimal: Any, fraction: Any) -> Any:
    """DOLLARFR: 1.125 becomes 1.02 in sixteenths."""
    given = finance_numbers(decimal, fraction)
    if isinstance(given, ExcelError):
        return given
    scale = fraction_scale(given[1])
    if isinstance(scale, ExcelError):
        return scale
    part, whole = math.modf(given[0])
    return whole + part * scale[0] / scale[1]


EXCEL = {
    "PMT": spec("loan_payment", "value value value value value", least=3),
    "PPMT": spec("principal_in_payment", "value value value value value value", least=4),
    "IPMT": spec("interest_in_payment", "value value value value value value", least=4),
    "NPV": spec("discount_cash_flows", "value line", repeat=1, least=2),
    "IRR": spec("solve_rate_of_return", "line value", least=1),
    "XNPV": spec("discount_dated_cash_flows", "value line line"),
    "XIRR": spec("solve_dated_rate_of_return", "line line value", least=2),
    "MIRR": spec("rate_of_return_with_reinvestment", "line value value"),
    "PV": spec("present_value_of", "value value value value value", least=3),
    "FV": spec("future_value_of", "value value value value value", least=3),
    "NPER": spec("periods_to_repay", "value value value value value", least=3),
    "RATE": spec("solve_loan_rate", "value value value value value value", least=3),
    "CUMIPMT": spec("interest_between", "value value value value value value"),
    "CUMPRINC": spec("principal_between", "value value value value value value"),
    "ISPMT": spec("interest_with_level_principal", "value value value value"),
    "FVSCHEDULE": spec("grow_by_schedule", "value line"),
    "RRI": spec("growth_rate_between", "value value value"),
    "PDURATION": spec("periods_to_grow", "value value value"),
    "EFFECT": spec("effective_from_nominal", "value value"),
    "NOMINAL": spec("nominal_from_effective", "value value"),
    "SLN": spec("depreciate_straight_line", "value value value"),
    "SYD": spec("depreciate_by_year_digits", "value value value value"),
    "DB": spec("depreciate_fixed_rate", "value value value value value", least=4),
    "DDB": spec("depreciate_double_declining", "value value value value value", least=4),
    "VDB": spec("depreciate_between", "value value value value value value value", least=5),
    "COUPNUM": spec("coupons_left", "value value value value", least=3),
    "COUPPCD": spec("coupon_date_before", "value value value value", least=3),
    "COUPNCD": spec("coupon_date_after", "value value value value", least=3),
    "COUPDAYS": spec("coupon_days", "value value value value", least=3),
    "COUPDAYBS": spec("coupon_days_before", "value value value value", least=3),
    "COUPDAYSNC": spec("coupon_days_after", "value value value value", least=3),
    "PRICE": spec("bond_price_from_yield", "value value value value value value value", least=6),
    "YIELD": spec("bond_yield_from_price", "value value value value value value value", least=6),
    "DURATION": spec("bond_duration", "value value value value value value", least=5),
    "MDURATION": spec("modified_bond_duration", "value value value value value value", least=5),
    "ACCRINT": spec("interest_accrued", "value value value value value value value value", least=6),
    "ACCRINTM": spec("interest_accrued_at_maturity", "value value value value value", least=3),
    "DISC": spec("discount_rate_of", "value value value value value", least=4),
    "INTRATE": spec("simple_interest_rate", "value value value value value", least=4),
    "YIELDDISC": spec("simple_interest_rate", "value value value value value", least=4),
    "RECEIVED": spec("received_at_maturity", "value value value value value", least=4),
    "PRICEDISC": spec("price_with_discount", "value value value value value", least=4),
    "PRICEMAT": spec("price_with_interest_at_maturity", "value value value value value value", least=5),
    "YIELDMAT": spec("yield_with_interest_at_maturity", "value value value value value value", least=5),
    "TBILLEQ": spec("treasury_bill_bond_yield", "value value value"),
    "TBILLPRICE": spec("treasury_bill_price", "value value value"),
    "TBILLYIELD": spec("treasury_bill_yield", "value value value"),
    "DOLLARDE": spec("fraction_price_to_decimal", "value value"),
    "DOLLARFR": spec("decimal_price_to_fraction", "value value"),
}
