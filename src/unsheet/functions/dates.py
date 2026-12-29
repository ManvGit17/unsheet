"""Date and time functions. A date is Excel's serial number: 1 is 1 January 1900.

Excel believes 1900 was a leap year, so serial 60 is 29 February 1900, a day that never was.
Serial 0 shows as "January 0, 1900".
"""

from __future__ import annotations

import datetime
import math
import re
from typing import Any

from .core import NUM, VALUE, ExcelError, num, text_to_number, truth
from .logic import problem_in, whole_number
from .spec import spec

LAST_DAY = 2958465  # 31 December 9999
MONTH_NAMES = (
    "January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
    "November", "December",
)  # fmt: skip


def today() -> Any:
    """TODAY as an Excel date number."""
    return (datetime.date.today() - datetime.date(1899, 12, 30)).days


def now() -> Any:
    """NOW as an Excel date number with the time as its fraction."""
    return (datetime.datetime.now() - datetime.datetime(1899, 12, 30)) / datetime.timedelta(days=1)


def calendar_day(day: int) -> tuple[int, int, int]:
    """Year, month and day of an Excel date number between 0 and LAST_DAY."""
    if day == 0:
        return 1900, 1, 0
    if day == 60:
        return 1900, 2, 29
    found = datetime.date(1899, 12, 31 if day < 60 else 30) + datetime.timedelta(days=day)
    return found.year, found.month, found.day


def day_number(year: int, month: int, day: int) -> Any:
    """The Excel date number of a day. Months and days that run over carry on, as in DATE."""
    year, month = year + (month - 1) // 12, (month - 1) % 12 + 1
    if not 1 <= year <= 9999:
        return NUM
    leap_day_passed = (year, month) > (1900, 2)
    start = datetime.date(year, month, 1) - datetime.date(1899, 12, 30 if leap_day_passed else 31)
    serial = start.days + day - 1
    return serial if 0 <= serial <= LAST_DAY else NUM


def month_length(year: int, month: int) -> int:
    """How many days a month has, counting Excel's 29 February 1900."""
    if month == 2:
        return 29 if year == 1900 or (year % 4 == 0 and year % 100 != 0) or year % 400 == 0 else 28
    return 30 if month in (4, 6, 9, 11) else 31


def time_from_text(value: str) -> Any:
    """The day fraction of a text such as "14:30", "2:30:15 PM" or "9 am"; more than 1 after 24:00."""
    match = re.fullmatch(r"(\d{1,4})(?::(\d{1,2}))?(?::(\d{1,2}))?(\.\d*)?\s*([AaPp])?[Mm]?", value.strip())
    if not match or bool(match[5]) != value.strip()[-1:].lower().endswith("m"):
        return VALUE
    hours, minutes, seconds = int(match[1]), int(match[2] or 0), int(match[3] or 0)
    part = float(f"0{match[4]}0") if match[4] else 0.0
    if (match[2] is None and not match[5]) or (match[4] and match[2] is None):
        return VALUE
    if match[4] and match[3] is None:
        hours, minutes, seconds = 0, hours, minutes  # "5:30.5" is five and a half minutes
    if seconds > 59 or (minutes > 59 and hours):
        return VALUE
    if match[5]:
        if hours > 12:
            return VALUE
        hours = hours % 12 + (12 if match[5] in "Pp" else 0)
    return (hours * 3600 + minutes * 60 + seconds + part) / 86400


def full_year(digits: str) -> int:
    """Two-digit years: 00 to 29 are 2000 to 2029, 30 to 99 are 1930 to 1999."""
    year = int(digits)
    if len(digits) > 2:
        return year
    return year + (2000 if year < 30 else 1900)


def month_from_name(name: str) -> int:
    """1 to 12 for a month name or its first three letters, else 0."""
    name = name.lower()
    names = [m.lower() for m in MONTH_NAMES]
    if name in names:
        return names.index(name) + 1
    if name == "sept":
        return 9
    return next((i for i, m in enumerate(names, 1) if name == m[:3]), 0)


def date_from_text(value: str) -> Any:
    """The date number of a text such as "1/31/2001", "31-Jan-2001", "2001-01-31" or "January 31, 2001".

    Reads month/day/year, as American Excel does. A text without a year means this year.
    """
    words = value.strip()
    year = ""
    if m := re.fullmatch(r"(\d{4})([/-])(\d{1,2})\2(\d{1,2})", words):
        year, month, day = m[1], int(m[3]), int(m[4])
    elif m := re.fullmatch(r"(\d{1,2})([/-])(\d{1,2})(?:[/-](\d{4}|\d{1,2}))?", words):
        month, day, year = int(m[1]), int(m[3]), m[4] or ""
        if not year and day > 31:
            month, day, year = month, 1, m[3]
    elif m := re.fullmatch(r"(\d{1,2})[/-](\d{4})", words):
        month, day, year = int(m[1]), 1, m[2]
    elif m := re.fullmatch(r"(\d{1,2})[\s/-]*([A-Za-z]{3,9})\.?(?:[\s,/-]*(\d{4}|\d{1,2}))?", words):
        month, day, year = month_from_name(m[2]), int(m[1]), m[3] or ""
    elif m := re.fullmatch(r"([A-Za-z]{3,9})\.?[\s/-]*(\d{1,2})(?:\s*,\s*|\s+|[/-])(\d{4}|\d{2})", words):
        month, day, year = month_from_name(m[1]), int(m[2]), m[3]
    elif m := re.fullmatch(r"([A-Za-z]{3,9})\.?[\s,/-]*(\d{4}|\d{1,2})", words):
        month, day = month_from_name(m[1]), int(m[2])
        if len(m[2]) == 4 or day > 31:
            day, year = 1, m[2]
    else:
        return VALUE
    if year:
        full = full_year(year)
    else:
        this_year = year_of(today())
        if isinstance(this_year, ExcelError):
            return this_year
        full = this_year
    if not 1 <= month <= 12 or full < 1900 or not 1 <= day <= month_length(full, month):
        return VALUE
    return day_number(full, month, day)


def moment_from_text(value: str) -> Any:
    """The date number, with the time as its fraction, of a text holding a date, a time or both."""
    words = value.strip()
    clock = time_from_text(words)
    if not isinstance(clock, ExcelError):
        return clock
    day = date_from_text(words)
    if day is not VALUE:
        return day
    # Try "date time": the time starts at the last word, or the one before it for "2:30 PM".
    for m in re.finditer(r"\s+", words):
        day, clock = date_from_text(words[: m.start()]), time_from_text(words[m.end() :])
        if not isinstance(clock, ExcelError) and day is not VALUE:
            return day + clock
    return VALUE


def moment(value: Any) -> Any:
    """Read a cell as a date with its time: a number, or a text such as "1/31/2001"."""
    if isinstance(value, str):
        number = text_to_number(value)
        value = moment_from_text(value) if isinstance(number, ExcelError) else number
    number = num(value)
    if isinstance(number, ExcelError):
        return number
    return number if 0 <= number < LAST_DAY + 1 else NUM


def date_number(value: Any) -> Any:
    """Read a cell as a date and drop the time of day."""
    number = moment(value)
    return number if isinstance(number, ExcelError) else math.floor(number)


def strict_date(value: Any) -> Any:
    """Like date_number, for the functions that refuse TRUE and FALSE."""
    return VALUE if isinstance(value, bool) else date_number(value)


def make_date(year: Any, month: Any, day: Any) -> Any:
    """DATE: month 13 is January of the next year, day 0 is the last day of the month before."""
    year, month, day = whole_number(year), whole_number(month), whole_number(day)
    if (problem := problem_in(year, month, day)) is not None:
        return problem
    if not 0 <= year <= 9999:
        return NUM
    return day_number(year + 1900 if year < 1900 else year, month, day)


def year_of(value: Any) -> Any:
    """YEAR of a date."""
    day = date_number(value)
    return day if isinstance(day, ExcelError) else calendar_day(day)[0]


def month_of(value: Any) -> Any:
    """MONTH of a date, 1 to 12."""
    day = date_number(value)
    return day if isinstance(day, ExcelError) else calendar_day(day)[1]


def day_of_month(value: Any) -> Any:
    """DAY of a date, 1 to 31."""
    day = date_number(value)
    return day if isinstance(day, ExcelError) else calendar_day(day)[2]


def day_of_week(value: Any, numbering: Any = 1) -> Any:
    """WEEKDAY: 1 is Sunday unless `numbering` picks another first day."""
    day, numbering = date_number(value), whole_number(numbering)
    if (problem := problem_in(day, numbering)) is not None:
        return problem
    if numbering == 3:
        return (day - 2) % 7
    first_day = {1: 1, 2: 2, 11: 2, 12: 3, 13: 4, 14: 5, 15: 6, 16: 7, 17: 1}.get(numbering)
    return NUM if first_day is None else (day - first_day) % 7 + 1


def last_day_of_month(value: Any, months: Any = 0) -> Any:
    """EOMONTH: the last day of the month that is `months` after this date."""
    day, months = strict_date(value), whole_number(months)
    if (problem := problem_in(day, months)) is not None:
        return problem
    year, month, _ = calendar_day(day)
    return day_number(year, month + months + 1, 0)


def add_months(value: Any, months: Any) -> Any:
    """EDATE: the same day of the month, `months` later, or that month's last day if it is shorter."""
    day, months = strict_date(value), whole_number(months)
    if (problem := problem_in(day, months)) is not None:
        return problem
    year, month, day_in_month = calendar_day(day)
    year, month = year + (month + months - 1) // 12, (month + months - 1) % 12 + 1
    return day_number(year, month, min(day_in_month, month_length(year, month)))


def seconds_of_day(value: Any) -> Any:
    """The time of day of a date number, in seconds, to the nearest second."""
    number = moment(value)
    return number if isinstance(number, ExcelError) else math.floor(number % 1 * 86400 + 0.5) % 86400


def hour_of(value: Any) -> Any:
    """HOUR of a time, 0 to 23."""
    seconds = seconds_of_day(value)
    return seconds if isinstance(seconds, ExcelError) else seconds // 3600


def minute_of(value: Any) -> Any:
    """MINUTE of a time, 0 to 59."""
    seconds = seconds_of_day(value)
    return seconds if isinstance(seconds, ExcelError) else seconds // 60 % 60


def second_of(value: Any) -> Any:
    """SECOND of a time, 0 to 59."""
    seconds = seconds_of_day(value)
    return seconds if isinstance(seconds, ExcelError) else seconds % 60


def make_time(hours: Any, minutes: Any, seconds: Any) -> Any:
    """TIME: a time of day as a fraction of a day. 25 hours is 1 o'clock."""
    hours, minutes, seconds = whole_number(hours), whole_number(minutes), whole_number(seconds)
    if (problem := problem_in(hours, minutes, seconds)) is not None:
        return problem
    elapsed = hours * 3600 + minutes * 60 + seconds
    if elapsed < 0 or max(hours, minutes, seconds) > 32767:
        return NUM
    return elapsed % 86400 / 86400


def date_in_text(value: Any) -> Any:
    """DATEVALUE: the date number of a date written as text."""
    if isinstance(value, ExcelError):
        return value
    found = moment_from_text(value) if isinstance(value, str) else VALUE
    return found if isinstance(found, ExcelError) else math.floor(found)


def time_in_text(value: Any) -> Any:
    """TIMEVALUE: the day fraction of a time written as text."""
    if isinstance(value, ExcelError):
        return value
    found = moment_from_text(value) if isinstance(value, str) else VALUE
    return found if isinstance(found, ExcelError) else found % 1


def days_between(end: Any, start: Any) -> Any:
    """DAYS from start to end."""
    end, start = date_number(end), date_number(start)
    problem = problem_in(end, start)
    return end - start if problem is None else problem


def days_between_360(start: Any, end: Any, european: Any = False) -> Any:
    """DAYS360: days between two dates in a year of twelve 30-day months."""
    start, end, european = date_number(start), date_number(end), truth(european)
    if (problem := problem_in(start, end, european)) is not None:
        return problem
    (year1, month1, day1), (year2, month2, day2) = calendar_day(start), calendar_day(end)
    if european:
        day1, day2 = min(day1, 30), min(day2, 30)
    else:
        if day1 == month_length(year1, month1):
            day1 = 30
        if day2 == 31 and day1 >= 30:
            day2 = 30
    return (year2 - year1) * 360 + (month2 - month1) * 30 + day2 - day1


def year_fraction(start: Any, end: Any, basis: Any = 0) -> Any:
    """YEARFRAC: the part of a year between two dates.

    basis 0: 30-day months (US), 1: real days / real year length, 2: real days / 360,
    3: real days / 365, 4: 30-day months (European).
    """
    start, end, basis = strict_date(start), strict_date(end), whole_number(basis)
    if (problem := problem_in(start, end, basis)) is not None:
        return problem
    if not 0 <= basis <= 4:
        return NUM
    start, end = min(start, end), max(start, end)
    if basis == 1:
        return (end - start) / average_year_length(start, end)
    if basis in (2, 3):
        return (end - start) / (360 if basis == 2 else 365)
    (year1, month1, day1), (year2, month2, day2) = calendar_day(start), calendar_day(end)
    if basis == 4:
        day1, day2 = min(day1, 30), min(day2, 30)
    else:
        starts_at_end_of_february = month1 == 2 and day1 == month_length(year1, 2)
        if starts_at_end_of_february and month2 == 2 and day2 == month_length(year2, 2):
            day2 = 30
        if day2 == 31 and day1 >= 30:
            day2 = 30
        if day1 == 31 or starts_at_end_of_february:
            day1 = 30
    return ((year2 - year1) * 360 + (month2 - month1) * 30 + day2 - day1) / 360


def average_year_length(start: int, end: int) -> float:
    """The year length YEARFRAC divides by with basis 1."""
    (year1, month1, day1), (year2, month2, day2) = calendar_day(start), calendar_day(end)
    if year1 == year2:
        return 337 + month_length(year1, 2)
    if year2 == year1 + 1 and (month1, day1) >= (month2, day2):
        # Up to a year apart: 366 days if a 29 February lies between them.
        leap_days = [day_number(y, 2, 29) for y in (year1, year2) if month_length(y, 2) == 29]
        return 366 if any(start <= leap_day <= end for leap_day in leap_days) else 365
    days = sum(337 + month_length(y, 2) for y in range(year1, year2 + 1))
    return days / (year2 - year1 + 1)


def difference_in(start: Any, end: Any, unit: Any) -> Any:
    """DATEDIF: whole years "Y", months "M" or days "D" between two dates.

    "YM" ignores the years, "MD" the years and months, "YD" the years, but in days.
    """
    start, end = date_number(start), date_number(end)
    if (problem := problem_in(start, end, unit)) is not None:
        return problem
    unit = unit.upper() if isinstance(unit, str) else ""
    if start > end or unit not in ("Y", "M", "D", "YM", "MD", "YD"):
        return NUM
    (year1, month1, day1), (year2, month2, day2) = calendar_day(start), calendar_day(end)
    months = (year2 - year1) * 12 + month2 - month1 - (day2 < day1)
    if unit == "D":
        return end - start
    if unit in ("Y", "M", "YM"):
        return {"Y": months // 12, "M": months, "YM": months % 12}[unit]
    if unit == "MD":
        # Excel borrows the length of the month before the end date, even when that is too short.
        borrowed = month_length(year2, month2 - 1) if month2 > 1 else 31
        return day2 - day1 + (borrowed if day2 < day1 else 0)
    same_year = day_number(year1 + ((month2, day2) < (month1, day1)), month2, day2)
    return same_year if isinstance(same_year, ExcelError) else same_year - start


def free_weekdays(weekend: Any) -> Any:
    """Which weekdays are free, Monday first: from Excel's weekend number or a text like "0000011"."""
    if isinstance(weekend, str):
        if len(weekend) != 7 or weekend.strip("01"):
            return VALUE
        return [mark == "1" for mark in weekend]
    number = whole_number(1 if weekend is None else weekend)
    if isinstance(number, ExcelError):
        return number
    if 1 <= number <= 7:
        free = {(number + 4) % 7, (number + 5) % 7}
    elif 11 <= number <= 17:
        free = {(number - 12) % 7}
    else:
        return NUM
    return [weekday in free for weekday in range(7)]


def working_holidays(holidays: Any, resting: list[bool]) -> Any:
    """The holidays that fall on a working day, as a set of date numbers, or the first error."""
    found = set()
    for holiday in holidays if isinstance(holidays, list) else [holidays]:
        if holiday is None:
            continue
        day = date_number(holiday)
        if isinstance(day, ExcelError):
            return day
        if not resting[(day - 2) % 7]:
            found.add(day)
    return found


def workdays_between(start: Any, end: Any, holidays: Any = None) -> Any:
    """NETWORKDAYS: working days from start to end, both counted, without weekends and holidays."""
    return workdays_between_custom(start, end, 1, holidays)


def workdays_between_custom(start: Any, end: Any, weekend: Any = 1, holidays: Any = None) -> Any:
    """NETWORKDAYS.INTL: working days from start to end with your own weekend days."""
    start, end = strict_date(start), strict_date(end)
    if (problem := problem_in(start, end, weekend)) is not None:
        return problem
    resting = free_weekdays(weekend)
    if isinstance(resting, ExcelError):
        return resting
    off = working_holidays(holidays, resting)
    if isinstance(off, ExcelError):
        return off
    low, high = min(start, end), max(start, end)
    weeks, extra = divmod(high - low + 1, 7)
    working = weeks * resting.count(False)
    working += sum(not resting[(high - i - 2) % 7] for i in range(extra))
    working -= sum(low <= day <= high for day in off)
    return working if start <= end else -working


def add_workdays(start: Any, days: Any, holidays: Any = None) -> Any:
    """WORKDAY: the date a number of working days after start, or before it when negative."""
    return add_workdays_custom(start, days, 1, holidays)


def add_workdays_custom(start: Any, days: Any, weekend: Any = 1, holidays: Any = None) -> Any:
    """WORKDAY.INTL: the date a number of working days away, with your own weekend days."""
    start, days = strict_date(start), whole_number(days)
    if (problem := problem_in(start, days, weekend)) is not None:
        return problem
    resting = free_weekdays(weekend)
    if isinstance(resting, ExcelError):
        return resting
    if all(resting):
        return VALUE
    off = working_holidays(holidays, resting)
    if isinstance(off, ExcelError):
        return off
    if abs(days) > LAST_DAY:
        return NUM
    step, left = (1 if days > 0 else -1), abs(days)
    # Whole weeks first, putting back the holidays they jumped over, then day by day.
    weeks = max(left - 1, 0) // resting.count(False)
    day = start + step * 7 * weeks
    jumped = sum(start < holiday <= day or day <= holiday < start for holiday in off)
    left += jumped - weeks * resting.count(False)
    while left:
        day += step
        if not resting[(day - 2) % 7] and day not in off:
            left -= 1
    return day if 0 <= day <= LAST_DAY else NUM


def week_of_year(value: Any, numbering: Any = 1) -> Any:
    """WEEKNUM: the week that holds 1 January is week 1. `numbering` picks the first day of the week."""
    day, numbering = strict_date(value), whole_number(numbering)
    if (problem := problem_in(day, numbering)) is not None:
        return problem
    if numbering == 21:
        return iso_week(day)
    first_day = {1: 1, 2: 2, 11: 2, 12: 3, 13: 4, 14: 5, 15: 6, 16: 7, 17: 1}.get(numbering)
    if first_day is None:
        return NUM
    new_year = day_number(calendar_day(day)[0], 1, 1)
    return (day - new_year + (new_year - first_day) % 7) // 7 + 1


def iso_week(value: Any) -> Any:
    """ISOWEEKNUM: weeks start on Monday, and week 1 holds the year's first Thursday."""
    day = date_number(value)
    if isinstance(day, ExcelError):
        return day
    thursday = min(day - (day - 2) % 7 + 3, LAST_DAY)
    if thursday < 1:
        return 52  # still in the last week of 1899
    return (thursday - day_number(calendar_day(thursday)[0], 1, 1)) // 7 + 1


EXCEL = {
    "TODAY": spec("today", volatile=True, safe=True),
    "NOW": spec("now", volatile=True, safe=True),
    "DATE": spec("make_date", "value value value"),
    "YEAR": spec("year_of", "value"),
    "MONTH": spec("month_of", "value"),
    "DAY": spec("day_of_month", "value"),
    "WEEKDAY": spec("day_of_week", "value value", least=1),
    "EOMONTH": spec("last_day_of_month", "value value"),
    "EDATE": spec("add_months", "value value"),
    "HOUR": spec("hour_of", "value"),
    "MINUTE": spec("minute_of", "value"),
    "SECOND": spec("second_of", "value"),
    "DATEVALUE": spec("date_in_text", "value"),
    "TIME": spec("make_time", "value value value"),
    "TIMEVALUE": spec("time_in_text", "value"),
    "YEARFRAC": spec("year_fraction", "value value value", least=2),
    "WORKDAY": spec("add_workdays", "value value line", least=2),
    "NETWORKDAYS": spec("workdays_between", "value value line", least=2),
    "WORKDAY.INTL": spec("add_workdays_custom", "value value value line", least=2),
    "NETWORKDAYS.INTL": spec("workdays_between_custom", "value value value line", least=2),
    "DAYS360": spec("days_between_360", "value value value", least=2),
    "DAYS": spec("days_between", "value value"),
    "DATEDIF": spec("difference_in", "value value value"),
    "WEEKNUM": spec("week_of_year", "value value", least=1),
    "ISOWEEKNUM": spec("iso_week", "value"),
}
