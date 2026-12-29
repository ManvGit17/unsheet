"""Date and time functions, against Microsoft's documentation."""

from __future__ import annotations

import datetime
from pathlib import Path
from typing import Any

import pytest

from unsheet.functions import dates
from unsheet.functions.core import DIV0, NA, NUM, VALUE, ExcelError
from unsheet.reader import read_workbook
from unsheet.verify import convert

from ..workbooks import build, disagreements


def on(year: int, month: int, day: int) -> int:
    return (datetime.date(year, month, day) - datetime.date(1899, 12, 30)).days


@pytest.mark.parametrize(
    ("helper", "arguments", "expected"),
    [
        ("make_date", (108, 1, 2), on(2008, 1, 2)), ("make_date", (2008, 14, 2), on(2009, 2, 2)),
        ("make_date", (2008, -3, 2), on(2007, 9, 2)), ("make_date", (2008, 1, 35), on(2008, 2, 4)),
        ("make_date", (2008, 1, -15), on(2007, 12, 16)), ("make_date", (1900, 2, 29), 60),
        ("make_date", (1900, 3, 1), 61), ("make_date", (1900, 1, 0), 0), ("make_date", (1900, 1, -1), NUM),
        ("make_date", (10000, 1, 1), NUM), ("make_date", (9999, 12, 32), NUM), ("make_date", ("x", 1, 1), VALUE),
        ("make_date", (NA, DIV0, 1), NA), ("make_date", ("2008", True, None), on(2007, 12, 31)),
        ("year_of", ("7/5/2008",), 2008), ("year_of", (0,), 1900), ("month_of", (0,), 1), ("day_of_month", (0,), 0),
        ("day_of_month", (60,), 29), ("month_of", (60,), 2), ("month_of", ("15-Apr-2011",), 4), ("year_of", (-1,), NUM),
        ("year_of", (2958465.5,), 9999), ("year_of", (2958466,), NUM), ("month_of", (None,), 1),
        ("day_of_week", (on(2008, 2, 14),), 5), ("day_of_week", (on(2008, 2, 14), 2), 4),
        ("day_of_week", (on(2008, 2, 14), 3), 3), ("day_of_week", (on(2008, 2, 14), 14), 1),
        ("day_of_week", (on(2008, 2, 14), 4), NUM), ("day_of_week", (1,), 1),
        ("last_day_of_month", (on(2011, 1, 1), 1), on(2011, 2, 28)),
        ("last_day_of_month", (on(2011, 1, 1), -3), on(2010, 10, 31)), ("last_day_of_month", (5, -2), NUM),
        ("last_day_of_month", (True, 1), VALUE), ("last_day_of_month", (40, 0), 60),
        ("add_months", ("15-Jan-11", 1), on(2011, 2, 15)), ("add_months", ("31-Jan-11", 1), on(2011, 2, 28)),
        ("add_months", (on(2011, 1, 15), -1.9), on(2010, 12, 15)), ("add_months", (1, 200000), NUM),
        ("hour_of", (0.75,), 18), ("hour_of", ("7/18/2011 7:45",), 7), ("hour_of", ("4/21/2012",), 0),
        ("minute_of", ("12:45:00 PM",), 45), ("second_of", ("4:48:18 PM",), 18), ("second_of", ("4:48 PM",), 0),
        ("hour_of", (0.99999999,), 0), ("hour_of", (-0.1,), NUM),
        ("make_time", (12, 0, 0), 0.5), ("make_time", (16, 48, 10), 0.7001157407),
        ("make_time", (27, 0, 0), 0.125), ("make_time", (0, 750, 0), 0.5208333333), ("make_time", (0, -1, 0), NUM),
        ("make_time", (40000, 0, 0), NUM),
        ("date_in_text", ("8/22/2011",), 40777), ("date_in_text", ("22-MAY-2011",), 40685),
        ("date_in_text", ("2011/02/23",), 40597), ("date_in_text", ("1/1/29",), on(2029, 1, 1)),
        ("date_in_text", ("1/1/30",), on(1930, 1, 1)), ("date_in_text", ("January 31, 2001",), on(2001, 1, 31)),
        ("date_in_text", ("2/30/2001",), VALUE), ("date_in_text", ("12",), VALUE), ("date_in_text", (40777,), VALUE),
        ("date_in_text", ("Sales",), VALUE), ("date_in_text", (NA,), NA),
        ("time_in_text", ("2:24 AM",), 0.1), ("time_in_text", ("22-Aug-2011 6:35 AM",), 0.2743055556),
        ("time_in_text", ("6:75 AM",), VALUE), ("time_in_text", ("13:00 PM",), VALUE),
        ("days_between", ("15-MAR-2021", "1-FEB-2021"), 42), ("days_between", (on(2021, 12, 31), on(2021, 1, 1)), 364),
        ("days_between_360", (on(2011, 1, 30), on(2011, 2, 1)), 1),
        ("days_between_360", (on(2011, 1, 1), on(2011, 12, 31)), 360),
        ("days_between_360", (on(2011, 1, 1), on(2011, 12, 31), True), 359),
        ("days_between_360", (on(2011, 2, 1), on(2011, 1, 1)), -30),
        ("days_between_360", (on(2011, 2, 28), on(2011, 3, 31)), 30),
        ("year_fraction", (on(2012, 1, 1), on(2012, 7, 30)), 0.58055556),
        ("year_fraction", (on(2012, 1, 1), on(2012, 7, 30), 1), 0.57650273),
        ("year_fraction", (on(2012, 1, 1), on(2012, 7, 30), 2), 211 / 360),
        ("year_fraction", (on(2012, 7, 30), on(2012, 1, 1), 3), 0.57808219),
        ("year_fraction", (on(2011, 1, 31), on(2011, 3, 31), 4), 1 / 6),
        ("year_fraction", (on(2011, 2, 28), on(2012, 2, 29), 0), 1.0),
        ("year_fraction", (on(2011, 6, 1), on(2012, 5, 31), 1), 365 / 366),
        ("year_fraction", (on(2010, 1, 1), on(2013, 1, 1), 1), 1096 / 365.25), ("year_fraction", (1, 2, 5), NUM),
        ("add_workdays", (on(2008, 10, 1), 151), on(2009, 4, 30)),
        ("add_workdays", (on(2008, 10, 1), 151, [on(2008, 11, 26), on(2008, 12, 4), on(2009, 1, 21)]), on(2009, 5, 5)),
        ("add_workdays", (on(2024, 1, 8), -1, [None]), on(2024, 1, 5)), ("add_workdays", (on(2024, 1, 6), 0), on(2024, 1, 6)),
        ("add_workdays", (on(2024, 1, 8), 1, ["x"]), VALUE),
        ("workdays_between", (on(2012, 10, 1), on(2013, 3, 1)), 110),
        ("workdays_between", (on(2012, 10, 1), on(2013, 3, 1), [on(2012, 11, 22)]), 109),
        ("workdays_between", (on(2012, 10, 1), on(2013, 3, 1), [on(2012, 11, 22), on(2012, 12, 4), on(2013, 1, 21)]), 107),
        ("workdays_between_custom", (on(2006, 1, 1), on(2006, 1, 31)), 22),
        ("workdays_between_custom", (on(2006, 2, 28), on(2006, 1, 31)), -21),
        ("workdays_between_custom", (on(2006, 1, 1), on(2006, 2, 1), 7, [on(2006, 1, 2), on(2006, 1, 16)]), 22),
        ("workdays_between_custom", (on(2006, 1, 1), on(2006, 2, 1), "0010001", [on(2006, 1, 2), on(2006, 1, 16)]), 20),
        ("workdays_between_custom", (1, 9, "1111111"), 0), ("workdays_between_custom", (1, 9, "012"), VALUE),
        ("add_workdays_custom", (on(2012, 1, 1), 30, 0), NUM),
        ("add_workdays_custom", (on(2012, 1, 1), 90, 11), on(2012, 4, 14)),
        ("add_workdays_custom", (on(2012, 1, 1), 30, 17), on(2012, 2, 5)),
        ("add_workdays_custom", (on(2012, 1, 1), 30, "1111111"), VALUE),
        ("week_of_year", (on(2012, 3, 9),), 10), ("week_of_year", (on(2012, 3, 9), 2), 11),
        ("week_of_year", (on(2012, 3, 9), 21), 10), ("week_of_year", (on(2012, 3, 9), 5), NUM),
        ("iso_week", (on(2012, 3, 9),), 10), ("iso_week", (on(2021, 1, 3),), 53), ("iso_week", (1,), 52),
        ("difference_in", (on(2001, 1, 1), on(2003, 1, 1), "Y"), 2),
        ("difference_in", (on(2001, 6, 1), on(2002, 8, 15), "D"), 440),
        ("difference_in", (on(2001, 6, 1), on(2002, 8, 15), "yd"), 75),
        ("difference_in", (on(2001, 6, 1), on(2002, 8, 15), "MD"), 14),
        ("difference_in", (on(2001, 6, 1), on(2002, 8, 15), "YM"), 2),
        ("difference_in", (5, 1, "D"), NUM), ("difference_in", (1, 5, "Q"), NUM),
    ],
)  # fmt: skip
def test_documented(helper: str, arguments: tuple[Any, ...], expected: Any) -> None:
    result = getattr(dates, helper)(*arguments)
    if isinstance(expected, ExcelError):
        assert result is expected
    else:
        assert result == pytest.approx(expected, abs=5e-9)


def test_text_without_a_year_means_this_year() -> None:
    assert dates.date_in_text("5-JUL") == on(datetime.date.today().year, 7, 5)


def test_workday_undoes_networkdays() -> None:
    holidays = [on(2024, 1, 1), on(2024, 5, 1), on(2024, 5, 4), on(2024, 12, 25)]
    for days in (*range(1, 40), 200, 700, -1, -7, -300):
        start = on(2024, 6, 12)
        end = dates.add_workdays(start, days, holidays)
        counted = dates.workdays_between(start, end, holidays)
        assert counted == days + (1 if days > 0 else -1)


def test_workbook(tmp_path: Path) -> None:
    cells: dict[str, Any] = {"A1": 44957, "A2": 45400, "A3": 7, "A4": 45001.62, "A5": "1/31/2001",
                             "B1": 44960, "B2": 44980}  # fmt: skip
    formulas = [
        "DATE(YEAR(A1),MONTH(A1)+A3,DAY(A1))", "WEEKDAY(A1)", "WEEKDAY(A1,2)", "EOMONTH(A1,A3)", "EDATE(A1,-A3)",
        "HOUR(A4)", "MINUTE(A4)", "TIME(A3,30,15)", "DATEVALUE(A5)", 'TIMEVALUE("2:24:00")', "YEAR(A5)",
        "YEARFRAC(A1,A1+A3)", "YEARFRAC(A1,A1+500,1)", "YEARFRAC(A1,A2,2)", "YEARFRAC(A1,A2,3)", "YEARFRAC(A1,A1+90,4)",
        "WORKDAY(A1,A3*5,B1:B2)", "NETWORKDAYS(A1,A2,B1:B2)", "WORKDAY.INTL(A1,A3,11,B1:B2)",
        'NETWORKDAYS.INTL(A1,A2,"0000011")', "DAYS360(A1,A2)", "DAYS360(A1,A2,TRUE)", "WEEKNUM(A1)", "WEEKNUM(A1,21)",
        "ISOWEEKNUM(A2)", "DAYS(A2,A1)", 'DATEDIF(A1,A1+800,"M")', 'DATEDIF(A1,A1+800,"Y")', "NETWORKDAYS(A1,A2)",
    ]  # fmt: skip
    cells |= {f"D{r}": f"={f}" for r, f in enumerate(formulas, 1)}
    done = convert(read_workbook(build(tmp_path / "book.xlsx", {"S": cells})))
    assert done.check.counts["match"] == len(formulas), done.check.cells

    def choose(rng: Any, value: float) -> int:
        return rng.randint(1, 20) if value < 100 else rng.randint(37000, 50000)

    assert disagreements(done, {"S": cells}, choose=choose) == []
