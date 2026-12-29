"""Text functions and number formats, against Microsoft's documentation."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from unsheet.functions import text as t
from unsheet.functions.core import CALC, DIV0, NA, NUM, VALUE, ExcelError, NotAvailable
from unsheet.reader import read_workbook
from unsheet.verify import convert

from ..workbooks import build, disagreements

ACCOUNTING = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'


@pytest.mark.parametrize(
    ("value", "code", "expected"),
    [
        (1234.567, "$#,##0.00", "$1,234.57"), (44993, "MM/DD/YY", "03/08/23"), (44993, "DDDD", "Wednesday"),
        (0.5613, "H:MM AM/PM", "1:28 PM"), (0.285, "0.0%", "28.5%"), (4.34, "# ?/?", "4 1/3"),
        (0.34, "# ?/?", " 1/3"), (12200000, "0.00E+00", "1.22E+07"), (1234, "0000000", "0001234"),
        (1234567898, "[<=9999999]###-####;(###) ###-####", "(123) 456-7898"),
        (5551234, "[<=9999999]###-####;(###) ###-####", "555-1234"), (12200000, "##0.0E+0", "12.2E+6"),
        (0.00012, "0.0E-0", "1.2E-4"), (9.996, "0.00E+00", "1.00E+01"),
        (1234567, "#,##0,", "1,235"), (1234567, '0.0,,"M"', "1.2M"), (12000, "0.0,", "12.0"),
        (0.631, "0.??", "0.63"), (5, "0.??", "5.  "), (5, "0.##", "5."), (0.5, ".00", ".50"), (0, "#,###", ""),
        (1234.568, "0.#", "1234.6"), (12, "#.0#", "12.0"), (2.675, "0.00", "2.68"), (1e20, "0", "1" + "0" * 20),
        (-5, "0", "-5"), (-5, "$0.00", "-$5.00"), (-5, "0;(0)", "(5)"), (0, '0;-0;"none"', "none"), (5, ";;;", ""),
        (150, '[>100]"big";[<0]"minus";"small"', "big"), (5, '[>100]"big";[<0]"minus";"small"', "small"),
        (1234.5, "[Red]#,##0.0;[Blue]-0.0", "1,234.5"), (1234.5, "[$€-407] #,##0.00", "€ 1,234.50"),
        (1234.5, ACCOUNTING, " $1,234.50 "), (-1234.5, ACCOUNTING, " $(1,234.50)"), (0, ACCOUNTING, " $-   "),
        ("total", ACCOUNTING, " total "), (5, '0 "units"', "5 units"), (5, r"0\x", "5x"), (5, "0 units", VALUE),
        (123456789, "000-00-0000", "123-45-6789"), (5, "0,000", "0,005"), (5, "# ?/?", "5    "), (1.5, "?/?", "3/2"),
        (1.25, "# ?/8", "1 2/8"), (0.999, "# ?/?", "1    "), (12.3, "General", "12.3"), (5, "@", "5"),
        ("abc", "0.00", "abc"), ("abc", '"<"@">"', "<abc>"), ("abc", "0;0;0;", ""), ("12", "0.00", "12.00"),
        ("1/31/2001", "yyyy", "2001"), (True, "0", "TRUE"), (None, "0.0", "0.0"), (NA, "0", NA), (5, "", ""),
        (45000, "d mmm yyyy", "15 Mar 2023"), (45000, "mmmmm", "M"), (45000, "mmmm d, yy", "March 15, 23"),
        (45000.0625, "m/d/yyyy h:mm", "3/15/2023 1:30"), (0, "yyyy-mm-dd ddd", "1900-01-00 Sat"),
        (60, "d-mmm-yy", "29-Feb-00"), (1.5, "[h]:mm:ss", "36:00:00"), (1.5, "[mm]", "2160"), (-1, "yyyy", VALUE),
        (0.123456, "hh:mm:ss.00", "02:57:46.60"), (0.99999, "hh:mm", "23:59"), (0.999999, "hh:mm:ss", "00:00:00"),
        (0.75, "h a/p", "6 p"), (0, "h AM/PM", "12 AM"), (0.5, "mm:ss", "00:00"), (45000, "yyyymmdd", "20230315"),
        (5, "[>1.2.3]0", "5"),
    ],
)  # fmt: skip
def test_number_formats(value: Any, code: str, expected: Any) -> None:
    assert t.format_value(value, code) == expected


@pytest.mark.parametrize(
    ("helper", "arguments", "expected"),
    [
        ("first_letters", ("Sale Price", 4), "Sale"), ("first_letters", ("Sweden",), "S"), ("first_letters", (True, 2), "TR"),
        ("first_letters", ("abc", -1), VALUE), ("first_letters", (None,), ""), ("first_letters", (1234.5, 5), "1234."),
        ("last_letters", ("Sale Price", 5), "Price"), ("last_letters", ("abc", 0), ""), ("last_letters", ("abc", 9), "abc"),
        ("middle_letters", ("Fluid Flow", 1, 5), "Fluid"), ("middle_letters", ("Fluid Flow", 7, 20), "Flow"),
        ("middle_letters", ("Fluid Flow", 20, 5), ""), ("middle_letters", ("abc", 0, 1), VALUE),
        ("text_length", ("Phoenix, AZ",), 11), ("text_length", (None,), 0), ("text_length", (0.1,), 3),
        ("find_text", ("M", "Miriam McGovern"), 1), ("find_text", ("m", "Miriam McGovern"), 6),
        ("find_text", ("M", "Miriam McGovern", 3), 8), ("find_text", ("x", "abc"), VALUE), ("find_text", ("", "abc", 4), 4),
        ("find_text", ("a", "abc", 0), VALUE), ("find_text", (NA, DIV0), NA),
        ("search_text", ("e", "Statements", 6), 7), ("search_text", ("margin", "Profit Margin"), 8),
        ("search_text", ("p?o", "a Pro"), 3), ("search_text", ("~?", "why?"), 4), ("search_text", ("(", "a(b"), 2),
        ("search_text", ("a*c", "xxabbc"), 3),
        ("replace_text", ("Sales Data", "Sales", "Cost"), "Cost Data"),
        ("replace_text", ("Quarter 1, 2008", "1", "2", 1), "Quarter 2, 2008"),
        ("replace_text", ("Quarter 1, 2011", "1", "2", 3), "Quarter 1, 2012"),
        ("replace_text", ("aa", "a", "b", 3), "aa"), ("replace_text", ("aa", "a", "b", 0), VALUE),
        ("replace_text", ("aa", "", "b"), "aa"),
        ("replace_letters", ("abcdefghijk", 6, 5, "*"), "abcde*k"), ("replace_letters", (2009, 3, 2, "10"), "2010"),
        ("text_before", ("Red riding hood's, red hood", ["hood"]), "Red riding "),
        ("text_before", ("a-b-c", ["-"], -1), "a-b"), ("text_before", ("a-b", ["x"]), NA),
        ("text_before", ("a-b", ["x"], 1, 0, 0, "none"), "none"), ("text_before", ("aXb", ["x"], 1, 1), "a"),
        ("text_before", ("Socrates", [" "], None, None, 1), "Socrates"), ("text_before", ("a-b", ["-"], 0), VALUE),
        ("text_after", ("Red riding hood's, red hood", ["hood"]), "'s, red hood"),
        ("text_after", ("a-b_c", ["-", "_"], 2), "c"), ("text_after", ("Socrates", [" "], 1, 0, 1), ""),
        ("text_after", ("a-b", [NUM]), NUM), ("text_after", ("a-b", [""]), "a-b"),
        ("split_text", ("a,b;c", [","], [";"]), [["a", "b"], ["c", NA]]),
        ("split_text", ("a,,b", [","], [None], True), [["a", "b"]]), ("split_text", ("", [","], (), True), CALC),
        ("join_with", ([" "], True, ["The", "sun", None], "will"), "The sun will"),
        ("join_with", ([",", ";"], False, ["a", None, 1.5, True]), "a,;1.5,TRUE"), ("join_with", ([","], True, [NA]), NA),
        ("join_with", (["x" * 200], False, ["y"] * 200), VALUE), ("join_text", (["a", None], 2, True), "a2TRUE"),
        ("repeat_text", ("*-", 3), "*-*-*-"), ("repeat_text", ("-", 32768), VALUE), ("repeat_text", ("a", -1), VALUE),
        ("upper_case", ("straße",), "STRAßE"), ("lower_case", ("Apt. 2B",), "apt. 2b"),
        ("title_case", ("this is a TITLE",), "This Is A Title"), ("title_case", ("2-way street",), "2-Way Street"),
        ("title_case", ("76BudGet",), "76Budget"), ("title_case", ("2-cent's worth",), "2-Cent'S Worth"),
        ("trim_spaces", (" First  Quarter Earnings ",), "First Quarter Earnings"), ("trim_spaces", ("\ta",), "\ta"),
        ("remove_control_characters", ("\tMonthly\nreport",), "Monthlyreport"), ("text_only", (19,), ""),
        ("text_only", ("Rain",), "Rain"), ("text_only", (NA,), NA), ("exactly_same", ("word", "Word"), False),
        ("exactly_same", (1, "1"), True), ("character_from_code", (65,), "A"), ("character_from_code", (128,), "€"),
        ("character_from_code", (0,), VALUE), ("character_from_code", (129,), "\x81"), ("character_code", ("€",), 128),
        ("character_code", ("",), VALUE), ("character_code", ("字",), 63), ("unicode_character", (66,), "B"),
        ("unicode_character", (0,), VALUE), ("unicode_character", (0xD800,), NA), ("unicode_number", ("B",), 66),
        ("number_in_text", ("$1,000",), 1000), ("number_in_text", ("16:48:00",), 0.7), ("number_in_text", ("",), VALUE),
        ("number_in_text", ("1 1/2",), 1.5), ("number_in_text", (True,), VALUE), ("number_in_text", (None,), 0),
        ("number_in_text", ("1/31/2001",), 36922), ("number_in_text", ("x",), VALUE),
        ("number_in_local_text", ("2.500,27", ",", "."), 2500.27), ("number_in_local_text", ("3.5%",), 0.035),
        ("number_in_local_text", ("",), 0), ("number_in_local_text", (" 3 000 ",), 3000),
        ("number_in_local_text", ("9%%",), 0.0009), ("number_in_local_text", ("1.2.3",), VALUE),
        ("fixed_decimals", (1234.567, 1), "1,234.6"), ("fixed_decimals", (1234.567, -1), "1,230"),
        ("fixed_decimals", (-1234.567, -1, True), "-1230"), ("fixed_decimals", (44.332,), "44.33"),
        ("fixed_decimals", (0.004,), "0.00"), ("fixed_decimals", (1, 128), VALUE), ("fixed_decimals", (4, -3), "0"),
        ("in_dollars", (1234.567, 2), "$1,234.57"), ("in_dollars", (-1234.567, -2), "($1,200)"),
        ("in_dollars", (-0.123, 4), "($0.1230)"), ("in_dollars", (99.888,), "$99.89"),
        ("number_to_base", (7, 2), "111"), ("number_to_base", (100, 16), "64"), ("number_to_base", (15, 2, 10), "0000001111"),
        ("number_to_base", (-1, 2), NUM), ("number_to_base", (1, 37), NUM), ("number_from_base", ("FF", 16), 255),
        ("number_from_base", (111, 2), 7), ("number_from_base", ("zap", 36), 45745), ("number_from_base", ("2", 2), NUM),
        ("decimal_to_binary", (9, 4), "1001"), ("decimal_to_binary", (-100,), "1110011100"), ("decimal_to_binary", (512,), NUM),
        ("decimal_to_binary", (9, 3), NUM), ("decimal_to_hex", (100, 4), "0064"), ("decimal_to_hex", (-54,), "FFFFFFFFCA"),
        ("decimal_to_octal", (58, 3), "072"), ("binary_to_decimal", (1100100,), 100), ("binary_to_decimal", ("1111111111",), -1),
        ("binary_to_hex", (11111011, 4), "00FB"), ("binary_to_octal", (1001, 3), "011"), ("hex_to_decimal", ("FFFFFFFF5B",), -165),
        ("hex_to_decimal", ("3DA408B9",), 1034160313), ("hex_to_binary", ("F", 8), "00001111"), ("hex_to_octal", ("3B4E",), "35516"),
        ("octal_to_decimal", (54,), 44), ("octal_to_binary", (3, 3), "011"), ("octal_to_hex", (100, 4), "0040"),
        ("hex_to_decimal", ("G",), NUM), ("binary_to_hex", (NA,), NA),
        ("roman_numeral", (499, 0), "CDXCIX"), ("roman_numeral", (499, 1), "LDVLIV"), ("roman_numeral", (499, 2), "XDIX"),
        ("roman_numeral", (499, 3), "VDIV"), ("roman_numeral", (499, 4), "ID"), ("roman_numeral", (499, False), "ID"),
        ("roman_numeral", (0,), ""), ("roman_numeral", (4000,), VALUE), ("number_from_roman", ("LVII",), 57),
        ("number_from_roman", ("mcmxii",), 1912), ("number_from_roman", ("-X",), -10), ("number_from_roman", ("",), 0),
        ("number_from_roman", ("ABC",), VALUE),
    ],
)  # fmt: skip
def test_documented(helper: str, arguments: tuple[Any, ...], expected: Any) -> None:
    result = getattr(t, helper)(*arguments)
    if isinstance(expected, ExcelError):
        assert result is expected
    elif isinstance(expected, (int, float)) and not isinstance(expected, bool):
        assert result == pytest.approx(expected, rel=1e-12)
    else:
        assert result == expected


def test_errors_and_unavailable_values_come_through() -> None:
    missing = NotAvailable("volatile")
    for name, entry in t.EXCEL.items():
        for bad in (DIV0, missing):
            given = [bad if i == 0 else 1 for i in range(entry.least or len(entry.params))]
            shaped = [[a] if kind == "line" else a for a, kind in zip(given, entry.params)]
            assert getattr(t, entry.helper)(*shaped) is bad, name


def test_workbook(tmp_path: Path) -> None:
    cells: dict[str, Any] = {"A1": 1234.5, "A2": 45000, "A3": 3, "A4": "North-East region", "A5": "42",
                             "B1": "x", "B3": "y"}  # fmt: skip
    formulas = [
        'TEXT(A1,"#,##0.00")', 'TEXT(A1,"0.0%")', 'TEXT(A2,"d mmm yyyy")', 'TEXT(A2,"dddd")', 'TEXT(A3,"000")',
        "LEFT(A4,A3)", "RIGHT(A4,A3)", "MID(A4,A3,4)", 'FIND("-",A4)', 'SEARCH("e?s",A4)', "LEN(A4)", "LEN(A3)",
        "UPPER(A4)", "LOWER(A4)", "PROPER(A4)", 'TRIM("  a   b ")', 'SUBSTITUTE(A4,"r","R",2)', 'REPLACE(A4,1,A3,"")',
        "REPT(B1,A3)", "VALUE(A5)+1", "FIXED(A1,1)", "DOLLAR(A1)", 'TEXTJOIN(", ",TRUE,B1:B3,A3)',
        'TEXTJOIN("-",FALSE,B1:B3)', "CONCAT(B1:B3,A3)", 'TEXTBEFORE(A4,"-")', 'TEXTAFTER(A4," ")', "CHAR(64+A3)",
        "CODE(A4)", 'EXACT(A4,"north")', "ROMAN(A3)", "BASE(A3,2,8)", "DEC2BIN(A3)", "HEX2DEC(A5)", 'ARABIC("XLII")',
        'CONCATENATE(A4,": ",A3)', "T(A4)", 'NUMBERVALUE("1.234,5",",",".")', "LEFT(A4)&MID(A4,2,1)",
    ]  # fmt: skip
    cells |= {f"D{r}": f"={f}" for r, f in enumerate(formulas, 1)}
    done = convert(read_workbook(build(tmp_path / "book.xlsx", {"S": cells})))
    assert done.check.counts["match"] == len(formulas), done.check.cells

    def choose(rng: Any, value: float) -> float:
        if value < 100:
            return rng.randint(1, 15)
        return rng.randint(100, 60000) + (0.25 if value == 1234.5 else 0)

    assert disagreements(done, {"S": cells}, choose=choose) == []
