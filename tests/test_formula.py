from datetime import datetime

import pytest

from docgen.formats import format_date, format_number
from docgen.formula import Formula, FormulaError

VALUES = {"a": ["2"], "b": [3], "none": [], "list": [1, 2, 3], "d": ["2026-01-31"]}


def run(text):
    return Formula(text, resolve=VALUES.__getitem__).evaluate()


@pytest.mark.parametrize("text, expected", [
    ("1+2*3", 7), ("(1+2)*3", 9), ("-2^2", -4), ("${a}+${b}", 5), ("${a} = 2", True), ("${a} <> '2'", False),
    ('IF(${a}>1, "big", 1/0)', "big"), ("IFERROR(1/0, 'x')", "x"), ("SUM(${list}, 4)", 10), ("SUM(${none})", 0),
    ("AVERAGE(${list})", 2), ("ROUND(2.345, 2)", 2.35), ("'a' & 1", "a1"), ("NOT(true) || ${a} = 2 && 1 < 2", True),
    ("1 = 1 and 2 = 3", False), ("50%", .5), ("LEFT('hello', 2)", "he"), ("PROPER('ann lee')", "Ann Lee"),
    ("TEXT(1234.5, '$#,##0.00')", "$1,234.50"), ("DATEDIF('2025-01-15', ${d}, 'm')", 12), ("YEAR(${d})", 2026),
    ("NUMBERTOWORD(1205)", "one thousand two hundred five"), ("${a} = \"02\"", True), ("MAX({1, 5, 3})", 5)])
def test_equations(text, expected):
    assert run(text) == expected


@pytest.mark.parametrize("text", ["1+", "NOPE(1)", "(1", "1 2", "1/0", "'x'+1"])
def test_bad_equations(text):
    with pytest.raises(FormulaError):
        run(text)


@pytest.mark.parametrize("value, pattern, expected", [
    (1234.5, "$#,##0", "$1,235"), (0, "$#,##0", "$0"), (-5, "0.0", "-5.0"), (.256, "0%", "26%"), (7.5, r"#,##0.00\%", "7.50%"),
    (-1234, "$#,##0_);[Red]($#,##0)", "($1,234)"), (1500000, '0.0,,"M"', "1.5M"), (5, "000", "005"), (1.5, "0.##", "1.5"),
    (3, "0.##", "3"), (1.005, "0.00", "1.01"), (-0.001, "0.00", "0.00"), (12, "[$\u20ac-407]#,##0", "\u20ac12")])
def test_numbers(value, pattern, expected):
    assert format_number(value, pattern)[0] == expected


@pytest.mark.parametrize("pattern, expected", [
    ("m/d/yyyy", "3/9/2026"), ("MM/dd/yy", "03/09/26"), ("h:mm AM/PM", "2:05 PM"), ("HH:mm:ss", "14:05:07"),
    ("[$-409]MMMM d, yyyy;@", "March 9, 2026"), ("ddd d mmm", "Mon 9 Mar"), ("yyyy-mm-dd hh:mm", "2026-03-09 14:05")])
def test_dates(pattern, expected):
    assert format_date(datetime(2026, 3, 9, 14, 5, 7), pattern) == expected
