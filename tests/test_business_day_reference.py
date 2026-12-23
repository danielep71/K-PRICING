"""Tests that the business-day reference agrees with Excel's examples and with the suite.

The VBA of CORE_BusinessDays runs only in Excel, so its suite,
tests/modules/TEST_CoreBusinessDays.bas, holds its expected values as literals. These tests
keep those literals honest without Excel:

- the reference of tests/derivations/business_day_reference.py reproduces the published
  examples of WORKDAY.INTL and NETWORKDAYS.INTL (SRC-52, SRC-53);
- the count of CALC-14 is NETWORKDAYS.INTL without the start date, and is the shift of
  CALC-13 from the start to the end;
- FOLLOWING and PRECEDING of CALC-15 are WORKDAY.INTL one day on from the day before or
  after, and a modified convention stays in the month whenever it can;
- the holiday list of CALC-16 is, year by year, the closed days and names of every
  built-in calendar, and a holiday named alike by several calendars is named once;
- every literal call of the suite's text helpers, with its expected text, equals the
  reference.
"""

from __future__ import annotations

import datetime as dt
import random
import re
import sys
import unittest
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tests" / "derivations"))

import business_day_reference as reference  # noqa: E402
import calendar_reference  # noqa: E402

SUITE = ROOT / "tests/modules/TEST_CoreBusinessDays.bas"

D = dt.date
JAN_2_AND_16 = [D(2006, 1, 2), D(2006, 1, 16)]

# The examples of the two Microsoft support pages, read on 2026-12-17.
WORKDAY_INTL_EXAMPLES = (
    # SRC-52: =WORKDAY.INTL(DATE(2012,1,1),90,11) is 41013, and
    # =TEXT(WORKDAY.INTL(DATE(2012,1,1),30,17),"m/dd/yyyy") is 2/05/2012.
    (D(2012, 1, 1), 90, 11, D(2012, 4, 14)),
    (D(2012, 1, 1), 30, 17, D(2012, 2, 5)),
)
Weekend = int | str
NETWORKDAYS_INTL_EXAMPLES: tuple[tuple[dt.date, dt.date, Weekend, list[dt.date], int], ...] = (
    # SRC-53: 22, -21, 22 with weekend 7 and two holidays, 20 with "0010001".
    (D(2006, 1, 1), D(2006, 1, 31), 1, [], 22),
    (D(2006, 2, 28), D(2006, 1, 31), 1, [], -21),
    (D(2006, 1, 1), D(2006, 2, 1), 7, JAN_2_AND_16, 22),
    (D(2006, 1, 1), D(2006, 2, 1), "0010001", JAN_2_AND_16, 20),
)

HELPERS = ("WeekendText", "HolidayText", "BusinessText", "AddText", "BetweenText",
           "ConventionText", "RollText", "NameText", "ListText")
# The helpers whose case also passes values that are not literals: types and Empty.
TYPED = ("WeekendText", "ConventionText")
ASSERTION = re.compile(
    r'TEST_Harness\.AssertEqualText "(?P<name>[^"]+)", "(?P<expected>[^"]*)", '
    r"(?P<helper>\w+)\((?P<args>.*)\)$")
LITERAL = re.compile(r'"[^"]*"|-?\d+(?:\.\d+)?#?')


def serial(day: dt.date) -> int:
    return (day - dt.date(1899, 12, 30)).days


def statements(path: Path) -> list[str]:
    """The suite's lines with continued statements joined."""
    joined, pending = [], ""
    for line in path.read_text(encoding="cp1252").splitlines():
        if line.lstrip().startswith("'"):
            continue
        if line.endswith(" _"):
            pending += line[:-2].strip() + " "
            continue
        joined.append(pending + line.strip())
        pending = ""
    return joined


def literal_args(text: str) -> list[Any] | None:
    """The arguments when every one is a string or number literal, else None."""
    parts = [part.strip() for part in re.split(r",(?=(?:[^\"]*\"[^\"]*\")*[^\"]*$)", text)]
    values: list[Any] = []
    for part in parts:
        if not LITERAL.fullmatch(part):
            return None
        if part.startswith('"'):
            values.append(part[1:-1])
        elif "." in part:
            values.append(float(part.rstrip("#")))
        else:
            values.append(int(part.rstrip("#")))
    return values


def mark(text: str) -> str:
    """The suite's form of a reference result: a condition starts with !."""
    if text in ("TRUE", "FALSE") or text in reference.CONVENTIONS.values() \
            or not re.fullmatch(r"[A-Z_]+", text):
        return text
    return "!" + text


def recompute(helper: str, args: list[Any]) -> str:
    if helper == "WeekendText":
        return mark(reference.flags_text(args[0]))
    if helper == "HolidayText":
        return mark(reference.is_holiday(*args))
    if helper == "BusinessText":
        return mark(reference.is_business_day(*args))
    if helper == "AddText":
        return mark(reference.add_business_days(*args))
    if helper == "ConventionText":
        return mark(reference.convention_text(args[0]))
    if helper == "RollText":
        return mark(reference.roll_date(*args))
    if helper == "NameText":
        return mark(reference.holiday_name(*args))
    if helper == "ListText":
        rows = reference.holidays(*args)
        if isinstance(rows, str):
            return mark(rows)
        return "|".join(f"{day}={name}" for day, name in rows)
    return mark(reference.business_days_between(*args))


class PublishedExampleTest(unittest.TestCase):
    def test_the_reference_gives_the_workday_intl_examples(self) -> None:
        for start, days, weekend, expected in WORKDAY_INTL_EXAMPLES:
            with self.subTest(start=start, days=days, weekend=weekend):
                self.assertEqual(reference.workday_intl(start, days, weekend, []), expected)
        self.assertEqual(serial(D(2012, 4, 14)), 41013)
        self.assertEqual(serial(D(2012, 2, 5)), 40944)

    def test_the_reference_gives_the_networkdays_intl_examples(self) -> None:
        for start, end, weekend, holidays, expected in NETWORKDAYS_INTL_EXAMPLES:
            with self.subTest(start=start, end=end, weekend=weekend):
                self.assertEqual(
                    reference.networkdays_intl(start, end, weekend, holidays), expected)

    def test_a_weekend_number_excel_does_not_know_is_refused(self) -> None:
        # SRC-52: =WORKDAY.INTL(DATE(2012,1,1),30,0) is #NUM!; the library refuses the control.
        self.assertEqual(reference.flags_text(0), "CONTROL_TOKEN_UNKNOWN")


class ContractTest(unittest.TestCase):
    def test_the_count_is_networkdays_intl_without_the_start(self) -> None:
        rng = random.Random(14)
        for _ in range(300):
            weekend = rng.choice(list[Weekend]([1, 2, 7, 11, 17, "0010001", "0000000"]))
            start = D(2000, 1, 1) + dt.timedelta(days=rng.randrange(0, 73000))
            end = start + dt.timedelta(days=rng.randrange(-60, 61))
            holidays = [start + dt.timedelta(days=rng.randrange(-60, 61)) for _ in range(3)]
            spec = "|".join(day.isoformat() for day in holidays)
            opens = reference.is_business_day(spec, start.isoformat(), weekend) == "TRUE"
            count = int(reference.business_days_between(
                spec, start.isoformat(), end.isoformat(), weekend))
            excel = reference.networkdays_intl(start, end, weekend, holidays)
            sign = -1 if end < start else 1
            with self.subTest(start=start, end=end, weekend=weekend):
                self.assertEqual(excel, count + sign * opens if end != start else int(opens))

    def test_the_count_is_the_shift_that_reaches_the_end(self) -> None:
        rng = random.Random(13)
        for _ in range(300):
            spec = rng.choice(["EUTA", "USNY+GBLO", "NONE", "NYSE|2026-12-28"])
            weekend = rng.choice(list[Weekend]([1, 7, 11, "0010001"]))
            start = D(2002, 1, 1) + dt.timedelta(days=rng.randrange(0, 71000))
            shift = rng.randrange(-300, 301)
            end = reference.add_business_days(spec, start.isoformat(), shift, weekend)
            with self.subTest(spec=spec, start=start, shift=shift, weekend=weekend):
                self.assertEqual(
                    reference.business_days_between(spec, start.isoformat(), end, weekend),
                    str(shift))


class RollContractTest(unittest.TestCase):
    """CALC-15 against WORKDAY.INTL and the month rule, on dates drawn with a fixed seed."""

    def test_following_and_preceding_are_workday_intl(self) -> None:
        # VALIDATION_PLAN.md: WORKDAY.INTL(d - 1, 1) and WORKDAY.INTL(d + 1, -1).
        rng = random.Random(15)
        one = dt.timedelta(days=1)
        for _ in range(300):
            weekend = rng.choice(list[Weekend]([1, 2, 7, 11, 17, "0010001", "1111110"]))
            day = D(2000, 1, 1) + dt.timedelta(days=rng.randrange(0, 73000))
            holidays = [day + dt.timedelta(days=rng.randrange(-10, 11)) for _ in range(4)]
            spec = "|".join(holiday.isoformat() for holiday in holidays)
            with self.subTest(day=day, weekend=weekend, holidays=holidays):
                self.assertEqual(reference.roll_date(spec, day.isoformat(), "F", weekend),
                                 reference.workday_intl(day - one, 1, weekend, holidays).isoformat())
                self.assertEqual(reference.roll_date(spec, day.isoformat(), "P", weekend),
                                 reference.workday_intl(day + one, -1, weekend, holidays).isoformat())

    def test_a_modified_convention_stays_in_the_month_when_it_can(self) -> None:
        rng = random.Random(16)
        for _ in range(300):
            spec = rng.choice(["EUTA", "USNY+GBLO", "NONE", "NYSE|2026-12-28"])
            weekend = rng.choice(list[Weekend]([1, 7, 11, "0010001", "1111110"]))
            day = D(2001, 1, 1) + dt.timedelta(days=rng.randrange(0, 72000))
            iso = day.isoformat()
            following = reference.roll_date(spec, iso, "F", weekend)
            preceding = reference.roll_date(spec, iso, "P", weekend)
            with self.subTest(spec=spec, day=day, weekend=weekend):
                in_month = dt.date.fromisoformat(following).month == day.month
                self.assertEqual(reference.roll_date(spec, iso, "MF", weekend),
                                 following if in_month else preceding)
                in_month = dt.date.fromisoformat(preceding).month == day.month
                self.assertEqual(reference.roll_date(spec, iso, "MP", weekend),
                                 preceding if in_month else following)
                self.assertEqual(reference.roll_date(spec, iso, "NONE", weekend), iso)


class ListingContractTest(unittest.TestCase):
    """CALC-16 on the reference: the list is the calendars' closed days, named once."""

    def test_the_list_of_a_year_is_the_calendars_closed_days(self) -> None:
        for code in ("EUTA", "USNY", "USGS", "NYSE", "GBLO"):
            for year in (2000, 2026, 2100, 2199):
                with self.subTest(code=code, year=year):
                    rows = reference.holidays(code, f"{year}-01-01", f"{year}-12-31")
                    expected = [(day.isoformat(), name) for day, name
                                in calendar_reference.closed_days(code, year)]
                    self.assertEqual(rows, expected)

    def test_a_holiday_of_several_calendars_is_named_once(self) -> None:
        self.assertEqual(reference.holiday_name("USNY|USGS|NYSE", "2027-02-15"),
                         "Washington's Birthday")
        self.assertEqual(reference.holiday_name("USNY|GBLO", "2027-05-31"),
                         "Memorial Day; Spring Bank Holiday")

    def test_a_weekend_day_is_listed_only_when_it_is_a_holiday(self) -> None:
        rows = reference.holidays("EUTA", "2026-12-24", "2026-12-27")
        self.assertEqual(rows, [("2026-12-25", "Christmas Day"), ("2026-12-26", "Boxing Day")])


class SuiteLiteralTest(unittest.TestCase):
    def test_every_literal_call_of_the_suite_is_the_reference(self) -> None:
        checked = {helper: 0 for helper in HELPERS}
        for line in statements(SUITE):
            match = ASSERTION.search(line)
            if not match or match["helper"] not in HELPERS:
                continue
            args = literal_args(match["args"])
            if args is None:
                self.assertIn(match["helper"], TYPED, line)
                continue
            with self.subTest(name=match["name"]):
                self.assertEqual(match["expected"], recompute(match["helper"], args))
            checked[match["helper"]] += 1
        self.assertGreaterEqual(checked["WeekendText"], 30)
        self.assertGreaterEqual(checked["HolidayText"], 30)
        self.assertGreaterEqual(checked["BusinessText"], 20)
        self.assertGreaterEqual(checked["AddText"], 70)
        self.assertGreaterEqual(checked["BetweenText"], 35)
        self.assertGreaterEqual(checked["ConventionText"], 28)
        self.assertGreaterEqual(checked["RollText"], 75)
        self.assertGreaterEqual(checked["NameText"], 25)
        self.assertGreaterEqual(checked["ListText"], 17)

    def test_the_suite_holds_the_published_examples(self) -> None:
        text = "\n".join(statements(SUITE))
        self.assertIn('"2012-04-14", AddText("NONE", "2012-01-01", 90, 11)', text)
        self.assertIn('"2012-02-05", AddText("NONE", "2012-01-01", 30, 17)', text)
        self.assertIn('"-20", BetweenText("NONE", "2006-02-28", "2006-01-31", 1)', text)


if __name__ == "__main__":
    unittest.main()
