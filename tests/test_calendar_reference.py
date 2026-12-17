"""Tests that the built-in calendars agree with their publishers and with their methodology.

The VBA of CORE_Calendars runs only in Excel, so its suite, tests/modules/TEST_CoreCalendars.bas,
holds its expected values as literals. These tests keep those literals honest without Excel:

- the publishers' own lists, held below with their sources, equal the reference rules of
  tests/derivations/calendar_reference.py, and the suite's published lists equal them;
- the published Easter table equals the reference, and the suite's Easter dates equal the
  reference for every year of the coverage;
- the suite's full lists of a year, with names, equal the reference;
- the codes table and the exception tables of CORE_Calendars equal the data contract's codes
  table and the exception tables of docs/methodology/CALENDARS.md.

A publisher's list holds the weekdays it closes; the weekend days on which a holiday falls
are not in it, so a list is compared with the reference's closed weekdays.
"""

from __future__ import annotations

import datetime as dt
import re
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tests" / "derivations"))

import calendar_reference as reference  # noqa: E402

SUITE = ROOT / "tests/modules/TEST_CoreCalendars.bas"
CORE = ROOT / "src/core/CORE_Calendars.bas"
CALENDARS_MD = ROOT / "docs/methodology/CALENDARS.md"
DATA_CONTRACT = ROOT / "docs/methodology/DATA_CONTRACT.md"

# The weekdays each publisher closes, by year, as month-day pairs, read on 2026-12-17.
PUBLISHED: dict[str, dict[str, object]] = {
    "GBLO": {
        "source": "SRC-42, gov.uk bank-holidays.json, england-and-wales.events",
        "years": {
            2021: "01-01 04-02 04-05 05-03 05-31 08-30 12-27 12-28",
            2022: "01-03 04-15 04-18 05-02 06-02 06-03 08-29 09-19 12-26 12-27",
            2023: "01-02 04-07 04-10 05-01 05-08 05-29 08-28 12-25 12-26",
            2024: "01-01 03-29 04-01 05-06 05-27 08-26 12-25 12-26",
            2025: "01-01 04-18 04-21 05-05 05-26 08-25 12-25 12-26",
            2026: "01-01 04-03 04-06 05-04 05-25 08-31 12-25 12-28",
            2027: "01-01 03-26 03-29 05-03 05-31 08-30 12-27 12-28",
            2028: "01-03 04-14 04-17 05-01 05-29 08-28 12-25 12-26",
            2029: "01-01 03-30 04-02 05-07 05-28 08-27 12-25 12-26",
        },
    },
    "USNY": {
        # A date marked * (Saturday) closes no Reserve Bank; ** (Sunday) closes the Monday.
        "source": "SRC-19, Federal Reserve K.8 table and its footnotes",
        "years": {
            2026: "01-01 01-19 02-16 05-25 06-19 09-07 10-12 11-11 11-26 12-25",
            2027: "01-01 01-18 02-15 05-31 07-05 09-06 10-11 11-11 11-25",
            2028: "01-17 02-21 05-29 06-19 07-04 09-04 10-09 11-23 12-25",
            2029: "01-01 01-15 02-19 05-28 06-19 07-04 09-03 10-08 11-12 11-22 12-25",
            2030: "01-01 01-21 02-18 05-27 06-19 07-04 09-02 10-14 11-11 11-28 12-25",
        },
    },
    "NYSE": {
        "source": "SRC-33, NYSE Holidays and Trading Hours, Market Holidays table",
        "years": {
            2026: "01-01 01-19 02-16 04-03 05-25 06-19 07-03 09-07 11-26 12-25",
            2027: "01-01 01-18 02-15 03-26 05-31 06-18 07-05 09-06 11-25 12-24",
            2028: "01-17 02-21 04-14 05-29 06-19 07-04 09-04 11-23 12-25",
        },
    },
    "USGS": {
        # The full closes of each yearly table, early closes left out. The archive gives no
        # date for Presidents Day in 2015 and 2016, which the PDF (SRC-26) gives; and it lists
        # regular holidays only, so the closure of 2018-12-05 is from SRC-31 and SRC-26.
        "source": "SRC-25, SIFMA U.S. Holiday Archive, 2015 to 2025; SRC-24, 2026",
        "years": {
            2015: "01-01 01-19 02-16 05-25 07-03 09-07 10-12 11-11 11-26 12-25",
            2016: "01-01 01-18 02-15 03-25 05-30 07-04 09-05 10-10 11-11 11-24 12-26",
            2017: "01-02 01-16 02-20 04-14 05-29 07-04 09-04 10-09 11-23 12-25",
            2018: "01-01 01-15 02-19 03-30 05-28 07-04 09-03 10-08 11-12 11-22 12-05 12-25",
            2019: "01-01 01-21 02-18 04-19 05-27 07-04 09-02 10-14 11-11 11-28 12-25",
            2020: "01-01 01-20 02-17 04-10 05-25 07-03 09-07 10-12 11-11 11-26 12-25",
            2021: "01-01 01-18 02-15 05-31 07-05 09-06 10-11 11-11 11-25 12-24",
            2022: "01-17 02-21 04-15 05-30 06-20 07-04 09-05 10-10 11-11 11-24 12-26",
            2023: "01-02 01-16 02-20 05-29 06-19 07-04 09-04 10-09 11-23 12-25",
            2024: "01-01 01-15 02-19 03-29 05-27 06-19 07-04 09-02 10-14 11-11 11-28 12-25",
            2025: "01-01 01-20 02-17 04-18 05-26 06-19 07-04 09-01 10-13 11-11 11-27 12-25",
            2026: "01-01 01-19 02-16 05-25 06-19 07-03 09-07 10-12 11-11 11-26 12-25",
        },
    },
}

# Easter Sunday by decade, as month-day pairs: SRC-55, U.S. Census Bureau, Easter Dates from
# 1600 to 2099, table Date of Easter (2000-2099).
CENSUS_EASTER = {
    2000: "04-23 04-15 03-31 04-20 04-11 03-27 04-16 04-08 03-23 04-12",
    2010: "04-04 04-24 04-08 03-31 04-20 04-05 03-27 04-16 04-01 04-21",
    2020: "04-12 04-04 04-17 04-09 03-31 04-20 04-05 03-28 04-16 04-01",
    2030: "04-21 04-13 03-28 04-17 04-09 03-25 04-13 04-05 04-25 04-10",
    2040: "04-01 04-21 04-06 03-29 04-17 04-09 03-25 04-14 04-05 04-18",
    2050: "04-10 04-02 04-21 04-06 03-29 04-18 04-02 04-22 04-14 03-30",
    2060: "04-18 04-10 03-26 04-15 04-06 03-29 04-11 04-03 04-22 04-14",
    2070: "03-30 04-19 04-10 03-26 04-15 04-07 04-19 04-11 04-03 04-23",
    2080: "04-07 03-30 04-19 04-04 03-26 04-15 03-31 04-20 04-11 04-03",
    2090: "04-16 04-08 03-30 04-12 04-04 04-24 04-15 03-31 04-20 04-12",
}


def read(path: Path) -> str:
    return path.read_text(encoding="utf-8").replace("\r\n", "\n")


def month_day(day: dt.date) -> str:
    return day.strftime("%m-%d")


def closed_weekdays(code: str, year: int) -> str:
    return " ".join(month_day(day) for day, _ in reference.closed_days(code, year)
                    if day.weekday() < reference.SATURDAY)


def suite_assertions() -> list[tuple[str, str, str]]:
    """Each text assertion of the suite, continuations joined: its name, its expected
    literal and the expression it compares with."""
    text = re.sub(r'" & _\n\s*"', "", read(SUITE))
    text = re.sub(r", _\n\s*", ", ", text)
    return re.findall(r'^\s+TEST_Harness\.AssertEqualText "([^"]+)", "([^"]*)", (.+)$', text, re.M)


def suite_lists(weekdays_only: bool) -> dict[tuple[str, int], str]:
    """The expected lists that the suite compares with ListText, by code and year; the
    name of each assertion names the same code and year."""
    held = {}
    flag = "True" if weekdays_only else "False"
    for name, expected, actual in suite_assertions():
        call = re.fullmatch(rf'ListText\("(\w+)", (\d{{4}}), {flag}\)', actual)
        if call:
            code, year = call.group(1), int(call.group(2))
            assert name == f"{code}-{year}" + ("" if weekdays_only else "-list"), name
            held[(code, year)] = expected
    return held


def suite_easter() -> dict[int, str]:
    """The Easter Sundays that the suite asserts, by year."""
    held = {}
    for name, expected, actual in suite_assertions():
        call = re.fullmatch(r"MonthDay\(CORE_Calendars\.EasterSunday\((\d{4})\)\)", actual)
        if call:
            assert name == f"easter-{call.group(1)}", name
            held[int(call.group(1))] = expected
    return held


def vba_constant(name: str) -> str:
    """The text of a string constant of CORE_Calendars, its pieces joined."""
    lines = read(CORE).split("\n")
    start = next(i for i, line in enumerate(lines) if re.search(rf"Const {name}\s+As String = _$", line))
    pieces = []
    for line in lines[start + 1:]:
        pieces += re.findall(r'"([^"]*)"', line)
        if not line.rstrip().endswith(" _"):
            return "".join(pieces)
    raise AssertionError(name)


def published_years(entry: dict[str, object]) -> dict[int, str]:
    """The years of one publisher's entry, each with its closed weekdays."""
    years = entry["years"]
    assert isinstance(years, dict)
    return {int(year): str(days) for year, days in years.items()}


class PublishedListTest(unittest.TestCase):
    def test_the_reference_closes_the_weekdays_each_publisher_lists(self) -> None:
        for code, entry in PUBLISHED.items():
            for year, days in published_years(entry).items():
                with self.subTest(code=code, year=year):
                    self.assertEqual(closed_weekdays(code, year), days)

    def test_the_suite_holds_every_published_list(self) -> None:
        expected = {(code, year): days for code, entry in PUBLISHED.items()
                    for year, days in published_years(entry).items()}
        self.assertEqual(suite_lists(weekdays_only=True), expected)


class EasterTest(unittest.TestCase):
    def test_the_reference_gives_the_published_table(self) -> None:
        for decade, days in CENSUS_EASTER.items():
            for offset, day in enumerate(days.split()):
                with self.subTest(year=decade + offset):
                    self.assertEqual(month_day(reference.easter(decade + offset)), day)

    def test_easter_is_a_sunday_from_22_march_to_25_april_in_every_covered_year(self) -> None:
        for year in range(reference.FIRST_YEAR, reference.LAST_YEAR + 1):
            day = reference.easter(year)
            self.assertEqual(day.weekday(), reference.SUNDAY, year)
            self.assertTrue(dt.date(year, 3, 22) <= day <= dt.date(year, 4, 25), year)

    def test_the_suite_holds_every_covered_year(self) -> None:
        held = suite_easter()
        self.assertEqual(held, {year: month_day(reference.easter(year))
                                for year in range(reference.FIRST_YEAR, reference.LAST_YEAR + 1)})
        for decade, days in CENSUS_EASTER.items():
            for offset, day in enumerate(days.split()):
                self.assertEqual(held[decade + offset], day)


class YearListTest(unittest.TestCase):
    def test_each_full_list_of_the_suite_is_the_reference(self) -> None:
        lists = suite_lists(weekdays_only=False)
        self.assertGreater(len(lists), 30)
        for (code, year), days in lists.items():
            with self.subTest(code=code, year=year):
                self.assertEqual(days, ";".join(f"{month_day(day)} {name}"
                                                for day, name in reference.closed_days(code, year)))

    def test_every_exception_year_has_a_full_list(self) -> None:
        listed = set(suite_lists(weekdays_only=False))
        for code, rows in reference.EXCEPTIONS.items():
            for text, _, _ in rows:
                with self.subTest(code=code, day=text):
                    self.assertIn((code, int(text[:4])), listed)

    def test_no_holiday_moves_into_another_year(self) -> None:
        for code, _ in reference.CALENDARS:
            for year in range(reference.FIRST_YEAR, reference.LAST_YEAR + 1):
                days = [day for day, _ in reference.closed_days(code, year)]
                self.assertTrue(all(day.year == year for day in days), (code, year))
                self.assertEqual(days, sorted(set(days)), (code, year))


class TableTest(unittest.TestCase):
    def test_the_codes_table_is_the_data_contract_s(self) -> None:
        text = read(DATA_CONTRACT)
        section = text[text.index('<a id="calendar-codes"></a>'):text.index('<a id="calendar-argument">')]
        rows = re.findall(r"^\| `(\w+)` \| ([^|]+?) \| ([^|]+?) \|", section, re.M)
        contract = [(code, description, [] if aliases == "—" else re.findall(r"`(\w+)`", aliases))
                    for code, description, aliases in rows]
        core = [(code, description, aliases.split(",") if aliases else [])
                for code, description, aliases in
                (row.split("|") for row in vba_constant("CALENDAR_TABLE").split(";"))]
        self.assertEqual(core, contract)
        self.assertEqual([(code, description) for code, description, _ in core],
                         list(reference.CALENDARS))
        self.assertEqual([(alias, code) for code, _, aliases in core for alias in aliases],
                         list(reference.ALIASES))

    def test_the_exceptions_are_the_methodology_s(self) -> None:
        text = read(CALENDARS_MD)
        for code in ("EUTA", "USGS", "NYSE", "GBLO"):
            with self.subTest(code=code):
                start = text.index(f'<a id="{code.lower()}"></a>')
                end = text.index("<a id=", start + 10)
                rows = re.findall(r"^\| (\d{4}-\d\d-\d\d) \| (Closed|Open)[^|]*\| ([^|]+?) \|",
                                  text[start:end], re.M)
                methodology = [(day, kind == "Closed", name if kind == "Closed" else "")
                               for day, kind, name in rows]
                core = [(day, kind == "C", name) for day, kind, name in
                        (row.split("|") for row in vba_constant(f"EXCEPTIONS_{code}").split(";"))]
                self.assertEqual(core, methodology)
                self.assertEqual(core, list(reference.EXCEPTIONS[code]))


if __name__ == "__main__":
    unittest.main()
