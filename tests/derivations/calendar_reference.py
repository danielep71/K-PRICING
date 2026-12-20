#!/usr/bin/env python3
"""Reference rules of the built-in calendars, for tests/modules/TEST_CoreCalendars.bas.

A second implementation of docs/methodology/CALENDARS.md, written from that document
and not from the VBA: the rules, the observance of each publisher, the exceptions and
the names. Its author also wrote CORE_Calendars, so it is a cross-check that catches a
slip in either, not an independent reference: the values it derives stay illustrative
(docs/methodology/TEST_CASES.md, Reference classes). The publishers' own lists, which
tests/test_calendar_reference.py holds, are what validate the calendars.

Easter is computed here by the Gauss formula with Lichtenberg's corrections, a different
formulation from the one CORE_Calendars uses, so that the two agree only when both are
right.

Run it with a code and a year to print that year's closed days:
    python tests/derivations/calendar_reference.py GBLO 2022
"""

from __future__ import annotations

import datetime as dt
import sys

FIRST_YEAR = 2000
LAST_YEAR = 2199

# The codes table of the data contract, in its order: code, description.
CALENDARS = (
    ("EUTA", "TARGET settlement days, euro area"),
    ("USNY", "New York banking days, on the Federal Reserve holiday schedule"),
    ("USGS", "U.S. Government Securities business days, on SIFMA's recommendations"),
    ("NYSE", "New York Stock Exchange business days"),
    ("GBLO", "London banking days, on the bank holidays of England and Wales"),
    ("NONE", "No holidays: only the weekend closes a day"),
)
# The aliases, in the order of the codes table: alias, code.
ALIASES = (
    ("TARGET", "EUTA"), ("TARGET2", "EUTA"), ("T2", "EUTA"),
    ("FED", "USNY"),
    ("SIFMA", "USGS"),
    ("XNYS", "NYSE"),
    ("LONDON", "GBLO"),
)

OBSERVED = " (observed)"
MONDAY, THURSDAY, FRIDAY, SATURDAY, SUNDAY = 0, 3, 4, 5, 6

# Exceptions: (date, closed, name); an open row has no name.
EXCEPTIONS: dict[str, tuple[tuple[str, bool, str], ...]] = {
    "EUTA": (("2001-12-31", True, "Euro changeover closing day"),),
    "USNY": (),
    "USGS": (
        ("2001-09-11", True, "Market closure"),
        ("2001-09-12", True, "Market closure"),
        ("2004-06-11", True, "National day of mourning"),
        ("2007-01-02", False, ""),
        ("2007-04-06", False, ""),
        ("2010-04-02", False, ""),
        ("2012-04-06", False, ""),
        ("2012-10-30", True, "Hurricane Sandy"),
        ("2015-04-03", False, ""),
        ("2018-12-05", True, "National day of mourning"),
        ("2021-04-02", False, ""),
        ("2023-04-07", False, ""),
        ("2026-04-03", False, ""),
    ),
    "NYSE": (
        ("2001-09-11", True, "Market closure"),
        ("2001-09-12", True, "Market closure"),
        ("2001-09-13", True, "Market closure"),
        ("2001-09-14", True, "Market closure"),
        ("2004-06-11", True, "National day of mourning"),
        ("2007-01-02", True, "National day of mourning"),
        ("2012-10-29", True, "Hurricane Sandy"),
        ("2012-10-30", True, "Hurricane Sandy"),
        ("2018-12-05", True, "National day of mourning"),
        ("2025-01-09", True, "National day of mourning"),
    ),
    "GBLO": (
        ("2002-05-27", False, ""),
        ("2002-06-03", True, "Golden Jubilee Bank Holiday"),
        ("2002-06-04", True, "Spring Bank Holiday"),
        ("2011-04-29", True, "Royal Wedding Bank Holiday"),
        ("2012-05-28", False, ""),
        ("2012-06-04", True, "Spring Bank Holiday"),
        ("2012-06-05", True, "Diamond Jubilee Bank Holiday"),
        ("2020-05-04", False, ""),
        ("2020-05-08", True, "Early May Bank Holiday (VE Day)"),
        ("2022-05-30", False, ""),
        ("2022-06-02", True, "Spring Bank Holiday"),
        ("2022-06-03", True, "Platinum Jubilee Bank Holiday"),
        ("2022-09-19", True, "Bank Holiday for the State Funeral of Queen Elizabeth II"),
        ("2023-05-08", True, "Bank Holiday for the Coronation of King Charles III"),
    ),
    "NONE": (),
}


def easter(year: int) -> dt.date:
    """Gregorian Easter Sunday: Gauss's formula with Lichtenberg's corrections."""
    k = year // 100
    m = 15 + (3 * k + 3) // 4 - (8 * k + 13) // 25
    s = 2 - (3 * k + 3) // 4
    a = year % 19
    d = (19 * a + m) % 30
    r = (d + a // 11) // 29
    og = 21 + d - r
    sz = 7 - (year + year // 4 + s) % 7
    oe = 7 - (og - sz) % 7
    os_ = og + oe  # days after 1 March, counting 1 March as day 1
    return dt.date(year, 3, 1) + dt.timedelta(days=os_ - 1)


def nth_weekday(year: int, month: int, weekday: int, n: int) -> dt.date:
    first = dt.date(year, month, 1)
    return first + dt.timedelta(days=(weekday - first.weekday()) % 7 + 7 * (n - 1))


def last_weekday(year: int, month: int, weekday: int) -> dt.date:
    after = dt.date(year + (month == 12), month % 12 + 1, 1)
    last = after - dt.timedelta(days=1)
    return last - dt.timedelta(days=(last.weekday() - weekday) % 7)


def us_rules(code: str, year: int) -> list[tuple[str, dt.date]]:
    """The holidays of USNY, USGS or NYSE on their rule dates, before observance."""
    rules = [("New Year's Day", dt.date(year, 1, 1)),
             ("Martin Luther King Jr. Day", nth_weekday(year, 1, MONDAY, 3)),
             ("Washington's Birthday", nth_weekday(year, 2, MONDAY, 3))]
    if code in ("USGS", "NYSE"):
        rules.append(("Good Friday", easter(year) - dt.timedelta(days=2)))
    rules.append(("Memorial Day", last_weekday(year, 5, MONDAY)))
    if year >= 2022:
        rules.append(("Juneteenth", dt.date(year, 6, 19)))
    rules += [("Independence Day", dt.date(year, 7, 4)),
              ("Labor Day", nth_weekday(year, 9, MONDAY, 1))]
    if code in ("USNY", "USGS"):
        rules += [("Columbus Day", nth_weekday(year, 10, MONDAY, 2)),
                  ("Veterans Day", dt.date(year, 11, 11))]
    rules += [("Thanksgiving Day", nth_weekday(year, 11, THURSDAY, 4)),
              ("Christmas Day", dt.date(year, 12, 25))]
    return rules


def us_days(code: str, year: int) -> dict[dt.date, str]:
    days: dict[dt.date, str] = {}
    for name, day in us_rules(code, year):
        days[day] = name
        if day.weekday() == SUNDAY:
            days[day + dt.timedelta(days=1)] = name + OBSERVED
        elif (day.weekday() == SATURDAY and code != "USNY"
              and name not in ("New Year's Day", "Veterans Day")):
            days[day - dt.timedelta(days=1)] = name + OBSERVED
    return days


def euta_days(year: int) -> dict[dt.date, str]:
    sunday = easter(year)
    return {dt.date(year, 1, 1): "New Year's Day",
            sunday - dt.timedelta(days=2): "Good Friday",
            sunday + dt.timedelta(days=1): "Easter Monday",
            dt.date(year, 5, 1): "Labour Day",
            dt.date(year, 12, 25): "Christmas Day",
            dt.date(year, 12, 26): "Boxing Day"}


def gblo_days(year: int) -> dict[dt.date, str]:
    sunday = easter(year)
    days = {dt.date(year, 1, 1): "New Year's Day",
            sunday - dt.timedelta(days=2): "Good Friday",
            sunday + dt.timedelta(days=1): "Easter Monday",
            nth_weekday(year, 5, MONDAY, 1): "Early May Bank Holiday",
            last_weekday(year, 5, MONDAY): "Spring Bank Holiday",
            last_weekday(year, 8, MONDAY): "Summer Bank Holiday",
            dt.date(year, 12, 25): "Christmas Day",
            dt.date(year, 12, 26): "Boxing Day"}
    # A weekend holiday moves to the next weekday that is not a bank holiday; New Year's
    # Day first, then Christmas Day before Boxing Day.
    for day in (dt.date(year, 1, 1), dt.date(year, 12, 25), dt.date(year, 12, 26)):
        if day.weekday() >= SATURDAY:
            target = day + dt.timedelta(days=1)
            while target.weekday() >= SATURDAY or target in days:
                target += dt.timedelta(days=1)
            days[target] = days[day] + OBSERVED
    return days


def closed_days(code: str, year: int) -> list[tuple[dt.date, str]]:
    """The closed days of a calendar in a covered year, in date order, with names."""
    if code != "NONE" and not FIRST_YEAR <= year <= LAST_YEAR:
        raise ValueError(f"{year} is outside the coverage")
    if code == "EUTA":
        days = euta_days(year)
    elif code in ("USNY", "USGS", "NYSE"):
        days = us_days(code, year)
    elif code == "GBLO":
        days = gblo_days(year)
    elif code == "NONE":
        days = {}
    else:
        raise ValueError(f"unknown calendar {code}")
    for text, closed, name in EXCEPTIONS[code]:
        day = dt.date.fromisoformat(text)
        if day.year != year:
            continue
        if closed:
            days[day] = name
        else:
            days.pop(day, None)
    return sorted(days.items())


def resolve(text: str) -> str | None:
    """The code that a code or an alias names, or None."""
    key = text.strip(" ").upper()
    if key in {code for code, _ in CALENDARS}:
        return key
    return dict(ALIASES).get(key)


if __name__ == "__main__":
    for day, name in closed_days(sys.argv[1], int(sys.argv[2])):
        print(day.isoformat(), day.strftime("%a"), name)
