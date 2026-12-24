#!/usr/bin/env python3
"""Reference rules of the business-day core, for tests/modules/TEST_CoreBusinessDays.bas.

A second implementation of CALC-11 to CALC-16 (docs/methodology/CALCULATION_CONTRACTS.md)
and of the weekend, calendar and convention arguments (docs/methodology/DATA_CONTRACT.md),
written from those documents and not from the VBA. It walks day by day, where
CORE_BusinessDays counts whole weeks and bisects, and it rolls by the conventions'
definitions, where CORE_BusinessDays first counts what is left of the month, so that the
two agree only when both are right. Its
author also wrote CORE_BusinessDays, so it is a cross-check, not an independent
reference: the values it derives stay illustrative (docs/methodology/TEST_CASES.md,
Reference classes). The published examples of WORKDAY.INTL and NETWORKDAYS.INTL
(SRC-52, SRC-53), which tests/test_business_day_reference.py holds, check it.

The holidays of the built-in calendars come from tests/derivations/calendar_reference.py.

Run it with a calendar, a date, a shift and a weekend to print the shifted date:
    python tests/derivations/business_day_reference.py "EUTA" 2026-12-24 1 1
or with a convention in place of the shift to print the rolled date:
    python tests/derivations/business_day_reference.py "EUTA" 2026-12-25 MF 1

A calendar is written as rows joined by "|": codes joined by "+", or a user holiday as
an ISO date, with its description after "=" (2026-12-24=Office closed).
"""

from __future__ import annotations

import calendar
import datetime as dt
import functools
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import calendar_reference  # noqa: E402

WINDOW_FIRST = dt.date(1900, 3, 1)
WINDOW_LAST = dt.date(9999, 12, 31)
COVERAGE_FIRST = dt.date(calendar_reference.FIRST_YEAR, 1, 1)
COVERAGE_LAST = dt.date(calendar_reference.LAST_YEAR, 12, 31)


class Refused(Exception):
    """A rule refused the input: the condition identifier of the data contract."""


def weekend(value: int | float | str) -> tuple[bool, ...]:
    """The closed weekdays of an Opt_Weekend, Monday first (DATA_CONTRACT.md, Weekend argument)."""
    if isinstance(value, str):
        if len(value) != 7 or any(ch not in "01" for ch in value):
            raise Refused("CONTROL_TOKEN_UNKNOWN")
        if value == "1111111":
            raise Refused("WEEKEND_NO_BUSINESS_DAY")
        return tuple(ch == "1" for ch in value)
    whole = round(value)
    if abs(value - whole) > 1e-9:
        raise Refused("CONTROL_TOKEN_UNKNOWN")
    # Excel's numbering: 1 Saturday-Sunday ... 7 Friday-Saturday, 11 Sunday ... 17 Saturday.
    pairs = {1: (5, 6), 2: (6, 0), 3: (0, 1), 4: (1, 2), 5: (2, 3), 6: (3, 4), 7: (4, 5)}
    singles = {11: 6, 12: 0, 13: 1, 14: 2, 15: 3, 16: 4, 17: 5}
    if whole in pairs:
        closed = set(pairs[whole])
    elif whole in singles:
        closed = {singles[whole]}
    else:
        raise Refused("CONTROL_TOKEN_UNKNOWN")
    return tuple(day in closed for day in range(7))


def flags_text(value: int | float | str) -> str:
    """The closed weekdays as seven characters 0 or 1, Monday first, or the condition."""
    try:
        return "".join("1" if closed else "0" for closed in weekend(value))
    except Refused as refused:
        return str(refused)


@functools.lru_cache(maxsize=None)
def closed_set(code: str, year: int) -> frozenset[dt.date]:
    return frozenset(day for day, _ in calendar_reference.closed_days(code, year))


USER_HOLIDAY = "User holiday"
NAME_SEPARATOR = "; "


class Joint:
    """A joint calendar of codes and user holidays, read from rows of text.

    ``sources`` keeps the calendars in the order given, each once: a built-in code, or
    the user list at its first holiday (CALC-16 step 4). ``labels`` keeps the
    description of the first row that names a user holiday.
    """

    def __init__(self, spec: str) -> None:
        self.codes: set[str] = set()
        self.users: set[dt.date] = set()
        self.labels: dict[dt.date, str] = {}
        self.sources: list[str] = []
        for row in spec.split("|"):
            text, _, label = row.partition("=")
            try:
                day = dt.date.fromisoformat(text)
            except ValueError:
                pass
            else:
                if not self.users:
                    self.sources.append("")
                self.users.add(day)
                self.labels.setdefault(day, label)
                continue
            for part in row.split("+"):
                code = calendar_reference.resolve(part)
                if code is None:
                    raise Refused("CALENDAR_UNKNOWN")
                if code != "NONE" and code not in self.codes:
                    self.codes.add(code)
                    self.sources.append(code)

    def covered(self, day: dt.date) -> bool:
        return not self.codes or COVERAGE_FIRST <= day <= COVERAGE_LAST

    def first(self) -> dt.date:
        return COVERAGE_FIRST if self.codes else WINDOW_FIRST

    def last(self) -> dt.date:
        return COVERAGE_LAST if self.codes else WINDOW_LAST

    def holiday(self, day: dt.date) -> bool:
        return day in self.users or any(day in closed_set(code, day.year) for code in self.codes)

    def name(self, day: dt.date) -> str:
        """CALC-16 steps 3 and 4: the different names of the calendars closing the day."""
        names: list[str] = []
        for source in self.sources:
            if source:
                found = dict(calendar_reference.closed_days(source, day.year)).get(day)
            elif day in self.users:
                found = self.labels[day] or USER_HOLIDAY
            else:
                found = None
            if found is not None and found not in names:
                names.append(found)
        return NAME_SEPARATOR.join(names)


def _check(joint: Joint, *days: dt.date) -> None:
    for day in days:
        if not joint.covered(day):
            raise Refused("CALENDAR_COVERAGE")


def is_holiday(spec: str, iso: str) -> str:
    """CALC-11 as the suite writes it: TRUE, FALSE or the condition."""
    joint, day = Joint(spec), dt.date.fromisoformat(iso)
    try:
        _check(joint, day)
    except Refused as refused:
        return str(refused)
    return "TRUE" if joint.holiday(day) else "FALSE"


def is_business_day(spec: str, iso: str, opt_weekend: int | str) -> str:
    """CALC-12 step 2 as the suite writes it: TRUE, FALSE or the condition."""
    joint, day, closed = Joint(spec), dt.date.fromisoformat(iso), weekend(opt_weekend)
    try:
        _check(joint, day)
    except Refused as refused:
        return str(refused)
    return "FALSE" if closed[day.weekday()] or joint.holiday(day) else "TRUE"


def _open(joint: Joint, closed: tuple[bool, ...], day: dt.date) -> bool:
    return not closed[day.weekday()] and not joint.holiday(day)


def add_business_days(spec: str, iso: str, shift: int, opt_weekend: int | str) -> str:
    """CALC-13, day by day: the shifted date in ISO form, or the condition."""
    joint, day, closed = Joint(spec), dt.date.fromisoformat(iso), weekend(opt_weekend)
    try:
        _check(joint, day)
    except Refused as refused:
        return str(refused)
    limit = "CALENDAR_COVERAGE" if joint.codes else "RESULT_WINDOW"
    step = dt.timedelta(days=1 if shift > 0 else -1)
    remaining = abs(shift)
    while remaining:
        if day == (joint.last() if shift > 0 else joint.first()):
            return limit
        day += step
        if _open(joint, closed, day):
            remaining -= 1
    return day.isoformat()


def business_days_between(spec: str, start: str, end: str, opt_weekend: int | str) -> str:
    """CALC-14, day by day: the signed count as text, or the condition."""
    joint, closed = Joint(spec), weekend(opt_weekend)
    first, last = dt.date.fromisoformat(start), dt.date.fromisoformat(end)
    try:
        _check(joint, first, last)
    except Refused as refused:
        return str(refused)
    if first == last:
        return "0"
    one = dt.timedelta(days=1)
    low, high = (first + one, last) if first < last else (last, first - one)
    count = sum(_open(joint, closed, low + dt.timedelta(days=offset))
                for offset in range((high - low).days + 1))
    return str(count if first < last else -count)


# DATA_CONTRACT.md, Convention argument: each token and alias, after trimming and folding.
CONVENTIONS = {
    "FOLLOWING": "FOLLOWING", "F": "FOLLOWING",
    "MODFOLLOWING": "MODFOLLOWING", "MF": "MODFOLLOWING", "MODIFIED FOLLOWING": "MODFOLLOWING",
    "PRECEDING": "PRECEDING", "P": "PRECEDING",
    "MODPRECEDING": "MODPRECEDING", "MP": "MODPRECEDING", "MODIFIED PRECEDING": "MODPRECEDING",
    "NONE": "NONE", "UNADJUSTED": "NONE", "U": "NONE",
}


def convention(value: object) -> str:
    """The token a Convention names (DATA_CONTRACT.md, Convention argument), or Refused."""
    if value is None:
        raise Refused("SETTING_BLANK")
    if not isinstance(value, str):
        raise Refused("CONVENTION_TYPE_REJECTED")
    folded = value.strip(" \t").translate(str.maketrans("abcdefghijklmnopqrstuvwxyz",
                                                         "ABCDEFGHIJKLMNOPQRSTUVWXYZ"))
    if folded not in CONVENTIONS:
        raise Refused("CONVENTION_UNKNOWN")
    return CONVENTIONS[folded]


def convention_text(value: object) -> str:
    """The token, or the condition."""
    try:
        return convention(value)
    except Refused as refused:
        return str(refused)


def _walk(joint: Joint, closed: tuple[bool, ...], day: dt.date, forward: bool,
          stop_month: bool) -> dt.date | None:
    """The first business day after or before day; None when the month ends first and
    stop_month is set. Refused at the limit the walk meets."""
    limit = "CALENDAR_COVERAGE" if joint.codes else "RESULT_WINDOW"
    step = dt.timedelta(days=1 if forward else -1)
    while True:
        month_edge = day.day == (calendar.monthrange(day.year, day.month)[1] if forward else 1)
        if stop_month and month_edge:
            # The first business day in this direction lies in another month.
            return None
        if day == (joint.last() if forward else joint.first()):
            raise Refused(limit)
        day += step
        if _open(joint, closed, day):
            return day


def roll_date(spec: str, iso: str, conv: object, opt_weekend: int | str) -> str:
    """CALC-15, by the definitions: the rolled date in ISO form, or the condition."""
    joint, day, closed = Joint(spec), dt.date.fromisoformat(iso), weekend(opt_weekend)
    try:
        token = convention(conv)
        _check(joint, day)
        if token == "NONE" or _open(joint, closed, day):
            return day.isoformat()
        forward = token in ("FOLLOWING", "MODFOLLOWING")
        modified = token.startswith("MOD")
        rolled = _walk(joint, closed, day, forward, modified)
        if rolled is None:
            rolled = _walk(joint, closed, day, not forward, False)
    except Refused as refused:
        return str(refused)
    assert rolled is not None, "a walk that does not stop at the month finds a day or is refused"
    return rolled.isoformat()


def holiday_name(spec: str, iso: str) -> str:
    """CALC-16 steps 3 and 4: the holiday's name, empty text, or the condition."""
    joint, day = Joint(spec), dt.date.fromisoformat(iso)
    try:
        _check(joint, day)
    except Refused as refused:
        return str(refused)
    return joint.name(day)


def holidays(spec: str, start: str, end: str) -> list[tuple[str, str]] | str:
    """CALC-16 steps 5 and 6: the holidays from start to end with their names, by walking
    day by day, or the condition."""
    joint = Joint(spec)
    first, last = dt.date.fromisoformat(start), dt.date.fromisoformat(end)
    try:
        _check(joint, first, last)
    except Refused as refused:
        return str(refused)
    rows = [(day.isoformat(), joint.name(day))
            for day in (first + dt.timedelta(days=offset)
                        for offset in range((last - first).days + 1))
            if joint.holiday(day)]
    if not rows:
        return "HOLIDAYS_NONE"
    if 2 * len(rows) > 100_000:
        return "CAPACITY_EXCEEDED"
    return rows


def workday_intl(start: dt.date, days: int, opt_weekend: int | str,
                 holidays: list[dt.date]) -> dt.date:
    """Excel's WORKDAY.INTL (SRC-52), for the published examples."""
    spec = "|".join(day.isoformat() for day in holidays) or "NONE"
    return dt.date.fromisoformat(add_business_days(spec, start.isoformat(), days, opt_weekend))


def networkdays_intl(start: dt.date, end: dt.date, opt_weekend: int | str,
                     holidays: list[dt.date]) -> int:
    """Excel's NETWORKDAYS.INTL (SRC-53), both ends counted, for the published examples."""
    joint = Joint("|".join(day.isoformat() for day in holidays) or "NONE")
    closed = weekend(opt_weekend)
    low, high = min(start, end), max(start, end)
    count = sum(_open(joint, closed, low + dt.timedelta(days=offset))
                for offset in range((high - low).days + 1))
    return count if start <= end else -count


if __name__ == "__main__":
    try:
        SHIFT = int(sys.argv[3])
    except ValueError:
        print(roll_date(sys.argv[1], sys.argv[2], sys.argv[3], int(sys.argv[4])))
    else:
        print(add_business_days(sys.argv[1], sys.argv[2], SHIFT, int(sys.argv[4])))
