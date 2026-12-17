# 📅 Built-in calendars

The holiday rules of the built-in calendars that the [calendar
argument](DATA_CONTRACT.md#calendar-argument) names, written before their code
(Decision (#89)). `CALC-11` closes a date when a rule or an exception below
closes it; [#90](https://github.com/danielep71/K-PRICING/issues/90) implements
them in the core, and its tests compare them with the publishers' own lists.
Every rule cites a [source](SOURCES.md#register) with its locator, or a
decision recorded under [Decisions](#decisions).

Only public publications are used: no holiday data comes from a production
system, a vendor feed or a private calendar.

<a id="coverage"></a>

## Coverage

Each built-in calendar covers **2000-01-01 to 2199-12-31**, both included.
A date outside it is `#N/A`, `CALENDAR_COVERAGE`, under the coverage rule of
the [business-day contracts](CALCULATION_CONTRACTS.md#business-day-contracts).

- **From 2000:** every rule and every exception from 2000 on is listed below
  with its source. Earlier years hold closures that no public list gathers,
  such as TARGET's first calendars of 1999 and the market closures of the
  1990s, and a calendar that silently misses one returns a plausible but
  wrong date.
- **To 2199:** a publisher announces its holidays one to five years ahead.
  Beyond that the rules below are a projection, which a later announcement,
  such as a one-off closure, can change. The cap lets a 100-year instrument
  that starts in 2099 be scheduled, and refuses a date in 9999 rather than
  judge it by today's rules.
- **A changed rule:** when a publisher announces a closure or a change, it is
  added here and to the code in the same change, with its source, as a
  `behavior-change` for the dates it affects.

<a id="easter"></a>

## Easter

Good Friday and Easter Monday are two days before and one day after Easter
Sunday of the Gregorian calendar, computed for each year with the Gregorian
Easter algorithm ([SRC-54](SOURCES.md#register)). It holds for every year of
the coverage, and needs neither a table nor the workbook's date system: Easter
is computed as a year, month and day, never from a serial. The tests compare
it with the published table of Easter dates for 2000 to 2099
([SRC-55](SOURCES.md#register)); for 2100 to 2199, which no table reached
covers, with a second, independent formulation of the algorithm.

<a id="observance"></a>

## Observance

A holiday that falls on a weekend is either lost or moved to a weekday, by
the publisher's own rule. Both the holiday's date and the day it moves to are
closed (`CALC-11` step 1).

| Calendar | Holiday on a Saturday | Holiday on a Sunday | Source |
| --- | --- | --- | --- |
| `EUTA` | Not moved | Not moved | [SRC-17](SOURCES.md#register), *T2 opening hours*: the closing days are fixed dates, with no substitute day |
| `USNY` | Not moved: the Reserve Banks are open on the Friday before | Moved to the Monday after | [SRC-19](SOURCES.md#register), *Saturday and Sunday holidays* |
| `USGS` | Moved to the Friday before, except New Year's Day and Veterans Day, which are not moved | Moved to the Monday after | [SRC-25](SOURCES.md#register), the observed dates of each year; [SRC-26](SOURCES.md#register), rows *holiday falls on a Saturday* and *holiday occurs on a Saturday* |
| `NYSE` | Moved to the Friday before, except New Year's Day, which is not moved: that Friday ends a yearly accounting period | Moved to the Monday after | [SRC-34](SOURCES.md#register), Rule 7.2 and its footnote 6; [SRC-33](SOURCES.md#register), footnote 2 |
| `GBLO` | Moved to the next weekday that is not already a bank holiday | Moved to the next weekday that is not already a bank holiday | [SRC-41](SOURCES.md#register), *substitute day*; [SRC-44](SOURCES.md#register), paragraph 1 |

- **`GBLO` at Christmas:** Christmas Day is moved first, then Boxing Day. On a
  Saturday 25 December the bank holidays are Monday 27 and Tuesday 28; on a
  Sunday 25 December they are Monday 26 (Boxing Day) and Tuesday 27 (Christmas
  Day). Schedule 1 of the 1971 Act states the second case
  ([SRC-44](SOURCES.md#register)), and gov.uk lists both for 2021 and 2022
  ([SRC-42](SOURCES.md#register)).
- **The weekend argument:** observance is the publisher's and assumes a
  Saturday and Sunday weekend. `Opt_Weekend` decides which weekdays are
  closed; it never moves a holiday
  ([weekend argument](DATA_CONTRACT.md#weekend-argument)).

<a id="names"></a>

## Names

`KPR_Dates_HolidayName` and `KPR_Dates_Holidays` (`CALC-16`) return the names
of the tables below, in English. One holiday has one name in every calendar,
so that a joint calendar names it once: the federal holiday of the third
Monday of February is *Washington's Birthday* in `USNY`, `USGS` and `NYSE`,
the name of the statute ([SRC-20](SOURCES.md#register)), although SIFMA writes
*Presidents Day*. A moved holiday is named on its new date with ` (observed)`
after its name, such as *Christmas Day (observed)*; an exception is named as
its table says.

<a id="euta"></a>

## `EUTA` TARGET

TARGET, now T2, settles euro payments. The ECB set the closing days year by
year until 2001, and from 2002 by a long-term calendar
([SRC-16](SOURCES.md#register)), now in the TARGET Guideline
([SRC-18](SOURCES.md#register), Appendix V, point 2).

| Name | Date | From | Source |
| --- | --- | --- | --- |
| New Year's Day | 1 January | 2000 | [SRC-14](SOURCES.md#register); [SRC-16](SOURCES.md#register); [SRC-17](SOURCES.md#register) |
| Good Friday | Easter Sunday less 2 days | 2000 | [SRC-14](SOURCES.md#register); [SRC-16](SOURCES.md#register); [SRC-17](SOURCES.md#register) |
| Easter Monday | Easter Sunday plus 1 day | 2000 | [SRC-14](SOURCES.md#register); [SRC-16](SOURCES.md#register); [SRC-17](SOURCES.md#register) |
| Labour Day | 1 May | 2000 | [SRC-14](SOURCES.md#register); [SRC-16](SOURCES.md#register); [SRC-17](SOURCES.md#register) |
| Christmas Day | 25 December | 2000 | [SRC-14](SOURCES.md#register); [SRC-16](SOURCES.md#register); [SRC-17](SOURCES.md#register) |
| Boxing Day | 26 December | 2000 | [SRC-14](SOURCES.md#register); [SRC-16](SOURCES.md#register); [SRC-17](SOURCES.md#register) |

| Date | Exception | Name | Source |
| --- | --- | --- | --- |
| 2001-12-31 | Closed | Euro changeover closing day | [SRC-15](SOURCES.md#register) |

<a id="usny"></a>

## `USNY` Federal Reserve

New York banking days, on the holiday schedule of the Federal Reserve Banks
([SRC-19](SOURCES.md#register)), which observe the federal holidays of 5
U.S.C. 6103 ([SRC-20](SOURCES.md#register)).

| Name | Date | From | Source |
| --- | --- | --- | --- |
| New Year's Day | 1 January | 2000 | [SRC-19](SOURCES.md#register); [SRC-20](SOURCES.md#register), (a) |
| Martin Luther King Jr. Day | Third Monday of January | 2000 | [SRC-19](SOURCES.md#register); [SRC-20](SOURCES.md#register), (a) |
| Washington's Birthday | Third Monday of February | 2000 | [SRC-19](SOURCES.md#register); [SRC-20](SOURCES.md#register), (a) |
| Memorial Day | Last Monday of May | 2000 | [SRC-19](SOURCES.md#register); [SRC-20](SOURCES.md#register), (a) |
| Juneteenth | 19 June | 2022 | [SRC-19](SOURCES.md#register); [SRC-21](SOURCES.md#register): the Reserve Banks did not close in 2021. That they first closed on 20 June 2022 is an assumption (#89): no Federal Reserve page of 2022 was found |
| Independence Day | 4 July | 2000 | [SRC-19](SOURCES.md#register); [SRC-20](SOURCES.md#register), (a) |
| Labor Day | First Monday of September | 2000 | [SRC-19](SOURCES.md#register); [SRC-20](SOURCES.md#register), (a) |
| Columbus Day | Second Monday of October | 2000 | [SRC-19](SOURCES.md#register); [SRC-20](SOURCES.md#register), (a) |
| Veterans Day | 11 November | 2000 | [SRC-19](SOURCES.md#register); [SRC-20](SOURCES.md#register), (a) |
| Thanksgiving Day | Fourth Thursday of November | 2000 | [SRC-19](SOURCES.md#register); [SRC-20](SOURCES.md#register), (a) |
| Christmas Day | 25 December | 2000 | [SRC-19](SOURCES.md#register); [SRC-20](SOURCES.md#register), (a) |

No exception closes a day. These dates are **open**, although the Board of
Governors or the federal government closed:

| Date | Why it stays open | Source |
| --- | --- | --- |
| 2021-06-18 | Juneteenth became a federal holiday on 17 June 2021; the Board closed, the Reserve Banks' services operated normally | [SRC-21](SOURCES.md#register) |
| 2018-12-05 | National day of mourning: the Board closed, the Reserve Bank payment services operated | [SRC-22](SOURCES.md#register) |
| 2025-01-09 | National day of mourning: the Board closed, the Reserve Bank payment services operated | [SRC-23](SOURCES.md#register) |

<a id="usgs"></a>

## `USGS` SIFMA

U.S. Government Securities business days, as FpML defines the centre
([SRC-49](SOURCES.md#register)): the days that SIFMA does not recommend as a
full close of the U.S. bond market ([SRC-24](SOURCES.md#register),
[SRC-25](SOURCES.md#register), [SRC-26](SOURCES.md#register)). An early close
is a business day.

| Name | Date | From | Source |
| --- | --- | --- | --- |
| New Year's Day | 1 January | 2000 | [SRC-26](SOURCES.md#register); [SRC-25](SOURCES.md#register); [SRC-24](SOURCES.md#register) |
| Martin Luther King Jr. Day | Third Monday of January | 2000 | as above |
| Washington's Birthday | Third Monday of February | 2000 | as above |
| Good Friday | Easter Sunday less 2 days | 2000 | as above; years with an early close are exceptions |
| Memorial Day | Last Monday of May | 2000 | as above |
| Juneteenth | 19 June | 2022 | [SRC-27](SOURCES.md#register); [SRC-25](SOURCES.md#register) |
| Independence Day | 4 July | 2000 | as for New Year's Day |
| Labor Day | First Monday of September | 2000 | as above |
| Columbus Day | Second Monday of October | 2000 | as above |
| Veterans Day | 11 November | 2000 | as above |
| Thanksgiving Day | Fourth Thursday of November | 2000 | as above |
| Christmas Day | 25 December | 2000 | as above |

| Date | Exception | Name | Source |
| --- | --- | --- | --- |
| 2001-09-11 | Closed: attacks of 11 September | Market closure | Assumption (#89): no BMA document found; contemporary EMTA and CBOT notices report the bond market closed on 11 and 12 September and reopened on 13 September with an early close |
| 2001-09-12 | Closed: attacks of 11 September | Market closure | Assumption (#89), as above |
| 2004-06-11 | Closed: national day of mourning for President Reagan | National day of mourning | Assumption (#89): [SRC-36](SOURCES.md#register) confirms the closure of the securities markets but does not name the bond market, and no BMA document was found |
| 2007-01-02 | Open: early close on the national day of mourning for President Ford | — | [SRC-37](SOURCES.md#register): *the early close of the bond markets* |
| 2007-04-06 | Open: early close on Good Friday | — | [SRC-26](SOURCES.md#register), 2007 |
| 2010-04-02 | Open: early close on Good Friday, for the employment report | — | [SRC-26](SOURCES.md#register), 2010 |
| 2012-04-06 | Open: early close on Good Friday | — | [SRC-26](SOURCES.md#register), 2012 |
| 2012-10-30 | Closed: Hurricane Sandy | Hurricane Sandy | [SRC-26](SOURCES.md#register), 2012 |
| 2015-04-03 | Open: early close on Good Friday, for the employment report | — | [SRC-28](SOURCES.md#register); [SRC-25](SOURCES.md#register), 2015. [SRC-26](SOURCES.md#register) shows a full close, which SIFMA's own releases contradict |
| 2018-12-05 | Closed: national day of mourning for President George H. W. Bush | National day of mourning | [SRC-31](SOURCES.md#register); [SRC-26](SOURCES.md#register), 2018 |
| 2021-04-02 | Open: early close on Good Friday | — | [SRC-25](SOURCES.md#register), 2021 |
| 2023-04-07 | Open: early close on Good Friday | — | [SRC-25](SOURCES.md#register), 2023 |
| 2026-04-03 | Open: early close on Good Friday | — | [SRC-29](SOURCES.md#register) |

- **Early closes that stay business days:** 2012-10-29, the first day of
  Hurricane Sandy ([SRC-30](SOURCES.md#register)), and 2025-01-09, the
  national day of mourning for President Carter
  ([SRC-32](SOURCES.md#register)).
- **New Year's Day on a Saturday:** 2005, 2011 and 2022 have no closure on the
  Friday before ([SRC-26](SOURCES.md#register), 2004 and 2010;
  [SRC-25](SOURCES.md#register), 2021).
- **Veterans Day on a Saturday:** 2000, 2006, 2017 and 2023 have no closure on
  the Friday before ([SRC-26](SOURCES.md#register), 2000 and 2006;
  [SRC-25](SOURCES.md#register), 2017 and 2023).

<a id="nyse"></a>

## `NYSE` New York Stock Exchange

NYSE business days, as FpML defines the centre
([SRC-49](SOURCES.md#register)), with the holidays of NYSE Rule 7.2
([SRC-34](SOURCES.md#register)) as the NYSE publishes them
([SRC-33](SOURCES.md#register)). It has no Columbus Day or Veterans Day, and
it has Good Friday.

| Name | Date | From | Source |
| --- | --- | --- | --- |
| New Year's Day | 1 January | 2000 | [SRC-34](SOURCES.md#register); [SRC-33](SOURCES.md#register) |
| Martin Luther King Jr. Day | Third Monday of January | 2000 | as above |
| Washington's Birthday | Third Monday of February | 2000 | as above |
| Good Friday | Easter Sunday less 2 days | 2000 | as above |
| Memorial Day | Last Monday of May | 2000 | as above |
| Juneteenth | 19 June | 2022 | [SRC-34](SOURCES.md#register), the 2021 amendment |
| Independence Day | 4 July | 2000 | as for New Year's Day |
| Labor Day | First Monday of September | 2000 | as above |
| Thanksgiving Day | Fourth Thursday of November | 2000 | as above |
| Christmas Day | 25 December | 2000 | as above |

| Date | Exception | Name | Source |
| --- | --- | --- | --- |
| 2001-09-11 | Closed: attacks of 11 September | Market closure | [SRC-35](SOURCES.md#register): the markets reopen on Monday 17 September |
| 2001-09-12 | Closed: attacks of 11 September | Market closure | [SRC-35](SOURCES.md#register) |
| 2001-09-13 | Closed: attacks of 11 September | Market closure | [SRC-35](SOURCES.md#register) |
| 2001-09-14 | Closed: attacks of 11 September | Market closure | [SRC-35](SOURCES.md#register) |
| 2004-06-11 | Closed: national day of mourning for President Reagan | National day of mourning | [SRC-36](SOURCES.md#register) |
| 2007-01-02 | Closed: national day of mourning for President Ford | National day of mourning | [SRC-37](SOURCES.md#register): *closure of the equities markets* |
| 2012-10-29 | Closed: Hurricane Sandy | Hurricane Sandy | [SRC-38](SOURCES.md#register): the markets reopen on 31 October |
| 2012-10-30 | Closed: Hurricane Sandy | Hurricane Sandy | [SRC-38](SOURCES.md#register) |
| 2018-12-05 | Closed: national day of mourning for President George H. W. Bush | National day of mourning | [SRC-39](SOURCES.md#register) |
| 2025-01-09 | Closed: national day of mourning for President Carter | National day of mourning | [SRC-40](SOURCES.md#register) |

<a id="gblo"></a>

## `GBLO` London

London banking days: the bank holidays of England and Wales, under the Banking
and Financial Dealings Act 1971 ([SRC-43](SOURCES.md#register),
[SRC-44](SOURCES.md#register)) and the royal proclamations made under it, as
gov.uk lists them ([SRC-41](SOURCES.md#register),
[SRC-42](SOURCES.md#register)).

| Name | Date | From | Source |
| --- | --- | --- | --- |
| New Year's Day | 1 January | 2000 | [SRC-41](SOURCES.md#register); [SRC-42](SOURCES.md#register) |
| Good Friday | Easter Sunday less 2 days | 2000 | [SRC-43](SOURCES.md#register), (4); [SRC-41](SOURCES.md#register) |
| Easter Monday | Easter Sunday plus 1 day | 2000 | [SRC-44](SOURCES.md#register), paragraph 1 |
| Early May Bank Holiday | First Monday of May | 2000 | [SRC-41](SOURCES.md#register); [SRC-42](SOURCES.md#register) |
| Spring Bank Holiday | Last Monday of May | 2000 | [SRC-44](SOURCES.md#register), paragraph 1 |
| Summer Bank Holiday | Last Monday of August | 2000 | [SRC-44](SOURCES.md#register), paragraph 1 |
| Christmas Day | 25 December | 2000 | [SRC-43](SOURCES.md#register), (4); [SRC-41](SOURCES.md#register) |
| Boxing Day | 26 December | 2000 | [SRC-44](SOURCES.md#register), paragraph 1 |

A moved bank holiday is two rows: its rule date opens, and its new date
closes.

| Date | Exception | Name | Source |
| --- | --- | --- | --- |
| 2002-05-27 | Open: the Spring Bank Holiday moves to 4 June | — | [SRC-45](SOURCES.md#register) |
| 2002-06-03 | Closed: Golden Jubilee | Golden Jubilee Bank Holiday | [SRC-45](SOURCES.md#register) |
| 2002-06-04 | Closed: the moved Spring Bank Holiday | Spring Bank Holiday | [SRC-45](SOURCES.md#register) |
| 2011-04-29 | Closed: royal wedding | Royal Wedding Bank Holiday | [SRC-46](SOURCES.md#register) |
| 2012-05-28 | Open: the Spring Bank Holiday moves to 4 June | — | [SRC-47](SOURCES.md#register) |
| 2012-06-04 | Closed: the moved Spring Bank Holiday | Spring Bank Holiday | [SRC-47](SOURCES.md#register) |
| 2012-06-05 | Closed: Diamond Jubilee | Diamond Jubilee Bank Holiday | [SRC-47](SOURCES.md#register) |
| 2020-05-04 | Open: the Early May Bank Holiday moves to 8 May | — | [SRC-48](SOURCES.md#register) |
| 2020-05-08 | Closed: the moved Early May Bank Holiday, VE Day | Early May Bank Holiday (VE Day) | [SRC-48](SOURCES.md#register) |
| 2022-05-30 | Open: the Spring Bank Holiday moves to 2 June | — | [SRC-42](SOURCES.md#register) |
| 2022-06-02 | Closed: the moved Spring Bank Holiday | Spring Bank Holiday | [SRC-42](SOURCES.md#register) |
| 2022-06-03 | Closed: Platinum Jubilee | Platinum Jubilee Bank Holiday | [SRC-42](SOURCES.md#register) |
| 2022-09-19 | Closed: State Funeral of Queen Elizabeth II | Bank Holiday for the State Funeral of Queen Elizabeth II | [SRC-42](SOURCES.md#register) |
| 2023-05-08 | Closed: coronation of King Charles III | Bank Holiday for the Coronation of King Charles III | [SRC-42](SOURCES.md#register) |

<a id="validation"></a>

## Validation

[#90](https://github.com/danielep71/K-PRICING/issues/90) tests each calendar
against the publisher's own list for the years it publishes, as `published`
values: gov.uk for `GBLO` ([SRC-42](SOURCES.md#register), 2021 to 2029), the
NYSE for `NYSE` ([SRC-33](SOURCES.md#register), 2026 to 2028), SIFMA for
`USGS` ([SRC-25](SOURCES.md#register), 2015 to 2025, and
[SRC-24](SOURCES.md#register), 2026), the Federal Reserve for `USNY`
([SRC-19](SOURCES.md#register), 2026 to 2030) and the ECB rule for `EUTA`; and
every exception row above, with the days before and after it.

`tests/derivations/calendar_reference.py` computes every calendar again from
the tables of this page, apart from the VBA. `tests/test_calendar_reference.py`
compares it with the publishers' lists, with the Easter table
([SRC-55](SOURCES.md#register)), with the exception and code tables of
`CORE_Calendars` and with every literal of the `core-calendars` suite
(`tests/modules/TEST_CoreCalendars.bas`), which runs the VBA in Excel.

## Decisions

| Date | Decision | Reason | Issue |
| --- | --- | --- | --- |
| *Illustrative* | How a rule the source leaves open is applied | Why | Link |
| 2026-12-16 | The built-in calendars cover 2000-01-01 to 2199-12-31; a date outside is `#N/A`, `CALENDAR_COVERAGE` | Every rule and exception from 2000 has a public source; earlier closures are not gathered anywhere; beyond the announced years a rule is a projection, and a cap refuses dates no rule can vouch for | [#89](https://github.com/danielep71/K-PRICING/issues/89) |
| 2026-12-16 | A holiday is a full closure of the calendar's settlement or trading; an early close, and a closure of the publisher's offices that its settlement does not follow, are business days | A business day is a day on which the market settles; an early close settles | [#89](https://github.com/danielep71/K-PRICING/issues/89) |
| 2026-12-16 | `USNY` follows the Federal Reserve Banks, not the Board: no Good Friday, a Saturday holiday not moved, and Board-only closures open | The Reserve Banks run the settlement that New York banking days serve; the Board's office closures do not stop it | [#89](https://github.com/danielep71/K-PRICING/issues/89) |
| 2026-12-16 | One holiday has one English name in every calendar, the statute's where there is one, with ` (observed)` on a moved date | A joint calendar names a shared holiday once | [#89](https://github.com/danielep71/K-PRICING/issues/89) |
| 2026-12-17 | `USGS` does not move Veterans Day from a Saturday to the Friday before, as it does not move New Year's Day | SIFMA's lists show no closure on the Friday before in 2000, 2006, 2017 and 2023, while they move the other Saturday holidays | [#90](https://github.com/danielep71/K-PRICING/issues/90) |
| 2026-12-17 | The calendar core keeps no cache: each call builds its list of closed days again, and returns new arrays | The core holds no mutable state ([repository structure](../REPOSITORY_STRUCTURE.md)); a year is at most a few dozen dates, and a caller that needs a cache keeps its own | [#90](https://github.com/danielep71/K-PRICING/issues/90) |
| 2026-12-17 | Easter is tested against the published table for 2000 to 2099 only, and for 2100 to 2199 by two independent formulations of the algorithm that agree | No published table for 2100 to 2199 was reached; the algorithm is the same rule for every year | [#90](https://github.com/danielep71/K-PRICING/issues/90) |
