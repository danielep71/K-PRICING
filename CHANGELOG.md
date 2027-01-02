# 📜 Changelog

Notable changes to this repository, from a user's point of view. The format
follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions
follow [Semantic Versioning](https://semver.org/spec/v2.0.0.html). It is
neither a commit log nor release evidence.

## 🧭 Maintenance policy

- Add a material change under `[Unreleased]` in the pull request that makes
  it. A change nobody would notice, such as a typo or a refactor with no
  effect, needs no entry.
- Describe the observable result: what exists, what a user or contributor
  can now do, what changed in a contract, and what to do about it.
- Link the issue or pull request that holds the detail.
- Record only evidence that was produced. A static check is not an Excel run:
  say what was and was not run in Excel.
- Once a version has been released, edit an existing entry of the next
  version rather than adding one that describes a change to its unreleased
  work: an entry describes what the release contains. The first release's
  section also records, as **Changed** and **Fixed**, how its additions
  changed while it was prepared.
- Entries move into a dated section only when a release is prepared, as
  [RELEASING.md](RELEASING.md) describes. After that, until the tag exists,
  a fix for a release gate that failed on the candidate records its change in
  the dated section being released
  ([step 2](RELEASING.md#2-integrate-and-freeze-the-candidate)). A published section is not
  rewritten; a demonstrable error is corrected in review, with a line
  `Corrected after release on YYYY-MM-DD: <reason>` in that section.

<a id="date-and-version-rules"></a>

### Date and version rules

`python tools/check_changelog.py` checks the headings, dates, order, link
references and `VERSION`, and that this introduction, the *Current status* of
[RELEASING.md](RELEASING.md#current-status) and the README describe the same
release state; **Repository integrity** also checks that every link reference
points to this repository. Once a release's tag exists, its section must equal
that section at the tag, unless it holds the dated correction line above; a
correction is reported as a note. What a version number means is checked
in review.

| Rule | Standard |
| --- | --- |
| Version | `MAJOR.MINOR.PATCH`, without a leading `v` in headings |
| Release heading | `## [X.Y.Z] - YYYY-MM-DD`, with a real calendar date |
| Order | `[Unreleased]` first, then releases from newest to oldest, by version and date |
| Link references | One for `[Unreleased]` and one for every release; a release's points to `.../releases/tag/vX.Y.Z` |
| `0.y.z` | Initial development: no compatibility is promised between versions |
| Patch, minor, major | From `1.0.0`: a compatible correction, a compatible capability, an incompatible change to a calculation result, an input or output layout, or the supported VBA API |

| Category | Use for |
| --- | --- |
| **Added** | New capabilities, files, checks or tests |
| **Changed** | Changes to existing behaviour, contracts, tooling or documentation |
| **Fixed** | Corrected defects |
| **Security** | Safely disclosed security corrections |
| **Validation** | Evidence actually produced |
| **Known limitations** | Deliberate, unresolved boundaries |

Use only the categories an entry needs.

## [Unreleased]

### Added

- The calendar methodology, ahead of its code: the calendar, weekend and roll
  convention arguments of the business-day functions, with the conditions
  they will return
  ([data contract](docs/methodology/DATA_CONTRACT.md#calendar-arguments)); the
  calculation contracts `CALC-11` to `CALC-16` for holidays, business days,
  business-day shifts and counts, roll conventions and calendar listings,
  with provisional function names; and the built-in calendars `EUTA`, `USNY`,
  `USGS`, `NYSE` and `GBLO` from 2000 to 2199, with their holidays,
  observance rules, exceptions and sources
  ([built-in calendars](docs/methodology/CALENDARS.md)). `ON` and `TN` stay
  calendar days in `KPR_Dates_DateFromPillar`. No function exists yet
  ([#89](https://github.com/danielep71/K-PRICING/issues/89)).
- The calendar core, `CORE_Calendars`: the codes and aliases of the built-in
  calendars, Easter, and the closed days and holiday names of each calendar
  for any year from 2000 to 2199, with the conditions `CALENDAR_UNKNOWN` and
  `CALENDAR_COVERAGE` in the
  [conditions table](docs/methodology/DATA_CONTRACT.md#conditions). The VBA
  suite `core-calendars` tests it against the publishers' lists and a Python
  reference, and passes in Excel. `USGS` does not move Veterans Day
  from a Saturday, as SIFMA's lists show, and the
  [built-in calendars](docs/methodology/CALENDARS.md#observance) now say so.
  The business-day functions use it
  ([#90](https://github.com/danielep71/K-PRICING/issues/90)).
- The business-day core, `CORE_BusinessDays` with the class `CJointCalendar`:
  the weekend argument of `WORKDAY.INTL`, the calendar argument read as a
  joint calendar of built-in codes and user holiday dates with their
  descriptions, holiday and business-day tests, business-day shifts and
  signed counts, with the conditions `WEEKEND_NO_BUSINESS_DAY`,
  `CALENDAR_TYPE_REJECTED`, `CALENDAR_LIST_WINDOW`, `CALENDAR_LIST_SHAPE`,
  `CALENDAR_ERROR_PROPAGATED` and `SETTING_BLANK` in the
  [conditions table](docs/methodology/DATA_CONTRACT.md#conditions). The VBA
  suite `core-business-days` tests it against a Python reference that walks
  day by day and reproduces Microsoft's published examples, and passes in
  Excel ([#91](https://github.com/danielep71/K-PRICING/issues/91)).
- The roll conventions in the business-day core: the convention argument,
  read without letter case and blanks before and after, with its tokens and
  aliases, and the roll of `CALC-15` under `FOLLOWING`, `MODFOLLOWING`,
  `PRECEDING`, `MODPRECEDING` and `NONE`, with the conditions
  `CONVENTION_UNKNOWN`, `CONVENTION_TYPE_REJECTED`,
  `CONVENTION_ERROR_PROPAGATED` and `SETTING_NOT_SCALAR` in the
  [conditions table](docs/methodology/DATA_CONTRACT.md#conditions). A
  modified convention looks for a business day only within the date's month
  before it falls back, so that the last month a calendar covers rolls
  instead of failing. The VBA suite `core-business-days` tests it against
  the reference, which rolls by the definitions day by day; the worksheet
  function follows ([#92](https://github.com/danielep71/K-PRICING/issues/92)).
- The worksheet function `KPR_Dates_RollDate` in the facade
  `KPR_DATES_BUSINESS_DAYS`: a date, an array or a Range rolled by
  `Convention`, read once for the call before `Calendar`, so that each of
  its conditions is one Excel error for the whole call. It is registered
  under *KPR Dates* with the other 27 and listed in the *Business days*
  group of the **Functions** menus; the VBA suite `business-days` calls it
  as a worksheet would
  ([#92](https://github.com/danielep71/K-PRICING/issues/92)).
- 95 worksheet-function cases of `KPR_Dates_RollDate`, derived by the
  reference model of the date layer, which now reads `Convention` before
  `Calendar`: every convention and alias, the modified conventions at month
  ends and on a month with no business day, the edges of the coverage and
  the window, every condition of every argument, the order of the call's
  stages and three worksheet callers; the completeness policy now requires
  them. The Excel oracle computes 33 of them again with `WORKDAY.INTL`, and with
  `MONTH` and `IF` for a modified convention; both suites pass in Excel.
  `IMPL-03` in the source register is Excel's `WORKDAY.INTL`, `MONTH` and
  `IF`, in Excel 16.0 build 20625, 64-bit: the 33 values the oracle
  confirmed are `independent`, each citing `IMPL-03`, its formula, the
  passing run and the step of its contract; the other 62 stay
  `illustrative` ([#92](https://github.com/danielep71/K-PRICING/issues/92)).
- The holiday names and lists of `CALC-16` in the business-day core: the
  name of the holiday on a date, its different names joined with `; ` in the
  order the calendars are given, a user holiday's description or
  `User holiday`, and the holidays between two dates with their names, with
  the condition `HOLIDAYS_NONE` in the
  [conditions table](docs/methodology/DATA_CONTRACT.md#conditions). A user
  holiday list takes its place in that order at its first holiday. The VBA
  suite `core-business-days` tests it against the reference, which lists
  the holidays day by day, and checks the list of every built-in calendar,
  year by year, against `CORE_Calendars`; the worksheet functions follow
  ([#93](https://github.com/danielep71/K-PRICING/issues/93)).
- Four calendar worksheet functions in the facade `KPR_DATES_CALENDAR_LISTS`:
  `KPR_Dates_Calendars` and `KPR_Dates_CalendarAliases` list the built-in
  calendars and their aliases, `KPR_Dates_Holidays` spills the holidays of a
  calendar between two dates with their names, and `KPR_Dates_HolidayName`
  names the holiday on a date. They are registered with Insert Function
  descriptions and listed in a **Calendars** submenu of both Functions menus,
  which now hold 32 functions. The two lists take no date, so a 1904 workbook
  gets them. The VBA suites `business-days` and `excel-host` test them. The
  **Dates Demo** note on `TN` now points to `KPR_Dates_AddBusinessDays`. The
  facade was first named `KPR_DATES_CALENDARS`; VBA names are
  case-insensitive, so the first Excel run read `KPR_Dates_Calendars` as the
  module: a compile error, `#NAME?` on the worksheet and a failed
  registration. The module is now `KPR_DATES_CALENDAR_LISTS`, and
  `tools/check_vba_source.py` refuses a procedure named like a component
  ([#93](https://github.com/danielep71/K-PRICING/issues/93)).
- 100 worksheet-function cases of `KPR_Dates_Calendars`,
  `KPR_Dates_CalendarAliases`, `KPR_Dates_Holidays` and
  `KPR_Dates_HolidayName`, derived by the reference model of the date layer,
  which now lists the holidays and names them: both lists, holiday names and
  lists on every built-in calendar, joint calendars in both orders, user lists
  with and without descriptions, the edges of the coverage and the window,
  `HOLIDAYS_NONE`, every condition of every argument, the order of the call's
  stages and worksheet callers. The completeness policy now requires them; the
  two lists, which take no argument, need one `nominal` case each, and
  `KPR_Dates_Holidays`, whose dates take no array, no `SHAPE_MISMATCH`. Their
  values are `illustrative`: no Excel function lists or names holidays. Not
  yet run in Excel ([#93](https://github.com/danielep71/K-PRICING/issues/93)).
- Five business-day worksheet functions in the facade
  `KPR_DATES_BUSINESS_DAYS`: `KPR_Dates_IsWeekend`, `KPR_Dates_IsHoliday`,
  `KPR_Dates_IsBusinessDay`, `KPR_Dates_AddBusinessDays` and
  `KPR_Dates_BusinessDaysBetween`, on dates, arrays and Ranges, with a
  `Calendar` read whole for the call and `Opt_Weekend` as in
  `WORKDAY.INTL`. They are registered with the other 22, under *KPR Dates*,
  and the **Functions** menus show them in a *Business days* group. The VBA
  suite `business-days` calls them as a worksheet would, and passes in Excel
  ([#91](https://github.com/danielep71/K-PRICING/issues/91)).
- 290 worksheet-function cases of the five business-day functions, derived
  by the reference model of the date layer, which now reads `Calendar` and
  `Opt_Weekend`: every condition of every argument, the walks to the edges of
  the coverage and the window, every weekend number and four weekend strings,
  and six worksheet callers; the completeness policy now requires them. The
  Excel oracle computes 100 of them again with `WORKDAY.INTL` and
  `NETWORKDAYS.INTL`, which join its allowed functions, passing a calendar as
  its list of holidays. Both suites pass in Excel. `IMPL-02` in the source
  register is Excel's `WORKDAY.INTL` and `NETWORKDAYS.INTL`, in Excel 16.0
  build 20527, 64-bit: the 100 values the oracle confirmed are `independent`,
  each citing `IMPL-02`, its formula, the passing run and the step of its
  contract; the other 190 stay `illustrative`
  ([#91](https://github.com/danielep71/K-PRICING/issues/91)).
- `tools/check_vba_source.py` fails on a VBA statement continued more than
  24 times, the most the VBE loads: past that, Excel cannot load the module
  and gives no line. It found the `Case` of `CORE_Err.ErrForCondition` that
  the business-day conditions had brought to 25, which now groups related
  conditions on one line; no condition or error changed. The build now
  stores a class module with the attributes the VBE writes (`VB_Base`,
  `VB_TemplateDerived`, `VB_Customizable`), which an exported `.cls` leaves
  out: without them Excel loaded `CJointCalendar` but could not compile the
  project. The Excel run of the fix loads every module and passes every
  suite ([#100](https://github.com/danielep71/K-PRICING/issues/100)).
- FpML is the design reference of the data model: the
  [data contract](docs/methodology/DATA_CONTRACT.md#fpml-alignment) records
  the decision and its plan, the rules for coded values, dates, legs and
  schedules, and shows that the calendar codes and the roll conventions
  already follow them. No code or result changes, and no FpML document is
  read or written ([#114](https://github.com/danielep71/K-PRICING/issues/114)).
- A project website, `docs/index.html`, for GitHub Pages to publish from
  `docs/` on `main`, with its sitemap and
  [maintenance guide](docs/WEBSITE.md); `tools/check_website.py` checks its
  links and addresses. It is online once Pages is turned on after the next
  integration into `main` ([#123](https://github.com/danielep71/K-PRICING/issues/123)).
- The workbook opens on a `Cover` sheet: version, build stamp, the date demo's checks and links,
  readable with macros disabled, beside a generated mosaic; with macros enabled its notice is
  hidden, and every saved file shows it ([#102](https://github.com/danielep71/K-PRICING/issues/102)).
- From v0.3.0 on, a release attaches the production workbook, `K-PRICING-X.Y.Z.xlsm`, beside the
  add-in, `K-PRICING-X.Y.Z.xlam`: someone who only wants to look at a release opens its pages and
  its demo without installing anything. [RELEASING.md](RELEASING.md#released-files), the release
  certification and the installation guide describe both files
  ([#103](https://github.com/danielep71/K-PRICING/issues/103)).
- `tools/release.py evidence` and `verify` take `--attached FILE`, once for each workbook or
  add-in that a release attaches: each must name the release's commit in its build stamp and hold
  the parts of its production build, which the command makes again and compares, and its SHA-256 is
  printed for the certification record. Both files of a release are checked in one command, before
  the tag and after the download; a second Excel run is not needed
  ([#103](https://github.com/danielep71/K-PRICING/issues/103)).

### Changed

- A build is named after the project: `tools/devbuild/build_workbook.py` writes
  `test-results/build/K-PRICING-<configuration>.xlsm`, or `.xlam` with `--add-in`,
  where it wrote `Workbook-<configuration>`. A script or shortcut of yours that
  opens the old name needs the new one; a file of the old name that an earlier build
  left there is no longer updated, and can be deleted
  ([#129](https://github.com/danielep71/K-PRICING/issues/129)).
- Dependabot's version updates of the GitHub Actions and the Python tools
  now open against the active release branch, `release/0.3.0`, as the
  [pull request rules](docs/repo_governance/PULL_REQUESTS.md) require; the
  *Current status* of [RELEASING.md](RELEASING.md#current-status) reads the
  active release branch from there. Security updates still open against `main`
  ([#105](https://github.com/danielep71/K-PRICING/issues/105)).
- `SECURITY.md` links the private vulnerability report form with its full
  address, beside **Security → Report a vulnerability**; the policy is
  otherwise unchanged ([#87](https://github.com/danielep71/K-PRICING/issues/87)).
- `tools/devbuild/excel_run.py` runs with no click by default: it sets
  `AutomationSecurity` to `msoAutomationSecurityLow` on the Excel instance it
  starts, before it opens the workbook, and no longer waits for **Enable
  Content**. `--keep-automation-security` keeps the setting Excel started
  with, as before. `host.txt` records the value set in the new field
  `automation_security_set`, which `tools/check_excel_run.py` reports and
  checks; evidence without the field stays valid
  ([#99](https://github.com/danielep71/K-PRICING/issues/99)).
- The report of an Excel run lists how long each suite took, slowest first,
  with the total, and how long the evidence check took, by phase. When
  `tools/devbuild/excel_run.py` records the run, it also says how long Excel
  took to exit after `Quit`, and the command says when that check starts. The
  harness writes the duration in the new field `seconds` of each certification
  log; evidence without the field stays valid, and the times never change an
  outcome ([#130](https://github.com/danielep71/K-PRICING/issues/130),
  [#137](https://github.com/danielep71/K-PRICING/issues/137)).

## [0.2.0] - 2026-12-18

### Added

- The date-layer methodology, ahead of its code: how the arguments of the 22
  `KPR_Dates_*` worksheet functions are read and which Excel error each
  rejection returns, with a stable condition identifier
  ([data contract](docs/methodology/DATA_CONTRACT.md#function-arguments)); the
  calculation contracts `CALC-02` to `CALC-10`, with the host, array and
  tolerance rules they share
  ([calculation contracts](docs/methodology/CALCULATION_CONTRACTS.md#date-layer-contracts));
  their sources; and the cases, relation tests and Excel host checks that
  will validate them
  ([validation plan](docs/methodology/VALIDATION_PLAN.md#date-layer-coverage)).
  No function exists yet and nothing was run in Excel
  ([#4](https://github.com/danielep71/K-PRICING/issues/4)).
- The date layer's error and parsing core, `CORE_Err` and `CORE_Parse` in
  `src/core/`: the native `#VALUE!`, `#NUM!` and `#N/A` values, the 31
  conditions of the data contract with their identifiers and errors, the one
  raised error `ERR_UNMAPPED_CONDITION`, the supported date window, and the
  strict parsers of dates, whole numbers, Boolean controls and `Opt_Rounding`.
  They use no Excel object model and are not supported API. A VBA suite,
  `TEST_CoreErrParse` (467 assertions), and a Python test that keeps the code
  equal to the data contract check them. Only the static checks and, as an early
  warning that is not Excel evidence, a LibreOffice run were done: 457 of the
  467 assertions passed, and the ten that failed need a `Decimal`, which
  LibreOffice lacks. Nothing was run in Excel
  ([#5](https://github.com/danielep71/K-PRICING/issues/5)).
- The date layer's calendar core, `CORE_Dates` in `src/core/`: the window
  predicate and argument domains, the leap and month-length rules, the weekday,
  the period boundaries and tests, shifts by days and months, the weekday
  locators, and the parse, shift and format of pillar tokens, one routine for
  each rule of `CALC-02` to `CALC-09`. Its tests, `TEST_CoreDates` (2,083
  assertions), take their expected values from `date_core_reference.py`. Only
  the static checks and, as an early warning that is not Excel evidence, a
  LibreOffice run were done: all 2,083 assertions passed, and so did a
  comparison of the pillar format with the reference on 9,000 random intervals.
  Nothing was run in Excel
  ([#6](https://github.com/danielep71/K-PRICING/issues/6)).
- The date layer's shape engine, split in two: `CORE_Array` in `src/core/`,
  which applies the array rules (shape, capacity, broadcasting, traversal) to
  plain values with no Excel object, and the adapter `M_Ranges` in
  `src/workbook/`, which describes a Range from its counts and reads it only
  after its size passes the cap. An element that is an object or an array
  is now refused on every path, where the engine it replaces read an object
  element through its default member and returned a nested array as a scalar;
  a worksheet cannot pass either. Their tests are `TEST_CoreArray` (122
  assertions) and `TEST_Ranges` (62). Only the static checks and, as an early
  warning that is not Excel evidence, a LibreOffice run were done: all 62 range
  assertions and 121 of the 122 core ones passed, the one left being an
  unallocated array that LibreOffice ranks 1, where VBA ranks it 0; and,
  before those two corrections, the split engine gave the same results as the
  engine it replaces on 24 argument shapes. Nothing was run in Excel
  ([#7](https://github.com/danielep71/K-PRICING/issues/7)).
- The 22 `KPR_Dates_*` worksheet functions, in the facade `KPR_DATES_DAYS` in
  `src/modules/`, with the names, signatures, argument order and defaults
  that `docs/PUBLIC_API.txt` lists as the supported API. Each function checks
  the calling workbook (the adapter `M_Host` refuses the 1904 date system),
  reads its arguments in the contract's order and returns its result or an
  Excel error cell for cell; only `KPR_Dates_HostDateSystem` is volatile. Its
  tests are `TEST_Dates` (81 assertions). Only the static checks and, as an
  early warning that is not Excel evidence, a LibreOffice run were done: 72 of
  the 81 assertions passed, the other 9 meeting LibreOffice's handling of
  optional arguments, and the functions gave the same results as the ones they
  replace on 29,440 combinations of arguments. Nothing was run in Excel
  ([#8](https://github.com/danielep71/K-PRICING/issues/8)).
- The registration of the 22 worksheet functions, the adapter `M_Register` in
  `src/workbook/`: `RegisterFunctions` gives each `KPR_Dates_*` function the
  category `KPR Dates`, its description and one description per argument for
  the Insert Function dialog, and `UnregisterFunctions` returns them to the User
  Defined category with no description; both can run again without adding an
  entry. The texts are those of the facade's documentation, and a Python test
  keeps them equal to it and to the signatures of the supported API. Only the
  static checks were run. Nothing was run in Excel, so what the Insert Function
  dialog shows is not yet verified
  ([#10](https://github.com/danielep71/K-PRICING/issues/10)).
- The date layer's 1,361 test cases, converted from the project's earlier
  fixture set into a third case form, the worksheet-function case: one call of
  a `KPR_Dates_*` function, its caller (VBA, a 1900 or a 1904 worksheet) and
  its arguments as encoded values, which can hold an Excel error, `Empty`, a
  `Date`, an array or a 100,001-element call
  ([worksheet-function cases](docs/methodology/TEST_CASES.md#worksheet-function-cases)).
  The expected file holds the result and, for a failing call, its condition.
  `tests/derivations/date_layer_reference.py`, the earlier reference model
  carried over, recomputes every expected value from the contracts without VBA
  or Excel, so the values are `illustrative`; it now reads a number given as a
  `Double`, a date serial or a whole number, in its binary value, as VBA
  does, refuses an empty or nested array at a control or a value as
  `SHAPE_UNSUPPORTED`, and reads a pillar token from left to right, its first
  fault deciding its condition, as the data contract now states; no
  correction changes a converted case; `tools/check_test_cases.py`
  checks the new form, and `tools/check_derivations.py`, which now runs several
  cases at a time, compares all of them. The cases are 601 `nominal`, 246
  `boundary` and 514 `invalid`. None was run in Excel: the runner is
  [#13](https://github.com/danielep71/K-PRICING/issues/13) and the `independent` values from
  Excel are [#14](https://github.com/danielep71/K-PRICING/issues/14)
  ([#11](https://github.com/danielep71/K-PRICING/issues/11)).
- The date layer's accuracy contracts and completeness policy. An accuracy
  contract can now use the `exact` metric, for a text output such as an
  encoded date or Excel error: a result is the expected text or it is wrong,
  with threshold and target 0, and a results file holds a `text` for it.
  `ACC-02` to `ACC-23`, one for each `KPR_Dates_*` function, are `exact` and
  draft until the `independent` values of
  [#14](https://github.com/danielep71/K-PRICING/issues/14). The completeness
  policy ([validation plan](docs/methodology/VALIDATION_PLAN.md#date-layer-completeness))
  lists the case categories each function needs and the conditions each of
  its arguments, its call and its result need, and
  `tests/test_date_layer_completeness.py` fails on any that no case covers;
  145 cases were added to meet it, so the date layer has 1,506. Nothing was
  run in Excel
  ([#12](https://github.com/danielep71/K-PRICING/issues/12)).
- The project suite `date-cases`, `tests/modules/TEST_DateCases.bas`, which
  replays in Excel the 1,561 worksheet-function cases whose caller is VBA: each
  is one assertion named after the case, comparing the encoded result with its
  expected file, and one text result for the `exact` contracts, recorded with
  the harness's new `RecordTextResult`. The suite is generated from the cases
  by `tools/gen_date_case_suite.py`, and a test fails while it is stale; it is
  listed in the evidence policy, so an Excel run certifies it. Not yet run in
  Excel; in LibreOffice the facade cannot read a `Date` argument, so it is no
  early warning there
  ([#13](https://github.com/danielep71/K-PRICING/issues/13)).
- The suites `core-err-parse`, `core-dates`, `core-array`, `ranges` and
  `dates` are now certified: the evidence policy lists them with their
  certification entry points, so an Excel run records them as evidence. Their
  assertions were made in helper procedures, which the certification does not
  read; each helper is now a `Probe*` procedure that keeps the values to
  compare, and the case asserts them under literal names. The names and their
  order equal those of the Excel run of 2026-11-26, assertion for assertion
  (467, 2,083, 122, 62 and 81), and `tests/test_project_suites.py` fails when a
  project suite's source no longer reads as its counts state
  ([#13](https://github.com/danielep71/K-PRICING/issues/13)).
- The `date-domain` check, `tools/check_date_domain.py`, which **Repository
  integrity** runs: six rules of the date layer that the generic VBA checks
  do not cover, each tied to the methodology section it enforces and each with
  a self-test that makes the defect in a copy of the production source: no
  `DateSerial` day of zero or below, the window pinned in `CORE_Parse` and
  nowhere copied, the host rule once per call and before any argument,
  `Application.Volatile` only first in `KPR_Dates_HostDateSystem`,
  `Application.Caller` only in `M_Host` with no workbook fallback, and no
  conversion that depends on regional settings. The production source already
  satisfies all of them; no VBA changed
  ([#15](https://github.com/danielep71/K-PRICING/issues/15)).
- The date demo: a **Dates Demo** sheet in every build, linked from Home. It
  shows each of the 22 functions on inputs you can edit, beside a formula of
  Excel's own functions, with a status per row (`OK`, `DIFFERS` for a
  documented difference, `FAIL`, or `NO VBA` while the functions are not
  loaded). A side panel counts the statuses and lists inputs that must give
  an Excel error value. It also spills one formula over 30 dates and shows
  the array limits. `tools/gen_workbook_template.py` generates it into
  `src/workbook/KPR_Template.xlsx` from `tools/demo_dates.py`, with live
  dynamic-array formulas that Excel calculates when it opens the workbook. It
  is the one sheet with formulas, as the
  [workbook contract](docs/methodology/WORKBOOK_CONTRACT.md#dates-demo)
  records. The project suite `ui` reads its checks in Excel (case
  `demo-sheet`). The demo was opened in LibreOffice only, where Excel's own
  formulas calculate; it has not run in Excel
  ([#18](https://github.com/danielep71/K-PRICING/issues/18)).
- The workbook's menus: a **K-PRICING** Ribbon tab,
  `src/workbook/customUI14.xml`, which every build now writes into the
  workbook, and a **KPR Dates** toolbar for an Excel that does not show the tab,
  installed and removed from the macro list. Both offer the same actions,
  through `M_Actions`: insert one of the 22 functions in the active cell with
  Excel's Function Arguments dialog, register or clear their help in the
  Insert Function dialog and, in a development build only, run the project
  suites. The callbacks are in `M_Ribbon`, the toolbar in `M_CommandBars`.
  **Repository integrity** fails when the Ribbon names a callback that
  `M_Ribbon` does not declare with Office's signature, or a tag that is no
  action of `M_Actions` (`ribbon`). A new project suite, `ui`, checks the
  menus' list of functions, their actions, the cells where a function is not
  inserted (a cell of a table among them), the Ribbon's menu and the
  toolbar's lifecycle; it is in the evidence policy and has not run in Excel.
  No button has been clicked in Excel yet; the certification run does that
  ([#17](https://github.com/danielep71/K-PRICING/issues/17)).
- The workbook's layout. The [workbook contract](docs/methodology/WORKBOOK_CONTRACT.md)
  now states its one sheet, **Home**: the build stamp, what the workbook
  provides and does not cover, how to use it, and a link to every sheet. It
  also states the columns, the title band and the bordered sections, the
  navigation by cell links, the three stamp names, and that no sheet is
  protected unless a decision says so. `src/workbook/KPR_Template.xlsx`
  is generated from source by `tools/gen_workbook_template.py`, with no VBA
  project and no document properties; the build starts from it, and
  **Repository integrity** fails when it differs from its source
  (`workbook-template`) or from its protection matrix,
  `docs/methodology/workbook-protection.json`. The template was not opened in
  Excel; the certification run does that
  ([#16](https://github.com/danielep71/K-PRICING/issues/16)).
- `IMPL-01` in the source register: Excel's own worksheet functions, as the
  Excel oracle calls them, in Excel 16.0 build 20527, 64-bit. The 416 expected
  values the oracle confirmed in Excel are `independent`: each cites
  `IMPL-01`, its formula, the passing run and the step of its calculation
  contract. The holdout of `ACC-02` to `ACC-20` is now every fifth, by ID, of
  the function's covered cases, so it holds only `independent` values; the
  contracts stay `draft` until the release certification. `ACC-16` and
  `ACC-18` hold fewer than three such cases. A test keeps the values, the
  oracle and the holdouts in step
  ([#48](https://github.com/danielep71/K-PRICING/issues/48)).
- The Excel oracle, the project suite `excel-oracle`,
  `tests/modules/TEST_ExcelOracle.bas`: 416 of the 1,635 worksheet-function
  cases computed a second time with Excel's own worksheet functions only
  (`DATE`, `YEAR`, `MONTH`, `DAY`, `EOMONTH`, `EDATE`, `WEEKDAY`, `INT`, `MOD`,
  `IF`) and compared with their expected files; it calls no procedure of the
  date layer. The other 1,219 are excluded, each for a stated reason, as
  [EXCEL_ORACLE.md](docs/methodology/EXCEL_ORACLE.md) lists them. Generated
  by `tools/gen_excel_oracle_suite.py`; a test fails while it is stale, when
  a formula calls another function and when it names the date layer. Checked
  against an emulation of those functions only; not yet run in Excel, and no
  expected value changes class
  ([#14](https://github.com/danielep71/K-PRICING/issues/14)).
- The project suite `worksheet-cases`, `tests/modules/TEST_WorksheetCases.bas`,
  which replays in Excel the 74 worksheet-function cases whose caller is a
  worksheet: each is a formula in a scratch workbook of the case's date
  system, on arguments written to cells, compared as encoded text with its
  expected file and recorded for the `exact` contracts; each group of cases
  asserts that its workbook was closed and the calculation mode restored.
  Generated by `tools/gen_worksheet_case_suite.py`, and a test fails while it
  is stale. The project suite `excel-host`, `tests/modules/TEST_Host.bas`:
  one workbook changing date system on an ordinary recalculation, a
  dynamic-array formula spilling one result per row and nothing under 1904, a
  block of a workbook's cells read with its blank and its error, and the
  registration of the 22 functions, twice each way, leaving the session
  unchanged. Both are in the evidence policy; neither has run in Excel yet
  ([#13](https://github.com/danielep71/K-PRICING/issues/13)).
- Regression coverage of the date layer: 129 `regression-*`
  worksheet-function cases, so the date layer has 1,635; the cases
  `date-regression` and `long-regression` of `core-err-parse` (165
  assertions), `pillar-regression` of `core-dates` (28),
  `regression-shapes` of `core-array` (10), and four control assertions of
  `dates`. The
  [validation plan](docs/methodology/VALIDATION_PLAN.md#regression-coverage)
  maps each regression area to the suites that cover it; the calibration and
  holdout cases of `ACC-02` to `ACC-23` are recomputed by the same rule. Not
  yet run in Excel
  ([#13](https://github.com/danielep71/K-PRICING/issues/13)).

- A [user manual](docs/user-manual/0.2.0/MANUAL.md) for the people who
  receive the workbook, which needs neither the repository nor VBA: how to
  open and enable it without administrator rights and without bypassing a
  macro policy, how to check it, how each argument is read, the 22
  `KPR_Dates_*` functions with their arguments, results and error values,
  the Ribbon tab and the toolbar, and the Dates Demo sheet. The
  [installation guide](INSTALLATION.md#opening-the-workbook) gains the same
  opening steps, and the README links both. The steps were not followed in
  Excel in this change; the certification run does that
  ([#19](https://github.com/danielep71/K-PRICING/issues/19)).

- K-PRICING can be built as an Excel add-in (`.xlam`), the form in which it is
  mainly distributed: `python tools/devbuild/build_workbook.py --add-in`.
  - The add-in holds the same sheets, names, stamp, VBA project and Ribbon as
    the workbook of the same commit. Its title, `K-PRICING`, and its build
    stamp, as its description, show in Excel's **Add-ins** dialog.
  - `tools/devbuild/excel_run.py --add-in` records the Excel run with the
    development add-in. Its worksheet suites then call the functions from
    another workbook without a prefix, and `tools/check_excel_run.py` binds
    the add-in to its commit by rebuilding it as an add-in.
  - The [user manual](docs/user-manual/0.2.0/MANUAL.md), the
    [installation guide](INSTALLATION.md#opening-the-workbook), the
    [workbook contract](docs/methodology/WORKBOOK_CONTRACT.md#build) and
    [RELEASING.md](RELEASING.md) install, describe and publish the add-in
    first.

  Nothing was run in Excel in this change: no add-in has been installed or
  run yet ([#60](https://github.com/danielep71/K-PRICING/issues/60)).

- **Build demo** on the Ribbon's *Date functions* group, and **Build the date
  demo** in the toolbar's *Functions* menu, write the date demo into a new
  workbook, so that it can be seen with the add-in, whose sheets are hidden.
  - The new workbook holds the template's `Dates Demo`: its names, layout,
    formats, inputs, formulas and checks. Its formulas call the functions by
    name with the add-in, and through the workbook's name otherwise. It has no
    link back to Home, and it is not saved.
  - `src/workbook/M_DemoDates.bas`, which writes it, is generated by
    `tools/gen_demo_builder.py` from the rows the template's demo is laid out
    from, and `tests/test_gen_demo_builder.py` compares it with the committed
    template cell by cell.
  - The action gives back the settings it changes; a failed or cancelled build
    closes the new workbook. The `ui` suite gains a case that builds the demo
    and reads its checks: 7 cases and 50 assertions.

  Nothing was run in Excel in this change
  ([#59](https://github.com/danielep71/K-PRICING/issues/59)).

- The Dates Demo sheet, in the template and as the Ribbon builds it, follows
  the reference demo layout, in Aptos:
  - black and navy title bands;
  - tables framed in black with light lines inside, under navy bands and grey
    headers;
  - the inputs in Excel's *Input* colours, frozen with the title band;
  - the sections in the order Day, Month and Year primitives, Date arithmetic,
    EOM policy, Weekday locators and Pillars, each row naming its function;
  - the side panel in `I` to `L`;
  - a new Playground, which calls every function on inputs of its own and
    shows each formula's text with `FORMULATEXT`;
  - drop-down lists on the Boolean, weekday and occurrence inputs, whose
    choices are real Booleans and numbers in a hidden column, so that they
    work in any language of Excel;
  - the rule of each error case, shown when its input is selected;
  - dates in Excel's regional short date format.

  The statuses, the checks and their count (57) are unchanged. Nothing was run
  in Excel in this change
  ([#59](https://github.com/danielep71/K-PRICING/issues/59)).

- Three Windows launchers in `tools\`, started with a double click from the
  checkout:
  - `Build-KPR-Workbook.cmd` builds the development workbook and add-in, or, given
    a folder, builds them with its modules, marked not evidence-grade; then it
    opens the workbook, and it refuses to build over an open one;
  - `Run-KPR.cmd` records and checks the Excel run of both forms;
  - `Verify-KPR-Branch.cmd` checks out a branch by fast-forward, then does what
    `Run-KPR.cmd` does in a new Python process, with the tools of that branch.

  `Run-KPR.cmd` and `Verify-KPR-Branch.cmd` print one verdict with the commit,
  and save it as `test-results\verify-summary.txt`. They share
  `tools/devbuild/launcher.py`, which checks Python, a clean checkout and Excel
  first. None of them needs administrator rights, *Trust access to the VBA
  project object model* or a change to the execution policy
  ([installation guide](INSTALLATION.md#windows-launchers),
  [#58](https://github.com/danielep71/K-PRICING/issues/58)).

### Changed

- `tools/devbuild/excel_run.py` holds every COM object its PowerShell script
  creates in a variable and releases it before Excel must exit: the `Workbooks`
  collection was reached twice through `$excel.Workbooks` and never released,
  which can keep Excel running after `Quit` in an add-in run. Before `Quit`, it
  closes without saving any workbook a suite left open, prints their number as
  `EXCEL-LEFT-OPEN=`, and turns `DisplayAlerts` off again.

- The menu and registration modules take the names I use for this layer, in
  `src/workbook/`:
  - `M_Actions` is `KPR_UI_Actions`, `M_Ribbon` is `KPR_UI_Ribbon`,
    `M_CommandBars` is `KPR_UI_CommandBars` and `M_DemoDates` is
    `KPR_UI_DemoDates`;
  - `M_Register` is `KPR_REGISTER_PUBLIC_UDFS`.

  They stay outside the supported API. The macro list shows `InstallToolbar`
  and `RemoveToolbar` under the new module name
  ([#68](https://github.com/danielep71/K-PRICING/issues/68)).
- The **Functions** menu, on the Ribbon and on the toolbar, groups the 22
  functions in submenus: Day, Month and Year primitives, Date arithmetic,
  Weekday locators, Pillars and Host.
  - **Register function help** and **Clear function help** name each function
    Excel refuses, with Excel's error.
  - The Ribbon keeps its object from `onLoad`, and `RefreshRibbon` redraws the
    tab.

  The `host` suite counts 43 assertions and the `ui` suite 53. Nothing was run
  in Excel in this change
  ([#68](https://github.com/danielep71/K-PRICING/issues/68)).

- The facade module of the 22 date functions is `KPR_DATES_DAYS`, no longer
  `KPR_Dates`, so that the planned `KPR_DATES_BUSINESS_DAYS` and
  `KPR_DATES_CALENDARS` sit beside it. The worksheet functions keep their
  names and signatures; a VBA caller that names the module, as in
  `KPR_Dates.KPR_Dates_AddDays`, uses the new name. The
  [house style](docs/VBA_HOUSE_STYLE.md#naming-and-visibility) states the
  facade naming rule, and `tools/check_vba_source.py` enforces it. Nothing was
  run in Excel ([#61](https://github.com/danielep71/K-PRICING/issues/61)).
- The public API inventory is reconciled with the code: the 22 `KPR_Dates_*`
  functions are the `[supported]` tier, with their exact signatures; the other
  60 public declarations of the core and the adapters stay `[project-public]`,
  and the inventory says why the ones that only the tests call are not
  private. The repository structure no longer says that nothing is supported
  yet. No procedure changed
  ([#9](https://github.com/danielep71/K-PRICING/issues/9)).
- The [VBA house style](docs/VBA_HOUSE_STYLE.md#layout) states the full
  layout of a procedure body: centred titles, the blank lines around
  signatures, sections, group banners and `End`, `PROC_NAME` first in
  `DECLARE`, the section order, the first error handler in `INITIALIZE`,
  declarations aligned to the first of their run, `Case Else` and explicit
  compare modes, and a table of which tool checks each rule.
  `tools/check_vba_layout.py` now reports each of those rules, and every VBA
  module, hand-written or generated, is reformatted to pass. Only layout
  changed: no procedure, parameter or public name was renamed, and
  `PUBLIC_API.txt` is unchanged. The modules were not run in Excel after the
  reformat ([#54](https://github.com/danielep71/K-PRICING/issues/54)).
- Every VBA module, hand-written or generated, also passes the four rules the
  house style gained since: an error handler reads `Err` before anything
  else, `Err.Raise` names `PROC_NAME` as its source, a local object variable
  is released with `Set ... = Nothing`, and a continuation line is indented
  four more than its statement. `TEST_Harness.RecordCaseError` now takes the
  error's number, source and description, read in the case's handler before
  the call. A handler that discards its error by design, and a re-raise that
  keeps the original source, carry a named `style-ignore` exception. No
  calculation, public name or `PUBLIC_API.txt` row changed
  ([#54](https://github.com/danielep71/K-PRICING/issues/54)).

### Validation

- Excel run of `573884baeb4258a53e8bc7bbe43cbb7c8c44ce5f` on 2026-11-26,
  the same host as below: every suite of the evidence policy certified,
  `excel-oracle` included, `excel-run: PASS`, `Binding: VERIFIED`. Excel's own
  worksheet functions give the expected value of all 416 cases the oracle
  covers; the values stay `illustrative` until
  [#48](https://github.com/danielep71/K-PRICING/issues/48) registers Excel
  as an independent source
  ([#14](https://github.com/danielep71/K-PRICING/issues/14)).
- Excel run of `10706ac88fd7fe04f1905f0aabe59c17e50a4695` on 2026-11-26,
  recorded with `tools/devbuild/excel_run.py` in Excel for Microsoft 365
  (build 16.0.20527, 64-bit) on Windows 11: every suite of the evidence
  policy certified, `examples`, `core-err-parse`, `core-dates`, `core-array`,
  `ranges`, `dates`, `date-cases`, `worksheet-cases` and `excel-host`;
  `excel-run: PASS`, `Binding: VERIFIED`, compile `ON_DEMAND`. The
  calibration cases of `ACC-02` to `ACC-23` have an exact error of 0; their
  holdouts stay sealed while the contracts are draft. The
  [host policy](INSTALLATION.md#%EF%B8%8F-host-policy) records the
  environment
  ([#13](https://github.com/danielep71/K-PRICING/issues/13)).
- The five date-layer suites ran in Excel for Microsoft 365 (build
  16.0.20527, 64-bit) on the development workbook, after a clean compile:
  `TEST_CoreErrParse` 467, `TEST_CoreDates` 2,083, `TEST_CoreArray` 122,
  `TEST_Ranges` 62 and `TEST_Dates` 81 assertions, all passed, with no
  failure and the Excel state unchanged. This includes the 9 `TEST_Dates`
  assertions that failed in LibreOffice. Four worksheet formulas gave the
  expected values, in the 1900 and in the 1904 date system. The suites are
  not certified and are not in the evidence policy; the cases of the 22
  functions are converted in
  [#11](https://github.com/danielep71/K-PRICING/issues/11).

### Known limitations

- The date layer was not checked under a non-Gregorian VBA calendar
  (`VBA.Calendar = vbCalHijri`). K-PRICING never changes the calendar; whether
  a change made by another VBA project alters a result is tracked in
  [#77](https://github.com/danielep71/K-PRICING/issues/77).

[Unreleased]: https://github.com/danielep71/K-PRICING/compare/v0.2.0...HEAD
[0.2.0]: https://github.com/danielep71/K-PRICING/releases/tag/v0.2.0
