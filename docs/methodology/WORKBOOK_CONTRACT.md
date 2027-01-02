# 📊 Workbook contract

This contract defines what the workbook looks like:

- its sheets and their code names;
- how a user moves between the sheets;
- the defined names the code addresses;
- which areas are inputs and which the code writes;
- how each operation reads and writes them;
- how a failed run marks earlier results as no longer current;
- what the build creates, and how each sheet is protected.

The [data contract](DATA_CONTRACT.md) defines the inputs and the
[calculation contracts](CALCULATION_CONTRACTS.md) the results; this contract
says where they sit in the workbook. The
[repository structure](../REPOSITORY_STRUCTURE.md) says which components may
touch a sheet, and the [house style](../VBA_HOUSE_STYLE.md) how they are
named.

## Principles

These defaults hold unless a decision below replaces one:

- **Built from source, never committed.** The build creates the workbook from
  the exported source of one commit, as the
  [installation guide](../../INSTALLATION.md) describes, and saves it outside
  the checkout or under `test-results/`. Only the macro-free
  `src/workbook/KPR_Template.xlsx` is tracked, and it is generated from source
  too ([build](#build)).
- **Datasets where the data contract says.** The *File or sheet* column of the
  data contract's *Datasets* table says whether a dataset is read from a file
  into memory or typed on a sheet. A dataset read from a file is never copied
  onto a sheet.
- **No calculation formulas on sheets.** VBA writes every calculated value,
  through the public facade, as a value. Input areas may use data validation;
  conditional formats and charts may read written values. The one exception
  is **Dates Demo**, whose purpose is to show the worksheet functions as a
  user calls them ([decisions](#decisions)).
- **Adapters own the sheets.** Only the Excel adapters (`M_` modules, the
  menu modules `KPR_UI_` and the registration module `KPR_REGISTER_PUBLIC_UDFS`) and the
  document modules in `src/workbook/` read or write a worksheet. They address
  a sheet by its code name and a range by its defined name, never by tab name
  or a hard-coded address. `M_Ranges` reads only the Range objects that a
  worksheet function receives as arguments, and `M_Host` only
  `Application.Caller` and the `Date1904` of the caller's own workbook;
  `KPR_REGISTER_PUBLIC_UDFS` only gives the 32 functions of its own workbook their
  Insert Function descriptions (`Application.MacroOptions`); none addresses a
  sheet. `KPR_UI_Actions` writes only the cell the user made active, one formula
  at a time, and, through `KPR_UI_DemoDates`, the one sheet of the new workbook it
  creates for the date demo ([operations](#operations)); `KPR_UI_CommandBars` only
  its own toolbar and `KPR_UI_Ribbon` nothing. Core, classes and the facade never touch a
  workbook object: the facade passes a Range argument to `M_Ranges` unread,
  and its one call to the Excel object model is `Application.Volatile` in
  `KPR_Dates_HostDateSystem`.
- **No partial results.** An operation validates first, calculates in memory,
  then clears and writes all of its result areas. On failure it writes no
  new result: it clears its result areas and marks them `FAILED`
  ([status and staleness](#status-and-staleness)).

## Sheets

Tab order is the order of the table. A sheet is visible unless a decision
below says why it is hidden.

| # | Tab name | Code name | Role | Code writes | Content |
| ---: | --- | --- | --- | --- | --- |
| 1 | `Cover` | `shCover` | Reference | Build only | What the file is, its version, its build and the result of the date demo's checks, with links to Home and Dates Demo; the workbook opens on it |
| 2 | `Home` | `shHome` | Reference | Build only | The build stamp, what the workbook provides and does not cover, how to use it, and a link to every sheet |
| 3 | `Dates Demo` | `shDatesDemo` | Reference | Build only | A worked example of each of the 22 functions on inputs users may edit, beside Excel's own formulas, with a status per row and a count of the statuses |

The workbook's 32 `KPR_Dates_*` worksheet functions return their results to
the cells that call them and write no sheet, so it has no input, parameter,
output or diagnostics sheet yet; the inputs of **Dates Demo** only feed its
own formulas. A sheet added later takes the next row of
the table, and the [navigation](#navigation) and the template follow it.

- **Code name:** `sh` plus the tab name in PascalCase, as the house style
  requires. The workbook's own document module is `ThisWorkbook`.
- **Role:**
  - `Reference`: what the workbook is, its limits and its build;
  - `Input`: typed by users;
  - `Parameter`: values a calibration writes and later runs read;
  - `Output`: results;
  - `Diagnostics`: findings, logs and test results;
  - `Test`: present only in a development build.
- **Code writes:**
  - `No`: users edit the sheet, and code never writes it;
  - `Yes`: code replaces its content, and users never edit it;
  - `Append only`: code adds rows, and never changes or deletes them;
  - `Build only`: only the build writes it.

## Layout

Every sheet shares this layout, except a `Test` sheet, which the build
appends blank to a development workbook, the [Cover](#cover) and
**Dates Demo**, which has [its own columns](#dates-demo):

- **Columns:** A and B are margins 4.625 wide, C holds labels and section
  titles (26), D text and values (185.375), E is a margin (4.625), and the
  columns after E are hidden. Every column is centred vertically, and
  gridlines are off.
- **Title band:** rows 1 to 3, frozen, and nothing else frozen. Row 1, 24
  points high, is the black band of `B1:D1`, with the workbook name,
  `K-PRICING`, in gold in `B1`. Row 2, 26.1 points, is the blue band
  (`#265A99`) of `B2:D2`, with the sheet's tab name in bold white in `B2`.
  Row 3, 30 points, holds a grey italic subtitle in `C3` that says what the
  sheet is for.
- **Sections:** from row 4, each section is a title row, 30 points high, in
  bold navy (`#1F3864`) in column C, then a table of one row per entry, 20.1
  points high: the label in bold in C, the text in D, wrapped. A thin line
  boxes the table, and dashed lines separate its rows and its two columns.
  A row 9.95 points high separates a table from the next section.
- **Print:** landscape, one page wide.
- Every sheet that code writes has a status line, named `<Sheet>_Status`.
- A table's first header cell carries the name `<Sheet>_<Table>`, and its data
  starts on the row below. Tables that grow downward sit side by side, so
  that none can overwrite another.
- Input cells look different from cells that code writes, and are the only
  unlocked cells ([protection](#protection)).
- A table that would exceed a worksheet's 1,048,576 rows fails the operation
  before anything is written; it is never truncated.

### Cover

The **Cover** is the first sheet and the one the template is saved on, so the
workbook opens on it. It holds no input and no data, and it reads with macros
disabled. It is one landscape screen at 100% zoom, with no gridlines, no row
or column headings and nothing frozen, on a grid of narrow columns from `C`;
the columns after the grid are hidden.

- **Macro notice, row 2:** an amber line, named `Cover_Notice`, says that
  macros are disabled: the sheets can be read and every link works, but the
  `KPR_Dates_*` functions and the K-PRICING tab need macros.
  - With macros enabled, `ThisWorkbook`'s `Workbook_Open` hides the row and
    activates the Cover, even in a file saved on another sheet
    (`KPR_UI_Cover.OpenOnCover`).
  - `Workbook_BeforeSave` shows the row again for the save and
    `Workbook_AfterSave` hides it, so every saved file shows it. A
    cancelled *Save As*, which raises no `Workbook_AfterSave`, hides it
    through `Application.OnTime`.
  - None of them changes `ThisWorkbook.Saved`, so opening asks for no save.
  - In an add-in, and in a workbook without `Cover_Notice`, they do nothing.
- **Text block, from row 17:** the label `K-PRICING · VERSION x.y.z`, with
  the version of `VERSION`; the title; the subtitle; and a scope line, the
  one place that says what the version provides.
- **Status block, from row 23:** formulas only, which read the defined names:
  the version; `build_configuration`, `build_commit` and `build_time`, or
  *Not built* while the build has not written them; and the date demo's
  checks, read from `DatesDemo_Checks`: *All n pass*, *FAIL: k of n*, or
  *Needs macros* while `KPR_Dates_HostDateSystem()` returns `#NAME?`, the
  functions not running. That function is volatile, so it recalculates at
  every opening, also in a file Excel saved, whose counts are those of its
  last calculation.
- **Links, from row 30:** *Start here: Home* and *Dates Demo*, cell
  hyperlinks to each sheet's `A1`.
- **Mosaic:** on the right, cells filled in the template's palette, from
  white through `#265A99` to `#1F3864`, darkening from left to right and
  fading out at its edges, so that it opens behind the text block.
  `tools/gen_workbook_template.py` draws it from a fixed seed; it is fills
  only, with no picture, shape or external file.
- **Print:** one landscape page, centred.
- It carries no organization or person name.

### Dates Demo

**Dates Demo** follows the layout of the reference demo sheet, in Aptos: a
black band with the workbook's name in `B1` and the link back to Home in
`D1`, a navy band with the sheet's title, then tables framed in thin black
lines with light grey lines inside, navy bands over them and grey headers.
Rows 1 to 13 are frozen, the title band and the inputs. Below them:

- **Global inputs, `C4` to `D13`:** one row each, the label in `C` and the
  value in `D`, in Excel's *Input* colours. Each value cell carries a defined
  name, the argument name the formulas use.
- **Sections, `C` to `G`:** Day, Month and Year primitives, Date arithmetic,
  the EOM policy illustration, Weekday locators and Pillars, each a band, a
  header and one row per call: the function's name in `C`, its formula live
  in `D`, a formula of Excel's own functions in `E`, the status in `F` and a
  note in `G`. The 22 functions each appear at least once. Two notes in
  italics follow.
- **Playground, `C` to `E`:** inputs of its own, in Excel's *Input*
  colours, then every function on them, grouped as the sections are, its
  result in Excel's *Output* colours and the text of its formula in `E`,
  through `FORMULATEXT`. It has no status.
- **Side panel, `I` to `L`:** the checks, which count the statuses under the
  anchor `DatesDemo_Checks`; inputs that must give an Excel error value,
  each with its result, the expected error value and a status; one formula
  spilled over 30 dates with three functions spilled beside it, each with a
  status; and the array limits.
- **Status:** `OK` when the function's result equals the reference, or both
  are the same error value; `DIFFERS` when they differ while the row's
  condition holds, a documented difference by design; `NO VBA` while the
  functions are not loaded; `FAIL` otherwise. *Fail* in the checks counts
  every status that is neither `OK` nor `DIFFERS`, and must be 0.
- Every formula is a dynamic-array formula, and Excel calculates the sheet
  when it opens the workbook. The spill and the array limits need an Excel
  with dynamic arrays; elsewhere their statuses are `FAIL`.
- **Lists and messages:** the Boolean inputs, the weekday indexes and the
  occurrences offer a drop-down list of `TRUE` and `FALSE`, 1 to 7 or 1 to 5.
  The choices are real Booleans and numbers in column `N`, which is hidden,
  so that a choice is a Boolean or a number in any language of Excel.
  Selecting the input of a case shows the rule that case illustrates.
- Columns: `A` and `B` 3, `C` 38, `D` to `F` 17.86, `G` 80.71, `H` 3, `I`
  14, `J` to `L` 17.86, `M` 3; the columns after `M` are hidden. Dates take
  Excel's short date format, which follows the regional settings.

**The demo in a new workbook.** The sheets of an add-in are hidden, so the
**Build demo** button of the Ribbon's *Date functions* group, and **Build the
date demo** in the toolbar's *Functions* menu, write the same demo into a new
workbook of one sheet, `Dates Demo`, on the 1900 date system.
`tools/gen_demo_builder.py` generates the VBA that writes it,
`src/workbook/KPR_UI_DemoDates.bas`, from the rows that
`tools/gen_workbook_template.py` lays out from `tools/demo_dates.py`, so the
two cannot drift; `tests/test_gen_demo_builder.py` compares the module with
the committed template cell by cell. The built sheet has the template's
names, column widths, row heights, formats, frames, frozen rows, lists,
messages, inputs and formulas, with two differences:

- `D1` keeps the black band without the link: the new workbook has no Home;
- each formula calls the functions without a prefix when K-PRICING runs as an
  add-in, and through this workbook's quoted name otherwise, as
  `KPR_UI_Actions.FormulaQualifier` gives it. A workbook built from the `.xlsm`
  then links to it.

The sheet is not protected, and its inputs and the playground's are its only
unlocked cells. The new workbook is not saved: the user saves it, or closes
it.

## Navigation

- **Home lists every sheet.** Its *Sheets* section has one entry per sheet of
  the [table](#sheets), in tab order: the tab name in column C and what the
  sheet holds in column D. The tab name of each sheet other than Home is a
  link to that sheet's cell `A1`.
- **Every other sheet links back.** Cell `D1`, in the black band, holds the
  link `Home` to Home's cell `A1`. A `Test` sheet is exempt, as in
  [Layout](#layout); the [Cover](#cover) links to Home from its own links.
- Links are cell hyperlinks to a location in this workbook: they work while
  the sheet is protected, and need no shape, macro or external address.

## Defined names

| Name | Sheet | Refers to | Written by |
| --- | --- | --- | --- |
| `Cover_Notice` | `shCover` | `C2`: the Cover's macro notice | The build |
| `build_commit` | `shHome` | `D5`: the commit the workbook was built from | The build |
| `build_time` | `shHome` | `D6`: the commit's committer time | The build |
| `build_configuration` | `shHome` | `D7`: `production` or `development` | The build |
| `DateIn` | `shDatesDemo` | `D5`: the demo input DateIn | Users |
| `nDays` | `shDatesDemo` | `D6`: the demo input nDays | Users |
| `nWeeks` | `shDatesDemo` | `D7`: the demo input nWeeks | Users |
| `nMonths` | `shDatesDemo` | `D8`: the demo input nMonths | Users |
| `nYears` | `shDatesDemo` | `D9`: the demo input nYears | Users |
| `KeepEOM` | `shDatesDemo` | `D10`: the demo input Keep EOM | Users |
| `WdIndex` | `shDatesDemo` | `D11`: the demo input Weekday index | Users |
| `nOccur` | `shDatesDemo` | `D12`: the demo input Occurrence n | Users |
| `WeekBaseMonday` | `shDatesDemo` | `D13`: the demo input WeekBase Monday | Users |
| `DatesDemo_Checks` | `shDatesDemo` | `I5`: the first header cell of the demo's checks | The build |

The three names sit in Home's *This workbook* section, each with its label
in column C: `Commit`, `Commit time` and `Configuration`.

- Every name is workbook-scoped and visible, and refers to one cell of this
  workbook by an absolute reference. External and relative references are
  not allowed.
- **Settings:** `cfg_<code>`, on the value cell of each setting.
- **Table anchors:** `<Sheet>_<Table>`, on a table's first header cell. No
  table is named `Status`, so an anchor never collides with a status line.
- **State:** the status line `<Sheet>_Status` of each sheet that code writes,
  and `Run_Status`, the state of the last run, on one of those sheets. Home
  is written by the build only, so the workbook has neither; declare them
  here with the first sheet that code writes.
- **Build stamp:** `build_commit`, `build_time` and `build_configuration`, on
  the reference sheet.
- **Cover notice:** `Cover_Notice`, on the first cell of the Cover's macro
  notice.
- **Demo inputs:** the argument names that the formulas of **Dates Demo**
  use, such as `DateIn`, each on its input cell.
- The build creates every name of the table. Before an operation, the
  adapter checks that each name it uses exists and refers to the expected
  sheet; a missing or moved name stops the operation before any calculation.

## Areas

The workbook has no area yet. The first sheet that holds one lists it here,
in a table with the columns *Area*, *Sheet*, *Kind*, *Written by* and
*Holds*.

An area is named by its table anchor, which refers to its first header cell
only ([defined names](#defined-names)). Code that reads, writes or restores
an area derives it from the anchor: the rows below it, with the columns of
its header. The contract fixes each area's size in its table, or says that
its number of rows varies.

- In a settings area, users type only the value column. Its other columns,
  such as the code, the unit and the contract that uses the setting, are
  labels that the template fills and keeps locked, with the header row
  ([protection](#protection)).

- **Input** areas hold what users type: settings, parameters chosen by hand,
  and datasets the data contract places on a sheet. Each cell's type, unit
  and valid range come from the data contract or the calculation contract
  that reads it. A value that fails validation stops the operation; it is
  never corrected.
- **Parameter** areas hold values one operation writes and later operations
  read, with the operation and run that wrote them, such as the data an
  import reads from a file and its lineage.
- **Result** areas hold the outputs of the calculation contracts, in the units
  and scopes they define. Every row names the scope and the run it belongs
  to.
- **Diagnostics** areas hold findings, the operation log and, in a development
  build, test results.

## Operations

The worksheet functions are evaluated by Excel and write no sheet. The
operations are the actions of the menus: the **K-PRICING** Ribbon tab and the
**KPR Dates** toolbar call the same entry points of `KPR_UI_Actions`, with the
action text that each control stores. Their **Functions** menus group the 32
functions in the same submenus, which `KPR_UI_Actions.FunctionGroups` and
`GroupFunctions` list: Day, Month and Year primitives, Date arithmetic, Weekday
locators, Pillars, Business days, Calendars and Host.

| Entry point | Reads | Writes | Requires |
| --- | --- | --- | --- |
| `KPR_UI_Actions.InsertFunction` | The active cell | One formula in the active cell, `=<function>()`, through the Function Arguments dialog; a cancelled dialog gives the cell back its content | A cell selected, outside a table, where Excel would copy the formula to the whole column, and not locked on a protected sheet |
| `KPR_UI_Actions.BuildDemo` | Nothing | A new workbook holding the [date demo](#dates-demo), calculated and not saved; no open workbook changes | An Excel with dynamic arrays, for `Formula2` and the demo's spill |
| `KPR_UI_Actions.RegisterHelp` | Nothing | The category, description and argument descriptions that Excel keeps for the 32 functions until it closes; a function Excel refuses is named in the message with Excel's error, from `KPR_REGISTER_PUBLIC_UDFS.LastReport` | Nothing |
| `KPR_UI_Actions.ClearHelp` | Nothing | The same options, returned to the User Defined category with no description | Nothing |
| `KPR_UI_Actions.RunTests` | The project suites | Scratch workbooks that each suite closes, and each suite's log in the Immediate window | A development build |
| `KPR_UI_CommandBars.InstallToolbar`, `RemoveToolbar` | Nothing | The **KPR Dates** toolbar, temporary: Excel discards it when it closes | Nothing |
| `KPR_UI_Ribbon.RefreshRibbon` | The Ribbon object that `RibbonOnLoad` kept | Nothing: Excel redraws the tab and asks again for its dynamic content and visibility | The tab loaded in this session; otherwise it does nothing |


- Each entry point is an Excel adapter procedure that calls the facade; it
  holds no regulatory formula.
- It captures and restores the Excel settings it changes, and reports both
  the operation and the cleanup outcome
  ([house style](../VBA_HOUSE_STYLE.md#operation-and-cleanup-outcomes)).
- A cancelled selection, such as a closed file dialog, changes nothing.

## Status and staleness

These rules apply from the first sheet that code writes; Home is written by
the build only. `Run_Status` and each `<Sheet>_Status` hold `CURRENT`,
`STALE` or `FAILED`, with the run ID and the time of the operation that set
it.

| Area kind | After success | After failure |
| --- | --- | --- |
| Input | Unchanged: no operation writes it | Unchanged |
| Parameter | An import replaces its data and their lineage; another operation appends one row or set | Unchanged: nothing replaced or appended |
| Result | Replaced and `CURRENT` | Cleared and `FAILED` |
| Diagnostics | Findings rewritten; one log row appended | Findings rewritten, so those that explain the failure are shown; one log row appended |

- A successful import marks every result that depends on it `STALE`. A
  rejected import keeps the previous data and still marks those results
  `STALE`, so no result from earlier data is shown as current, as the data
  contract requires.
- A result records a fingerprint of the inputs it used. Each operation
  compares it with the current inputs and marks the result `STALE` on any
  difference. Without worksheet event handlers, an edit made after a run is
  flagged at the next operation, not when it is typed; state which applies.

## Build

The build writes, from one commit:

- the sheets of [Sheets](#sheets), in order, with their tab and code names;
- every defined name;
- once a decision here defines them, the formats, the data validation of the
  input areas and the print areas;
- the build stamp on the reference sheet: the commit, its committer time
  (not the clock, so that a rebuild is byte-identical) and the configuration.
  A working tree with changes, or a build whose `--override` replaces
  modules, is stamped as not evidence-grade;
- the VBA components of that commit, as the
  [installation guide](../../INSTALLATION.md) lists them;
- the Ribbon tab, `src/workbook/customUI14.xml`, as the package's
  `customUI/customUI14.xml` part, in every configuration. Its Development
  group shows only in a development build.

It writes no data and no results. A production build has no `Test` sheet, test
module or example; a development build adds them.

**Add-in.** K-PRICING is distributed mainly as an Excel add-in (`.xlam`),
built from the same configuration with `--add-in`. It holds the same sheets,
names, stamp, VBA project and Ribbon; only its main part's content type and
its core properties differ:

- Excel opens it with its sheets hidden, so **Home** and **Dates Demo** are not
  shown, and `ThisWorkbook.IsAddin` is `True`; the Ribbon's **Build demo**
  writes the demo into a new workbook instead;
- its functions are called from any open workbook without a prefix, and the
  host rule reads the calling workbook's date system;
- its title, `K-PRICING`, names it in Excel's **Add-ins** dialog;
- its description holds the build stamp, which the dialog shows for the
  selected add-in.

The [user manual](../user-manual/0.2.0/MANUAL.md) installs it, and
**Insert function** writes formulas without a prefix in an add-in.

`tools/devbuild/build_workbook.py` builds the sheets, code names, defined
names, stamp and VBA project. It reads them from
`tools/devbuild/workbook.json`, whose sheets, roles and names must match the
tables above. It leaves the `Test` sheets and their names out of every
configuration but `development`. It builds the sheets in one of two ways:

- **Blank sheets**, while there is no `src/workbook/KPR_Template.xlsx`. Each
  sheet holds only the stamp, a title on the reference sheet and, to the
  left of each stamp and setting cell, its label; a table anchor has none. Formats, data validation and print areas are not
  built on this path.
- **From the template**, the path this workbook takes, since
  `src/workbook/KPR_Template.xlsx` exists. The build
  starts from a copy of it, so the formats, data validation, print areas and
  protection are the template's. The template holds the sheets of the table
  other than `Test`, in order, and defines their names on the same cells; the
  build stops otherwise. The build sets the code names, writes the stamp
  values into the stamp cells, keeping their style, makes the workbook
  macro-enabled and adds the VBA project. A development build appends each
  `Test` sheet blank, with its names, so `Test` sheets come last in the
  table. Every other part of the template is copied unchanged, and two builds
  of the same commit and working tree stay byte-identical.

`tools/gen_workbook_template.py` generates the template from its source: the
sheets and names of `tools/devbuild/workbook.json`, laid out as
[Layout](#layout) and [Navigation](#navigation) say, with the text of Home
held in the script and the content of **Dates Demo** in
`tools/demo_dates.py`. It writes no VBA project, no document properties and
no external link, and the same source always gives the same bytes. Never
edit the template in Excel: change the script or `workbook.json`, then run

```sh
python tools/gen_workbook_template.py --write
```

**Repository integrity** runs it with `--check`, which fails when the
template differs from what the script generates. It also fails on macros
in the template, or on an author, last editor, company or manager in it. The
[installation guide](../../INSTALLATION.md#building-a-workbook-from-source)
says how to run the build.

## Protection

The template carries the protection of each sheet and the lock flag of each
cell. The protection matrix, `docs/methodology/workbook-protection.json`,
records them. It reads:

```json
{
  "schema_version": 1,
  "sheets": {
    "shCover": {
      "protection": {},
      "output": ["A1:DP58"]
    },
    "shHome": {
      "protection": {},
      "output": ["A1:E22"]
    },
    "shDatesDemo": {
      "protection": {},
      "input": ["D5:D13", "D75:D84"],
      "output": ["A1:N4", "A5:C13", "E5:N13", "A14:N74", "A75:C84", "E75:N84", "A85:N115"]
    }
  }
}
```

No sheet is protected unless a decision below says so, so neither sheet is
protected. The demo's input cells, the global inputs and the playground's,
are unlocked; every other cell keeps
Excel's default lock flag, which takes effect only
if a later decision protects the sheet; the matrix still lists them as
output, so that such a decision cannot leave a label or the stamp unlocked.

- **Sheets:** one entry for each sheet of the template, by code name. `Test`
  sheets are not in the template and have no entry.
- **`protection`:** the options of the sheet's protection, named as the
  attributes of the SpreadsheetML `sheetProtection` element. `sheet: true`
  turns protection on; every other option set to `true` blocks its action, or
  protects its part, while the sheet is protected. An option left out takes
  the standard's default: `false` for `sheet`, `objects`, `scenarios`,
  `selectLockedCells` and `selectUnlockedCells`, `true` for the others. `{}`
  is an unprotected sheet. Never put a password in the matrix.
- **`input`:** the cells and ranges, such as `C5` or `C5:D10`, that users
  type in. They must be unlocked.
- **`output`:** the cells and ranges that users must not change, such as
  results and labels. They must be locked. An input range never overlaps an
  output range; a cell in neither is not checked.

`tools/check_workbook_protection.py`, which **Repository integrity** runs,
compares the matrix with the template's sheets and styles. A cell takes the
style of its own cell, or else of its row when the row is formatted, or else
of its column, as Excel shows it; a style is locked unless it unlocks the
cell. A lock flag that differs from the matrix fails the check, and so does
a protection option, compared when the matrix or the template protects the
sheet; the options of a sheet that neither protects are not compared. Without the template the check reads the matrix alone, and
without either it passes as inactive; a template without a matrix fails. It
compares neither the password nor protection that VBA sets at run time with
`Worksheet.Protect`.

## Decisions

| Date | Decision | Reason | Issue |
| --- | --- | --- | --- |
| 2026-11-27 | The workbook has one sheet, Home, of role Reference; no sheet is hidden | The 22 worksheet functions write no sheet, so there is nothing to input, store or show beyond what the workbook is and how it was built | [#16](https://github.com/danielep71/K-PRICING/issues/16) |
| 2026-11-27 | `tools/gen_workbook_template.py` generates `src/workbook/KPR_Template.xlsx`; it is never saved from Excel | The same source always gives the same bytes, a change is reviewed as a diff of the script, and no personal document metadata can enter it | [#16](https://github.com/danielep71/K-PRICING/issues/16) |
| 2026-11-27 | Navigation is by cell hyperlinks: Home lists every sheet, and every other sheet links back to Home from `D1` | Cell links work on a protected sheet and need no shape, macro or drawing part, and the template's source states every link | [#16](https://github.com/danielep71/K-PRICING/issues/16) |
| 2026-11-27 | The date demo is a sheet of the template, **Dates Demo**, that `tools/gen_workbook_template.py` generates from `tools/demo_dates.py`; it is not a VBA builder, and it holds live formulas | Every build carries it, users of the production workbook see it without a macro, its source is reviewed as a diff, and the certification run reads its checks in Excel. A demo shows the functions as a user calls them, so it is the one sheet with formulas | [#18](https://github.com/danielep71/K-PRICING/issues/18) |
| 2026-11-27 | The menus are a Ribbon tab and a toolbar that run the same actions of `KPR_UI_Actions`; the toolbar is installed from the macro list, never on open | The tab needs Office 2010 or later and a policy that allows custom tabs; the toolbar covers the rest, and installing it on open would show the same buttons twice where the tab works | [#17](https://github.com/danielep71/K-PRICING/issues/17) |
| 2026-11-27 | No sheet is protected unless a decision here says so | Protection is a choice I make per sheet, with its reason; by default users may type anywhere, including the functions on Home | [#16](https://github.com/danielep71/K-PRICING/issues/16) |
| 2026-11-30 | The Ribbon and the toolbar build the date demo in a new workbook, with VBA that `tools/gen_demo_builder.py` generates from the rows of the template's demo | An add-in's sheets are hidden, and K-PRICING is distributed mainly as an add-in; generating the writer from the template's rows keeps one source, where copying the hidden sheet would carry its Home link and leave the formulas' prefix to Excel | [#59](https://github.com/danielep71/K-PRICING/issues/59) |
| 2026-12-02 | The menu modules are `KPR_UI_Actions`, `KPR_UI_Ribbon`, `KPR_UI_CommandBars` and `KPR_UI_DemoDates`, and the registration module is `KPR_REGISTER_PUBLIC_UDFS`, all in `src/workbook/`, outside the supported API | They keep the names I use for this layer; `src/modules/` stays the supported facade alone | [#68](https://github.com/danielep71/K-PRICING/issues/68) |
| 2027-01-01 | The workbook opens on a Cover sheet, first in tab order, of role Reference, with a generated mosaic and a status block of formulas only | A reader who only receives the file needs to see what it is, its version and build, and where to start, even with macros disabled; Home stays the operating guide | [#102](https://github.com/danielep71/K-PRICING/issues/102) |
