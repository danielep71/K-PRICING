#!/usr/bin/env python3
"""Generate or check the macro-free workbook template, src/workbook/KPR_Template.xlsx.

The template holds the sheets of tools/devbuild/workbook.json other than the
Test sheets, laid out as docs/methodology/WORKBOOK_CONTRACT.md describes, and
defines their names on the same cells. Its first sheet is the Cover, the sheet
it is saved on, so that the workbook opens on it:

- a grid of narrow columns with no gridlines, no headings and nothing frozen;
- row 2, named Cover_Notice, an amber notice that macros are disabled;
- a text block: the version label, from VERSION, the title, the subtitle and
  the scope line, SCOPE;
- a status block of formulas only, which read the defined names and work with
  macros disabled: the version, the build stamp, or Not built, and the result
  of the date demo's checks, or Needs macros while the functions do not run;
- links to Home and Dates Demo;
- on the right, a mosaic of filled cells drawn from a fixed seed, in the
  palette of the other sheets: no picture, shape or external file;
- one landscape page when printed.

Its second sheet is Home:

- columns A and B are narrow margins, C holds labels, D text, E is a margin
  and the columns after it are hidden;
- rows 1 to 3 are the title band: the workbook name on a black band, the
  sheet title on a blue band, and a subtitle; they are frozen;
- below them, sections: a title, then a bordered table of labels and text,
  with a short empty row before the next section.
  They give the build stamp, whose cells the build fills, what the workbook
  provides, how to use it, and its sheets, each other sheet with a link to
  its cell A1;
- the sheet is not protected, and its cells keep Excel's default lock flag,
  as docs/methodology/workbook-protection.json records.

Its third sheet is Dates Demo, with the content of tools/demo_dates.py, laid
out as the reference demo sheet, in Aptos: a black and a navy title band with
the link back to Home, then the inputs, frozen with the title band, one row
per function call with the function's result beside a formula of Excel's own
functions and a status, a playground that calls every function on inputs of
its own, and a side panel of checks, cases, a spill and the array limits. Its
tables are framed in black with light lines inside (Box); its Boolean, weekday
and occurrence inputs offer drop-down lists of choices held in a hidden column,
and each case's input shows its rule when selected (Validation). Its formulas are
live: Excel calculates them when it opens the workbook, as dynamic-array
formulas. Only its input cells are unlocked.

It carries no VBA project, no document properties and no external link, so
tools/check_binaries.py and tools/check_workbook_privacy.py pass it. The file
is generated, never edited in Excel: the same source always gives the same
bytes, with fixed entry times. --check (the default) fails when the committed
template differs from what this script generates, or when the sheets of
tools/devbuild/workbook.json are not the sheets this script lays out; so a
cover cell, the mosaic or the version label changed by hand, or a VERSION that
moved on, fails it. --write rewrites it.

Usage: python tools/gen_workbook_template.py [--check | --write]
Standard library only.
"""

from __future__ import annotations

import argparse
import dataclasses
import datetime
import functools
import math
import random
import re
import sys
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

sys.path.insert(0, str(Path(__file__).resolve().parent / "devbuild"))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import build_workbook  # noqa: E402
import demo_dates  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = build_workbook.TEMPLATE
MAIN = build_workbook.MAIN
RELATIONSHIPS = build_workbook.RELATIONSHIPS
PACKAGE = build_workbook.PACKAGE_RELATIONSHIPS
HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
WORKBOOK_NAME = "K-PRICING"
SOURCE = "https://github.com/danielep71/K-PRICING"
FONT = "Aptos"
FROZEN_ROWS = 3
# Heights in points: the title band, rows 1 to 3; a section title; a table
# row; the empty row after a table. Rows that hold nothing take the default.
BAND_HEIGHTS = (24.0, 26.1, 30.0)
SECTION_HEIGHT, TABLE_HEIGHT, GAP_HEIGHT = 30.0, 20.1, 9.95
# Column widths, in characters: A and B margins, C labels, D text, E a margin;
# the columns after E are hidden.
WIDTHS = (4.625, 4.625, 26.0, 185.375, 4.625)
# The protection of every sheet, as options of the sheetProtection element: none.
# No sheet is protected unless a decision of the workbook contract says so.
PROTECTION: dict[str, bool] = {}

BLACK, WHITE, GOLD, BLUE, NAVY, GREY, LINK_BLUE = ("000000", "FFFFFF", "FFC000", "265A99",
                                                   "1F3864", "595959", "0563C1")
# The demo's palette: its navy bands, its grey headers, Excel's Input style (an
# orange fill, a dark blue text, grey lines) and Output style, the fill of a
# playground group, and the light lines inside its tables.
DEMO_NAVY, HEADER_GREY, INPUT_FILL, INPUT_TEXT, INPUT_LINE = ("133760", "F6F6F6", "FFCC99",
                                                              "3F3F76", "7F7F7F")
OUTPUT_FILL, OUTPUT_TEXT, GROUP_FILL = "F2F2F2", "3F3F3F", "EBEEF2"
MAIN_LINE, SIDE_LINE = "D0D0D0", "BFBFBF"
# Cell formats, as indexes into cellXfs; every one is locked but the demo's
# inputs. A table cell's format is TABLE + 4 * kind + position (TABLE_KINDS,
# POSITIONS); the demo's formats follow the table formats. A demo cell's lines
# come from the boxes it lies in, so its format in the file is one of the
# formats after these, which pair a demo format with a border.
(NORMAL, BLUE_BAND, SUBTITLE, CENTERED, SECTION, WORDMARK, SHEET_TITLE,
 TABLE) = range(8)
TABLE_KINDS = ("label", "text", "link")
POSITIONS = ("first", "middle", "last", "only")
DEMO_FORMATS = ("title", "black_band", "home_link", "sheet_title", "navy_band", "band",
                "band_left", "header", "header_left", "header_across", "label", "input", "input_date",
                "input_text", "function", "value", "value_date", "status", "note", "italic",
                "case_input", "case_date", "case_text", "case_result", "count", "meaning",
                "spill", "spill_date", "group", "play_label", "output", "output_date",
                "formula_text")
(DEMO_TITLE, DEMO_BLACK_BAND, DEMO_HOME_LINK, DEMO_SHEET_TITLE, DEMO_NAVY_BAND, DEMO_BAND,
 DEMO_BAND_LEFT, DEMO_HEADER, DEMO_HEADER_LEFT, DEMO_HEADER_ACROSS, DEMO_LABEL, DEMO_INPUT, DEMO_INPUT_DATE,
 DEMO_INPUT_TEXT, DEMO_FUNCTION, DEMO_VALUE, DEMO_VALUE_DATE, DEMO_STATUS, DEMO_NOTE,
 DEMO_ITALIC, DEMO_CASE_INPUT, DEMO_CASE_DATE, DEMO_CASE_TEXT, DEMO_CASE_RESULT, DEMO_COUNT,
 DEMO_MEANING, DEMO_SPILL, DEMO_SPILL_DATE, DEMO_GROUP, DEMO_PLAY_LABEL, DEMO_OUTPUT,
 DEMO_OUTPUT_DATE, DEMO_FORMULA_TEXT) = \
    range(TABLE + 4 * len(TABLE_KINDS), TABLE + 4 * len(TABLE_KINDS) + len(DEMO_FORMATS))
DEMO_INPUT_FORMATS = (DEMO_INPUT, DEMO_INPUT_DATE, DEMO_INPUT_TEXT)
# The Cover's formats follow the demo's, then one format per shade of its mosaic.
COVER_FORMATS = ("notice_text", "notice_band", "label", "title", "subtitle", "scope",
                 "status_label", "status_value", "link")
(COVER_NOTICE_TEXT, COVER_NOTICE_BAND, COVER_LABEL, COVER_TITLE, COVER_SUBTITLE, COVER_SCOPE,
 COVER_STATUS_LABEL, COVER_STATUS_VALUE, COVER_LINK) = \
    range(DEMO_FORMULA_TEXT + 1, DEMO_FORMULA_TEXT + 1 + len(COVER_FORMATS))
COVER_SHADES = DEMO_FORMULA_TEXT + 1 + len(COVER_FORMATS)
# The demo's columns, in characters: A and B margins; C to G the main column
# (the function or the input's label, the function's result or the input,
# Excel's reference, the status, the note); H a gap; I to L the side panel
# (input, result, expected value, status); M a margin. The columns after M are
# hidden.
DEMO_WIDTHS = (3.0, 3.0, 38.0, 17.86, 17.86, 17.86, 80.71, 3.0, 14.0, 17.86, 17.86, 17.86, 3.0)
DEMO_SHEET = "shDatesDemo"
DEMO_CHECKS = "DatesDemo_Checks"
# The demo's dates are serials of the 1900 date system, the system of the workbook.
EPOCH = datetime.date(1899, 12, 30)
# Dates take Excel's built-in short date (14), which follows the regional settings.
DATE_FORMAT_ID, TEXT_FORMAT_ID = 14, 49
# Excel calls the functions of Excel 2010 and later by a prefixed name in the file.
FILE_NAMES = (("SEQUENCE(", "_xlfn.SEQUENCE("), ("FORMULATEXT(", "_xlfn.FORMULATEXT("))


@dataclass(frozen=True)
class Cell:
    """A cell: inline text, or a typed value, or a formula as Excel shows it
    (starting with "="), which spills over ``spill`` rows."""

    column: str
    text: str
    style: int
    link: str = ""
    value: demo_dates.Value = None
    formula: str = ""
    spill: int = 1


@dataclass(frozen=True)
class Row:
    number: int
    cells: tuple[Cell, ...]
    height: float | None = None


@dataclass(frozen=True)
class SheetLayout:
    """What a sheet part needs besides its rows: its columns, the last visible
    one, whether it is the selected tab, where the cursor starts, and how many
    rows are frozen at the top."""

    widths: tuple[float, ...]
    selected: bool
    active_cell: str
    frozen_rows: int = 3


HOME_LAYOUT = SheetLayout(WIDTHS, False, "C4", FROZEN_ROWS)
# The demo freezes its title band and its inputs, which end on row 4 + the inputs.
DEMO_LAYOUT = SheetLayout(DEMO_WIDTHS, False, "D5", 4 + len(demo_dates.INPUTS))

# What each sheet holds, in the words of the Home sheet's Sheets section.
SHEET_TEXT = {
    "shCover": "What the file is, its version and build, and where to start; it reads with "
               "macros disabled. The workbook opens on it.",
    "shHome": "Start here: what the workbook provides, how to use it, its sheets and the "
              "commit it was built from. This sheet.",
    DEMO_SHEET: "A worked example of each of the 22 functions on inputs you can edit, beside "
                "Excel's own formulas, with a status per row and a count of the statuses.",
}

ABOUT: tuple[tuple[str, tuple[tuple[str, str], ...]], ...] = (
    ("What it provides", (
        ("Functions", "The 22 KPR_Dates_* worksheet functions: Gregorian date primitives for "
                      "dates from 1 March 1900 to 31 December 9999, with strict parsing, "
                      "explicit error values and dynamic-array arguments."),
        ("Does not cover", "Business calendars and holidays, business-day arithmetic, day-count "
                           "conventions, schedules, valuation and pricing."),
        ("Source", f"{SOURCE}: the exported source, the calculation contracts and the "
                   "evidence of each release."),
    )),
    ("How to use", (
        ("1. Enable macros", "Open this .xlsm with macros enabled, as your organization's "
                             "policy allows: the functions work only while it is open."),
        ("2. Use a function", "Type =KPR_Dates_ in a cell of this workbook and pick a function. "
                              "Each returns a value or an Excel error value, and never changes "
                              "a sheet."),
        ("3. Date system", "Use the 1900 date system: in a workbook on the 1904 date system, "
                           "every function with a value argument returns #N/A, never a value "
                           "shifted by 1,462 days."),
    )),
)


def table_style(kind: str, index: int, count: int) -> int:
    """The format of a table cell: its kind, and its row's place in the table."""
    position = "only" if count == 1 else "first" if index == 0 else \
        "last" if index == count - 1 else "middle"
    return TABLE + 4 * TABLE_KINDS.index(kind) + POSITIONS.index(position)


def section(number: int, title: str, entries: Sequence[tuple[str, str, str]]) -> list[Row]:
    """A section from row ``number``: its title, then a table of (label, text, link)
    entries, one row each."""
    rows = [Row(number, (Cell("C", title, SECTION),), SECTION_HEIGHT)]
    for index, (label, text, link) in enumerate(entries):
        rows.append(Row(number + 1 + index, (
            Cell("C", label, table_style("link" if link else "label", index, len(entries)),
                 link),
            Cell("D", text, table_style("text", index, len(entries)))), TABLE_HEIGHT))
    return rows


def home_rows(layout: build_workbook.Layout) -> list[Row]:
    """The rows of the Home sheet, from the layout's stamp names and sheets."""
    stamp = sorted((build_workbook.cell_position(item.cell)[0], item) for item in layout.names
                   if item.sheet == "shHome" and item.name in layout.stamp.values())
    for offset, (row, item) in enumerate(stamp):
        if row != 5 + offset or item.cell != f"D{row}":
            raise build_workbook.BuildError(
                f"{build_workbook.CONFIG}: the stamp names must be on consecutive cells of "
                f"column D of shHome from D5, below the section This workbook; "
                f"{item.name} is on {item.cell}")
    sections = [
        # The build writes each stamp value; the template keeps the cell and its style.
        ("This workbook", [(item.label, "", "") for _, item in stamp]),
        *[(title, [(label, text, "") for label, text in entries]) for title, entries in ABOUT],
        ("Sheets", [(sheet.tab, SHEET_TEXT[sheet.code_name],
                     "" if sheet.code_name == "shHome" else f"{quoted(sheet.tab)}!A1")
                    for sheet in template_sheets(layout)]),
    ]
    rows = [Row(1, (Cell("B", WORKBOOK_NAME, WORDMARK), Cell("C", "", WORDMARK),
                    Cell("D", "", WORDMARK)), BAND_HEIGHTS[0]),
            Row(2, (Cell("B", "Home", SHEET_TITLE), Cell("C", "", BLUE_BAND),
                    Cell("D", "", SHEET_TITLE)), BAND_HEIGHTS[1]),
            Row(3, (Cell("C", "Start here: what this workbook provides, how to use it and a "
                              "link to every sheet.", SUBTITLE),), BAND_HEIGHTS[2])]
    number = 4
    for index, (title, entries) in enumerate(sections):
        if index:
            # A short empty row separates a table from the next section.
            rows.append(Row(number, (), GAP_HEIGHT))
            number += 1
        rows += section(number, title, entries)
        number = rows[-1].number + 1
    return rows


# ---------------------------------------------------------------------------
# The Dates Demo sheet.

MAIN_FIRST, MAIN_LAST, SIDE_FIRST, SIDE_LAST = "C", "G", "I", "L"
# Heights in points: the title band, a band or a header, a row, a line of a
# wrapped note, and the playground's bands.
TITLE_HEIGHT, BAND_HEIGHT, ROW_HEIGHT, LINE_HEIGHT, PLAY_BAND_HEIGHT = (21.0, 24.95, 15.0,
                                                                       12.75, 15.75)
STATUS_OK, STATUS_DIFFERS = "OK", "DIFFERS"
FUNCTION = re.compile(r"KPR_Dates_[A-Za-z]+")


def letter(number: int) -> str:
    return build_workbook.column_letters(number)


def column(text: str) -> int:
    return build_workbook.column_number(text)


def offset(text: str, by: int) -> str:
    return letter(column(text) + by)


def status_formula(actual: str, expected: str, differs_when: str = "") -> str:
    """The status of a result: OK when it equals the expected value, or both are the
    same error value; DIFFERS when they differ while ``differs_when`` holds; NO VBA
    while the functions are not loaded (#NAME?); FAIL otherwise."""
    same = (f"IF(ISERROR({expected}),IFERROR(ERROR.TYPE({actual})=ERROR.TYPE({expected}),"
            f"FALSE),IFERROR({actual}={expected},FALSE))")
    other = (f'IF(IFERROR({differs_when},FALSE),"{STATUS_DIFFERS}","FAIL")' if differs_when
             else '"FAIL"')
    return (f'=IF(IFERROR(ERROR.TYPE({actual})=5,FALSE),"NO VBA",IF({same},"{STATUS_OK}",'
            f"{other}))")


def lines(text: str, width: float) -> int:
    """The lines a wrapped text takes in a column of ``width`` characters."""
    return max(1, math.ceil(len(text) / max(width * 1.1, 1.0)))


@dataclass(frozen=True)
class Box:
    """A rectangle of cells framed in thin black lines, with thin lines of
    ``inner`` between its cells, or none; ``across`` False keeps the lines
    between its columns out."""

    top: int
    left: int
    bottom: int
    right: int
    inner: str | None = None
    across: bool = True

    @property
    def address(self) -> str:
        first, last = f"{letter(self.left)}{self.top}", f"{letter(self.right)}{self.bottom}"
        return first if first == last else f"{first}:{last}"


@dataclass(frozen=True)
class Border:
    """The colour of each side of a cell's thin lines, or None for no line."""

    left: str | None = None
    right: str | None = None
    top: str | None = None
    bottom: str | None = None

    def xml(self) -> str:
        def side(name: str, rgb: str | None) -> str:
            return (f'<{name} style="thin"><color rgb="FF{rgb}"/></{name}>' if rgb
                    else f"<{name}/>")

        return (f"<border>{side('left', self.left)}{side('right', self.right)}"
                f"{side('top', self.top)}{side('bottom', self.bottom)}<diagonal/></border>")


@dataclass(frozen=True)
class Validation:
    """A data validation: a drop-down list of the cells of ``source``, or, without a
    source, a message shown when one of ``cells`` is selected."""

    cells: tuple[str, ...]
    source: str = ""
    title: str = ""
    message: str = ""

    def xml(self) -> str:
        sqref = " ".join(self.cells)
        if self.source:
            return (f'<dataValidation type="list" allowBlank="1" showErrorMessage="1" '
                    f'sqref="{sqref}"><formula1>{escape(self.source)}</formula1>'
                    "</dataValidation>")
        return (f'<dataValidation allowBlank="1" showInputMessage="1" '
                f"promptTitle={quoteattr(self.title)} prompt={quoteattr(self.message)} "
                f'sqref="{sqref}"/>')


# The column, hidden, that holds the choices of the demo's drop-down lists, and its
# first row.
CHOICES_COLUMN, CHOICES_ROW = "N", 5
# Excel's limits on the title and the text of a data validation's message.
PROMPT_TITLE, PROMPT_TEXT = 32, 255


@dataclass
class DemoSheet:
    """The demo's rows as they are written: cells by row, heights, the cells
    every status is in, the boxes that frame its tables, and its data validations."""

    cells: dict[int, list[Cell]]
    heights: dict[int, float]
    statuses: list[str]
    boxes: list[Box]
    validations: list[Validation] = dataclasses.field(default_factory=list)
    lists: dict[str, list[str]] = dataclasses.field(default_factory=dict)

    def choose(self, kind: str, cell: str) -> None:
        """Offers ``cell`` the drop-down list of ``kind``, one of demo_dates.LISTS."""
        if kind:
            if kind not in demo_dates.LISTS:
                raise build_workbook.BuildError(f"tools/demo_dates.py: no list of choices "
                                                f"named {kind!r}")
            self.lists.setdefault(kind, []).append(cell)

    def put(self, row: int, *cells: Cell, height: float | None = None) -> None:
        self.cells.setdefault(row, []).extend(cells)
        if height is not None:
            self.heights[row] = max(self.heights.get(row, 0.0), height)

    def box(self, top: int, first: str, bottom: int, last: str, inner: str | None = None,
            across: bool = True) -> None:
        self.boxes.append(Box(top, column(first), bottom, column(last), inner, across))

    def band(self, row: int, first: str, last: str, title: str, style: int = DEMO_BAND,
             height: float = BAND_HEIGHT, framed: bool = True) -> None:
        """A band across ``first`` to ``last``, its title in its first cell."""
        self.put(row, *(Cell(letter(index), title if index == column(first) else "", style)
                        for index in range(column(first), column(last) + 1)), height=height)
        if framed:
            self.box(row, first, row, last)

    def header(self, row: int, first: str, titles: Sequence[str], inner: str,
               first_style: int = DEMO_HEADER) -> None:
        self.put(row, *(Cell(offset(first, index), title,
                             first_style if index == 0 else DEMO_HEADER)
                        for index, title in enumerate(titles)), height=BAND_HEIGHT)
        self.box(row, first, row, offset(first, len(titles) - 1), inner)

    def status(self, row: int, at: str, formula: str) -> None:
        self.put(row, Cell(at, "", DEMO_STATUS, formula=formula))
        self.statuses.append(f"{at}{row}")


def value_style(value: demo_dates.Value, date_style: int, text_style: int, other: int) -> int:
    if isinstance(value, datetime.date):
        return date_style
    return text_style if isinstance(value, str) else other


def write_inputs(sheet: DemoSheet, layout: build_workbook.Layout, row: int) -> int:
    """The global inputs from ``row``: the band, then one named, editable cell each."""
    sheet.band(row, MAIN_FIRST, "D", demo_dates.INPUTS_TITLE)
    names = {item.name: item for item in layout.names if item.sheet == DEMO_SHEET}
    for index, item in enumerate(demo_dates.INPUTS, row + 1):
        named = names.get(item.name)
        if named is None or named.cell != f"D{index}":
            raise build_workbook.BuildError(
                f"{build_workbook.CONFIG}: the demo input {item.name} must be a name of "
                f"{DEMO_SHEET} on D{index}")
        sheet.put(index, Cell("C", item.label, DEMO_LABEL),
                  Cell("D", "", value_style(item.value, DEMO_INPUT_DATE, DEMO_INPUT_TEXT,
                                            DEMO_INPUT), value=item.value))
        sheet.choose(item.choices, f"D{index}")
    last = row + len(demo_dates.INPUTS)
    sheet.box(row + 1, "C", last, "C", MAIN_LINE)
    sheet.box(row + 1, "D", last, "D", INPUT_LINE)
    return last


def write_sections(sheet: DemoSheet, row: int) -> int:
    """Every comparison section after ``row``, each after a blank row: a band, a header
    and one row per call, framed apart."""
    for section in demo_dates.SECTIONS:
        row += 2
        sheet.band(row, MAIN_FIRST, MAIN_LAST, section.title)
        sheet.header(row + 1, MAIN_FIRST,
                     ("Function", "KPR UDF", "Expected (Excel)", "Status", "Notes"), MAIN_LINE,
                     DEMO_HEADER_LEFT)
        row += 1
        first = row + 1
        for item in section.rows:
            row += 1
            style = DEMO_VALUE_DATE if item.date else DEMO_VALUE
            name = FUNCTION.search(item.formula)
            assert name is not None, item.formula
            height = LINE_HEIGHT * lines(item.note, DEMO_WIDTHS[6])
            sheet.put(row, Cell("C", name.group(0), DEMO_FUNCTION),
                      Cell("D", "", style, formula=item.formula),
                      Cell("E", "", style, formula=item.reference),
                      Cell("G", item.note, DEMO_NOTE), height=max(ROW_HEIGHT, height))
            sheet.status(row, "F", status_formula(f"D{row}", f"E{row}", item.differs_when))
        sheet.box(first, MAIN_FIRST, row, MAIN_LAST, MAIN_LINE)
    for note in demo_dates.NOTES:
        row += 2
        sheet.put(row, Cell("C", note, DEMO_ITALIC))
    return row


def write_playground(sheet: DemoSheet, row: int) -> int:
    """The playground from ``row``: its inputs, then each function on them, with the
    text of its formula beside it."""
    sheet.band(row, MAIN_FIRST, "D", demo_dates.PLAYGROUND_TITLE, DEMO_BAND_LEFT,
               PLAY_BAND_HEIGHT, framed=False)
    cells = {}
    for index, entry in enumerate(demo_dates.PLAYGROUND_INPUTS, row + 1):
        cells[entry.key] = f"$D${index}"
        sheet.put(index, Cell("C", entry.label, DEMO_PLAY_LABEL),
                  Cell("D", "", value_style(entry.value, DEMO_INPUT_DATE, DEMO_INPUT_TEXT,
                                            DEMO_INPUT), value=entry.value))
        sheet.choose(entry.choices, f"D{index}")
    last = row + len(demo_dates.PLAYGROUND_INPUTS)
    sheet.box(row + 1, "C", last, "C", MAIN_LINE)
    sheet.box(row + 1, "D", last, "D", INPUT_LINE)
    row = last + 2
    sheet.band(row, MAIN_FIRST, "D", demo_dates.PLAYGROUND_FORMULAS_TITLE, DEMO_BAND_LEFT,
               PLAY_BAND_HEIGHT, framed=False)
    for group in demo_dates.PLAYGROUND:
        row += 1
        sheet.put(row, Cell("C", group.title, DEMO_GROUP), Cell("D", "", DEMO_GROUP))
        sheet.box(row, "C", row, "D", across=False)
        first = row + 1
        for play in group.rows:
            row += 1
            formula = play.formula
            for key, cell in cells.items():
                formula = formula.replace("{" + key + "}", cell)
            if "{" in formula:
                raise build_workbook.BuildError(f"tools/demo_dates.py: {play.label} names a "
                                                "playground input that does not exist")
            sheet.put(row, Cell("C", play.label, DEMO_PLAY_LABEL),
                      Cell("D", "", DEMO_OUTPUT_DATE if play.date else DEMO_OUTPUT,
                           formula=formula),
                      Cell("E", "", DEMO_FORMULA_TEXT, formula=f"=FORMULATEXT(D{row})"))
        sheet.box(first, "C", row, "D", MAIN_LINE)
    return row


def write_cases(sheet: DemoSheet, table: demo_dates.CaseTable, row: int) -> int:
    """A table of cases from ``row``: band, header, then one row per case."""
    sheet.band(row, SIDE_FIRST, SIDE_LAST, table.title)
    sheet.header(row + 1, SIDE_FIRST, ("Input", "Result", "Expected", "Status"), SIDE_LINE)
    row += 1
    first = row + 1
    for case in table.cases:
        row += 1
        style = (DEMO_CASE_INPUT if case.value is None else
                 value_style(case.value, DEMO_CASE_DATE, DEMO_CASE_TEXT, DEMO_CASE_INPUT))
        sheet.put(row, Cell("I", "", style, value=case.value),
                  Cell("J", "", DEMO_CASE_RESULT,
                       formula=case.formula.replace("{IN}", f"I{row}")),
                  Cell("K", "", DEMO_VALUE, value=case.expected))
        sheet.status(row, "L", status_formula(f"J{row}", f"K{row}"))
        if len(case.rule) > PROMPT_TEXT:
            raise build_workbook.BuildError(f"tools/demo_dates.py: the rule {case.rule!r} is "
                                            f"longer than Excel's {PROMPT_TEXT} characters")
        sheet.validations.append(Validation((f"I{row}",), title="Rule", message=case.rule))
    sheet.box(first, SIDE_FIRST, row, SIDE_LAST, SIDE_LINE)
    return row


def write_spill(sheet: DemoSheet, row: int) -> int:
    """The spill block from ``row``: band, headers, a status per column, then the
    source spill and one dependent spill per column."""
    spill = demo_dates.SPILL
    last = offset(SIDE_FIRST, len(spill.columns))
    sheet.band(row, SIDE_FIRST, last, spill.title)
    sheet.header(row + 1, SIDE_FIRST, (spill.header, *(item.header for item in spill.columns)),
                 SIDE_LINE)
    check, anchor = row + 2, row + 3
    sheet.put(check, Cell(SIDE_FIRST, "Check", DEMO_LABEL))
    sheet.box(check, SIDE_FIRST, check, last, SIDE_LINE)
    sheet.put(anchor, Cell(SIDE_FIRST, "", DEMO_SPILL_DATE, formula=spill.formula,
                           spill=spill.rows))
    source = f"{SIDE_FIRST}{anchor}#"
    for index, item in enumerate(spill.columns, 1):
        at = offset(SIDE_FIRST, index)
        own = f"{at}{anchor}#"
        sheet.put(anchor, Cell(at, "", DEMO_SPILL_DATE if item.date else DEMO_SPILL,
                               formula=item.formula.replace("{SRC}", source), spill=spill.rows))
        reference = item.reference.replace("{SRC}", source)
        sheet.status(check, at, f'=IF(IFERROR(ERROR.TYPE({at}{anchor})=5,FALSE),"NO VBA",'
                                f"IFERROR(IF(AND(ROWS({own})=ROWS({source}),{own}={reference}),"
                                '"OK","FAIL"),"FAIL"))')
    # Every row of each spill range carries its format, so that the spilled values
    # below the anchor show as dates where the column holds dates.
    formats = [DEMO_SPILL_DATE, *(DEMO_SPILL_DATE if item.date else DEMO_SPILL
                                  for item in spill.columns)]
    for extra in range(anchor + 1, anchor + spill.rows):
        sheet.put(extra, *(Cell(offset(SIDE_FIRST, index), "", style)
                           for index, style in enumerate(formats)))
    return anchor + spill.rows - 1


def write_checks(sheet: DemoSheet, layout: build_workbook.Layout, row: int) -> None:
    """The count of statuses from ``row``, under the anchor DEMO_CHECKS."""
    anchor = next((item for item in layout.names if item.name == DEMO_CHECKS), None)
    if anchor is None or anchor.sheet != DEMO_SHEET or anchor.cell != f"I{row + 1}":
        raise build_workbook.BuildError(
            f"{build_workbook.CONFIG}: the name {DEMO_CHECKS} must be on I{row + 1} of "
            f"{DEMO_SHEET}, the first header cell of the checks")
    sheet.band(row, SIDE_FIRST, SIDE_LAST, demo_dates.CHECKS_TITLE)
    # The header sits on the row of the first input, so it keeps the row's height; the
    # meaning is centred across K and L.
    sheet.put(row + 1, Cell("I", "Check", DEMO_HEADER), Cell("J", "Count", DEMO_HEADER),
              Cell("K", "Meaning", DEMO_HEADER_ACROSS), Cell("L", "", DEMO_HEADER_ACROSS))
    sheet.box(row + 1, "I", row + 1, "J", SIDE_LINE)
    sheet.box(row + 1, "K", row + 1, "L", across=False)
    ok = "+".join(f'({cell}="{STATUS_OK}")' for cell in sheet.statuses)
    differs = "+".join(f'({cell}="{STATUS_DIFFERS}")' for cell in sheet.statuses)
    count = len(sheet.statuses)
    lines_ = (("OK", f"={ok}", "Equal to Excel's own formula"),
              ("Differs by design", f"={differs}", "A documented difference"),
              ("Fail", f"={count}-J{row + 2}-J{row + 3}", "Must be 0; NO VBA: not loaded"),
              ("Checks", f"={count}", "Every status on this sheet"))
    for index, (label, formula, note) in enumerate(lines_, row + 2):
        sheet.put(index, Cell("I", label, DEMO_LABEL), Cell("J", "", DEMO_COUNT, formula=formula),
                  Cell("K", note, DEMO_MEANING), Cell("L", "", DEMO_MEANING))
    sheet.box(row + 2, "I", row + 5, "J", SIDE_LINE)
    sheet.box(row + 2, "K", row + 5, "L", SIDE_LINE, across=False)
    sheet.put(row + 6, Cell("I", "Built from source with the workbook. Edit the orange cells: "
                                 "every status recalculates.", DEMO_ITALIC))


def write_choices(sheet: DemoSheet) -> None:
    """The choices of the drop-down lists in the hidden column CHOICES_COLUMN, and one
    list validation per kind, over the inputs that offer it, before the messages."""
    for index, value in enumerate(demo_dates.CHOICES, CHOICES_ROW):
        sheet.put(index, Cell(CHOICES_COLUMN, "", CENTERED, value=value))
    lists = []
    for kind, (first, stop) in demo_dates.LISTS.items():
        cells = sheet.lists.get(kind)
        if cells:
            source = (f"${CHOICES_COLUMN}${CHOICES_ROW + first}:"
                      f"${CHOICES_COLUMN}${CHOICES_ROW + stop - 1}")
            lists.append(Validation(tuple(cells), source))
    sheet.validations[:0] = lists


def demo_sheet(layout: build_workbook.Layout) -> DemoSheet:
    """The Dates Demo sheet: its cells, heights, statuses and boxes."""
    sheet = DemoSheet({}, {}, [], [])
    edge = len(DEMO_WIDTHS)
    sheet.put(1, Cell("B", WORKBOOK_NAME, DEMO_TITLE),
              *(Cell(letter(index), "Home" if index == 4 else "",
                     DEMO_HOME_LINK if index == 4 else DEMO_BLACK_BAND,
                     link="Home!A1" if index == 4 else "")
                for index in range(3, edge + 1)), height=TITLE_HEIGHT)
    sheet.put(2, Cell("B", demo_dates.TITLE, DEMO_SHEET_TITLE),
              *(Cell(letter(index), "", DEMO_NAVY_BAND) for index in range(3, edge + 1)),
              height=TITLE_HEIGHT)
    inputs = write_inputs(sheet, layout, 4)
    write_playground(sheet, write_sections(sheet, inputs) + 2)
    side = write_cases(sheet, demo_dates.CASES, inputs + 2)
    side = write_spill(sheet, side + 2)
    write_cases(sheet, demo_dates.LIMITS, side + 2)
    # The checks count every status above, so they are written last, at the top.
    write_checks(sheet, layout, 4)
    write_choices(sheet)
    return sheet


def demo_rows(layout: build_workbook.Layout) -> list[Row]:
    """The rows of the Dates Demo sheet."""
    sheet = demo_sheet(layout)
    rows = []
    for number in range(1, max(sheet.cells) + 1):
        cells = tuple(sorted(sheet.cells.get(number, []), key=lambda cell: column(cell.column)))
        height = sheet.heights.get(number)
        rows.append(Row(number, cells, height or None))
    return [row for row in rows if row.cells or row.height]


def demo_borders(layout: build_workbook.Layout) -> dict[tuple[int, int], Border]:
    """The lines of each framed cell, by (row, column), from the boxes it lies in."""
    found = {}
    for box in demo_sheet(layout).boxes:
        for row in range(box.top, box.bottom + 1):
            for index in range(box.left, box.right + 1):
                across = box.inner if box.across else None
                found[(row, index)] = Border(
                    BLACK if index == box.left else across,
                    BLACK if index == box.right else across,
                    BLACK if row == box.top else box.inner,
                    BLACK if row == box.bottom else box.inner)
    return found


def demo_statuses(layout: build_workbook.Layout) -> list[str]:
    """The cells that hold a status on the demo sheet."""
    return [f"{cell.column}{row.number}" for row in demo_rows(layout) for cell in row.cells
            if cell.style == DEMO_STATUS and cell.formula]


def demo_inputs(layout: build_workbook.Layout) -> list[str]:
    """The ranges of the demo's editable cells: the global inputs, then the playground's."""
    found: list[str] = []
    for row in demo_rows(layout):
        for cell in row.cells:
            if cell.style not in DEMO_INPUT_FORMATS:
                continue
            if found and found[-1].startswith(cell.column) and \
                    int(found[-1].split(":")[-1][1:]) == row.number - 1:
                found[-1] = f"{found[-1].split(':')[0]}:{cell.column}{row.number}"
            else:
                found.append(f"{cell.column}{row.number}")
    return found


def demo_protection(layout: build_workbook.Layout) -> dict[str, list[str]]:
    """The demo's input and output ranges, as the protection matrix records them: the
    inputs, which are all in column D, and every other cell of the rows written."""
    rows = demo_rows(layout)
    last = rows[-1].number
    edge = letter(max(column(cell.column) for row in rows for cell in row.cells))
    inputs = demo_inputs(layout)
    output, top = [], 1
    for item in inputs:
        first, _, end = item.partition(":")
        start, stop = int(first[1:]), int((end or first)[1:])
        if start > top:
            output.append(f"A{top}:{edge}{start - 1}")
        output += [f"A{start}:C{stop}", f"E{start}:{edge}{stop}"]
        top = stop + 1
    output.append(f"A{top}:{edge}{last}")
    return {"input": inputs, "output": output}


# ---------------------------------------------------------------------------
# The Cover sheet.

COVER_SHEET = "shCover"
COVER_NOTICE = "Cover_Notice"
VERSION_FILE = "VERSION"
# The Cover's grid: A and B margins, then COVER_COLUMNS narrow columns from C,
# about 12 pixels each, and rows of COVER_ROW points, about 12 pixels, down to
# COVER_LAST_ROW; the columns after the grid are hidden.
COVER_MARGIN, COVER_GRID_WIDTH, COVER_COLUMNS = 3.75, 1.71, 118
COVER_ROW, COVER_LAST_ROW = 9.0, 58
COVER_FIRST = 3                           # column C: the text block, the notice, the links
COVER_VALUE = COVER_FIRST + 13            # column P: the status values
COVER_MOSAIC = (COVER_FIRST + 30, COVER_FIRST + COVER_COLUMNS - 2, 6, COVER_LAST_ROW - 4)
NOTICE_ROW, LABEL_ROW, STATUS_ROW, LINK_ROW = 2, 17, 23, 30
# The mosaic: tiles of a fixed seed, in LEVELS shades from white to navy, between
# the stops of RAMP.
SEED, TILES_ACROSS, TILES_DOWN, LEVELS = 102, 17, 11, 40
RAMP = ((0.0, WHITE), (0.30, "DCE4EF"), (0.55, "9DB2CF"), (0.75, "5F82B0"), (0.90, BLUE),
        (1.0, NAVY))
# The notice takes Excel's Neutral colours, apart from the demo's orange inputs.
NOTICE_TEXT, NOTICE_FILL, LIGHT_GREY = "9C5700", "FFEB9C", "7F7F7F"
NOTICE = ("\u26a0  Macros are disabled. The sheets can be read and every link works; the "
          "KPR_Dates_* functions and the K-PRICING tab need macros enabled.")
TAGLINE = "Financial analytics and instrument pricing for Excel/VBA"
# What the version provides: the one place the Cover takes its scope line from.
SCOPE = ("Date primitives, business calendars, business days and roll conventions, as "
         "KPR_Dates_* worksheet functions")
NOT_BUILT, NEEDS_MACROS = "Not built", "Needs macros"
# The call that tells whether the functions run. The demo already calls it, and it is the
# one volatile function of the project (CALC-10), so the Cover adds no recalculation of its
# own: it recalculates whenever the demo's call does, at every opening.
MACRO_PROBE = "KPR_Dates_HostDateSystem()"
COVER_LINKS = (("Start here: Home", "shHome"), ("Dates Demo", DEMO_SHEET))


def version(root: Path) -> str:
    """The version of VERSION, the newest release, which the Cover's label shows."""
    try:
        text = (root / VERSION_FILE).read_text(encoding="utf-8").strip()
    except OSError as error:
        raise build_workbook.BuildError(f"{VERSION_FILE}: cannot be read ({error})") from error
    if not re.fullmatch(r"[0-9]+\.[0-9]+\.[0-9]+", text):
        raise build_workbook.BuildError(f"{VERSION_FILE}: {text!r} is not a version x.y.z")
    return text


def hex_rgb(colour: str) -> tuple[int, int, int]:
    return int(colour[0:2], 16), int(colour[2:4], 16), int(colour[4:6], 16)


def ramp(level: float) -> str:
    """The colour of a level from 0 (white) to 1 (navy), between the stops of RAMP."""
    for (low, low_colour), (high, high_colour) in zip(RAMP, RAMP[1:]):
        if level <= high:
            share = (level - low) / (high - low)
            first, second = hex_rgb(low_colour), hex_rgb(high_colour)
            return "".join(f"{round(first[i] + (second[i] - first[i]) * share):02X}"
                           for i in range(3))
    return RAMP[-1][1]


def smooth(edge0: float, edge1: float, x: float) -> float:
    t = min(1.0, max(0.0, (x - edge0) / (edge1 - edge0)))
    return t * t * (3 - 2 * t)


def tiles() -> list[list[float]]:
    generator = random.Random(SEED)
    return [[generator.random() for _ in range(TILES_ACROSS)] for _ in range(TILES_DOWN)]


def shade(u: float, v: float, grid: Sequence[Sequence[float]]) -> float:
    """The mosaic's level at a point of the unit square, one of LEVELS shades: tiles
    that darken to the right, fading out over the left 42% and at the other edges."""
    if not (0 <= u < 1 and 0 <= v < 1):
        return 0.0
    tile = grid[int(v * TILES_DOWN)][int(u * TILES_ACROSS)]
    value = min(1.0, max(0.0, 0.12 + 0.80 * u ** 1.15 + (tile - 0.5) * 0.38))
    fade = (smooth(0.0, 0.42, u) * (1 - smooth(0.955, 1.0, u)) * smooth(0.0, 0.07, v)
            * (1 - smooth(0.93, 1.0, v)))
    return float(round(value * fade * LEVELS) / LEVELS)


def cover_heights() -> dict[int, float]:
    """The height of every row of the Cover, in points."""
    heights = {row: COVER_ROW for row in range(1, COVER_LAST_ROW + 1)}
    heights.update({NOTICE_ROW: 21.0, LABEL_ROW: 15.0, LABEL_ROW + 1: 44.0,
                    LABEL_ROW + 2: 21.0, LABEL_ROW + 3: 16.0})
    heights.update({STATUS_ROW + index: 16.0 for index in range(len(COVER_STATUS))})
    heights.update({LINK_ROW + index: 17.0 for index in range(len(COVER_LINKS))})
    return heights


@functools.lru_cache(maxsize=1)
def mosaic() -> dict[tuple[int, int], str]:
    """The colour of each cell of the mosaic, by (row, column), placed by the cell's
    centre in pixels, so that the taller text rows keep the tiles' proportions."""
    heights, grid = cover_heights(), tiles()
    left, right, top, bottom = COVER_MOSAIC
    tops, y = {}, 0.0
    for row in range(1, COVER_LAST_ROW + 1):
        tops[row] = y
        y += heights[row] * 4 / 3
    found = {}
    for row in range(1, COVER_LAST_ROW + 1):
        v = (tops[row] + heights[row] * 2 / 3 - tops[top]) / (tops[bottom] - tops[top])
        for index in range(left, right + 1):
            level = shade((index - left + 0.5) / (right - left + 1), v, grid)
            if level > 0:
                found[(row, index)] = ramp(level)
    return found


def shades() -> list[str]:
    """The mosaic's colours, in the order the Cover first uses them."""
    return list(dict.fromkeys(colour for _, colour in sorted(mosaic().items())))


COVER_STATUS = ("Version", "Configuration", "Commit", "Commit time", "Date demo checks")


def checks_cell(line: int, tab: str) -> str:
    """The count on ``line`` of the demo's checks (1 OK, 2 differs, 3 fail, 4 checks):
    write_checks writes the counts in the column after the anchor DEMO_CHECKS, on the
    rows below it. INDEX over the demo sheet ``tab``, at the anchor's ROW and COLUMN,
    reads it without a fixed address and, unlike OFFSET, is not volatile: a volatile
    formula would make Excel ask to save every workbook it closes."""
    return (f"INDEX({quoted(tab)}!$1:$1048576,ROW({DEMO_CHECKS})+{line},"
            f"COLUMN({DEMO_CHECKS})+1)")


def cover_status(layout: build_workbook.Layout) -> dict[str, str]:
    """The formula of each line of the status block but the version, which reads the
    defined names and works with macros disabled."""
    def stamp(role: str) -> str:
        name = layout.stamp[role]
        return f'=IF({name}="","{NOT_BUILT}",{name})'

    tab = next(sheet.tab for sheet in layout.sheets if sheet.code_name == DEMO_SHEET)
    fail, checks = checks_cell(3, tab), checks_cell(4, tab)
    # Whether the functions run is read from MACRO_PROBE, not from the counts: a file
    # Excel saved keeps the counts of its last calculation, and with macros disabled only
    # the volatile KPR_Dates_HostDateSystem recalculates, into #NAME? (ERROR.TYPE 5).
    demo = (f'=IF(IFERROR(ERROR.TYPE({MACRO_PROBE})=5,FALSE),"{NEEDS_MACROS}",'
            f'IF({fail}=0,"All "&{checks}&" pass","FAIL: "&{fail}&" of "&{checks}))')
    return {"Configuration": stamp("configuration"), "Commit": stamp("commit"),
            "Commit time": stamp("time"), "Date demo checks": demo}


def cover_rows(layout: build_workbook.Layout, release: str) -> list[Row]:
    """The rows of the Cover: the notice, the text block, the status block, the links
    and the mosaic in the cells that hold nothing else."""
    notice = next((item for item in layout.names if item.name == COVER_NOTICE), None)
    if notice is None or notice.sheet != COVER_SHEET or \
            notice.cell != f"{letter(COVER_FIRST)}{NOTICE_ROW}":
        raise build_workbook.BuildError(
            f"{build_workbook.CONFIG}: the name {COVER_NOTICE} must be on "
            f"{letter(COVER_FIRST)}{NOTICE_ROW} of {COVER_SHEET}, the Cover's macro notice")
    tabs = {sheet.code_name: sheet.tab for sheet in template_sheets(layout)}
    cells: dict[int, dict[int, Cell]] = {row: {} for row in range(1, COVER_LAST_ROW + 1)}

    def put(row: int, index: int, text: str, style: int, link: str = "",
            formula: str = "") -> None:
        cells[row][index] = Cell(letter(index), text, style, link, formula=formula)

    put(NOTICE_ROW, COVER_FIRST, NOTICE, COVER_NOTICE_TEXT)
    for index in range(COVER_FIRST + 1, COVER_FIRST + COVER_COLUMNS):
        put(NOTICE_ROW, index, "", COVER_NOTICE_BAND)
    for row, text, style in ((LABEL_ROW, f"{WORKBOOK_NAME}   \u00b7   VERSION {release}",
                              COVER_LABEL),
                             (LABEL_ROW + 1, WORKBOOK_NAME, COVER_TITLE),
                             (LABEL_ROW + 2, TAGLINE, COVER_SUBTITLE),
                             (LABEL_ROW + 3, SCOPE, COVER_SCOPE)):
        put(row, COVER_FIRST, text, style)
    formulas = cover_status(layout)
    for row, label in enumerate(COVER_STATUS, STATUS_ROW):
        put(row, COVER_FIRST, label, COVER_STATUS_LABEL)
        if label in formulas:
            put(row, COVER_VALUE, "", COVER_STATUS_VALUE, formula=formulas[label])
        else:
            put(row, COVER_VALUE, release, COVER_STATUS_VALUE)
    for row, (label, code) in enumerate(COVER_LINKS, LINK_ROW):
        put(row, COVER_FIRST, f"{label}   \u203a", COVER_LINK, link=f"{quoted(tabs[code])}!A1")
    styles = {colour: COVER_SHADES + index for index, colour in enumerate(shades())}
    for (row, index), colour in mosaic().items():
        if index not in cells[row]:
            put(row, index, "", styles[colour])
    heights = cover_heights()
    return [Row(row, tuple(cells[row][index] for index in sorted(cells[row])), heights[row])
            for row in range(1, COVER_LAST_ROW + 1)]


def cover_xml(rows: Sequence[Row]) -> bytes:
    """The Cover's part: one landscape screen and one printed page, with no gridlines,
    no headings and nothing frozen, selected, so that the workbook opens on it."""
    body, links = [], []
    for row in rows:
        cells = ""
        for cell in row.cells:
            reference = f"{cell.column}{row.number}"
            cells += cell_xml(reference, cell, row.number)
            if cell.link:
                links.append(f'<hyperlink ref="{reference}" location={quoteattr(cell.link)} '
                             f"display={quoteattr(cell.text)}/>")
        body.append(f'<row r="{row.number}" ht="{row.height:g}" customHeight="1">{cells}</row>')
    last = COVER_FIRST + COVER_COLUMNS - 1
    options = "".join(f' {name}="1"' for name, value in PROTECTION.items() if value)
    protection = f"<sheetProtection{options}/>" if PROTECTION.get("sheet") else ""
    return xml(
        f'<worksheet xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}">'
        '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'
        f'<dimension ref="A1:{letter(last)}{COVER_LAST_ROW}"/>'
        '<sheetViews><sheetView showGridLines="0" showRowColHeaders="0" tabSelected="1" '
        'zoomScaleNormal="100" workbookViewId="0">'
        '<selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>'
        f'<sheetFormatPr defaultRowHeight="{COVER_ROW:g}" customHeight="1"/>'
        f'<cols><col min="1" max="2" width="{COVER_MARGIN:g}" customWidth="1"/>'
        f'<col min="{COVER_FIRST}" max="{last}" width="{COVER_GRID_WIDTH:g}" customWidth="1"/>'
        f'<col min="{last + 1}" max="16384" width="0" hidden="1" customWidth="1"/></cols>'
        f'<sheetData>{"".join(body)}</sheetData>{protection}'
        f"<hyperlinks>{''.join(links)}</hyperlinks>"
        '<printOptions horizontalCentered="1" verticalCentered="1"/>'
        '<pageMargins left="0.25" right="0.25" top="0.25" bottom="0.25" header="0" footer="0"/>'
        '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="1"/>'
        "</worksheet>")


def quoted(tab: str) -> str:
    return "'" + tab.replace("'", "''") + "'"


def template_sheets(layout: build_workbook.Layout) -> list[build_workbook.Sheet]:
    """The sheets the template holds: every sheet but the Test sheets, in order."""
    return [sheet for sheet in layout.sheets if sheet.role != build_workbook.TEST_ROLE]


def layout_problems(layout: build_workbook.Layout) -> list[str]:
    """How the layout differs from what this script can lay out."""
    codes = [sheet.code_name for sheet in template_sheets(layout)]
    problems = []
    if codes[:2] != [COVER_SHEET, "shHome"]:
        problems.append(f"{build_workbook.CONFIG}: the first sheets must be {COVER_SHEET}, the "
                        "Cover, and shHome, the Home sheet")
    problems += [f"{build_workbook.CONFIG}: sheet {code} has no text in SHEET_TEXT of "
                 "tools/gen_workbook_template.py" for code in codes if code not in SHEET_TEXT]
    problems += [f"tools/gen_workbook_template.py: SHEET_TEXT describes {code}, which is not a "
                 f"sheet of {build_workbook.CONFIG}" for code in SHEET_TEXT if code not in codes]
    problems += [f"{build_workbook.CONFIG}: this script lays out the Cover, Home and Dates "
                 f"Demo sheets, not {code}" for code in codes[2:] if code != DEMO_SHEET]
    return problems


def xml(body: str) -> bytes:
    return (HEADER + body).encode("utf-8")


METADATA_CONTENT = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"
METADATA_TYPE = f"{RELATIONSHIPS}/sheetMetadata"


def content_types(sheets: int) -> bytes:
    overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{index}.xml" '
        f'ContentType="{build_workbook.WORKSHEET_CONTENT}"/>' for index in range(1, sheets + 1))
    overrides += f'<Override PartName="/xl/metadata.xml" ContentType="{METADATA_CONTENT}"/>'
    return xml(
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f'<Override PartName="/xl/workbook.xml" ContentType="{build_workbook.SHEET_MAIN}"/>'
        f"{overrides}"
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        "</Types>")


def package_relationships() -> bytes:
    return xml(f'<Relationships xmlns="{PACKAGE}">'
               f'<Relationship Id="rId1" Type="{build_workbook.DOCUMENT_TYPE}" '
               'Target="xl/workbook.xml"/></Relationships>')


def workbook(layout: build_workbook.Layout) -> bytes:
    sheets = template_sheets(layout)
    tabs = "".join(f"<sheet name={quoteattr(sheet.tab)} sheetId=\"{index}\" r:id=\"rId{index}\"/>"
                   for index, sheet in enumerate(sheets, 1))
    kept = {sheet.code_name for sheet in sheets}
    names = "".join(
        f"<definedName name={quoteattr(item.name)}>"
        f"{escape(build_workbook.absolute_reference(layout, item))}</definedName>"
        for item in sorted(layout.names, key=lambda item: item.name.casefold())
        if item.sheet in kept)
    return xml(f'<workbook xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}">'
               '<bookViews><workbookView activeTab="0"/></bookViews>'
               f"<sheets>{tabs}</sheets><definedNames>{names}</definedNames>"
               '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')


def workbook_relationships(sheets: int) -> bytes:
    body = "".join(f'<Relationship Id="rId{index}" Type="{build_workbook.WORKSHEET_TYPE}" '
                   f'Target="worksheets/sheet{index}.xml"/>' for index in range(1, sheets + 1))
    return xml(f'<Relationships xmlns="{PACKAGE}">{body}'
               f'<Relationship Id="rId{sheets + 1}" Type="{build_workbook.STYLES_TYPE}" '
               'Target="styles.xml"/>'
               f'<Relationship Id="rId{sheets + 2}" Type="{METADATA_TYPE}" '
               'Target="metadata.xml"/></Relationships>')


def metadata() -> bytes:
    """The cell metadata that marks a formula as a dynamic-array formula, as Excel writes it."""
    return xml(f'<metadata xmlns="{MAIN}" '
               'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
               '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" '
               'copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" '
               'clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>'
               '</metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst>'
               '<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">'
               '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>'
               '</futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk>'
               "</cellMetadata></metadata>")


@dataclass(frozen=True)
class Font:
    size: int
    rgb: str
    bold: bool = False
    italic: bool = False
    underline: bool = False
    name: str = FONT
    family: int = 2

    def xml(self) -> str:
        attributes = ("<b/>" if self.bold else "") + ("<i/>" if self.italic else "") + \
            ("<u/>" if self.underline else "")
        return (f'<font>{attributes}<sz val="{self.size}"/><color rgb="FF{self.rgb}"/>'
                f'<name val="{self.name}"/><family val="{self.family}"/></font>')


@dataclass(frozen=True)
class Alignment:
    horizontal: str = ""
    vertical: str = ""
    wrap: bool = False

    def xml(self) -> str:
        if not (self.horizontal or self.vertical or self.wrap):
            return ""
        return ("<alignment" + (f' horizontal="{self.horizontal}"' if self.horizontal else "")
                + (f' vertical="{self.vertical}"' if self.vertical else "")
                + (' wrapText="1"' if self.wrap else "") + "/>")


@dataclass(frozen=True)
class CellFormat:
    """A cell format: indexes into FONTS, FILLS and the borders, its alignment, its
    number format and whether the cell is unlocked."""

    font: int
    fill: int
    border: int
    alignment: Alignment
    number: int
    unlocked: bool


FONTS = (Font(11, BLACK),                     # 0 body
         Font(10, GREY, italic=True),         # 1 subtitle
         Font(12, NAVY, bold=True),           # 2 section
         Font(14, GOLD),                      # 3 wordmark
         Font(18, WHITE, bold=True),          # 4 sheet title
         Font(10, BLACK, bold=True),          # 5 label
         Font(9, BLACK),                      # 6 text
         Font(10, LINK_BLUE, underline=True),  # 7 link
         Font(14, GOLD, bold=True),           # 8 demo title
         Font(12, WHITE, bold=True),          # 9 demo band
         Font(11, BLACK, bold=True),          # 10 demo header
         Font(10, BLACK, bold=True),          # 11 demo label
         Font(10, BLACK),                     # 12 demo body
         Font(10, INPUT_TEXT),                # 13 demo input
         Font(10, BLACK, italic=True),        # 14 demo italic
         Font(9, BLACK),                      # 15 demo spill
         Font(10, OUTPUT_TEXT, bold=True),    # 16 demo output
         Font(10, WHITE, underline=True),     # 17 demo link on the black band
         Font(10, NOTICE_TEXT, bold=True),    # 18 cover notice
         Font(9, BLUE, bold=True),            # 19 cover label
         Font(32, NAVY, bold=True),           # 20 cover title
         Font(13, NAVY),                      # 21 cover subtitle
         Font(10, GREY),                      # 22 cover scope
         Font(9, LIGHT_GREY),                 # 23 cover status label
         Font(10, NAVY, bold=True),           # 24 cover status value
         Font(10, BLUE, bold=True))           # 25 cover link
# The fills: none, Excel's required gray125, then one solid colour each.
FILLS: tuple[str | None, ...] = (None, None, BLUE, BLACK, DEMO_NAVY, HEADER_GREY, INPUT_FILL,
                                 GROUP_FILL, OUTPUT_FILL, NOTICE_FILL)
# The mosaic's shades follow these fills, one each (shades()).
# The borders: the empty one, then the table borders of Home. The demo's borders
# follow them in the file, one per combination of lines its boxes give a cell.
TABLE_BORDERS = 2 * len(POSITIONS)
# The number formats the cell formats use, by id.
NUMBER_FORMATS = {0: "General", DATE_FORMAT_ID: "m/d/yyyy", TEXT_FORMAT_ID: "@"}


def cell_formats() -> list[CellFormat]:
    """Every cell format, in the order of the constants NORMAL to COVER_LINK, then one
    per shade of the Cover's mosaic."""
    center = Alignment(vertical="center")
    banded = Alignment("left", "center")
    wrapped = Alignment(vertical="center", wrap=True)
    left_wrapped = Alignment("left", "center", True)
    middle = Alignment("center", "center")
    middle_wrapped = Alignment("center", "center", True)
    across = Alignment("centerContinuous", "center", True)
    none = Alignment()
    formats = [CellFormat(0, 0, 0, none, 0, False), CellFormat(0, 2, 0, center, 0, False),
               CellFormat(1, 0, 0, center, 0, False), CellFormat(0, 0, 0, center, 0, False),
               CellFormat(2, 0, 0, center, 0, False), CellFormat(3, 3, 0, banded, 0, False),
               CellFormat(4, 2, 0, banded, 0, False)]
    for kind in TABLE_KINDS:
        font_id, column = {"label": (5, 0), "text": (6, 1), "link": (7, 0)}[kind]
        formats += [CellFormat(font_id, 0, 1 + 2 * index + column, wrapped, 0, False)
                    for index in range(len(POSITIONS))]
    date, text = DATE_FORMAT_ID, TEXT_FORMAT_ID
    demo = {"title": CellFormat(8, 3, 0, center, 0, False),
            "black_band": CellFormat(0, 3, 0, center, 0, False),
            "home_link": CellFormat(17, 3, 0, banded, 0, False),
            "sheet_title": CellFormat(9, 4, 0, center, 0, False),
            "navy_band": CellFormat(0, 4, 0, center, 0, False),
            "band": CellFormat(9, 4, 0, across, 0, False),
            "band_left": CellFormat(9, 4, 0, center, 0, False),
            "header": CellFormat(10, 5, 0, middle_wrapped, 0, False),
            "header_left": CellFormat(10, 5, 0, left_wrapped, 0, False),
            "header_across": CellFormat(10, 5, 0, across, 0, False),
            "label": CellFormat(11, 5, 0, left_wrapped, 0, False),
            "input": CellFormat(13, 6, 0, middle_wrapped, 0, True),
            "input_date": CellFormat(13, 6, 0, middle_wrapped, date, True),
            "input_text": CellFormat(13, 6, 0, middle_wrapped, text, True),
            "function": CellFormat(11, 0, 0, left_wrapped, 0, False),
            "value": CellFormat(12, 0, 0, middle_wrapped, 0, False),
            "value_date": CellFormat(12, 0, 0, middle_wrapped, date, False),
            "status": CellFormat(12, 0, 0, middle, 0, False),
            "note": CellFormat(12, 0, 0, left_wrapped, 0, False),
            "italic": CellFormat(14, 0, 0, center, 0, False),
            "case_input": CellFormat(12, 0, 0, middle, 0, False),
            "case_date": CellFormat(12, 0, 0, middle, date, False),
            "case_text": CellFormat(12, 0, 0, middle, text, False),
            "case_result": CellFormat(12, 0, 0, banded, 0, False),
            "count": CellFormat(11, 0, 0, middle, 0, False),
            "meaning": CellFormat(12, 0, 0, banded, 0, False),
            "spill": CellFormat(15, 0, 0, middle, 0, False),
            "spill_date": CellFormat(15, 0, 0, middle, date, False),
            "group": CellFormat(11, 7, 0, left_wrapped, 0, False),
            "play_label": CellFormat(12, 0, 0, left_wrapped, 0, False),
            "output": CellFormat(16, 8, 0, middle_wrapped, 0, False),
            "output_date": CellFormat(16, 8, 0, middle_wrapped, date, False),
            "formula_text": CellFormat(12, 0, 0, center, 0, False)}
    cover = {"notice_text": CellFormat(18, 9, 0, banded, 0, False),
             "notice_band": CellFormat(0, 9, 0, center, 0, False),
             "label": CellFormat(19, 0, 0, banded, 0, False),
             "title": CellFormat(20, 0, 0, banded, 0, False),
             "subtitle": CellFormat(21, 0, 0, banded, 0, False),
             "scope": CellFormat(22, 0, 0, banded, 0, False),
             "status_label": CellFormat(23, 0, 0, banded, 0, False),
             "status_value": CellFormat(24, 0, 0, banded, 0, False),
             "link": CellFormat(25, 0, 0, banded, 0, False)}
    mosaic_ = [CellFormat(0, len(FILLS) + index, 0, none, 0, False)
               for index in range(len(shades()))]
    return (formats + [demo[name] for name in DEMO_FORMATS]
            + [cover[name] for name in COVER_FORMATS] + mosaic_)


def styles(borders: Sequence[Border] = (), framed: Sequence[tuple[int, int]] = ()) -> bytes:
    """The style part: the fixed cell formats, then one per (format, index into
    ``borders``) of ``framed``, which gives that format the lines of that border."""
    def line(side: str, style: str) -> str:
        return f'<{side} style="{style}"><color auto="1"/></{side}>'

    fills = ('<fill><patternFill patternType="none"/></fill>'
             '<fill><patternFill patternType="gray125"/></fill>'
             + "".join(f'<fill><patternFill patternType="solid"><fgColor rgb="FF{rgb}"/>'
                       '<bgColor indexed="64"/></patternFill></fill>'
                       for rgb in (*FILLS[2:], *shades())))
    # A table is a box of thin lines, with dashed lines between its rows and
    # between its two columns.
    parts_ = ['<border><left/><right/><top/><bottom/><diagonal/></border>']
    for position in POSITIONS:
        top = "thin" if position in ("first", "only") else "dashed"
        bottom = "thin" if position in ("last", "only") else "dashed"
        for left, right in (("thin", "dashed"), ("dashed", "thin")):
            parts_.append(f"<border>{line('left', left)}{line('right', right)}"
                          f"{line('top', top)}{line('bottom', bottom)}<diagonal/></border>")
    parts_ += [border.xml() for border in borders]
    fixed = cell_formats()
    formats = fixed + [dataclasses.replace(fixed[style], border=1 + TABLE_BORDERS + border)
                       for style, border in framed]
    cells = ""
    for item in formats:
        alignment = item.alignment.xml()
        flags = (' applyNumberFormat="1"' if item.number else "") + \
            (' applyFont="1"' if item.font else "") + (' applyFill="1"' if item.fill else "") + \
            (' applyBorder="1"' if item.border else "") + \
            (' applyAlignment="1"' if alignment else "") + \
            (' applyProtection="1"' if item.unlocked else "")
        inner = alignment + ('<protection locked="0"/>' if item.unlocked else "")
        tail = f">{inner}</xf>" if inner else "/>"
        cells += (f'<xf numFmtId="{item.number}" fontId="{item.font}" fillId="{item.fill}" '
                  f'borderId="{item.border}" xfId="0"{flags}{tail}')
    return xml(f'<styleSheet xmlns="{MAIN}">'
               f'<fonts count="{len(FONTS)}">{"".join(font.xml() for font in FONTS)}</fonts>'
               f'<fills count="{len(FILLS) + len(shades())}">{fills}</fills>'
               f'<borders count="{len(parts_)}">{"".join(parts_)}</borders>'
               '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" '
               f'borderId="0"/></cellStyleXfs><cellXfs count="{len(formats)}">{cells}</cellXfs>'
               '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/>'
               "</cellStyles></styleSheet>")


def framed_rows(layout: build_workbook.Layout) -> tuple[list[Row], list[Border],
                                                        list[tuple[int, int]]]:
    """The demo's rows with each framed cell's format replaced by the format that adds
    its lines; the borders those formats use, and the (format, border) of each."""
    lines_ = demo_borders(layout)
    rows = demo_rows(layout)
    written = {(row.number, column(cell.column)) for row in rows for cell in row.cells}
    missing = sorted(set(lines_) - written)
    if missing:
        top, index = missing[0]
        raise build_workbook.BuildError(f"tools/gen_workbook_template.py: a box frames "
                                        f"{letter(index)}{top}, which holds no cell")
    borders: list[Border] = []
    framed: list[tuple[int, int]] = []
    base = len(cell_formats())
    out = []
    for row in rows:
        cells = []
        for cell in row.cells:
            border = lines_.get((row.number, column(cell.column)))
            if border is not None:
                if border not in borders:
                    borders.append(border)
                key = (cell.style, borders.index(border))
                if key not in framed:
                    framed.append(key)
                cell = dataclasses.replace(cell, style=base + framed.index(key))
            cells.append(cell)
        out.append(Row(row.number, tuple(cells), row.height))
    return out, borders, framed


def file_formula(formula: str) -> str:
    """A formula as the file stores it: without its "=", with the prefixed names of
    Excel's newer functions, and a spill reference such as I30# as ANCHORARRAY."""
    text = formula[1:] if formula.startswith("=") else formula
    for shown, stored in FILE_NAMES:
        text = text.replace(shown, stored)
    return re.sub(r"\b([A-Z]{1,3}[0-9]+)#", r"_xlfn.ANCHORARRAY(\1)", text)


def serial(value: datetime.date) -> int:
    return (value - EPOCH).days


def cell_xml(reference: str, cell: Cell, row: int) -> str:
    """One cell: a formula, a typed value, inline text, or an empty styled cell."""
    head = f'<c r="{reference}" s="{cell.style}"'
    if cell.formula:
        # Every formula is a dynamic-array formula (cell metadata 1), so Excel calculates
        # it as it would one typed today, without implicit intersection.
        last = f"{cell.column}{row + cell.spill - 1}"
        return (f'{head} cm="1"><f t="array" ref="{reference}'
                f'{":" + last if cell.spill > 1 else ""}">'
                f"{escape(file_formula(cell.formula))}</f></c>")
    value = cell.value
    if isinstance(value, demo_dates.ErrorValue):
        return f'{head} t="e"><v>{escape(value.text)}</v></c>'
    if isinstance(value, bool):
        return f'{head} t="b"><v>{int(value)}</v></c>'
    if isinstance(value, datetime.date):
        return f"{head}><v>{serial(value)}</v></c>"
    if isinstance(value, (int, float)):
        return f"{head}><v>{value:g}</v></c>"
    text = value if isinstance(value, str) else cell.text
    if text:
        return (f'{head} t="inlineStr"><is><t xml:space="preserve">{escape(text)}</t></is>'
                "</c>")
    return f"{head}/>"


def sheet_xml(rows: Sequence[Row], layout: SheetLayout = HOME_LAYOUT,
              validations: Sequence[Validation] = ()) -> bytes:
    body, links = [], []
    for row in rows:
        cells = ""
        for cell in row.cells:
            reference = f"{cell.column}{row.number}"
            cells += cell_xml(reference, cell, row.number)
            if cell.link:
                links.append(f'<hyperlink ref="{reference}" location={quoteattr(cell.link)} '
                             f"display={quoteattr(cell.text)}/>")
        height = f' ht="{row.height:g}" customHeight="1"' if row.height else ""
        body.append(f'<row r="{row.number}"{height}>{cells}</row>')
    # Every column takes the centred format; A and B share one element, as Excel writes it.
    widths = layout.widths
    columns = (f'<col min="1" max="2" width="{widths[0]:g}" style="{CENTERED}" customWidth="1"/>'
               + "".join(f'<col min="{index}" max="{index}" width="{width:g}" '
                         f'style="{CENTERED}" customWidth="1"/>'
                         for index, width in enumerate(widths[2:], 3))
               + f'<col min="{len(widths) + 1}" max="16384" width="9" style="{CENTERED}" '
               'hidden="1"/>')
    options = "".join(f' {name}="1"' for name, value in PROTECTION.items() if value)
    protection = f"<sheetProtection{options}/>" if PROTECTION.get("sheet") else ""
    hyperlinks = f"<hyperlinks>{''.join(links)}</hyperlinks>" if links else ""
    checks = (f'<dataValidations count="{len(validations)}">'
              f"{''.join(item.xml() for item in validations)}</dataValidations>"
              if validations else "")
    selected = ' tabSelected="1"' if layout.selected else ""
    active = layout.active_cell
    return xml(
        f'<worksheet xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}">'
        '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'
        f'<sheetViews><sheetView showGridLines="0"{selected} workbookViewId="0">'
        f'<pane ySplit="{layout.frozen_rows}" topLeftCell="A{layout.frozen_rows + 1}" '
        'activePane="bottomLeft" '
        f'state="frozen"/><selection pane="bottomLeft" activeCell="{active}" sqref="{active}"/>'
        '</sheetView></sheetViews><sheetFormatPr defaultColWidth="0" defaultRowHeight="15"/>'
        f'<cols>{columns}</cols><sheetData>{"".join(body)}</sheetData>'
        f"{protection}{checks}{hyperlinks}"
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" '
        'footer="0.3"/><pageSetup orientation="landscape" fitToHeight="0"/></worksheet>')


def parts(layout: build_workbook.Layout, release: str) -> dict[str, bytes]:
    """Every part of the template, in the order the package stores them."""
    problems = layout_problems(layout)
    if problems:
        raise build_workbook.BuildError(problems[0])
    count = len(template_sheets(layout))
    demo, borders, framed = framed_rows(layout)
    found = {"[Content_Types].xml": content_types(count),
             "_rels/.rels": package_relationships(),
             "xl/workbook.xml": workbook(layout),
             "xl/_rels/workbook.xml.rels": workbook_relationships(count),
             "xl/styles.xml": styles(borders, framed),
             "xl/metadata.xml": metadata()}
    for index, sheet in enumerate(template_sheets(layout), 1):
        found[f"xl/worksheets/sheet{index}.xml"] = (
            cover_xml(cover_rows(layout, release)) if sheet.code_name == COVER_SHEET
            else sheet_xml(home_rows(layout)) if sheet.code_name == "shHome"
            else sheet_xml(demo, DEMO_LAYOUT, demo_sheet(layout).validations))
    return found


def last_row(layout: build_workbook.Layout) -> int:
    """The last row the Home sheet writes, which the protection matrix covers."""
    return home_rows(layout)[-1].number


def generate(root: Path) -> bytes:
    """The bytes of KPR_Template.xlsx: the same source always gives the same bytes."""
    return build_workbook.zip_package(parts(build_workbook.load_layout(root), version(root)))


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=(__doc__ or "").splitlines()[0])
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--check", action="store_true",
                      help="fail when the template differs from its source (the default)")
    mode.add_argument("--write", action="store_true", help="rewrite the template")
    parser.add_argument("--root", type=Path, default=ROOT, help=argparse.SUPPRESS)
    args = parser.parse_args(argv)
    root = args.root.resolve()
    try:
        expected = generate(root)
    except build_workbook.BuildError as error:
        print(f"workbook-template: FAIL ({error})")
        return 1
    path = root / TEMPLATE
    if args.write:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(expected)
        print(f"workbook-template: wrote {TEMPLATE} ({len(expected)} bytes)")
        return 0
    if not path.is_file():
        print(f"workbook-template: FAIL ({TEMPLATE} is missing; run "
              "python tools/gen_workbook_template.py --write)")
        return 1
    if path.read_bytes() != expected:
        print(f"workbook-template: FAIL ({TEMPLATE} differs from its source; run "
              "python tools/gen_workbook_template.py --write)")
        return 1
    print(f"workbook-template: PASS ({TEMPLATE} matches its source, {len(expected)} bytes)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
