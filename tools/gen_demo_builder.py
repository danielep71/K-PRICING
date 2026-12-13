#!/usr/bin/env python3
"""Generate src/workbook/KPR_UI_DemoDates.bas, the VBA that writes the date demo into a sheet.

The workbook template's Dates Demo sheet is invisible to someone who installs the add-in,
so the Ribbon and the toolbar build the same demo in a new workbook (#59). This
script writes the module that does it from the rows that
tools/gen_workbook_template.py lays out from tools/demo_dates.py, so the
template sheet and the built sheet have one source:

- the defined names of the demo sheet in tools/devbuild/workbook.json, as names
  of the new workbook on the same cells;
- the column widths, the hidden columns, the row heights and the frozen title
  band of the template sheet;
- each cell format the sheet uses, from the workbook template's own format table, on the
  cells that carry it;
- every cell's text, value or formula. A formula is written through Formula2,
  with each KPR_Dates_ name preceded by the qualifier the caller passes: empty
  when K-PRICING runs as an add-in, the workbook's quoted name otherwise.

The workbook template's link back to its Home sheet is the one cell left out: the new
workbook has no Home sheet, so the cell keeps the black band without the link.

    python tools/gen_demo_builder.py --write   # regenerate the module
    python tools/gen_demo_builder.py --check   # fail if the module is stale
"""

from __future__ import annotations

import argparse
import datetime
import re
import sys
from collections.abc import Iterable, Sequence
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent / "devbuild"))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import build_workbook  # noqa: E402
import demo_dates  # noqa: E402
import gen_date_case_suite as base  # noqa: E402
import gen_workbook_template as template  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
MODULE = Path("src/workbook/KPR_UI_DemoDates.bas")
UPDATED = "2026-11-30"
FUNCTION_PREFIX = "KPR_Dates_"
# Cells per procedure that writes content: a VBA procedure is limited in size.
PART = 40
# A string literal is split into pieces of at most this many characters, quotes included.
PIECE = 80
RULE = base.RULE
HORIZONTAL = {"": "xlGeneral", "left": "xlLeft", "center": "xlCenter",
              "centerContinuous": "xlCenterAcrossSelection"}
VERTICAL = {"": "xlBottom", "center": "xlCenter"}
CALL = re.compile(rf"{FUNCTION_PREFIX}[A-Za-z]+\(")


def demo_cells(layout: build_workbook.Layout) -> list[tuple[int, template.Cell]]:
    """(row, cell) of the demo sheet, in row order; a linked cell loses its link and text."""
    found = []
    for row in template.demo_rows(layout):
        for cell in row.cells:
            if cell.link:
                cell = template.Cell(cell.column, "", template.DEMO_BLACK_BAND)
            found.append((row.number, cell))
    return found


def pieces(text: str) -> list[str]:
    """A text as VBA string literals of at most PIECE characters each. A doubled quote
    stays within one piece."""
    found, current = [], ""
    for char in text:
        if len(base.literal(current + char)) > PIECE:
            found.append(base.literal(current))
            current = ""
        current += char
    return [*found, base.literal(current)]


def statement(head: str, text: str) -> list[str]:
    """``head`` followed by ``text`` as a literal, continued over several lines when long."""
    parts = pieces(text)
    if len(parts) == 1 and len(head) + len(parts[0]) <= base.STATEMENT_WIDTH:
        return [head + parts[0]]
    lines = [head + "_"]
    for index, part in enumerate(parts):
        lines.append("            " + part + (" & _" if index < len(parts) - 1 else ""))
    if len(parts) > 24:
        raise ValueError(f"{head.strip()}: a text of {len(text)} characters needs more than "
                         "24 line continuations")
    return lines


def value_expression(value: demo_dates.Value) -> str:
    if isinstance(value, demo_dates.ErrorValue):
        return f"VBA.CVErr({base.ERRORS[value.text]})"
    if isinstance(value, bool):
        return "True" if value else "False"
    if isinstance(value, datetime.date):
        return f"VBA.CDbl(VBA.DateSerial({value.year}, {value.month}, {value.day}))"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        return repr(value).replace("e", "E")
    raise ValueError(f"no VBA expression for the value {value!r}")


def cell_lines(row: int, cell: template.Cell) -> list[str]:
    """The statements that write one cell's content; none for a cell that only has a format."""
    at = f'Sheet.Range("{cell.column}{row}")'
    if cell.formula:
        if cell.formula.count(FUNCTION_PREFIX) != len(CALL.findall(cell.formula)):
            raise ValueError(f"{cell.column}{row}: {FUNCTION_PREFIX} is not followed by a "
                             "function call in its formula")
        return statement(f"        PutFormula {at}, Qualifier, ", cell.formula)
    if isinstance(cell.value, str):
        return statement(f"        PutText {at}, ", cell.value)
    if cell.value is not None:
        return [f"        PutValue {at}, {value_expression(cell.value)}"]
    if cell.text:
        return statement(f"        PutText {at}, ", cell.text)
    return []


def runs(numbers: Iterable[int]) -> list[tuple[int, int]]:
    """Sorted numbers as (first, last) runs of consecutive numbers."""
    found: list[tuple[int, int]] = []
    for number in sorted(numbers):
        if found and found[-1][1] == number - 1:
            found[-1] = (found[-1][0], number)
        else:
            found.append((number, number))
    return found


def ranges(addresses: Iterable[tuple[int, int]]) -> list[str]:
    """(row, column) cells as range addresses: runs of columns in a row, then runs of
    identical runs over consecutive rows."""
    by_row: dict[int, list[int]] = {}
    for row, column in addresses:
        by_row.setdefault(row, []).append(column)
    spans: dict[tuple[int, int], list[int]] = {}
    for row, columns in sorted(by_row.items()):
        for span in runs(columns):
            spans.setdefault(span, []).append(row)
    found = []
    for (first, last), rows in sorted(spans.items(), key=lambda item: (item[1][0], item[0])):
        left, right = template.letter(first), template.letter(last)
        for top, bottom in runs(rows):
            found.append(f"{left}{top}" if (first, top) == (last, bottom)
                         else f"{left}{top}:{right}{bottom}")
    return found


def joined(addresses: Sequence[str], width: int = 200) -> list[str]:
    """Addresses joined by commas into groups short enough for Range."""
    groups, current = [], ""
    for address in addresses:
        if current and len(current) + 1 + len(address) > width:
            groups.append(current)
            current = address
        else:
            current = f"{current},{address}" if current else address
    return [*groups, current] if current else groups


def rgb(hex_rgb: str) -> str:
    return f"VBA.RGB({int(hex_rgb[0:2], 16)}, {int(hex_rgb[2:4], 16)}, {int(hex_rgb[4:6], 16)})"


def format_lines(cells: Sequence[tuple[int, template.Cell]]) -> list[str]:
    """One ApplyFont and one ApplyFormat call per cell format, on the cells that carry it."""
    formats = template.cell_formats()
    styles: dict[int, list[tuple[int, int]]] = {}
    for row, cell in cells:
        styles.setdefault(cell.style, []).append((row, template.column(cell.column)))
    lines = []
    for style, addresses in sorted(styles.items()):
        item = formats[style]
        if item.border:
            raise ValueError(f"format {style}: a demo format takes its lines from its boxes")
        font = template.FONTS[item.font]
        fill = template.FILLS[item.fill]
        alignment = item.alignment
        for group in joined(ranges(addresses)):
            lines += [f"    'Format {style}: {group}"[:base.COMMENT_WIDTH],
                      f'        Set Target = Sheet.Range("{group}")',
                      f'        ApplyFont Target, "{font.name}", {font.size}, {font.bold}, '
                      f"{font.italic}, {font.underline}, {rgb(font.rgb)}",
                      f"        ApplyFormat Target, {rgb(fill) if fill else '-1'}, "
                      f"{HORIZONTAL[alignment.horizontal]}, "
                      f"{VERTICAL[alignment.vertical]}, {alignment.wrap}, "
                      f'"{template.NUMBER_FORMATS[item.number]}", {not item.unlocked}']
    return lines + ["    'Release the formatted range", "        Set Target = Nothing"]


def box_lines(layout: build_workbook.Layout) -> list[str]:
    """One ApplyBox call per box of the demo, in the order the workbook template draws them."""
    lines = []
    for box in template.demo_sheet(layout).boxes:
        inner = rgb(box.inner) if box.inner else "-1"
        lines += [f"    'Frame {box.address}",
                  f'        ApplyBox Sheet.Range("{box.address}"), {inner}, {box.across}']
    return lines


def validation_lines(layout: build_workbook.Layout) -> list[str]:
    """One ApplyList or ApplyPrompt call per data validation of the demo, in its order."""
    lines = []
    for item in template.demo_sheet(layout).validations:
        target = f'Sheet.Range("{",".join(item.cells)}")'
        if item.source:
            lines += [f"    'Offer the choices {item.source}",
                      f'        ApplyList {target}, "={item.source}"']
        else:
            lines += [f"    'Explain the case of {item.cells[0]}",
                      *statement(f"        ApplyPrompt {target}, {base.literal(item.title)}, ",
                                 item.message)]
    return lines


def header(title: str, purpose: list[str], why: list[str], inputs: list[str],
           behavior: list[str], errors: list[str], dependencies: str) -> list[str]:
    return base.header(title, [("PURPOSE", purpose), ("WHY THIS EXISTS", why),
                               ("INPUTS", inputs), ("RETURNS", ["Nothing"]),
                               ("BEHAVIOR", behavior), ("ERROR POLICY", errors),
                               ("DEPENDENCIES", [dependencies]), ("NOTES", ["None"]),
                               ("UPDATED", [UPDATED])])


SHEET_INPUT = ["Sheet", "  The sheet that receives the demo."]
QUALIFIER_INPUT = ["Qualifier", "  What precedes each KPR_Dates_ name in a formula: an empty "
                   "text, or a workbook's", "  quoted name and an exclamation mark."]
RAISES = ["Raises what Excel raises; the caller closes the workbook and reports it."]


def procedure(signature: list[str], head: list[str], body: list[str]) -> list[str]:
    return [*signature, "", *head, "", *body, "", f"End {signature[0].split()[1]}", ""]


def module(root: Path) -> str:
    """The text of the generated module, with CRLF line endings."""
    layout = build_workbook.load_layout(root)
    cells = demo_cells(layout)
    rows = template.demo_rows(layout)
    tab = next(sheet.tab for sheet in layout.sheets if sheet.code_name == template.DEMO_SHEET)
    names = [item for item in layout.names if item.sheet == template.DEMO_SHEET]
    statuses = len(template.demo_statuses(layout))
    inputs = [item.name for item in demo_dates.INPUTS]
    written = [(row, cell) for row, cell in cells if cell_lines(row, cell)]
    parts = [written[index:index + PART] for index in range(0, len(written), PART)]

    lines = [f'Attribute VB_Name = "{MODULE.stem}"', "", "Option Explicit",
             "Option Private Module", "", "'", RULE, f"' MODULE: {MODULE.stem}", RULE]
    body = [
        ("PURPOSE", ["Writes the date demo, the content of the workbook template's Dates Demo sheet, "
                     "into a sheet of a",
                     "new workbook: its names, layout, formats, inputs, formulas and checks"]),
        ("WHY THIS EXISTS", ["The sheets of an add-in are hidden, so whoever installs K-PRICING "
                             "as an add-in sees",
                             "the demo only in a workbook of their own"]),
        ("INPUTS", ["None at module level"]),
        ("RETURNS", ["Nothing at module level"]),
        ("BEHAVIOR", ["WriteDemo writes the whole demo. Every formula calls the functions "
                      "through the qualifier",
                      "its caller passes. The input cells are unlocked; the sheet is not "
                      "protected"]),
        ("ERROR POLICY", ["Raises what Excel raises: KPR_UI_Actions.TryBuildDemo closes the "
                          "half-built workbook and",
                          "reports it"]),
        ("DEPENDENCIES", ["The Excel object model"]),
        ("NOTES", ["- GENERATED by tools/gen_demo_builder.py from tools/demo_dates.py, "
                   "through the rows that",
                   "  tools/gen_workbook_template.py lays out: never edit it by hand; "
                   "regenerate it with --write",
                   "- The workbook template's link to its Home sheet is left out: the new workbook "
                   "has no Home sheet",
                   "- Formula2 and the spill of SEQUENCE need an Excel with dynamic arrays",
                   "- Option Private Module keeps every member out of the macro list and "
                   "the function list"]),
        ("UPDATED", [UPDATED]),
    ]
    for index, (name, text) in enumerate(body):
        lines.append(f"' {name}")
        lines += [f"'   {line}" for line in text]
        if index < len(body) - 1:
            lines.append("'")
    lines += [RULE, "", *base.section("PRIVATE CONSTANTS"),
              "    'What a formula names to call a function of K-PRICING",
              f'    Private Const FUNCTION_PREFIX       As String = "{FUNCTION_PREFIX}"'
              "    'Followed by a name", "",
              *base.section("PUBLIC CONSTANTS"),
              "    'The demo sheet, the first header cell of its checks and the statuses "
              "they count",
              f'    Public Const DEMO_TAB               As String = "{tab}"'
              "            'Tab of the sheet",
              f'    Public Const DEMO_CHECKS            As String = "{template.DEMO_CHECKS}"'
              "      'Name of the anchor",
              f"    Public Const DEMO_STATUSES          As Long = {statuses}"
              "                    'Statuses on the sheet", "",
              "    'The demo's input names, separated by \";\", in the order of their cells",
              f'    Public Const DEMO_INPUTS            As String = "{";".join(inputs)}"'
              "    'Input names",
              "", "",
              "'", RULE, "'", "'" + "ENTRY POINT".center(78).rstrip(), "'", RULE, "'", ""]

    steps = ["DefineNames Sheet", "LayOut Sheet", "FormatCells Sheet",
             *(f"WritePart{index:02d} Sheet, Qualifier" for index in range(1, len(parts) + 1)),
             "Validate Sheet", "ShowDemo Sheet"]
    lines += procedure(
        ["Public Sub WriteDemo(ByVal Sheet As Worksheet, ByVal Qualifier As String)"],
        header("WRITE THE DATE DEMO",
               ["Writes the date demo into a sheet of a new workbook."],
               ["The demo must be the workbook template's, cell for cell, wherever K-PRICING runs."],
               [*SHEET_INPUT, "", *QUALIFIER_INPUT],
               [f"Names the sheet {tab}, defines the names of the demo on it, lays it out, "
                "formats it, writes",
                "its content and shows its first input. Calculates nothing."],
               RAISES, "DefineNames, LayOut, FormatCells, the WritePart procedures, ShowDemo"),
        [*base.section("WRITE"), "    'Name the sheet, then write the demo in order",
         "        Sheet.Name = DEMO_TAB", *(f"        {step}" for step in steps)])

    lines += ["'", RULE, "'", "'" + "STEPS".center(78).rstrip(), "'", RULE, "'", ""]
    defined = []
    for item in names:
        reference = build_workbook.absolute_reference(layout, item)
        defined += [f"    'The name {item.name}",
                    f'        Sheet.Parent.Names.Add Name:="{item.name}", '
                    f'RefersTo:="={reference}"']
    lines += procedure(
        ["Private Sub DefineNames(ByVal Sheet As Worksheet)"],
        header("DEFINE THE DEMO'S NAMES",
               ["Defines the names of the demo as names of the sheet's workbook."],
               ["The formulas and the checks reach the inputs and the checks by name."],
               SHEET_INPUT, ["Adds one workbook name per name of the workbook template's demo sheet."],
               RAISES, "Workbook.Names"),
        [*base.section("DEFINE"), *defined])

    body_font = template.FONTS[0]
    last_column = template.letter(len(template.DEMO_WIDTHS))
    layout_lines = [
        "    'The sheet's font, and the vertical centring the workbook template's columns carry",
        f'        Sheet.Cells.Font.Name = "{body_font.name}"',
        f"        Sheet.Cells.Font.Size = {body_font.size}",
        f'        Sheet.Range("A:{last_column}").VerticalAlignment = xlCenter',
        "    'The column widths, in characters"]
    layout_lines += [f"        Sheet.Columns({index}).ColumnWidth = {width:g}"
                     for index, width in enumerate(template.DEMO_WIDTHS, 1)]
    layout_lines += ["    'The columns after the demo are hidden",
                     f"        Sheet.Range(Sheet.Columns({len(template.DEMO_WIDTHS) + 1}), "
                     "Sheet.Columns(Sheet.Columns.Count)).Hidden = True",
                     "    'The row heights, in points"]
    layout_lines += [f"        Sheet.Rows({row.number}).RowHeight = {row.height:g}"
                     for row in rows if row.height]
    lines += procedure(
        ["Private Sub LayOut(ByVal Sheet As Worksheet)"],
        header("LAY OUT THE SHEET",
               ["Gives the sheet the workbook template's font, column widths and row heights."],
               ["A wrapped note or formula needs the workbook template's widths and heights to be read."],
               SHEET_INPUT, ["Sets the font, the widths, the hidden columns and the heights."],
               RAISES, "Worksheet.Columns, Worksheet.Rows"),
        [*base.section("LAY OUT"), *layout_lines])

    lines += procedure(
        ["Private Sub FormatCells(ByVal Sheet As Worksheet)"],
        header("FORMAT THE CELLS",
               ["Gives each cell of the demo the format the template gives it."],
               ["Bands, headers, inputs, dates and statuses read as they do in the workbook template."],
               SHEET_INPUT,
               ["Applies each format of the workbook template's format table to the cells that carry "
                "it; the inputs", "are the only unlocked cells."],
               RAISES, "ApplyFont, ApplyFormat, ApplyBox"),
        [*base.section("DECLARE"), "    Dim Target          As Range        'The cells of one "
         "format", "", *base.section("FORMAT"), *format_lines(cells),
         "", *base.section("FRAME"), *box_lines(layout)])

    for index, part in enumerate(parts, 1):
        content = []
        current = None
        for row, cell in part:
            if row != current:
                current = row
                content.append(f"    'Row {row}")
            content += cell_lines(row, cell)
        lines += procedure(
            [f"Private Sub WritePart{index:02d}(ByVal Sheet As Worksheet, "
             "ByVal Qualifier As String)"],
            header(f"WRITE PART {index} OF THE CONTENT",
                   [f"Writes the content of rows {part[0][0]} to {part[-1][0]} of the demo."],
                   ["The content is split so that no procedure grows past VBA's limit."],
                   [*SHEET_INPUT, "", *QUALIFIER_INPUT],
                   ["Writes each text, value and formula of those rows."],
                   RAISES, "PutText, PutValue, PutFormula"),
            [*base.section("WRITE"), *content])

    lines += procedure(
        ["Private Sub Validate(ByVal Sheet As Worksheet)"],
        header("OFFER THE LISTS AND THE RULES",
               ["Gives the demo's inputs their drop-down lists and the inputs of its cases "
                "the rule each", "illustrates."],
               ["A list keeps a Boolean or an index valid, and a case explains itself when "
                "it is selected."],
               SHEET_INPUT,
               ["Adds one list validation per kind of input, from the choices in the hidden "
                "column, then", "one input message per case."],
               RAISES, "ApplyList, ApplyPrompt"),
        [*base.section("VALIDATE"), *validation_lines(layout)])

    start = template.DEMO_LAYOUT.active_cell
    lines += procedure(
        ["Private Sub ShowDemo(ByVal Sheet As Worksheet)"],
        header("SHOW THE DEMO",
               ["Shows the sheet as the template opens: no gridlines, the title band frozen "
                "and the first", "input selected."],
               ["The title band stays in view while the demo scrolls."],
               SHEET_INPUT,
               ["Activates the sheet in its workbook's first window and sets that window."],
               RAISES, "Window"),
        [*base.section("DECLARE"),
         "    Dim View            As Window       'The first window of the sheet's workbook", "",
         *base.section("SHOW"),
         "    'Activate the sheet in its workbook's first window",
         "        Sheet.Activate",
         "        Set View = Sheet.Parent.Windows(1)",
         "    'Hide the gridlines and freeze the title band from the top of the sheet",
         "        View.DisplayGridlines = False",
         "        View.FreezePanes = False",
         "        View.ScrollRow = 1",
         "        View.ScrollColumn = 1",
         "        View.SplitColumn = 0",
         f"        View.SplitRow = {template.DEMO_LAYOUT.frozen_rows}",
         "        View.FreezePanes = True",
         "    'Select the first input",
         f'        Sheet.Range("{start}").Select',
         "        Set View = Nothing"])

    lines += ["'", RULE, "'", "'" + "HELPERS".center(78).rstrip(), "'", RULE, "'", ""]
    lines += procedure(
        ["Private Sub ApplyFont( _", "    ByVal Target As Range, _", "    ByVal FontName As String, _",
         "    ByVal Size As Double, _", "    ByVal Bold As Boolean, _",
         "    ByVal Italic As Boolean, _", "    ByVal Underline As Boolean, _",
         "    ByVal Color As Long)"],
        header("APPLY A FONT",
               ["Gives the cells a font."],
               ["Every format of the template names its font in full."],
               ["Target", "  The cells.", "", "FontName, Size, Bold, Italic, Underline, Color",
                "  The font's name, size in points, styles and colour."],
               ["None"], RAISES, "Range.Font"),
        [*base.section("APPLY"), "    'Set every attribute of the font",
         "        With Target.Font", "            .Name = FontName", "            .Size = Size",
         "            .Bold = Bold", "            .Italic = Italic",
         "            If Underline Then",
         "                .Underline = xlUnderlineStyleSingle", "            Else",
         "                .Underline = xlUnderlineStyleNone", "            End If",
         "            .Color = Color", "        End With"])
    lines += procedure(
        ["Private Sub ApplyFormat( _", "    ByVal Target As Range, _",
         "    ByVal FillColor As Long, _",
         "    ByVal Horizontal As Long, _", "    ByVal Vertical As Long, _",
         "    ByVal Wrap As Boolean, _", "    ByVal NumberFormat As String, _",
         "    ByVal Locked As Boolean)"],
        header("APPLY A FORMAT",
               ["Gives the cells a fill, an alignment, a number format and a lock flag."],
               ["Every format of the template states each of them."],
               ["Target", "  The cells.", "", "FillColor",
                "  The colour of the fill, or -1 for none.", "",
                "Horizontal, Vertical, Wrap",
                "  The alignment, as Excel's constants, and whether the text wraps.", "",
                "NumberFormat", "  The number format's code.", "", "Locked",
                "  Whether the cells are locked when the sheet is protected."],
               ["None"], RAISES, "Range.Interior"),
        [*base.section("APPLY"), "    'Fill the cells, or leave them without a fill",
         "        If FillColor < 0 Then", "            Target.Interior.Pattern = xlNone",
         "        Else", "            Target.Interior.Color = FillColor", "        End If",
         "    'Align, wrap, format the numbers and set the lock flag",
         "        Target.HorizontalAlignment = Horizontal",
         "        Target.VerticalAlignment = Vertical", "        Target.WrapText = Wrap",
         "        Target.NumberFormat = NumberFormat", "        Target.Locked = Locked"])
    lines += procedure(
        ["Private Sub ApplyBox( _", "    ByVal Target As Range, _",
         "    ByVal InnerColor As Long, _", "    ByVal Across As Boolean)"],
        header("FRAME A BOX",
               ["Frames the cells in thin black lines, with thin lines of a colour between "
                "them."],
               ["The demo's tables are framed in black, with light lines inside, as the "
                "workbook template draws", "them."],
               ["Target", "  The cells, one rectangle.", "", "InnerColor",
                "  The colour of the lines between the cells, or -1 for none.", "", "Across",
                "  Whether lines are drawn between the columns too."],
               ["Draws the inside lines first, then the frame, which keeps its black where a "
                "box meets", "the next one."],
               RAISES, "Range.Borders, Range.BorderAround"),
        [*base.section("FRAME"), "    'Draw the lines between the rows, then between the columns",
         "        If InnerColor >= 0 And Target.Rows.Count > 1 Then",
         "            With Target.Borders(xlInsideHorizontal)",
         "                .LineStyle = xlContinuous", "                .Weight = xlThin",
         "                .Color = InnerColor", "            End With", "        End If",
         "        If InnerColor >= 0 And Across And Target.Columns.Count > 1 Then",
         "            With Target.Borders(xlInsideVertical)",
         "                .LineStyle = xlContinuous", "                .Weight = xlThin",
         "                .Color = InnerColor", "            End With", "        End If",
         "    'Frame the box in thin black lines",
         "        Target.BorderAround LineStyle:=xlContinuous, Weight:=xlThin, "
         "Color:=VBA.RGB(0, 0, 0)"])
    lines += procedure(
        ["Private Sub ApplyList(ByVal Target As Range, ByVal Source As String)"],
        header("OFFER A DROP-DOWN LIST",
               ["Lets the cells take only the values of a range, from a drop-down list."],
               ["A list of cells holds real Booleans and numbers, which a list of texts "
                "would not in every", "language of Excel."],
               ["Target", "  The cells.", "", "Source",
                "  The range of the choices, as a formula, such as \"=$N$5:$N$6\"."],
               ["Replaces any validation of the cells; a blank stays allowed."],
               RAISES, "Range.Validation"),
        [*base.section("VALIDATE"), "    'Replace the validation with the list",
         "        With Target.Validation", "            .Delete",
         "            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, "
         "Operator:=xlBetween, Formula1:=Source",
         "            .IgnoreBlank = True", "            .InCellDropdown = True",
         "        End With"])
    lines += procedure(
        ["Private Sub ApplyPrompt( _", "    ByVal Target As Range, _",
         "    ByVal Title As String, _", "    ByVal Message As String)"],
        header("SHOW A MESSAGE ON SELECTION",
               ["Shows a message when one of the cells is selected, and accepts any value."],
               ["Each case of the side panel explains the rule it illustrates."],
               ["Target", "  The cells.", "", "Title", "  The message's title.", "",
                "Message", "  The message, at most 255 characters."],
               ["Replaces any validation of the cells with one that only shows the message."],
               RAISES, "Range.Validation"),
        [*base.section("VALIDATE"), "    'Replace the validation with a message",
         "        With Target.Validation", "            .Delete",
         "            .Add Type:=xlValidateInputOnly", "            .InputTitle = Title",
         "            .InputMessage = Message", "            .ShowInput = True",
         "        End With"])
    lines += procedure(
        ["Private Sub PutText(ByVal Cell As Range, ByVal Text As String)"],
        header("WRITE A TEXT",
               ["Writes a text into a cell as a text."],
               ["A text such as \"=KPR_Dates_Today()\" or \"2024-02-30\" must not become a "
                "formula or a date."],
               ["Cell", "  The cell.", "", "Text", "  The text."],
               ["Writes the text after an apostrophe, which Excel keeps as the cell's prefix."],
               RAISES, "Range.Value2"),
        [*base.section("WRITE"), "    'The apostrophe keeps the text a text",
         "        Cell.Value2 = \"'\" & Text"])
    lines += procedure(
        ["Private Sub PutValue(ByVal Cell As Range, ByVal Value As Variant)"],
        header("WRITE A VALUE",
               ["Writes a number, a date serial, a Boolean or an error value into a cell."],
               ["The inputs and the expected values of the cases are constants."],
               ["Cell", "  The cell.", "", "Value", "  The value."],
               ["None"], RAISES, "Range.Value2"),
        [*base.section("WRITE"), "    'Write the value as it is",
         "        Cell.Value2 = Value"])
    lines += procedure(
        ["Private Sub PutFormula( _", "    ByVal Cell As Range, _",
         "    ByVal Qualifier As String, _", "    ByVal Formula As String)"],
        header("WRITE A FORMULA",
               ["Writes a formula into a cell through Formula2, each function of K-PRICING "
                "qualified."],
               ["Formula applies implicit intersection, so the spill of the demo would not "
                "spill."],
               ["Cell", "  The cell.", "", *QUALIFIER_INPUT, "", "Formula",
                "  The formula as the template holds it, starting with \"=\"."],
               ["Writes Formula2 late bound, so that the module compiles in an Excel "
                "without it."],
               ["Raises what Excel raises, error 438 included in an Excel without dynamic "
                "arrays."], "Range.Formula2"),
        [*base.section("DECLARE"),
         "    Dim Probe           As Object       'The cell, late bound, for Formula2", "",
         *base.section("WRITE"), "    'Qualify each function, then write the formula",
         "        Set Probe = Cell",
         "        Probe.Formula2 = VBA.Replace(Formula, FUNCTION_PREFIX, Qualifier & "
         "FUNCTION_PREFIX, 1, -1, vbBinaryCompare)",
         "        Set Probe = Nothing"])
    while lines and lines[-1] == "":
        lines.pop()
    return "\r\n".join(base.house_style(lines, MODULE.stem)) + "\r\n"


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=(__doc__ or "").splitlines()[0])
    action = parser.add_mutually_exclusive_group(required=True)
    action.add_argument("--write", action="store_true", help="regenerate the module")
    action.add_argument("--check", action="store_true", help="fail if the module is stale")
    parser.add_argument("--root", type=Path, default=ROOT)
    args = parser.parse_args(argv)
    root = args.root.resolve()
    try:
        text = module(root)
    except (build_workbook.BuildError, ValueError) as error:
        print(f"demo-builder: FAIL ({error})")
        return 1
    path = root / MODULE
    if args.write:
        path.write_bytes(text.encode("ascii"))
        print(f"demo-builder: wrote {MODULE.as_posix()}")
        return 0
    current = path.read_bytes().decode("ascii") if path.is_file() else None
    if current != text:
        print(f"demo-builder: FAIL ({MODULE.as_posix()} is stale; run python "
              "tools/gen_demo_builder.py --write)")
        return 1
    print(f"demo-builder: PASS ({MODULE.as_posix()} matches tools/demo_dates.py)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
