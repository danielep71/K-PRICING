"""src/workbook/KPR_UI_DemoDates.bas writes the workbook template's Dates Demo into a new workbook.

tools/gen_demo_builder.py generates the module from the rows that
tools/gen_workbook_template.py lays out from tools/demo_dates.py. These tests
read the committed module as VBA and the committed src/workbook/KPR_Template.xlsx
as a package, and fail when the module is stale, or when a cell the module
writes, or a name it defines, differs from the workbook template's: the built demo and
the workbook template's sheet then come from the same data.
"""

from __future__ import annotations

import contextlib
import datetime
import io
import re
import shutil
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
sys.path.insert(0, str(ROOT / "tools/devbuild"))

import build_workbook  # noqa: E402
import gen_date_case_suite  # noqa: E402
import gen_demo_builder  # noqa: E402
import gen_workbook_template  # noqa: E402

NS = {"m": gen_workbook_template.MAIN}
PUT = re.compile(r'^\s*Put(Text|Value|Formula) Sheet\.Range\("([A-Z]+[0-9]+)"\), (.*)$')
NAME = re.compile(r'^\s*Sheet\.Parent\.Names\.Add Name:="([^"]+)", RefersTo:="=(.*)"$')
LITERAL = re.compile(r'"((?:[^"]|"")*)"')
ERRORS: dict[int, str] = {number: text for text, number in gen_date_case_suite.ERRORS.items()}


def statements(text: str) -> list[str]:
    """The module's statements, each continued line joined to its first."""
    found: list[str] = []
    pending = ""
    for line in text.splitlines():
        if line.endswith(" _"):
            pending += line[:-2].strip() + " "
            continue
        found.append(pending + line.strip() if pending else line)
        pending = ""
    return found


def string_value(expression: str) -> str:
    """The text of a concatenation of VBA string literals."""
    pieces = [piece.strip() for piece in expression.split(" & ")]
    for piece in pieces:
        if not LITERAL.fullmatch(piece):
            raise AssertionError(f"not a string literal: {piece}")
    return "".join(piece[1:-1].replace('""', '"') for piece in pieces)


def written(text: str) -> dict[str, tuple[str, str]]:
    """Cell -> (kind, content) as the module writes it: a text, a formula as the file stores
    it, or a value as the sheet XML spells it."""
    found = {}
    for line in statements(text):
        match = PUT.match(line)
        if not match:
            continue
        kind, cell, rest = match.groups()
        if kind == "Formula":
            assert rest.startswith("Qualifier, ")
            content = gen_workbook_template.file_formula(string_value(rest[len("Qualifier, "):]))
        elif kind == "Text":
            content = string_value(rest)
        else:
            content = value_text(rest)
        if cell in found:
            raise AssertionError(f"{cell} is written twice")
        found[cell] = (kind, content)
    return found


def value_text(expression: str) -> str:
    date = re.fullmatch(r"VBA\.CDbl\(VBA\.DateSerial\((\d+), (\d+), (\d+)\)\)", expression)
    if date:
        return str(gen_workbook_template.serial(datetime.date(*map(int, date.groups()))))
    error = re.fullmatch(r"VBA\.CVErr\((\d+)\)", expression)
    if error:
        return ERRORS[int(error.group(1))]
    if expression in ("True", "False"):
        return "1" if expression == "True" else "0"
    return f"{float(expression):g}"


def template_cells() -> tuple[dict[str, tuple[str, str]], set[str], dict[str, str]]:
    """Cell -> (kind, content) of the workbook template's Dates Demo sheet, its linked cells, and its
    defined names on that sheet."""
    codes = [item.code_name for item in
             gen_workbook_template.template_sheets(build_workbook.load_layout(ROOT))]
    part = f"xl/worksheets/sheet{codes.index(gen_workbook_template.DEMO_SHEET) + 1}.xml"
    with zipfile.ZipFile(ROOT / build_workbook.TEMPLATE) as package:
        sheet = ElementTree.fromstring(package.read(part))
        book = ElementTree.fromstring(package.read("xl/workbook.xml"))
    found = {}
    for cell in sheet.iterfind(".//m:sheetData/m:row/m:c", NS):
        reference = cell.get("r", "")
        formula = cell.find("m:f", NS)
        text = cell.find("m:is/m:t", NS)
        value = cell.find("m:v", NS)
        if formula is not None:
            found[reference] = ("Formula", formula.text or "")
        elif text is not None:
            found[reference] = ("Text", text.text or "")
        elif value is not None:
            found[reference] = ("Value", value.text or "")
    links = {item.get("ref", "") for item in sheet.iterfind(".//m:hyperlinks/m:hyperlink", NS)}
    names = {item.get("name", ""): item.text or ""
             for item in book.iterfind(".//m:definedNames/m:definedName", NS)
             if (item.text or "").startswith("'Dates Demo'!")}
    return found, links, names


def cells(address: str) -> list[str]:
    """The cells of a range address such as D5,D6:E8."""
    found = []
    for area in address.split(","):
        first, _, last = area.partition(":")
        last = last or first
        top_left = build_workbook.cell_position(first)
        bottom_right = build_workbook.cell_position(last)
        for row in range(top_left[0], bottom_right[0] + 1):
            for column in range(top_left[1], bottom_right[1] + 1):
                found.append(f"{gen_workbook_template.letter(column)}{row}")
    return found


def module_text() -> str:
    return (ROOT / gen_demo_builder.MODULE).read_text(encoding="ascii")


class GeneratedDemoBuilderTest(unittest.TestCase):
    def test_the_module_matches_its_source(self) -> None:
        self.assertEqual(gen_demo_builder.main(["--check"]), 0)

    def test_a_stale_or_missing_module_fails_the_check(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            layout = root / build_workbook.CONFIG
            layout.parent.mkdir(parents=True)
            shutil.copyfile(ROOT / build_workbook.CONFIG, layout)
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(gen_demo_builder.main(["--check", "--root", folder]), 1)
                module = root / gen_demo_builder.MODULE
                module.parent.mkdir(parents=True)
                module.write_bytes(module_text().replace("Dates Demo", "Demo").encode("ascii"))
                self.assertEqual(gen_demo_builder.main(["--check", "--root", folder]), 1)
                self.assertEqual(gen_demo_builder.main(["--write", "--root", folder]), 0)
                self.assertEqual(gen_demo_builder.main(["--check", "--root", folder]), 0)

    def test_the_module_writes_every_cell_of_the_template_sheet(self) -> None:
        expected, links, _ = template_cells()
        for cell in links:
            # The link back to Home has no sheet to point to in a new workbook.
            expected.pop(cell)
        actual = written(module_text())
        self.assertEqual(sorted(actual), sorted(expected))
        for cell, (kind, content) in expected.items():
            with self.subTest(cell=cell):
                self.assertEqual(actual[cell], (kind, content))

    def test_the_module_defines_the_template_names(self) -> None:
        _, _, expected = template_cells()
        actual = {}
        for line in statements(module_text()):
            match = NAME.match(line)
            if match:
                actual[match.group(1)] = match.group(2)
        self.assertEqual(actual, expected)

    def test_every_function_call_takes_the_qualifier(self) -> None:
        for line in statements(module_text()):
            match = PUT.match(line)
            if match and match.group(1) != "Formula":
                self.assertNotRegex(match.group(3), r"^\s*Qualifier\b")

    def test_the_input_cells_are_the_only_unlocked_cells(self) -> None:
        unlocked: set[str] = set()
        target = ""
        for line in statements(module_text()):
            found = re.match(r'^\s*Set Target = Sheet\.Range\("([^"]+)"\)$', line)
            if found:
                target = found.group(1)
            elif line.strip().startswith("ApplyFormat Target,") and line.endswith(", False"):
                unlocked |= set(cells(target))
        layout = build_workbook.load_layout(ROOT)
        inputs = {cell for item in gen_workbook_template.demo_inputs(layout)
                  for cell in cells(item)}
        self.assertEqual(unlocked, inputs)
        self.assertIn("D5", inputs)

    def test_the_module_offers_the_template_lists_and_rules(self) -> None:
        layout = build_workbook.load_layout(ROOT)
        expected = []
        for item in gen_workbook_template.demo_sheet(layout).validations:
            cells_ = ",".join(item.cells)
            expected.append(("List", cells_, f"={item.source}") if item.source
                            else ("Prompt", cells_, item.message))
        actual = []
        for line in statements(module_text()):
            found = re.match(r'^\s*Apply(List|Prompt) Sheet\.Range\("([^"]+)"\), (.*)$', line)
            if not found:
                continue
            kind, target, rest = found.groups()
            if kind == "List":
                actual.append((kind, target, string_value(rest)))
            else:
                title, _, message = rest.partition(", ")
                self.assertEqual(string_value(title), "Rule")
                actual.append((kind, target, string_value(message)))
        self.assertEqual(actual, expected)

    def test_the_module_frames_the_template_boxes(self) -> None:
        layout = build_workbook.load_layout(ROOT)
        expected = [box.address for box in gen_workbook_template.demo_sheet(layout).boxes]
        actual = re.findall(r'^\s*ApplyBox Sheet\.Range\("([^"]+)"\)', module_text(), re.M)
        self.assertEqual(actual, expected)

    def test_the_statuses_constant_counts_the_template_statuses(self) -> None:
        layout = build_workbook.load_layout(ROOT)
        statuses = len(gen_workbook_template.demo_statuses(layout))
        self.assertIn(f"Public Const DEMO_STATUSES          As Long = {statuses} ", module_text())
        ui = (ROOT / "tests/modules/TEST_Ui.bas").read_text(encoding="ascii")
        self.assertRegex(ui, rf"Private Const DEMO_CHECKS\s+As Long = {statuses}\s")

    def test_a_long_text_is_split_without_breaking_a_doubled_quote(self) -> None:
        text = 'a"' * 200
        pieces = gen_demo_builder.pieces(text)
        self.assertTrue(all(len(piece) <= gen_demo_builder.PIECE for piece in pieces))
        self.assertEqual(string_value(" & ".join(pieces)), text)


if __name__ == "__main__":
    unittest.main()
