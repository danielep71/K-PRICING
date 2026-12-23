"""tests/modules/TEST_ExcelOracle.bas is the Excel oracle, generated from the cases.

tools/gen_excel_oracle_suite.py writes the suite from tests/fixtures/ and
tests/expected/. These tests fail when the committed module differs from what the
cases give, when a formula calls a worksheet function outside the allowed list
or the module names a procedure of the date layer, when a case is neither
covered nor excluded, and when the evidence policy or
docs/methodology/EXCEL_ORACLE.md states other counts than the generator.
"""

from __future__ import annotations

import json
import re
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import gen_date_case_suite  # noqa: E402
import gen_excel_oracle_suite  # noqa: E402

POLICY = ROOT / ".github/excel-evidence-policy.json"
DOC = ROOT / "docs/methodology/EXCEL_ORACLE.md"
# A formula is a VBA string literal: a quote inside it is doubled.
FORMULA = re.compile(r'Sheet\.Evaluate\("((?:[^"]|"")*)"\)')
CALLED = re.compile(r"([A-Z][A-Z0-9.]*)\(")


def module_text() -> str:
    return (ROOT / gen_excel_oracle_suite.MODULE).read_text(encoding="ascii")


class ExcelOracleSuiteTest(unittest.TestCase):
    def test_the_module_matches_the_cases(self) -> None:
        self.assertEqual(gen_excel_oracle_suite.main(["--check"]), 0)

    def test_formulas_call_only_the_allowed_functions(self) -> None:
        formulas = [text.replace('""', '"') for text in FORMULA.findall(module_text())]
        self.assertTrue(formulas)
        called = {name for text in formulas for name in CALLED.findall(text)}
        self.assertLessEqual(called, set(gen_excel_oracle_suite.ALLOWED))

    def test_a_formula_outside_the_list_is_seen(self) -> None:
        called = set(CALLED.findall("DATEVALUE(A1)+NETWORKDAYS(B1,C1)+WORKDAY.INTL(B1,1)"))
        self.assertEqual(called - set(gen_excel_oracle_suite.ALLOWED),
                         {"DATEVALUE", "NETWORKDAYS"})

    def test_the_module_names_no_procedure_of_the_date_layer(self) -> None:
        text = module_text()
        self.assertNotIn("KPR_", text)
        self.assertIsNone(re.search(r"\b(CORE_|M_Ranges|M_Host|KPR_REGISTER_PUBLIC_UDFS)", text))

    def test_every_case_is_covered_or_excluded_once(self) -> None:
        coverage = gen_excel_oracle_suite.coverage(ROOT)
        covered = [case["id"] for case in coverage["covered"]]
        excluded = [case["id"] for case in coverage["excluded"]]
        every = []
        for path in (ROOT / "tests/fixtures").glob("*.json"):
            fixture = json.loads(path.read_text(encoding="utf-8"))
            if fixture.get("kind") == "test-call-fixture":
                every.append(fixture["id"])
        self.assertEqual(sorted(covered + excluded), sorted(every))
        asserted = re.findall(r'^\s*TEST_Harness\.AssertEqualText "([^"]+)"', module_text(),
                              re.M)
        self.assertEqual(sorted(asserted), sorted(covered))
        reasons = set(gen_excel_oracle_suite.REASONS)
        self.assertTrue(all(case["reason"] in reasons for case in coverage["excluded"]))

    def test_the_documentation_states_the_coverage(self) -> None:
        text = DOC.read_text(encoding="utf-8")
        start = "<!-- excel-oracle-coverage:start -->\n"
        stated = text[text.index(start) + len(start):text.index("<!-- excel-oracle-coverage:end")]
        self.assertEqual(stated, gen_excel_oracle_suite.coverage_tables(ROOT))

    def test_each_covered_value_is_independent_as_excel_computed_it(self) -> None:
        covered = {case["id"]: case for case in gen_excel_oracle_suite.coverage(ROOT)["covered"]}
        cited = {}
        for path in (ROOT / "tests/expected").glob("*.json"):
            expected = json.loads(path.read_text(encoding="utf-8"))
            for output in expected.get("outputs", []):
                if output["reference"]["source"] in ("IMPL-01", "IMPL-02"):
                    cited[expected["fixture"]] = output
        # The RollDate cases are covered before an Excel run computed them: they stay
        # illustrative until one passes (#92).
        pending = {case_id for case_id in covered if case_id.startswith("business-rolldate-")}
        self.assertEqual(sorted(cited), sorted(set(covered) - pending))
        for case_id, output in cited.items():
            with self.subTest(case=case_id):
                case = covered[case_id]
                # WORKDAY.INTL and NETWORKDAYS.INTL computed the business-day values in a
                # later run than the date functions (#91), so they cite their own source.
                source = "IMPL-02" if ".INTL(" in case["formula"] else "IMPL-01"
                self.assertEqual(output["reference"]["source"], source)
                self.assertEqual(output["reference"]["class"], "independent")
                self.assertEqual(output["reference"]["locator"],
                                 f"excel-oracle case {case_id}: {case['formula']}")
                self.assertEqual((output["rule"], output["text"]),
                                 (case["rule"], case["expected"]))

    def test_a_case_that_names_its_step_keeps_the_contract_of_its_function(self) -> None:
        found, _ = gen_excel_oracle_suite.cases(ROOT, gen_date_case_suite.load_model(ROOT))
        for case in found:
            with self.subTest(case=case["id"]):
                derived = gen_excel_oracle_suite.rule(case["function"], case["formula"])
                named = case["rule"] or derived
                self.assertEqual(named.split(".")[0], derived.split(".")[0])

    def test_a_date_given_as_a_serial_gives_the_same_formula_with_the_serial(self) -> None:
        model = gen_date_case_suite.load_model(ROOT)
        found, _ = gen_excel_oracle_suite.cases(ROOT, model)
        seen = set()
        for case in found:
            short = case["function"].removeprefix("KPR_Dates_")
            if short not in gen_excel_oracle_suite.BUSINESS_FUNCTIONS or short in seen:
                continue
            fixture = json.loads((ROOT / "tests/fixtures" / f"{case['id']}.json").read_text(
                encoding="utf-8"))
            expected = json.loads((ROOT / "tests/expected" / f"{case['id']}.json").read_text(
                encoding="utf-8"))
            spec = model.FUNCTIONS[case["function"]]
            numeric = dict(fixture, arguments=list(fixture["arguments"]))
            formula = case["formula"]
            for index, (_, kind) in enumerate(spec.params):
                text = fixture["arguments"][index]
                if kind != "date" or not text.startswith("date:"):
                    continue
                day = model.dt.date.fromisoformat(text[5:])
                serial = day.toordinal() - model.EPOCH_ORD
                numeric["arguments"][index] = f"num:{serial}"
                formula = formula.replace(f"DATE({day.year},{day.month},{day.day})", str(serial))
            seen.add(short)
            with self.subTest(case=case["id"]):
                self.assertEqual(gen_excel_oracle_suite.business_formula(numeric, expected, model),
                                 (formula, None))
        self.assertEqual(seen, set(gen_excel_oracle_suite.BUSINESS_FUNCTIONS))

    def test_holdouts_hold_only_independent_values_where_excel_covers(self) -> None:
        covered = {case["id"] for case in gen_excel_oracle_suite.coverage(ROOT)["covered"]}
        contracts = json.loads((ROOT / "tests/accuracy/contracts.json").read_text(
            encoding="utf-8"))["contracts"]
        checked = 0
        for contract in contracts:
            cases = set(contract["calibration_cases"]) | set(contract["holdout_cases"])
            if not cases & covered:
                continue
            checked += 1
            with self.subTest(contract=contract["id"]):
                self.assertLessEqual(set(contract["holdout_cases"]), covered)
                self.assertTrue(contract["holdout_cases"])
        self.assertEqual(checked, 19)

    def test_the_policy_states_the_module_counts(self) -> None:
        text = module_text()
        cases = int(re.search(r"EXPECTED_CASES\s+As Long = (\d+)", text).group(1))  # type: ignore[union-attr]
        assertions = int(re.search(r"EXPECTED_ASSERTIONS\s+As Long = (\d+)",  # type: ignore[union-attr]
                                   text).group(1))
        policy = json.loads(POLICY.read_text(encoding="utf-8"))
        entry = next(item for item in policy["suites"] if item["name"] == "excel-oracle")
        self.assertEqual((entry["expected_cases"], entry["expected_assertions"]),
                         (cases, assertions))
        self.assertEqual(entry["source"], gen_excel_oracle_suite.MODULE.as_posix())


if __name__ == "__main__":
    unittest.main()
