"""Tests of tools/devbuild/launcher.py and of the Windows launchers that call it.

The launchers tools/Build-KPR-Workbook.cmd, Run-KPR.cmd and Verify-KPR-Branch.cmd run only
on Windows. These tests check, without Excel, what the shared entry point
decides: the prerequisites it refuses, the branch it checks out, the two builds
it asks for, the verdict it draws from the saved reports; and that each
launcher calls a subcommand and options the entry point defines, with CRLF line
endings and no change to the PowerShell execution policy.
"""

from __future__ import annotations

import argparse
import contextlib
import io
import re
import sys
import tempfile
import types
import unittest
from collections.abc import Sequence
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools/devbuild"))
sys.path.insert(0, str(ROOT / "tests"))

import gitfixture  # noqa: E402
import launcher  # noqa: E402

SHA = "0123456789abcdef0123456789abcdef01234567"
LAUNCHERS = ("tools/Build-KPR-Workbook.cmd", "tools/Run-KPR.cmd", "tools/Verify-KPR-Branch.cmd")
CALL = re.compile(r"python tools\\devbuild\\launcher\.py (\w+)((?: --[\w-]+)*)")


def report(commit: str = SHA, outcome: str = "PASS", binding: str = "VERIFIED (parts)",
           verdict: str = "PASS (evidence checked)") -> str:
    return (f"Candidate commit: {commit}\nEnvironment: host=Excel\nOutcome: {outcome}\n"
            f"Binding: {binding}\nexcel-run: {verdict}\n")


class PrerequisiteTest(unittest.TestCase):
    def test_an_older_python_is_refused(self) -> None:
        self.assertIn("3.11 or later", launcher.python_problem((3, 10)) or "")
        self.assertIsNone(launcher.python_problem((3, 11)))
        self.assertIsNone(launcher.python_problem((3, 13)))

    def test_excel_is_found_by_its_registered_version(self) -> None:
        self.assertTrue(launcher.excel_registered(lambda hive, key, name: "Excel.Application.16"))
        self.assertFalse(launcher.excel_registered(lambda hive, key, name: None))

        def denied(hive: str, key: str, name: str) -> object:
            raise OSError("access denied")

        self.assertFalse(launcher.excel_registered(denied))
        with self.assertRaisesRegex(launcher.LaunchError, "Excel is not registered"):
            launcher.require_excel(lambda hive, key, name: None)

    def test_a_run_off_windows_is_skipped(self) -> None:
        with mock.patch("os.name", "posix"), \
                contextlib.redirect_stdout(io.StringIO()) as output:
            self.assertEqual(launcher.main(["run"]), 2)
        self.assertIn("SKIP", output.getvalue())


class RepositoryTest(unittest.TestCase):
    def setUp(self) -> None:
        self.folder = tempfile.TemporaryDirectory()
        base = Path(self.folder.name)
        self.origin = gitfixture.init(base / "origin.git", "--bare")
        self.work = gitfixture.init(base / "work")
        (self.work / "a.txt").write_text("a\n", encoding="utf-8")
        gitfixture.commit(self.work)
        gitfixture.git(self.work, "remote", "add", "origin", str(self.origin))
        gitfixture.git(self.work, "push", "--quiet", "origin", "main")
        gitfixture.git(self.work, "branch", "--quiet", "--set-upstream-to", "origin/main")
        # A second clone pushes a new commit, so that origin is ahead of the work clone.
        self.other = base / "other"
        gitfixture.git(base, "clone", "--quiet", str(self.origin), str(self.other))
        gitfixture.git(self.other, "checkout", "--quiet", "-b", "feature")
        (self.other / "b.txt").write_text("b\n", encoding="utf-8")
        gitfixture.commit(self.other)
        gitfixture.git(self.other, "push", "--quiet", "origin", "feature")

    def tearDown(self) -> None:
        self.folder.cleanup()

    def test_a_change_to_a_tracked_file_is_refused(self) -> None:
        launcher.require_clean(self.work)
        (self.work / "a.txt").write_text("changed\n", encoding="utf-8")
        with self.assertRaisesRegex(launcher.LaunchError, "has changes"):
            launcher.require_clean(self.work)

    def test_a_new_branch_is_checked_out_to_track_origin(self) -> None:
        self.assertEqual(launcher.checkout(self.work, "feature"), "feature")
        self.assertEqual(gitfixture.head(self.work), gitfixture.head(self.other))
        self.assertEqual(gitfixture.git(self.work, "rev-parse", "--abbrev-ref",
                                        "feature@{upstream}").strip(), "origin/feature")

    def test_a_branch_is_checked_out_from_a_single_branch_clone(self) -> None:
        single = Path(self.folder.name) / "single"
        gitfixture.git(Path(self.folder.name), "clone", "--quiet", "--single-branch",
                       "--branch", "main", str(self.origin), str(single))
        self.assertEqual(launcher.checkout(single, "feature"), "feature")
        self.assertEqual(gitfixture.head(single), gitfixture.head(self.other))
        self.assertEqual(gitfixture.git(single, "config", "branch.feature.merge").strip(),
                         "refs/heads/feature")
        (self.other / "e.txt").write_text("e\n", encoding="utf-8")
        gitfixture.commit(self.other)
        gitfixture.git(self.other, "push", "--quiet", "origin", "feature")
        launcher.checkout(single, "feature")
        self.assertEqual(gitfixture.head(single), gitfixture.head(self.other))

    def test_a_local_branch_behind_origin_is_fast_forwarded(self) -> None:
        launcher.checkout(self.work, "feature")
        gitfixture.git(self.work, "checkout", "--quiet", "main")
        (self.other / "c.txt").write_text("c\n", encoding="utf-8")
        gitfixture.commit(self.other)
        gitfixture.git(self.other, "push", "--quiet", "origin", "feature")
        launcher.checkout(self.work, "feature")
        self.assertEqual(gitfixture.head(self.work), gitfixture.head(self.other))

    def test_the_current_branch_is_kept_without_a_name(self) -> None:
        self.assertEqual(launcher.checkout(self.work, None), "main")

    def test_a_branch_with_local_commits_is_refused(self) -> None:
        launcher.checkout(self.work, "feature")
        (self.work / "d.txt").write_text("d\n", encoding="utf-8")
        gitfixture.commit(self.work)
        before = gitfixture.head(self.work)
        with self.assertRaisesRegex(launcher.LaunchError, "1 commit"):
            launcher.checkout(self.work, "feature")
        self.assertEqual(gitfixture.head(self.work), before)


class FreshRunTest(unittest.TestCase):
    def test_verify_runs_the_checked_out_launcher_in_a_new_process(self) -> None:
        order: list[str] = []
        before = set(sys.modules)

        def started(argv: Sequence[str], **options: object) -> mock.Mock:
            order.append("run")
            self.assertEqual(list(argv[1:]), [str(ROOT / "tools/devbuild/launcher.py"),
                                              "--root", str(ROOT), "run"])
            return mock.Mock(returncode=0)

        # Only the launcher sees Windows: pathlib keeps the os of this host.
        with mock.patch.object(launcher, "os", types.SimpleNamespace(name="nt")), \
                mock.patch.object(launcher, "require_excel"), \
                mock.patch.object(launcher, "require_clean"), \
                mock.patch.object(launcher, "checkout",
                                  side_effect=lambda root, branch: order.append("checkout")), \
                mock.patch.object(launcher, "run_forms") as in_process, \
                mock.patch("subprocess.run", side_effect=started):
            self.assertEqual(launcher.main(["--root", str(ROOT), "verify", "feature"]), 0)
        self.assertEqual(order, ["checkout", "run"])
        in_process.assert_not_called()
        loaded = set(sys.modules) - before
        self.assertFalse(loaded & {"excel_run", "build_workbook", "check_excel_run",
                                   "vba_project"})

    def test_the_excel_check_imports_no_build_tool(self) -> None:
        source = (ROOT / "tools/devbuild/launcher.py").read_text(encoding="utf-8")
        start = source.index("def registry_value")
        end = source.index("def checkout")
        self.assertNotRegex(source[start:end], r"import (excel_run|build_workbook)")


class VerdictTest(unittest.TestCase):
    def test_a_passing_report_passes(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "excel-run-workbook-report.txt"
            path.write_text(report(), encoding="utf-8")
            lines = launcher.report_lines(path)
        self.assertTrue(launcher.form_verdict("workbook", SHA, 0, lines)[0])

    def test_any_failing_line_fails(self) -> None:
        cases = {"another commit": report(commit="f" * 40), "outcome": report(outcome="FAIL"),
                 "binding": report(binding="UNVERIFIED"), "verdict": report(verdict="FAIL")}
        for name, text in cases.items():
            with self.subTest(name=name), tempfile.TemporaryDirectory() as folder:
                path = Path(folder) / "report.txt"
                path.write_text(text, encoding="utf-8")
                self.assertFalse(launcher.form_verdict("add-in", SHA, 0,
                                                       launcher.report_lines(path))[0])
        self.assertFalse(launcher.form_verdict("add-in", SHA, 1,
                                               {"Candidate commit": SHA})[0])

    def test_a_missing_report_fails_and_says_so(self) -> None:
        passed, line = launcher.form_verdict("add-in", SHA, 0,
                                             launcher.report_lines(Path("/no/such/file")))
        self.assertFalse(passed)
        self.assertIn("no report", line)

    def test_the_summary_passes_only_when_every_form_passes(self) -> None:
        self.assertIn(f"VERDICT: PASS {SHA}", launcher.summary("main", SHA, [(True, "a"),
                                                                            (True, "b")]))
        self.assertIn(f"VERDICT: FAIL {SHA}", launcher.summary("main", SHA, [(True, "a"),
                                                                            (False, "b")]))
        self.assertIn(f"VERDICT: FAIL {SHA}", launcher.summary("main", SHA, []))

    def test_both_forms_run_in_their_own_folders_and_the_summary_is_saved(self) -> None:
        calls: list[Sequence[str]] = []

        def record(argv: Sequence[str]) -> int:
            calls.append(list(argv))
            folder = Path(argv[argv.index("--evidence") + 1])
            launcher.report_path(folder).parent.mkdir(parents=True, exist_ok=True)
            launcher.report_path(folder).write_text(report(), encoding="utf-8")
            return 0

        with tempfile.TemporaryDirectory() as folder, \
                mock.patch.object(launcher, "git", return_value=SHA), \
                contextlib.redirect_stdout(io.StringIO()) as output:
            root = Path(folder)
            self.assertEqual(launcher.run_forms(root, "main", record), 0)
            saved = (root / launcher.SUMMARY).read_text(encoding="utf-8")
        self.assertEqual(len(calls), 2)
        self.assertNotIn("--add-in", calls[0])
        self.assertIn("--add-in", calls[1])
        self.assertNotEqual(calls[0][calls[0].index("--evidence") + 1],
                            calls[1][calls[1].index("--evidence") + 1])
        self.assertIn(f"VERDICT: PASS {SHA}", saved)
        self.assertIn("summary saved", output.getvalue())

    def test_a_stale_report_is_not_read_as_this_run(self) -> None:
        def record(argv: Sequence[str]) -> int:
            return 1

        with tempfile.TemporaryDirectory() as folder, \
                mock.patch.object(launcher, "git", return_value=SHA), \
                contextlib.redirect_stdout(io.StringIO()):
            root = Path(folder)
            for _, evidence, _ in launcher.FORMS:
                stale = launcher.report_path(root / evidence)
                stale.parent.mkdir(parents=True, exist_ok=True)
                stale.write_text(report(), encoding="utf-8")
            self.assertEqual(launcher.run_forms(root, "main", record), 1)
            self.assertIn("no report", (root / launcher.SUMMARY).read_text(encoding="utf-8"))


class BuildTest(unittest.TestCase):
    def test_both_forms_are_built_with_the_folder(self) -> None:
        calls: list[list[str]] = []
        def make(argv: Sequence[str]) -> int:
            calls.append(list(argv))
            return 0

        with tempfile.TemporaryDirectory() as folder, \
                contextlib.redirect_stdout(io.StringIO()) as output:
            code = launcher.build(Path(folder), Path(folder), make)
        self.assertEqual(code, 0)
        self.assertEqual([("--add-in" in call, "--override" in call) for call in calls],
                         [(False, True), (True, True)])
        self.assertIn("NOT evidence", output.getvalue())

    def test_a_failed_build_fails_and_a_file_is_not_a_folder(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            self.assertEqual(launcher.build(Path(folder), None, lambda argv: 1), 1)
            with self.assertRaisesRegex(launcher.LaunchError, "not a folder"):
                launcher.build(Path(folder), Path(folder) / "missing", lambda argv: 0)


class OpenBuildTest(unittest.TestCase):
    def test_a_build_over_an_open_workbook_is_refused(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            built = root / launcher.BUILT[0]
            built.parent.mkdir(parents=True)
            built.write_bytes(b"x")
            launcher.require_closed(root)
            with mock.patch.object(Path, "open", side_effect=PermissionError("locked")), \
                    self.assertRaisesRegex(launcher.LaunchError, "is open"):
                launcher.build(root, None, lambda argv: 0)

    def test_the_build_launcher_opens_the_built_workbook_last(self) -> None:
        lines = [line.strip() for line in (ROOT / LAUNCHERS[0]).read_bytes().decode("ascii")
                 .split("\r\n") if line.strip() and not line.lstrip().startswith("rem ")]
        workbook = str(launcher.BUILT[0]).replace("/", "\\")
        self.assertEqual(lines[-2], f'if "%RC%"=="0" start "" "{workbook}"')
        self.assertEqual(lines[-1], "exit /b %RC%")
        self.assertTrue(str(launcher.BUILT[0]).endswith(".xlsm"))


class LauncherFileTest(unittest.TestCase):
    def test_each_launcher_calls_a_defined_subcommand_with_defined_options(self) -> None:
        found = next(action for action in launcher.parser()._actions
                     if action.dest == "command").choices
        assert isinstance(found, dict)
        commands: dict[str, argparse.ArgumentParser] = found
        for path in LAUNCHERS:
            text = (ROOT / path).read_bytes().decode("ascii")
            calls = CALL.findall(text)
            with self.subTest(path=path):
                self.assertTrue(calls)
                for command, options in calls:
                    self.assertIn(command, commands)
                    defined = {option for action in commands[command]._actions
                               for option in action.option_strings}
                    self.assertLessEqual(set(options.split()), defined)

    def test_the_launchers_keep_crlf_and_the_execution_policy(self) -> None:
        for path in LAUNCHERS:
            data = (ROOT / path).read_bytes()
            with self.subTest(path=path):
                self.assertNotIn(b"\n", data.replace(b"\r\n", b""))
                commands = [line for line in data.decode("ascii").lower().split("\r\n")
                            if not line.lstrip().startswith("rem ")]
                self.assertFalse([line for line in commands
                                  if "powershell" in line or "executionpolicy" in line])
                self.assertIn("pause", commands)


if __name__ == "__main__":
    unittest.main()
