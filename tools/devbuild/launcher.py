#!/usr/bin/env python3
"""The shared entry point of the Windows launchers in tools/.

tools/Build-KPR-Workbook.cmd, tools/Run-KPR.cmd and tools/Verify-KPR-Branch.cmd are
started with a double click from the checkout. Each calls one subcommand of
this script, which checks the prerequisites and then calls the existing tools;
it reimplements none of them:

- ``build [--override DIR]`` builds the development workbook and the
  development add-in of the checked-out commit with
  tools/devbuild/build_workbook.py, with no Excel. With ``--override`` the
  modules of DIR replace the repository's, and the build is marked NOT
  evidence-grade; the repository's files are not changed. It refuses to build
  over a workbook or add-in that is open. Build-KPR-Workbook.cmd then opens the
  built workbook.
- ``run`` records the Excel run of the checked-out commit with
  tools/devbuild/excel_run.py, as a workbook and then as an add-in, each in its
  own evidence folder, and prints one verdict with the commit, each form's
  outcome and binding, and PASS or FAIL. It writes the verdict to SUMMARY too.
- ``verify [BRANCH]`` checks out BRANCH, or the branch checked out now: it
  fetches it from origin, creates a local branch that tracks it or
  fast-forwards the local one, and refuses one with commits that origin lacks.
  Then it starts ``run`` of the checked-out launcher.py in a new Python
  process, so that the build and the check are those of the revision being
  verified, not the tools loaded before the checkout.

Before any build, a subcommand stops and says why when Python is older than
3.11, when the checkout has changes (``run`` and ``verify``), or when Excel is
not registered on this Windows (``run`` and ``verify``). It needs no
administrator rights, no *Trust access to the VBA project object model* and no
change to the PowerShell execution policy: it reads one registry key, and
excel_run.py starts PowerShell with -EncodedCommand.

Exit status: 0 for a build or a run that passed, 1 for a failure or a refusal,
2 on a host where Excel cannot run (not Windows).

Usage:
    python tools/devbuild/launcher.py build [--override DIR]
    python tools/devbuild/launcher.py run
    python tools/devbuild/launcher.py verify [BRANCH]
"""

from __future__ import annotations

import argparse
import os
import subprocess
import sys
from collections.abc import Callable, Sequence
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
MINIMUM_PYTHON = (3, 11)
RESULTS = Path("test-results")
# One evidence folder per form, so that the second run keeps the first one's report.
FORMS = (("workbook", RESULTS / "excel-run-workbook", ()),
         ("add-in", RESULTS / "excel-run-add-in", ("--add-in",)))
SUMMARY = RESULTS / "verify-summary.txt"
# What build writes: the names of build_workbook.built_path, repeated here because verify
# must not load a build tool before the checkout; tests/test_devbuild.py compares them. The
# build launcher opens the first one when the build passed.
BUILT = (RESULTS / "build" / "K-PRICING-development.xlsm",
         RESULTS / "build" / "K-PRICING-development.xlam")
# The lines of a report that the verdict quotes, by their label.
REPORT_LABELS = ("Candidate commit", "Outcome", "Binding", "excel-run")
EXCEL_KEY = r"Excel.Application\CurVer"


class LaunchError(Exception):
    """A prerequisite is missing, or a step refused to go on; the message says why."""


def python_problem(version: tuple[int, ...] = tuple(sys.version_info[:2])) -> str | None:
    if version < MINIMUM_PYTHON:
        found = ".".join(str(part) for part in version)
        wanted = ".".join(str(part) for part in MINIMUM_PYTHON)
        return f"Python {wanted} or later is needed; this is Python {found}"
    return None


def git(root: Path, *arguments: str) -> str:
    completed = subprocess.run(["git", *arguments], cwd=root, capture_output=True, text=True,
                               check=False)
    if completed.returncode != 0:
        detail = (completed.stderr or completed.stdout).strip()
        raise LaunchError(f"git {' '.join(arguments)} failed: {detail}")
    return completed.stdout.strip()


def changes(root: Path) -> list[str]:
    """The tracked files with changes, as git status lists them."""
    listed = git(root, "status", "--porcelain", "--untracked-files=no")
    return [line for line in listed.splitlines() if line.strip()]


def require_clean(root: Path) -> None:
    found = changes(root)
    if found:
        shown = "\n  ".join(found[:10]) + ("\n  ..." if len(found) > 10 else "")
        raise LaunchError("the checkout has changes, so a run would not be evidence for its "
                          f"commit: commit or remove them first:\n  {shown}")


def registry_value(hive: str, key: str, name: str) -> object | None:
    """A registry value, read only; None when the key or the value is absent. It imports
    no build tool, so that ``verify`` loads none of them before its checkout."""
    import winreg  # Windows only

    try:
        with winreg.OpenKey(getattr(winreg, hive), key) as handle:  # type: ignore[attr-defined]
            value: object = winreg.QueryValueEx(handle, name)[0]  # type: ignore[attr-defined]
    except FileNotFoundError:
        return None
    return value


def excel_registered(read: Callable[[str, str, str], object | None] = registry_value) -> bool:
    """Whether Excel is registered for automation, read from one registry key."""
    try:
        return bool(read("HKEY_CLASSES_ROOT", EXCEL_KEY, ""))
    except OSError:
        return False


def require_excel(read: Callable[[str, str, str], object | None] = registry_value) -> None:
    if not excel_registered(read):
        raise LaunchError("Excel is not registered on this Windows (no "
                          f"HKEY_CLASSES_ROOT\\{EXCEL_KEY}): install Excel, or run on a "
                          "machine that has it")


def checkout(root: Path, branch: str | None) -> str:
    """Check out ``branch``, or keep the current one, and bring it level with origin by a
    fast-forward. Returns the branch."""
    current = git(root, "rev-parse", "--abbrev-ref", "HEAD")
    target = branch or current
    if target == "HEAD":
        raise LaunchError("no branch is checked out: name the branch to verify")
    remote = f"origin/{target}"
    # An explicit destination, so that origin/<target> is written even when the clone's
    # fetch mapping lists only some branches (a single-branch clone).
    git(root, "fetch", "origin", f"+refs/heads/{target}:refs/remotes/{remote}")
    local = git(root, "branch", "--list", target)
    if local:
        ahead = int(git(root, "rev-list", "--count", f"{remote}..{target}"))
        if ahead:
            raise LaunchError(f"{target} has {ahead} commit(s) that {remote} lacks: push or "
                              "remove them first, nothing was checked out")
        if target != current:
            git(root, "checkout", "--quiet", target)
        git(root, "merge", "--ff-only", "--quiet", remote)
    else:
        # --track refuses a start point outside the fetch mapping, so the upstream is set
        # by hand: the local branch follows origin's whatever the clone fetches by default.
        git(root, "checkout", "--quiet", "--no-track", "-b", target, remote)
        git(root, "config", f"branch.{target}.remote", "origin")
        git(root, "config", f"branch.{target}.merge", f"refs/heads/{target}")
    return target


def report_lines(path: Path) -> dict[str, str]:
    """The labelled lines of a saved report; an empty mapping when it is missing."""
    found: dict[str, str] = {}
    if not path.is_file():
        return found
    for line in path.read_text(encoding="utf-8").splitlines():
        label, _, value = line.partition(":")
        if label in REPORT_LABELS and label not in found:
            found[label] = value.strip()
    return found


def report_path(folder: Path) -> Path:
    """Where excel_run.py saves the report of an evidence folder."""
    return folder.parent / f"{folder.name}-report.txt"


def form_verdict(name: str, commit: str, code: int, lines: dict[str, str]) -> tuple[bool, str]:
    """Whether one form passed for ``commit``, and its line of the summary."""
    if not lines:
        return False, f"{name}: FAIL (no report: the run stopped before its check)"
    passed = (code == 0 and lines.get("Candidate commit") == commit
              and lines.get("Outcome") == "PASS"
              and lines.get("Binding", "").startswith("VERIFIED")
              and lines.get("excel-run", "").startswith("PASS"))
    detail = "; ".join(f"{label} {lines.get(label, 'missing')}"
                       for label in ("Outcome", "Binding", "excel-run"))
    return passed, f"{name}: {'PASS' if passed else 'FAIL'} ({detail})"


def summary(branch: str, commit: str, rows: Sequence[tuple[bool, str]]) -> str:
    passed = bool(rows) and all(ok for ok, _ in rows)
    text = [f"Branch: {branch}", f"Commit: {commit}", *(row for _, row in rows),
            f"VERDICT: {'PASS' if passed else 'FAIL'} {commit}"]
    return "\n".join(text) + "\n"


def run_forms(root: Path, branch: str,
              record: Callable[[Sequence[str]], int] | None = None) -> int:
    """Run both forms, write the summary and print the verdict; 0 when both passed."""
    if record is None:
        import excel_run
        record = excel_run.main
    commit = git(root, "rev-parse", "HEAD")
    rows = []
    for name, folder, options in FORMS:
        print(f"\n=== {name} ===")
        target = root / folder
        report = report_path(target)
        if report.exists():
            report.unlink()
        code = record(["--evidence", str(target), *options, "--root", str(root)])
        rows.append(form_verdict(name, commit, code, report_lines(report)))
    text = summary(branch, commit, rows)
    (root / SUMMARY).parent.mkdir(parents=True, exist_ok=True)
    (root / SUMMARY).write_text(text, encoding="utf-8")
    print("\n" + text + f"summary saved to {root / SUMMARY}")
    return 0 if text.rstrip().split("\n")[-1].startswith("VERDICT: PASS") else 1


def fresh_run(root: Path) -> int:
    """Run ``run`` of the launcher.py checked out in ``root`` in a new Python process, and
    return its exit status: this process may hold tools of the revision before the
    checkout."""
    entry = root / "tools/devbuild/launcher.py"
    return subprocess.run([sys.executable, str(entry), "--root", str(root), "run"],
                          cwd=root, check=False).returncode


def require_closed(root: Path) -> None:
    """Refuse to build over a workbook or add-in that Excel holds open: Windows would refuse
    the write midway."""
    for built in BUILT:
        path = root / built
        if not path.exists():
            continue
        try:
            with path.open("r+b"):
                pass
        except PermissionError as error:
            raise LaunchError(f"{path} is open, in Excel or another program: close it, then "
                              "build again") from error


def build(root: Path, override: Path | None,
          make: Callable[[Sequence[str]], int] | None = None) -> int:
    """Build both forms; 0 when both were written."""
    if make is None:
        import build_workbook
        make = build_workbook.main
    if override is not None and not override.is_dir():
        raise LaunchError(f"{override} is not a folder: drop a folder of .bas and .cls files")
    require_closed(root)
    extra = ["--override", str(override)] if override is not None else []
    codes = [make([*extra, *options, "--root", str(root)]) for options in ((), ("--add-in",))]
    if override is not None:
        print("These builds hold the modules of the folder: they are NOT evidence for the "
              "commit, and the repository's files were not changed.")
    return 0 if all(code == 0 for code in codes) else 1


def parser() -> argparse.ArgumentParser:
    made = argparse.ArgumentParser(description=(__doc__ or "").splitlines()[0])
    made.add_argument("--root", type=Path, default=ROOT, help=argparse.SUPPRESS)
    commands = made.add_subparsers(dest="command", required=True)
    built = commands.add_parser("build", help="build the development workbook and add-in")
    built.add_argument("--override", type=Path, metavar="DIR",
                       help="use the modules of DIR in place of the repository's")
    commands.add_parser("run", help="record and check the Excel run of both forms")
    verified = commands.add_parser("verify", help="check out a branch, then run both forms")
    verified.add_argument("branch", nargs="?", default=None,
                          help="the branch to verify (default: the branch checked out now)")
    return made


def main(argv: Sequence[str] | None = None) -> int:
    problem = python_problem()
    if problem:
        print(f"FAIL: {problem}")
        return 1
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    args = parser().parse_args(argv)
    root = args.root.resolve()
    try:
        if args.command == "build":
            return build(root, args.override)
        if os.name != "nt":
            print(f"{args.command}: SKIP (needs Windows with Excel; nothing was run)")
            return 2
        require_excel()
        require_clean(root)
        if args.command == "verify":
            checkout(root, args.branch)
            return fresh_run(root)
        return run_forms(root, git(root, "rev-parse", "--abbrev-ref", "HEAD"))
    except LaunchError as error:
        print(f"FAIL: {error}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
