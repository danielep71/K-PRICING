#!/usr/bin/env python3
"""Record an Excel run of the harness certification with one command, on Windows.

Usage: python tools/devbuild/excel_run.py [--evidence FOLDER] [--timeout SECONDS]
                                         [--enable-timeout SECONDS] [--operator NAME]
                                         [--add-in] [--keep-automation-security]

Run it in a clean checkout of the candidate commit, on Windows with Excel
installed. It replaces the steps of a run by hand
(docs/repo_governance/EXCEL_RUN.md), and never needs Trust access to the VBA
project object model:

1. builds the development workbook with build_workbook.py, or with --add-in
   the development add-in (.xlam), and stops if the build is not
   evidence-grade (a change in the checkout). An add-in is opened as Excel
   opens one, with its sheets hidden; the worksheet suites then call the
   functions from their scratch workbooks without a prefix, as a user of the
   add-in writes them;
2. empties the evidence folder (default test-results/excel-run, which Git
   ignores; a folder under test-results/ is emptied, any other must be empty
   or absent);
3. opens the workbook read-only in a visible Excel through COM, from
   PowerShell started with -NoProfile and -EncodedCommand. By default it sets
   AutomationSecurity to msoAutomationSecurityLow on the Excel instance it
   started, after it has read the value that instance started with and before
   it opens the workbook, so the workbook's macros run with no click, also
   where a policy makes programs follow the user's macro setting
   (VALIDATION_PLAN.md, HB-02). The setting belongs to that instance, which
   the run quits: no Excel setting is changed or kept. This overrides the
   host's macro setting for that instance; with --keep-automation-security it
   sets nothing, and where Excel opens the workbook with macros disabled you
   click Enable Content once (or Enable Macros in the security notice of an
   add-in), which enables them without reopening it (HB-04). Either way the
   command waits until the macros run, up to --enable-timeout seconds. Then it
   runs the certification entry
   point of the example suite and of each project suite the policy lists, in
   order, qualified with the workbook's name so that Application.Run reaches
   an Option Private Module module (HB-03), with the evidence folder and
   tests/fixtures, closes the workbook without saving and quits Excel. It
   records the process id and start time of the Excel instance it started,
   and if that instance is still running QUIT_WAIT seconds after it quits,
   it ends that process, never another one: a process whose name or start
   time differs is left alone. It prints how Excel ended (excel-quit:) and
   how long that took, and the report records both;
4. writes host.txt, the host record of docs/methodology/TEST_HARNESS.md:
   the operator (--operator, by default the Windows user), when the run
   started and finished, Windows from the registry, the Excel build, its
   bitness (from the EXCEL.EXE header), AutomationSecurity as the instance
   started with, the AutomationSecurity the run set and read back (empty with
   --keep-automation-security), the Trust access to the VBA project as the registry
   holds it, the references the build gives the project, compile=ON_DEMAND,
   because no automated run can compile the whole project without Trust
   access, so VBA compiled only the modules the run called (check_excel_run.py
   accepts it only with identity by rebuild, as step 5 checks it), and the
   outcome. It writes the record also when the run stops early: Excel
   unavailable, macros not enabled in time, a timeout, or a run that stopped
   before its end;
5. runs tools/check_excel_run.py with --workbook and --require-binding: with
   no exported folder it proves identity by rebuilding the commit and
   comparing the workbook's parts. It says when the check starts, because
   nothing else is printed until it ends. It prints the report, and saves it
   beside the evidence folder as <folder>-report.txt, with how Excel ended and
   how long its exit and the check took. The times judge nothing.

It exits 0 when the check passes, 1 when it fails or the run could not
complete, and 2 for an invalid option, or when it is not run on Windows.
Standard library only.
It never changes the Trust access, which it only reads, and it changes the
macro setting only of the Excel instance it starts, unless
--keep-automation-security is given.
"""

from __future__ import annotations

import argparse
import base64
import getpass
import os
import shutil
import subprocess
import sys
import time
from collections.abc import Callable, Mapping, Sequence
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(ROOT / "tools"))

import build_workbook  # noqa: E402
import check_excel_run  # noqa: E402
import vba_project  # noqa: E402

DEFAULT_EVIDENCE = Path("test-results") / "excel-run"
WORKBOOK = build_workbook.built_path(build_workbook.DEVELOPMENT)
ADD_IN = build_workbook.built_path(build_workbook.DEVELOPMENT, add_in=True)
FIXTURES = Path("tests") / "fixtures"
# References every VBA project in Excel has, besides those the build writes.
IMPLICIT_REFERENCES = ("Visual Basic For Applications", "Microsoft Excel 16.0 Object Library")
WINDOWS_KEY = r"SOFTWARE\Microsoft\Windows NT\CurrentVersion"
# Windows 11 keeps "Windows 10" in ProductName; its builds start at 22000.
WINDOWS_11_BUILD = 22000
# Seconds to wait, after Quit, for the Excel instance the run started to exit
# before its process is ended; then seconds to wait for it to end.
QUIT_WAIT = 30
STOP_WAIT = 10
# At most this many workbooks a suite left open are closed before Quit, so that a
# workbook that refuses to close cannot hold the run in a loop.
LEFT_OPEN_LIMIT = 50
# msoAutomationSecurityLow: the value the run sets on its own Excel instance.
AUTOMATION_SECURITY_LOW = 1
# How the Excel instance the run started ended, as the script prints it
# (EXCEL-QUIT=): what the command then tells you.
QUIT_RESULTS = {
    "EXITED": "Excel exited after Quit",
    "STOPPED": (f"Excel was still running {QUIT_WAIT} s after Quit, so the run ended the "
                "process of the instance it started, and no other"),
    "SURVIVED": ("the Excel instance this run started is still running and could not be "
                 "ended: close it yourself"),
    "UNKNOWN": ("whether the Excel instance this run started has exited is not known: if "
                "an Excel window of this run is left open, close it"),
}


class RunError(Exception):
    """The run could not be recorded."""


class ExcelStopped(RunError):
    """The run stopped before PowerShell returned: its outcome and what it printed."""

    def __init__(self, message: str, outcome: str, output: str = "") -> None:
        super().__init__(message)
        self.outcome = outcome
        self.output = output


def built_references() -> list[str]:
    """The references of the project build_workbook.py writes, by their names in Excel."""
    return [*IMPLICIT_REFERENCES,
            *(libid.rsplit("#", 1)[1] for _, libid in vba_project.REFERENCES)]


def describe_windows(values: Mapping[str, object]) -> str:
    """The text winver shows, from the CurrentVersion registry values."""
    build = str(values.get("CurrentBuild", "")).strip()
    product = str(values.get("ProductName", "Windows")).strip()
    if build.isdigit() and int(build) >= WINDOWS_11_BUILD:
        product = product.replace("Windows 10", "Windows 11")
    version = str(values.get("DisplayVersion", "")).strip()
    patch = values.get("UBR")
    full = f"{build}.{patch}" if build and patch is not None else build
    return ", ".join(part for part in (product, f"version {version}" if version else "",
                                       f"OS build {full}" if full else "") if part)


def windows_version() -> str:
    """The Windows description; a value that is absent is left out, and a read
    that fails otherwise raises OSError, so that it is not mistaken for one."""
    import winreg  # Windows only

    values: dict[str, object] = {}
    with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, WINDOWS_KEY) as key:  # type: ignore[attr-defined]
        for name in ("ProductName", "DisplayVersion", "CurrentBuild", "UBR"):
            try:
                values[name] = winreg.QueryValueEx(key, name)[0]  # type: ignore[attr-defined]
            except FileNotFoundError:
                continue
    return describe_windows(values)


def host_record(fields: Mapping[str, str]) -> str:
    """The host record: one key=value line per field of check_excel_run.HOST_FIELDS,
    UNKNOWN for a value the run could not read. An optional field given as an empty
    string stays empty: the run set no macro setting."""
    def value(key: str) -> str:
        if key in check_excel_run.OPTIONAL_HOST_FIELDS and fields.get(key) == "":
            return ""
        return fields.get(key) or check_excel_run.UNKNOWN
    return "".join(f"{key}={value(key)}\n" for key in check_excel_run.HOST_FIELDS)


def now() -> str:
    """The local time with its UTC offset, to the second."""
    return datetime.now().astimezone().isoformat(timespec="seconds")


# The Machine field of a PE header, for the bitness of EXCEL.EXE.
PE_MACHINES = {0x8664: "64-bit", 0x014C: "32-bit"}


def executable_bitness(path: Path) -> str:
    """The bitness of a Windows executable, from its PE header; UNKNOWN when it
    cannot be read."""
    try:
        with path.open("rb") as file:
            header = file.read(64)
            file.seek(int.from_bytes(header[0x3C:0x40], "little"))
            signature = file.read(6)
    except (OSError, ValueError):
        return check_excel_run.UNKNOWN
    if header[:2] != b"MZ" or signature[:4] != b"PE\0\0":
        return check_excel_run.UNKNOWN
    return PE_MACHINES.get(int.from_bytes(signature[4:6], "little"), check_excel_run.UNKNOWN)


def registry_value(hive: str, key: str, name: str) -> object | None:
    """A registry value, read only; None when the key or the value is absent
    (FileNotFoundError). Any other failure, such as a denied read, raises
    OSError: an unread value is not an absent one."""
    import winreg  # Windows only

    try:
        with winreg.OpenKey(getattr(winreg, hive), key) as handle:  # type: ignore[attr-defined]
            value: object = winreg.QueryValueEx(handle, name)[0]  # type: ignore[attr-defined]
    except FileNotFoundError:
        return None
    return value


def vba_project_access(version: str,
                       read: Callable[[str, str, str], object | None] = registry_value) -> str:
    """Trust access to the VBA project object model, as the AccessVBOM value
    holds it: a policy value before the user's own setting, off when none is set.
    UNKNOWN when a location could not be read, rather than a setting of lower
    precedence."""
    security = rf"Microsoft\Office\{version}\Excel\Security"
    for hive, key in (("HKEY_CURRENT_USER", rf"Software\Policies\{security}"),
                      ("HKEY_LOCAL_MACHINE", rf"SOFTWARE\Policies\{security}"),
                      ("HKEY_CURRENT_USER", rf"Software\{security}")):
        try:
            value = read(hive, key, "AccessVBOM")
        except OSError:
            return check_excel_run.UNKNOWN
        if value is not None:
            return "TRUSTED" if value == 1 else "NOT_TRUSTED"
    return "NOT_TRUSTED"


def excel_host(output: str) -> dict[str, str]:
    """The Excel fields of the host record, from the EXCEL-<NAME>= lines the
    script prints once Excel has started. automation_security_set is there only
    when the script printed the value it set."""
    found = {}
    for line in output.splitlines():
        name, separator, value = line.strip().partition("=")
        if separator and name.startswith("EXCEL-"):
            found[name.removeprefix("EXCEL-")] = value.strip()
    version, build, path = (found.get(name, "") for name in ("VERSION", "BUILD", "PATH"))
    security = found.get("AUTOMATION-SECURITY", "")
    names = check_excel_run.AUTOMATION_SECURITY
    fields = {"excel": f"{version} build {build}" if version and build else "",
              "bitness": executable_bitness(Path(path) / "EXCEL.EXE") if path else "",
              "automation_security": names[int(security) - 1]
              if security.isdigit() and 1 <= int(security) <= len(names) else ""}
    # Only when the script set it: absent means the run did not reach that line.
    if "AUTOMATION-SECURITY-SET" in found:
        value = found["AUTOMATION-SECURITY-SET"]
        fields["automation_security_set"] = (
            names[int(value) - 1] if value.isdigit() and 1 <= int(value) <= len(names)
            else check_excel_run.UNKNOWN)
    if version:
        try:
            fields["vba_project_access"] = vba_project_access(version)
        except ImportError:
            pass
    return fields


def excel_quit(output: str) -> str:
    """How the Excel instance the run started ended, from the EXCEL-QUIT= line the
    script prints: a key of QUIT_RESULTS, UNKNOWN when the line is absent (Excel did
    not start, or PowerShell stopped first) or holds another value."""
    result = check_excel_run.UNKNOWN
    for line in output.splitlines():
        name, separator, value = line.strip().partition("=")
        if separator and name == "EXCEL-QUIT":
            result = value.strip()
    return result if result in QUIT_RESULTS else check_excel_run.UNKNOWN


def quit_line(result: str) -> str:
    """The line that says how Excel ended, for the output and the report."""
    return f"excel-quit: {result} ({QUIT_RESULTS[result]})"


def quit_seconds(output: str) -> float | None:
    """How long the Excel instance the run started took to end, from the
    EXCEL-QUIT-SECONDS= line the script prints; None when the line is absent or is not
    a time."""
    found = None
    for line in output.splitlines():
        name, separator, value = line.strip().partition("=")
        if separator and name == "EXCEL-QUIT-SECONDS":
            found = float(value) if check_excel_run.SECONDS.fullmatch(value) else None
    return found


def exit_line(seconds: float | None) -> str:
    """The line that says how long Excel took to end after Quit."""
    return f"Excel exit after Quit: {'not recorded' if seconds is None else f'{seconds:.1f} s'}"


def check_line(seconds: float) -> str:
    """The line that says how long the evidence check took."""
    return f"Evidence check: {seconds:.1f} s"


def with_host_lines(report: str, added: Sequence[str]) -> str:
    """The report, with what the command saw of Excel's end and of its own check after
    its Outcome line."""
    lines = report.splitlines()
    at = next((index + 1 for index, line in enumerate(lines) if line.startswith("Outcome: ")),
              len(lines))
    return "\n".join([*lines[:at], *added, *lines[at:]])


def windows_found() -> str:
    try:
        return windows_version()
    except (OSError, ImportError):
        return check_excel_run.UNKNOWN


def prepare(folder: Path, root: Path) -> None:
    """An empty evidence folder. Only a folder under test-results/ is emptied."""
    scratch = (root / "test-results").resolve()
    folder = folder.resolve()
    if folder.exists() and any(folder.iterdir()):
        if scratch not in folder.parents:
            raise RunError(f"{folder} is not empty, and only a folder under {scratch} is "
                           "emptied: choose an empty or new folder")
        shutil.rmtree(folder)
    folder.mkdir(parents=True, exist_ok=True)


def quoted(text: str) -> str:
    """A PowerShell single-quoted literal."""
    return "'" + text.replace("'", "''") + "'"


def powershell_script(workbook: Path, folder: Path, fixtures: Path,
                      entry_points: Sequence[str], probe: str, enable_timeout: int,
                      quit_wait: int = QUIT_WAIT, set_low: bool = True) -> str:
    """Open the workbook read-only, wait until its macros run, run each certification
    entry point (``Module.Procedure``) in order, close without saving, quit. Every
    entry point runs even when an earlier one fails, so each suite leaves its logs; the
    first failure is reported. Each name is qualified with the workbook's name (``$prefix``),
    which lets Application.Run reach an Option Private Module module (HB-03). Once Excel
    has started it prints its version, build, folder and AutomationSecurity as found,
    for the host record. With ``set_low`` it then sets AutomationSecurity to
    msoAutomationSecurityLow on that instance, before Workbooks.Open, and prints the
    value it reads back (EXCEL-AUTOMATION-SECURITY-SET=), so the macros run with no
    click; without it, it sets nothing, and when the workbook opens with macros
    disabled (HB-02) a person enables them with Enable Content, without reopening it
    (HB-04). Every COM object it creates is held in a variable
    and released before it waits for Excel to exit; a workbook a suite left open is
    closed without saving first, and their number is printed as EXCEL-LEFT-OPEN=. It records the process id of that instance, from
    its window, and the process start time. After Quit it waits up to ``quit_wait``
    seconds for that process to exit, then ends it, but only while its name is EXCEL
    and its start time is the one recorded, so that a process that reuses the id is
    never touched; it prints EXCEL-QUIT= with the result (QUIT_RESULTS) and, when the
    result is known, EXCEL-QUIT-SECONDS= with the seconds since Quit was called. Its exit
    code says how the run ended (OUTCOME_BY_EXIT)."""
    low = (f"""    # Macros enabled for this instance only, before the workbook opens: the
    # setting is not saved, and this instance is quit at the end of the run.
    $excel.AutomationSecurity = {AUTOMATION_SECURITY_LOW}
    Write-Output ("EXCEL-AUTOMATION-SECURITY-SET=" + [int]$excel.AutomationSecurity)
""" if set_low else "")
    calls = "\n".join(
        f"""        try {{
            [void]$excel.Run($prefix + {quoted(entry)}, $evidence, $fixtures)
        }} catch {{
            if (-not $failure) {{ $failure = {quoted(entry + ": ")} + $_.Exception.Message }}
        }}""" for entry in entry_points)
    return f"""$ErrorActionPreference = 'Stop'
# Progress records would reach the caller as CLIXML on standard error.
$ProgressPreference = 'SilentlyContinue'
$workbookPath = {quoted(str(workbook))}
$evidence = {quoted(str(folder))}
$fixtures = {quoted(str(fixtures))}
$excel = $null
$workbooks = $null
$book = $null
$session = $null
$failure = $null
$stopped = $null
$excelId = $null
$excelStart = $null
$sinceQuit = $null
try {{
    $excel = New-Object -ComObject Excel.Application
    # The process of this instance, from its window, and when it started: after
    # Quit, only a process with this id, name and start time is ever ended.
    try {{
        if (-not ('ExcelRunWindow' -as [type])) {{
            Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class ExcelRunWindow {{
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
}}
'@
        }}
        [uint32]$windowProcess = 0
        $window = [IntPtr][int64]$excel.Hwnd
        [void][ExcelRunWindow]::GetWindowThreadProcessId($window, [ref]$windowProcess)
        if ($windowProcess -ne 0) {{
            $excelStart = (Get-Process -Id ([int]$windowProcess)).StartTime
            $excelId = [int]$windowProcess
        }}
    }} catch {{
        $excelId = $null
        $excelStart = $null
    }}
    # For the host record: the macro setting this instance started with.
    Write-Output ("EXCEL-VERSION=" + $excel.Version)
    Write-Output ("EXCEL-BUILD=" + $excel.Build)
    Write-Output ("EXCEL-PATH=" + $excel.Path)
    Write-Output ("EXCEL-AUTOMATION-SECURITY=" + [int]$excel.AutomationSecurity)
{low}    $excel.Visible = $true
    $excel.DisplayAlerts = $false
    # Every COM object the script creates is held in a variable and released in the
    # finally block: a reference left to the collection keeps Excel alive after Quit.
    $workbooks = $excel.Workbooks
    # UpdateLinks 0, ReadOnly: the workbook on disk stays the build.
    $book = $workbooks.Open($workbookPath, 0, $true)
    # An add-in has no window to activate and its sheets stay hidden: a blank
    # workbook, closed without saving, gives the suites the active workbook that a
    # user of the add-in has.
    if ($book.IsAddin) {{
        $session = $workbooks.Add()
    }} else {{
        [void]$book.Activate()
    }}
    $prefix = "'" + $book.Name.Replace("'", "''") + "'!"
    # Wait until the workbook's macros run: at once where Excel enables them, or
    # after a person clicks Enable Content. The probe only reads harness state.
    $deadline = (Get-Date).AddSeconds({enable_timeout})
    $enabled = $false
    while (-not $enabled) {{
        try {{
            [void]$excel.Run($prefix + {quoted(probe)})
            $enabled = $true
        }} catch {{
            if ((Get-Date) -gt $deadline) {{ break }}
            Start-Sleep -Seconds 2
        }}
    }}
    if (-not $enabled) {{
        $failure = "NOT-ENABLED"
    }} else {{
{calls}
    }}
}} catch {{
    # Excel did not start, or the run stopped before the certification ended.
    $stopped = if ($null -eq $excel) {{ "UNAVAILABLE" }} else {{ "INCOMPLETE" }}
    $failure = $_.Exception.Message
}} finally {{
    $started = $null -ne $excel
    try {{
        if ($null -ne $session) {{
            $session.Close($false)
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($session)
            $session = $null
        }}
        if ($null -ne $book) {{
            $book.Close($false)
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)
            $book = $null
        }}
        if ($null -ne $workbooks) {{
            # A workbook still open here was left by a suite: it is counted, then
            # closed without saving, so that none keeps Excel from exiting. An add-in
            # is not in the collection, and Excel started by automation opens no
            # startup workbook. A failed close does not stop the run from quitting.
            $left = 0
            while ($workbooks.Count -gt 0 -and $left -lt {LEFT_OPEN_LIMIT}) {{
                $item = $workbooks.Item(1)
                $left = $left + 1
                try {{ $item.Close($false) }} catch {{ }} finally {{
                    [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($item)
                    $item = $null
                }}
            }}
            Write-Output ("EXCEL-LEFT-OPEN=" + $left)
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($workbooks)
            $workbooks = $null
        }}
        if ($null -ne $excel) {{
            $sinceQuit = [System.Diagnostics.Stopwatch]::StartNew()
            # A suite may have changed it; Quit must not stop on a prompt.
            $excel.DisplayAlerts = $false
            $excel.Quit()
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
            $excel = $null
        }}
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        [GC]::Collect()
    }} finally {{
        # Runs even when closing failed. The instance this script started has
        # {quit_wait} s to exit; past that its process is ended, but only while the
        # process with its id still has its name and its start time.
        $quit = "UNKNOWN"
        if ($null -ne $excelId -and $null -ne $excelStart) {{
            try {{
                $process = Get-Process -Id $excelId -ErrorAction SilentlyContinue
                if ($null -eq $process -or $process.WaitForExit({quit_wait * 1000})) {{
                    $quit = "EXITED"
                }} else {{
                    $process.Refresh()
                    if ($process.ProcessName -ne 'EXCEL' -or $process.StartTime -ne $excelStart) {{
                        # Another process has the id now: this instance exited.
                        $quit = "EXITED"
                    }} else {{
                        try {{ Stop-Process -InputObject $process -Force }} catch {{ }}
                        $ended = $process.WaitForExit({STOP_WAIT * 1000})
                        $quit = if ($ended) {{ "STOPPED" }} else {{ "SURVIVED" }}
                    }}
                }}
            }} catch {{
                $quit = "UNKNOWN"
            }}
        }}
        if ($started) {{ Write-Output ("EXCEL-QUIT=" + $quit) }}
        if ($null -ne $sinceQuit -and $quit -ne "UNKNOWN") {{
            # A period as the decimal separator, whatever the regional settings.
            $seconds = $sinceQuit.Elapsed.TotalSeconds.ToString(
                '0.0', [System.Globalization.CultureInfo]::InvariantCulture)
            Write-Output ("EXCEL-QUIT-SECONDS=" + $seconds)
        }}
    }}
}}
if ($failure -eq "NOT-ENABLED") {{
    Write-Output "EXCEL-RUN=NOT-ENABLED"
    exit 4
}}
if ($stopped -eq "UNAVAILABLE") {{
    Write-Output "EXCEL-RUN=UNAVAILABLE; $failure"
    exit 5
}}
if ($stopped) {{
    Write-Output "EXCEL-RUN=INCOMPLETE; $failure"
    exit 6
}}
if ($failure) {{
    Write-Output "EXCEL-RUN=ERROR; $failure"
    exit 3
}}
Write-Output "EXCEL-RUN=DONE"
"""


def entry_points(policy: check_excel_run.Policy) -> list[str]:
    """The certification entry point of the example suite, then of each project suite,
    as ``Module.Procedure``."""
    return [f"{Path(policy.suite_source).stem}.{policy.entry_point}",
            *(f"{Path(item.source).stem}.{item.entry_point}" for item in policy.project_suites)]


def encoded(script: str) -> str:
    """The script as -EncodedCommand takes it: Base64 of UTF-16LE."""
    return base64.b64encode(script.encode("utf-16-le")).decode("ascii")


def run_excel(script: str, timeout: int) -> tuple[int, str]:
    command = ["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand",
               encoded(script)]
    try:
        completed = subprocess.run(command, capture_output=True, text=True, timeout=timeout,
                                   check=False)
    except subprocess.TimeoutExpired as error:
        printed = error.stdout or ""
        raise ExcelStopped(f"Excel did not finish within {timeout} s; close it, check for a "
                           "dialog, then run TEST_Harness.ResetTests if it reports recovery",
                           "EXECUTION_TIMEOUT",
                           printed.decode(errors="replace") if isinstance(printed, bytes)
                           else printed) from error
    except OSError as error:
        raise ExcelStopped(f"PowerShell could not be started: {error}", "UNAVAILABLE") \
            from error
    return completed.returncode, (completed.stdout + completed.stderr).strip()


# The exit code of the PowerShell script when the macros were never enabled.
NOT_ENABLED = 4
# The outcome of the host record for each exit code of the PowerShell script:
# every entry point returned, one raised, the macros were never enabled, Excel
# did not start, or the run stopped before its end. Any other code is INCOMPLETE.
OUTCOME_BY_EXIT = {0: "PASS", 3: "FAIL", NOT_ENABLED: "NOT_ENABLED", 5: "UNAVAILABLE",
                   6: "INCOMPLETE"}
ENABLE_HINT = ("Excel opens the workbook now. If it shows a yellow bar SECURITY WARNING, "
               "Macros have been disabled, click Enable Content (or File > Info > Enable "
               "Content > Enable All Content). Change nothing else, and leave Excel alone "
               "until it closes.")
ADD_IN_HINT = ("Excel opens the add-in now. If it shows a Microsoft Excel Security Notice, "
               "click Enable Macros. Change nothing else, and leave Excel alone until it "
               "closes.")
LOW_HINT = ("Excel opens the {kind} now, with macros enabled for this run only "
            "(AutomationSecurity=Low on the Excel instance it started): no click is needed. "
            "Leave Excel alone until it closes.")


def record(root: Path, folder: Path, timeout: int, enable_timeout: int = 300,
           operator: str | None = None, add_in: bool = False,
           keep_automation_security: bool = False) -> int:
    policy = check_excel_run.working_policy(root)
    workbook = root / (ADD_IN if add_in else WORKBOOK)
    built = build_workbook.build(root, check_excel_run.REBUILT_CONFIGURATION, workbook,
                                 add_in=add_in)
    print(f"built {workbook}: commit {built.commit}")
    if not built.clean:
        raise RunError("the checkout has local changes, so the build is not evidence-grade: "
                       "commit or remove them, or use a clean clone")
    prepare(folder, root)
    probe = f"{Path(policy.harness).stem}.LastResult"
    script = powershell_script(workbook, folder.resolve(), (root / FIXTURES).resolve(),
                               entry_points(policy), probe, enable_timeout,
                               set_low=not keep_automation_security)
    print(f"running {', '.join(entry_points(policy))} in Excel ...")
    if keep_automation_security:
        print(ADD_IN_HINT if add_in else ENABLE_HINT)
    else:
        print(LOW_HINT.format(kind="add-in" if add_in else "workbook"))
    host = {"operator": operator or getpass.getuser(), "started": now(),
            "references": "; ".join(built_references()),
            "compile": check_excel_run.COMPILE_ON_DEMAND}
    if keep_automation_security:
        # The run sets no macro setting: the field stays empty.
        host["automation_security_set"] = ""
    stopped: ExcelStopped | None = None
    try:
        code, output = run_excel(script, timeout)
    except ExcelStopped as error:
        code, output, stopped = -1, error.output, error
    host["finished"] = now()
    if output:
        print(output)
    host["outcome"] = stopped.outcome if stopped else OUTCOME_BY_EXIT.get(code, "INCOMPLETE")
    host.update(excel_host(output), windows=windows_found())
    # Written however the run ended, so that a run that stopped early is recorded.
    (folder / policy.host).write_text(host_record(host), encoding="utf-8")
    print(f"{policy.host}: outcome={host['outcome']}")
    quit_result = excel_quit(output)
    quit_lines = [quit_line(quit_result), exit_line(quit_seconds(output))]
    print("\n".join(quit_lines))
    if stopped:
        raise stopped
    if code == NOT_ENABLED:
        raise RunError(f"the workbook's macros were not enabled within {enable_timeout} s, so "
                       "nothing ran: " + ("run the command again and click Enable Content in "
                                          "Excel" if keep_automation_security else
                                          "see automation_security_set in "
                                          f"{policy.host}, and whether a policy disables "
                                          "the macros"))
    if code not in (0, 3):
        raise RunError(f"PowerShell or Excel failed (exit {code}, outcome "
                       f"{host['outcome']}); see the output above")
    # Flushed, so that the line is seen before the wait and not after it.
    print("checking the evidence: it rebuilds the commit and compares the "
          f"{'add-in' if add_in else 'workbook'}, and prints nothing until it ends ...",
          flush=True)
    started = time.perf_counter()
    evidence = check_excel_run.check(root, built.commit, folder, workbook, require_binding=True)
    checked = check_line(time.perf_counter() - started)
    print(checked)
    report = check_excel_run.report(built.commit, evidence)
    print(report)
    saved = folder.parent / f"{folder.name}-report.txt"
    saved.write_text(with_host_lines(report, [*quit_lines, checked]) + "\n", encoding="utf-8")
    print(f"report saved to {saved}")
    return 1 if evidence.findings else 0


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=(__doc__ or "").splitlines()[0])
    parser.add_argument("--evidence", type=Path, default=None,
                        help=f"the evidence folder (default: {DEFAULT_EVIDENCE.as_posix()})")
    parser.add_argument("--timeout", type=int, default=600,
                        help="seconds to wait for Excel in all (default: 600)")
    parser.add_argument("--enable-timeout", type=int, default=300,
                        help="seconds to wait until the macros run, as for Enable Content "
                             "with --keep-automation-security (default: 300)")
    parser.add_argument("--operator", default=None,
                        help="who runs it, for the host record (default: the Windows user)")
    parser.add_argument("--add-in", action="store_true",
                        help="build and run the development add-in (.xlam) instead of the "
                             "development workbook, so that the worksheet suites call the "
                             "functions from another workbook without a prefix")
    parser.add_argument("--keep-automation-security", action="store_true",
                        help="keep the AutomationSecurity Excel starts with instead of "
                             "setting it to Low on the run's own instance; where Excel then "
                             "opens the workbook with macros disabled, click Enable Content")
    parser.add_argument("--root", type=Path, default=ROOT)
    args = parser.parse_args(argv)
    if args.enable_timeout >= args.timeout:
        parser.error("--enable-timeout must be shorter than --timeout")
    if os.name != "nt":
        print("excel-run: SKIP (needs Windows with Excel; this records no evidence)")
        return 2
    root = args.root.resolve()
    folder = args.evidence if args.evidence is not None else root / DEFAULT_EVIDENCE
    try:
        return record(root, folder, args.timeout, args.enable_timeout, args.operator,
                      args.add_in, args.keep_automation_security)
    except (RunError, build_workbook.BuildError, check_excel_run.PolicyError, OSError) as error:
        print(f"FAIL: {error}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
