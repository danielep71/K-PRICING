@echo off
setlocal EnableExtensions
rem Check out a branch by fast-forward, then record and check its Excel run in both forms.
rem Runs tools\devbuild\launcher.py verify from the checkout this file sits in. It needs
rem Python 3.11 or later on PATH, and no administrator rights, no Trust access to the VBA
rem project object model and no change to the PowerShell execution policy.
cd /d "%~dp0.."

where python >nul 2>nul
if errorlevel 1 (
    echo FAIL: Python is not on PATH. Install Python 3.11 or later for your user, then run
    echo this file again.
    echo.
    pause
    exit /b 1
)

rem The branch is the argument; without one, it is asked for, and Enter keeps the branch
rem checked out now.
set "BRANCH=%~1"
if not defined BRANCH set /p "BRANCH=Branch to verify [the one checked out now]: "

echo.
echo K-PRICING branch verification
echo   Checkout: %CD%
if defined BRANCH (
    echo   Branch: "%BRANCH%"
    echo Enable the macros when Excel asks, change nothing else, and wait for the VERDICT line.
    echo.
    python tools\devbuild\launcher.py verify "%BRANCH%"
) else (
    echo   Branch: the one checked out now
    echo Enable the macros when Excel asks, change nothing else, and wait for the VERDICT line.
    echo.
    python tools\devbuild\launcher.py verify
)
set "RC=%ERRORLEVEL%"

echo.
if "%RC%"=="0" (
    echo PASS: both forms passed; the summary is test-results\verify-summary.txt.
) else if "%RC%"=="2" (
    echo SKIPPED: this needs Windows with Excel.
) else (
    echo FAILED: exit code %RC%. The lines above say why.
)
echo.
pause
exit /b %RC%
