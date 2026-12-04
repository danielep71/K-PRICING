@echo off
setlocal EnableExtensions
rem Record and check the Excel run of the checked-out commit, as a workbook and as an add-in.
rem Runs tools\devbuild\launcher.py run from the checkout this file sits in. It needs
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

echo K-PRICING Excel run, workbook and add-in
echo   Checkout: %CD%
echo Enable the macros when Excel asks, change nothing else, and wait for the VERDICT line.
echo.
python tools\devbuild\launcher.py run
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
