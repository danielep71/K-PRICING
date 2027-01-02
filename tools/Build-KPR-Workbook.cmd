@echo off
setlocal EnableExtensions
rem Build the development workbook and add-in of the checked-out commit, then open the
rem workbook in Excel.
rem Runs tools\devbuild\launcher.py build from the checkout this file sits in. It needs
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

rem With a folder dropped on this file, or given as its argument, its modules replace the
rem repository's in the build, which is then marked NOT evidence-grade.
set "OVERRIDE=%~1"

echo K-PRICING build
echo   Checkout: %CD%
if defined OVERRIDE (
    echo   Modules from: "%OVERRIDE%"
    echo.
    python tools\devbuild\launcher.py build --override "%OVERRIDE%"
) else (
    echo.
    python tools\devbuild\launcher.py build
)
set "RC=%ERRORLEVEL%"

echo.
if "%RC%"=="0" (
    echo DONE: the workbook and the add-in are in test-results\build.
    echo Opening test-results\build\K-PRICING-development.xlsm in Excel.
) else if "%RC%"=="2" (
    echo SKIPPED: this needs Windows with Excel.
) else (
    echo FAILED: exit code %RC%. The lines above say why.
)
echo.
pause
rem Last: open the built workbook, only after a build that passed.
if "%RC%"=="0" start "" "test-results\build\K-PRICING-development.xlsm"
exit /b %RC%
