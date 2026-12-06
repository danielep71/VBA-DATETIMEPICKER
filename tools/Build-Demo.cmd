@echo off
setlocal EnableExtensions
set "REPO_ROOT=%~dp0.."
cd /d "%REPO_ROOT%"

set "SCRIPT=%~dp0Build-Addin.ps1"

rem Nothing is read from the console unless -RibbonCheck is given: then the
rem window waits for a key at the end, so the answers and verdict stay visible.
set "PAUSE_AT_END="
for %%A in (%*) do if /i "%%~A"=="-RibbonCheck" set "PAUSE_AT_END=1"

if not exist "%SCRIPT%" (
    echo ERROR: PowerShell script not found:
    echo   %SCRIPT%
    if defined PAUSE_AT_END pause
    exit /b 1
)

rem Builds the demo workbook of the checked-out commit with its Ribbon, its demo
rem sheet and a Start sheet, reopens it in Excel, checks it by automation and
rem writes an evidence folder next to the checkout (Build-Addin.ps1 -Demo). See
rem tools\README.md. Extra arguments are passed to the script, for example
rem -PackageName DATETIMEPICKER-demo-v1.2.3.xlsm, -AllowDirty, or -RibbonCheck
rem to also answer questions about the Ribbon icons.
echo Demo workbook build and package check of the checked-out commit
echo Close other Excel work first. Nothing is asked (-RibbonCheck asks about the icons).
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" -Demo %*
set "CODE=%ERRORLEVEL%"
if defined PAUSE_AT_END (
    echo.
    pause
)
exit /b %CODE%
