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

rem Builds the add-in package of the checked-out commit with its Ribbon, reopens
rem it in Excel, checks it by automation and writes an evidence folder next to
rem the checkout. See tools\README.md. Extra arguments are passed to the script,
rem for example -PackageName DATETIMEPICKER.v1.2.3.xlam, -AllowDirty, or
rem -RibbonCheck to also answer questions about the Ribbon icons.
echo Add-in build and package check of the checked-out commit
echo Close other Excel work first. Nothing is asked (-RibbonCheck asks about the icons).
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" %*
set "CODE=%ERRORLEVEL%"
if defined PAUSE_AT_END (
    echo.
    pause
)
exit /b %CODE%
