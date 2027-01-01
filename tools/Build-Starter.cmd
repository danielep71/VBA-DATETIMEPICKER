@echo off
setlocal EnableExtensions
set "REPO_ROOT=%~dp0.."
cd /d "%REPO_ROOT%"

set "SCRIPT=%~dp0Build-Addin.ps1"

if not exist "%SCRIPT%" (
    echo ERROR: PowerShell script not found:
    echo   %SCRIPT%
    exit /b 1
)

rem Builds the starter workbook of the checked-out commit: production source, the
rem documented ThisWorkbook code and one "Start here" sheet, without the demo, the
rem regression harness or the Ribbon. Reopens it in Excel, checks it by automation
rem and writes an evidence folder next to the checkout (Build-Addin.ps1 -Starter).
rem See tools\README.md. Extra arguments are passed to the script, for example
rem -PackageName DATETIMEPICKER-starter-v1.4.0.xlsm or -AllowDirty.
echo Starter workbook build and package check of the checked-out commit
echo Close other Excel work first. Nothing is asked.
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" -Starter %*
exit /b %ERRORLEVEL%
