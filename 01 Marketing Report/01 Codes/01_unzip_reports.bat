@echo off
rem ============================================================
rem  Runs 01_unzip_reports.py (unzip 1C marketing reports).
rem  Keep this .bat file in the same folder as the .py file.
rem  Double-click to run. Extra options are passed to the script,
rem  e.g.:  01_unzip_reports.bat --force
rem ============================================================
setlocal
chcp 65001 >nul
title Unzip 1C marketing reports
cd /d "%~dp0"

set "SCRIPT=%~dp001_unzip_reports.py"
if not exist "%SCRIPT%" (
    echo ERROR: 01_unzip_reports.py not found in %~dp0
    echo Put this .bat file in the same folder as the .py file.
    goto :end_error
)

rem Find Python: first the "py" launcher, then "python"
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (
    where python >nul 2>nul && set "PY=python"
)
if not defined PY (
    echo ERROR: Python is not installed or not in PATH.
    echo Install it from https://www.python.org/downloads/
    echo and tick "Add python.exe to PATH" during installation.
    goto :end_error
)

%PY% "%SCRIPT%" --no-pause %*
set "RC=%errorlevel%"

echo.
if "%RC%"=="0" (
    echo Done. Everything was unzipped successfully.
) else (
    echo Finished with errors. Details are in unzip_log.txt next to the script.
)
echo.
pause
exit /b %RC%

:end_error
echo.
pause
exit /b 1
