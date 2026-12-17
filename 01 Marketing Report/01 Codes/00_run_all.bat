@echo off
rem ============================================================
rem  Runs all Marketing Report steps in order: 01 -> 02 -> 03
rem  (unzip from server, update report + PDF, send to Telegram)
rem  Keep this .bat in the same folder as the .py files.
rem
rem  Double-click:              runs and waits for Enter at the end
rem  00_run_all.bat auto        for Task Scheduler (no waiting)
rem  Logs: 01 Codes\00_Logs\run_all_log.txt
rem ============================================================
setlocal
chcp 65001 >nul
title Marketing Report - all steps
cd /d "%~dp0"

set "AUTO="
if /i "%~1"=="auto" set "AUTO=1"

set "SCRIPT=%~dp000_run_all.py"
if not exist "%SCRIPT%" (
    echo ERROR: 00_run_all.py not found in %~dp0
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
    goto :end_error
)

%PY% "%SCRIPT%" --no-pause
set "RC=%errorlevel%"

echo.
if "%RC%"=="0" (
    echo ALL DONE.
) else (
    echo Finished with errors. See 00_Logs\run_all_log.txt
)
if not defined AUTO pause
exit /b %RC%

:end_error
if not defined AUTO pause
exit /b 1
