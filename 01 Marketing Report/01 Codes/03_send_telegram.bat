@echo off
rem ============================================================
rem  Runs 03_send_telegram.py:
rem  sends yesterday's PDF report to the Telegram channel.
rem  Keep this .bat file in the same folder as the .py file.
rem  Double-click to run. Extra options are passed to the script,
rem  e.g.:  03_send_telegram.bat --test
rem ============================================================
setlocal
chcp 65001 >nul
title Send marketing report to Telegram
cd /d "%~dp0"

set "SCRIPT=%~dp003_send_telegram.py"
if not exist "%SCRIPT%" (
    echo ERROR: 03_send_telegram.py not found in %~dp0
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
    echo Done. Report sent to Telegram.
) else (
    echo Finished with errors. Details are in telegram_log.txt next to the script.
)
echo.
pause
exit /b %RC%

:end_error
echo.
pause
exit /b 1
