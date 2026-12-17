@echo off
rem ============================================================
rem  Runs 02_refresh_and_pdf.py:
rem  opens the newest report, Refresh All, saves, makes a PDF.
rem  Keep this .bat file in the same folder as the .py file.
rem  Double-click to run. Extra options are passed to the script,
rem  e.g.:  02_refresh_and_pdf.bat --date 16.12.2026
rem ============================================================
setlocal
chcp 65001 >nul
title Refresh marketing report and make PDF
cd /d "%~dp0"

set "SCRIPT=%~dp002_refresh_and_pdf.py"
if not exist "%SCRIPT%" (
    echo ERROR: 02_refresh_and_pdf.py not found in %~dp0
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

rem The script needs the pywin32 package to control Excel - install it once
%PY% -c "import win32com.client" >nul 2>nul
if errorlevel 1 (
    echo Installing pywin32 ^(needed to control Excel^) ...
    %PY% -m pip install --user pywin32
    %PY% -c "import win32com.client" >nul 2>nul
    if errorlevel 1 (
        echo ERROR: could not install pywin32. Run this in a command window:
        echo    py -m pip install pywin32
        goto :end_error
    )
)

%PY% "%SCRIPT%" --no-pause %*
set "RC=%errorlevel%"

echo.
if "%RC%"=="0" (
    echo Done. Report refreshed, saved and PDF created.
) else (
    echo Finished with errors. Details are in refresh_pdf_log.txt next to the script.
)
echo.
pause
exit /b %RC%

:end_error
echo.
pause
exit /b 1
