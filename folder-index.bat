@echo off
rem ==========================================================================
rem  Folder Index launcher
rem  Copy this file into any folder and double-click it: it builds the file
rem  index for the folder it is in (with all subfolders).
rem
rem  Optional arguments (for use from a console):
rem    folder-index.bat live            - skip the menu, start live mode
rem    folder-index.bat static          - skip the menu, write the HTML file
rem    any further arguments are passed to folder_index.py, e.g.
rem    folder-index.bat static --no-browser -x .git
rem ==========================================================================
setlocal

rem Path to the script. Change it if you move folder_index.py.
set "SCRIPT=C:\Users\abubnov\Documents\Projects\Agil\AI 4 AGI\folder-index\folder_index.py"

rem The folder this .bat file is in ("." avoids the trailing-backslash quote problem).
set "DATA=%~dp0."
title Folder Index - %~dp0

if not exist "%SCRIPT%" (
    echo [ERROR] Script not found:
    echo         %SCRIPT%
    echo         Edit the SCRIPT line at the top of this file.
    pause
    exit /b 1
)

rem Find Python: "python" first, then the "py" launcher.
set "PY="
where python >nul 2>nul && set "PY=python"
if not defined PY where py >nul 2>nul && set "PY=py -3"
if not defined PY (
    echo [ERROR] Python was not found. Install it from https://www.python.org/downloads/
    pause
    exit /b 1
)

set "MODE=%~1"
set "EXTRA=%2 %3 %4 %5 %6 %7 %8 %9"
if /i "%MODE%"=="live" goto live
if /i "%MODE%"=="static" goto static

echo.
echo   Folder Index for: %~dp0
echo.
echo   [1] Live mode   - files open in their apps, folders in Explorer
echo                     (keep this window open while you use the page)
echo   [2] Static file - writes an HTML file into this folder that you can share
echo.
choice /c 12 /n /t 15 /d 1 /m "  Choose 1 or 2 (live mode starts in 15 seconds): "
if errorlevel 2 goto static

:live
echo.
%PY% "%SCRIPT%" "%DATA%" --serve -x "%~nx0" -x "*-file-index.html" %EXTRA%
if errorlevel 1 pause
exit /b

:static
echo.
pushd "%DATA%"
%PY% "%SCRIPT%" "%DATA%" -x "%~nx0" -x "*-file-index.html" %EXTRA%
set "RC=%errorlevel%"
popd
if not "%RC%"=="0" (pause & exit /b %RC%)
timeout /t 5 >nul 2>nul
exit /b 0
