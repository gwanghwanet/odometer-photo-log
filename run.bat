@echo off
rem Odometer Photo Log launcher: starts the local server and opens the page in your browser.
chcp 65001 >nul
title Odometer Photo Log
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
set PYTHONUTF8=1

where python >nul 2>nul
if not errorlevel 1 (
  python "app\server.py" %*
  goto done
)
where py >nul 2>nul
if not errorlevel 1 (
  py -3 "app\server.py" %*
  goto done
)
echo Python 3 is required. Install it from https://www.python.org/downloads/ and run this file again.
pause
exit /b 1

:done
if errorlevel 1 pause
