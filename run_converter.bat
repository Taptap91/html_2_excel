@echo off
rem Double-click this file (Windows) to start Website to Excel.

cd /d "%~dp0"

set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (
    where python >nul 2>nul && set "PY=python"
)

rem Start the app with no console window. Closing the app ends its process.
set "PYW=pythonw"
if "%PY%"=="py -3" set "PYW=pyw -3"
start "" %PYW% app.py
exit /b 0
