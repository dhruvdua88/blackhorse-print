@echo off
rem Double-click to start Black Horse Print (Windows). Opens a page in your browser; close the page to stop.
cd /d "%~dp0"
set "PY=.venv\Scripts\python.exe"
if not exist "%PY%" (
  echo Python was not found. See README.md, "Windows setup".
  pause
  exit /b 1
)
"%PY%" bh_ui.py
if errorlevel 1 pause
