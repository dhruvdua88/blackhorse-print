@echo off
rem Double-click to start Black Horse Print (Windows). Opens a page in your browser; close the page to stop.
cd /d "%~dp0"
set "PY=.venv\Scripts\python.exe"
if not exist "%PY%" (
  echo Black Horse Print is not set up on this PC yet. Double-click "Set up (run once).bat" first.
  pause
  exit /b 1
)
if exist "C:\msys64\mingw64\bin" set "WEASYPRINT_DLL_DIRECTORIES=C:\msys64\mingw64\bin"
"%PY%" bh_ui.py
if errorlevel 1 pause
