@echo off
rem Double-click once on a new Windows PC. Installs what Black Horse Print needs, then tests it.
rem NOT YET TESTED on a real Windows PC. If a step fails, the window stays open: copy the text and send it on.
setlocal
cd /d "%~dp0"
where winget >nul 2>nul || (echo This PC does not have "winget" ^(the Windows installer tool^). Update "App Installer" from the Microsoft Store, then run this file again. & goto :fail)

echo.
echo == 1 of 5: Python
py -3 --version >nul 2>nul || winget install -e --id Python.Python.3.12 --accept-package-agreements --accept-source-agreements
set "PYCMD=py -3"
py -3 --version >nul 2>nul || set "PYCMD=%LocalAppData%\Programs\Python\Python312\python.exe"

echo.
echo == 2 of 5: LibreOffice
if not exist "%ProgramFiles%\LibreOffice\program\soffice.exe" winget install -e --id TheDocumentFoundation.LibreOffice --accept-package-agreements --accept-source-agreements

echo.
echo == 3 of 5: PDF libraries (MSYS2 and Pango)
if not exist "C:\msys64\usr\bin\bash.exe" winget install -e --id MSYS2.MSYS2 --accept-package-agreements --accept-source-agreements
if not exist "C:\msys64\usr\bin\bash.exe" (echo MSYS2 did not install to C:\msys64. & goto :fail)
if not exist "C:\msys64\mingw64\bin\libpango-1.0-0.dll" C:\msys64\usr\bin\bash.exe -lc "pacman -S --noconfirm --needed mingw-w64-x86_64-pango"
if not exist "C:\msys64\mingw64\bin\libpango-1.0-0.dll" (echo The Pango library did not install. & goto :fail)
set "WEASYPRINT_DLL_DIRECTORIES=C:\msys64\mingw64\bin"

echo.
echo == 4 of 5: Setting up the tool
%PYCMD% -m venv .venv || goto :fail
.venv\Scripts\python -m pip install --quiet --upgrade pip
.venv\Scripts\python -m pip install --quiet weasyprint==70.0 pyxlsb==1.0.11 openpyxl==3.1.5 python-docx==1.2.0 pymupdf fonttools pillow || goto :fail

echo.
echo == 5 of 5: Testing
.venv\Scripts\python bhprint.py --selftest || goto :fail

echo.
echo All set. From now on, double-click "Black Horse Print.bat" to start.
pause
exit /b 0

:fail
echo.
echo Set-up did not finish. Select the text in this window, copy it, and send it to the person who looks after your computer.
pause
exit /b 1
