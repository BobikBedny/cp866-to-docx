@echo off
setlocal
cd /d "%~dp0"

set "PY=py -3-64"
%PY% -c "import sys" >nul 2>&1
if errorlevel 1 set "PY=python"

%PY% -c "import sys, struct; sys.exit(0 if struct.calcsize('P') == 8 and sys.version_info >= (3, 9) else 1)"
if errorlevel 1 goto nopython

if not exist cp866-to-docx.py goto nosource
if not exist app.ico goto noicon

echo [1/3] Creating virtual environment...
if not exist .venv\Scripts\python.exe %PY% -m venv .venv
if errorlevel 1 goto fail

echo [2/3] Installing packages...
.venv\Scripts\python.exe -m pip install --upgrade pip
.venv\Scripts\python.exe -m pip install python-docx pymorphy3 pymorphy3-dicts-ru pywin32 pyinstaller
if errorlevel 1 goto fail

echo [3/3] Building exe...
.venv\Scripts\python.exe -m PyInstaller --noconfirm --clean --onefile --windowed --name cp866-to-docx --icon app.ico --collect-all pymorphy3 --collect-all pymorphy3_dicts_ru --collect-data docx --hidden-import win32com.client cp866-to-docx.py
if errorlevel 1 goto fail

echo.
echo Done: %~dp0dist\CP866-to-DOCX.exe
pause
exit /b 0

:nopython
echo ERROR: Python 3.9+ 64-bit not found. Install it from python.org
echo and enable "Add python.exe to PATH".
pause
exit /b 1

:nosource
echo ERROR: cp866-to-docx.py must be in the same folder as this bat file.
pause
exit /b 1

:noicon
echo ERROR: app.ico must be in the same folder as this bat file.
pause
exit /b 1

:fail
echo.
echo ERROR: build failed, see messages above.
pause
exit /b 1
