@echo off
setlocal
cd /d "%~dp0"

for /f "delims=" %%I in ('py -3 -c "import sys; print(sys.executable)" 2^>nul') do set "PYTHON_EXE=%%I"
if not defined PYTHON_EXE (
    echo Error: Python 3 with the py launcher is required.
    exit /b 1
)

"%PYTHON_EXE%" -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul
if errorlevel 1 (
    echo Error: Python 3.10 or newer is required. The py -3 interpreter is older.
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    "%PYTHON_EXE%" -m venv .venv
    if errorlevel 1 exit /b %errorlevel%
)

call ".venv\Scripts\activate.bat"
if errorlevel 1 exit /b %errorlevel%

python -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul
if errorlevel 1 (
    echo Error: the existing .venv uses Python older than 3.10.
    echo Remove .venv and rerun after installing Python 3.10 or newer.
    exit /b 1
)

python -m pip install --upgrade pip
if errorlevel 1 exit /b %errorlevel%

python -m pip install -r requirements.txt
if errorlevel 1 exit /b %errorlevel%

REM Something on this PC marks build\...\localpycs read-only, which makes PyInstaller --clean
REM fail with "Access is denied". Clear the attribute and the old build folder first.
if exist build attrib -R /S /D build\* >nul 2>&1
if exist build attrib -R build >nul 2>&1
if exist build rd /s /q build
python -m PyInstaller --noconfirm --clean --onefile --windowed --name OutlookTeamScanner --hidden-import pythoncom --hidden-import pywintypes --collect-submodules win32com main.py
if errorlevel 1 exit /b %errorlevel%

echo Portable app created under dist\OutlookTeamScanner.exe