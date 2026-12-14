@echo off
REM ============================================================
REM  IDS PH - DEA Logger (+ embedded NaviTool 2.0) - BUILD
REM  Standard build: venv + requirements + PyInstaller, built via
REM  %TEMP% (never in-place, so cloud-sync locks can't corrupt it),
REM  then the finished exe is copied to dist\ and launched so you
REM  can debug/test immediately. dist\ also collects every rollout
REM  file (install/uninstall scripts, version tag, config seed,
REM  offline admin-links fallback) so the whole folder is the
REM  copy-paste handout package for the shared drive.
REM ============================================================

setlocal EnableExtensions
cd /d "%~dp0"

REM --- Single-build lock: two builds at once (e.g. two sessions) corrupt dist\.
REM     A lock folder is held for the whole run; one older than 45 min is stale.
if /i "%~1"=="__inner" goto :inner
set "LOCKDIR=%TEMP%\dea_build.lock"
powershell -NoProfile -Command "if (Test-Path '%LOCKDIR%') { if ((Get-Item '%LOCKDIR%').LastWriteTime -lt (Get-Date).AddMinutes(-45)) { Remove-Item '%LOCKDIR%' -Recurse -Force } }" >nul 2>&1
mkdir "%LOCKDIR%" 2>nul
if errorlevel 1 (
    echo ERROR: another DEA build is already running ^(lock: %LOCKDIR%^).
    echo        Wait for it to finish, then run build again.
    exit /b 1
)
call "%~f0" __inner %*
set "BUILD_RC=%errorlevel%"
rmdir "%LOCKDIR%" 2>nul
exit /b %BUILD_RC%
:inner
REM Running DEA / its embedded Outlook scanner lock dist\ and outlook_scanner\build\ - close them first.
taskkill /F /IM IDS_DEA_Logger.exe >nul 2>&1
taskkill /F /IM "OutlookTeamScanner*" >nul 2>&1
ping -n 3 127.0.0.1 >nul

set "VENV_PY=%~dp0.venv\Scripts\python.exe"
set "BUILD_TMP=%TEMP%\dea_build_work"
set "DIST_TMP=%TEMP%\dea_build_dist"
set "EXE_NAME=IDS_DEA_Logger.exe"

echo.
echo [1/4] Checking Python...
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python was not found on PATH. Install Python 3.9+ from python.org
    echo        and make sure "Add python.exe to PATH" is checked during install.
    pause
    exit /b 1
)

echo.
echo [2/4] Ensuring venv (.venv) + requirements...
if not exist "%VENV_PY%" (
    echo       Creating .venv...
    python -m venv ".venv"
    if errorlevel 1 (
        echo ERROR: could not create .venv.
        pause
        exit /b 1
    )
)
"%VENV_PY%" -m pip install --upgrade pip >nul
"%VENV_PY%" -m pip install -r requirements.txt
if errorlevel 1 (
    echo ERROR: pip install failed. Check your internet connection.
    pause
    exit /b 1
)
echo       OK - dependencies installed in .venv.
REM RefQuery (sidebar search, Mikael only) is bundled from the RefQuery project
REM next to this one; without it the committed refquery\ copy is used.
"%VENV_PY%" "%~dp0refquery\sync_from_source.py"

echo.
echo [3/4] Building %EXE_NAME% via %TEMP% ...
echo       (matplotlib makes this take a few minutes and the exe large)
REM The Outlook scanner source lives in outlook_scanner\ (inside this project) and is rebuilt on
REM every DEA build, so the embedded scanner always matches the source. Its first build creates
REM outlook_scanner\.venv (needs Python 3.10+ via the py launcher) - one-time, takes a few minutes.
echo       Building the embedded Outlook scanner from outlook_scanner\ ...
if not exist "%~dp0build" mkdir "%~dp0build"
call "%~dp0outlook_scanner\build.bat" > "%TEMP%\dea_scanner_build.log" 2>&1
if errorlevel 1 (
    echo ERROR: the Outlook scanner build failed. Last lines of its log:
    powershell -NoProfile -Command "Get-Content -Tail 15 '%TEMP%\dea_scanner_build.log'"
    pause
    exit /b 1
)
copy /Y "%~dp0outlook_scanner\dist\OutlookTeamScanner.exe" "%~dp0build\OutlookTeamScanner.exe" >nul
if errorlevel 1 (
    echo ERROR: could not copy the built scanner into build\.
    pause
    exit /b 1
)
echo       OK - scanner embedded.
cd /d "%~dp0"
if not exist "%~dp0build\OutlookTeamScanner.exe" (
    echo ERROR: embedded Outlook scanner payload is missing.
    pause
    exit /b 1
)
if exist "%BUILD_TMP%" rmdir /S /Q "%BUILD_TMP%"
if exist "%DIST_TMP%" rmdir /S /Q "%DIST_TMP%"
"%VENV_PY%" -m PyInstaller --noconfirm --clean --onefile --windowed ^
    --name "IDS_DEA_Logger" ^
    --icon "%~dp0assets\icon.ico" ^
    --add-data "%~dp0assets\icon.ico;assets" ^
    --add-data "%~dp0admin_links.json;." ^
    --add-data "%~dp0build\OutlookTeamScanner.exe;outlook_payload" ^
    --workpath "%BUILD_TMP%" ^
    --distpath "%DIST_TMP%" ^
    --specpath "%BUILD_TMP%" ^
    --hidden-import client ^
    --hidden-import client.main_app ^
    --hidden-import client.outlook_preferences_dialog ^
    --hidden-import client.outlook_control ^
    --hidden-import client.admin_dashboard ^
    --hidden-import client.calendar_widget ^
    --hidden-import client.local_settings ^
    --hidden-import client.autocomplete ^
    --hidden-import client.autostart ^
    --hidden-import client.shortcuts ^
    --hidden-import client.tray ^
    --hidden-import client.hotkey ^
    --hidden-import client.personal_dashboard ^
    --hidden-import client.cutoff_summary_dialog ^
    --hidden-import client.admin_efficiency_dialog ^
    --hidden-import client.efficiency_view ^
    --hidden-import client.navigator_tab ^
    --hidden-import client.latest_details_tab ^
    --hidden-import client.link_generator_tab ^
    --paths "%~dp0refquery" ^
    --hidden-import client.refquery_bridge ^
    --hidden-import refquery ^
    --hidden-import app ^
    --hidden-import auth ^
    --hidden-import chunker ^
    --hidden-import document_parser ^
    --hidden-import indexer ^
    --hidden-import pst_parser ^
    --hidden-import query_log ^
    --hidden-import search_engine ^
    --hidden-import semantic_index ^
    --hidden-import ai_export ^
    --hidden-import docx ^
    --hidden-import xlrd ^
    --collect-all rank_bm25 ^
    --collect-all sklearn ^
    --collect-all extract_msg ^
    --collect-all RTFDE ^
    --hidden-import win32com.client ^
    --hidden-import pythoncom ^
    --hidden-import filler_tool ^
    --hidden-import filler_tool.app ^
    --hidden-import filler_tool.pdf_engine ^
    --hidden-import filler_tool.docx_engine ^
    --hidden-import filler_tool.package_engine ^
    --hidden-import filler_tool.package_workflow ^
    --hidden-import filler_tool.transmittal ^
    --hidden-import filler_tool.preview ^
    --hidden-import filler_tool.version ^
    --hidden-import filler_tool._build_info ^
    --hidden-import reportlab ^
    --hidden-import pypdf ^
    --collect-data reportlab ^
    --add-data "%~dp0filler_assets;filler_assets" ^
    --hidden-import tkinterdnd2 ^
    --hidden-import tkinterdnd2.TkinterDnD ^
    --add-data "%~dp0.venv\Lib\site-packages\tkinterdnd2\tkdnd;tkinterdnd2\tkdnd" ^
    --hidden-import shared ^
    --hidden-import shared.constants ^
    --hidden-import shared.config_manager ^
    --hidden-import shared.data_store ^
    --hidden-import shared.pathutils ^
    --hidden-import shared.applog ^
    --hidden-import pystray ^
    --hidden-import pystray._win32 ^
    --hidden-import PIL ^
    --hidden-import PIL._tkinter_finder ^
    --collect-submodules pystray ^
    --hidden-import matplotlib.backends.backend_tkagg ^
    --collect-data matplotlib ^
    --copy-metadata matplotlib ^
    dea_logger_entry.py

if errorlevel 1 (
    echo.
    echo BUILD FAILED. Scroll up for the PyInstaller error.
    pause
    exit /b 1
)

echo.
echo [4/4] Publishing to dist\ and launching...
REM The running exe locks its own file, so a rebuild cannot overwrite it
REM while it (or a previous debug launch) is still open - stop any such
REM instances first. This only touches IDS_DEA_Logger.exe test launches;
REM shared-drive log data is never affected.
taskkill /IM "%EXE_NAME%" /F >nul 2>&1
if not exist "dist" mkdir "dist"
copy /Y "%DIST_TMP%\%EXE_NAME%" "dist\%EXE_NAME%" >nul
if errorlevel 1 (
    echo ERROR: could not write dist\%EXE_NAME% - it is still locked by a
    echo        running copy. Close every IDS_DEA_Logger window including
    echo        its system tray icon, then re-run build.
    pause
    exit /b 1
)
REM The scanner ships inside IDS_DEA_Logger.exe and is unpacked to the
REM user's local app-data folder only when needed; keep the rollout folder
REM to one executable.
if exist "dist\OutlookTeamScanner.exe" del "dist\OutlookTeamScanner.exe" >nul 2>&1
rmdir /S /Q "%BUILD_TMP%" >nul 2>&1
rmdir /S /Q "%DIST_TMP%" >nul 2>&1
REM Stamp the release tag the app's auto-updater (and anyone rolling out)
REM reads to tell which build this is - copy it next to the exe on the
REM shared drive at rollout time.
"%VENV_PY%" -c "import sys; sys.path.insert(0, '.'); from shared.constants import APP_VERSION; open('dist/version.txt', 'w').write(APP_VERSION)"
if exist "dist\version.txt" (
    echo       OK - release tag written to dist\version.txt
)
REM Integrity manifest: the updater verifies the share exe
REM against this (size + SHA256) before swapping anything into place, so a
REM truncated/half-synced copy can never be installed. One line:
REM   <version>|<bytes>|<sha256>
"%VENV_PY%" -c "import sys, hashlib, os; sys.path.insert(0, '.'); from shared.constants import APP_VERSION; p = 'dist/IDS_DEA_Logger.exe'; f = open(p, 'rb'); h = hashlib.sha256(); [h.update(c) for c in iter(lambda: f.read(1048576), b'')]; f.close(); open('dist/manifest.txt', 'w').write(APP_VERSION + '|' + str(os.path.getsize(p)) + '|' + h.hexdigest().upper())"
if exist "dist\manifest.txt" (
    echo       OK - integrity manifest written to dist\manifest.txt
) else (
    echo ERROR: could not write dist\manifest.txt - installs would fall back
    echo        to size-only verification. Re-run build.
    pause
    exit /b 1
)
REM Stage the full rollout handout into dist\ so it can be copied to
REM the shared drive as-is (install.bat already resolves the exe,
REM config seed, and admin-links fallback from its own folder when no
REM dist\ subfolder sits next to it). The config seed is first-install
REM only - install.bat never overwrites a live shared config.
copy /Y "%~dp0install.bat" "dist\install.bat" >nul
copy /Y "%~dp0uninstall.bat" "dist\uninstall.bat" >nul
if exist "dist\repair.bat" del "dist\repair.bat" >nul 2>&1
REM The live shared folder is authoritative for the config and admin
REM links, so they are NEVER staged here - and any copies a previous
REM build left behind are removed so they can't be pasted over it.
if exist "dist\DEA_Config.xlsx" del "dist\DEA_Config.xlsx" >nul 2>&1
if exist "dist\admin_links.json" del "dist\admin_links.json" >nul 2>&1
echo       OK - dist\ now holds the safe handout only: exe + version.txt +
echo       manifest.txt + install.bat + uninstall.bat
echo       (never the live config/admin links)

echo.
echo ============================================================
echo  BUILD COMPLETE: dist\ is the rollout package (copy it whole
echo  to the shared drive; installed apps self-update from it).
echo  Launching the fresh exe now for debug/test...
echo ============================================================
start "" "%~dp0dist\%EXE_NAME%"
endlocal
