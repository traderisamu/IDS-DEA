"""
Silent auto-update from the shared dist folder.

At startup (background thread, short delay) the app reads version.txt next
to the staged IDS_DEA_Logger.exe on the shared drive and compares it with
its own APP_VERSION. When the staged build is newer it is downloaded to a
.pending file, a tiny updater .bat is written, and the app relaunches
itself through it: the bat waits for the old process to exit (Windows
cannot overwrite a running exe - exact PID match, abandoning after
~30s so a stuck handoff can never loop forever), swaps the new exe
in (keeping one .bak), and starts it again. A manual "Check for
Updates" runs the same path on demand. The handoff console is hidden;
the bat deletes itself either way, and stale .pending files are
cleaned at startup (see cleanup_stale_pending).

Safety rails, all deliberate:
- Never blocks launch, logging, or reminders; every failure (offline
  drive, missing/corrupt version.txt, bad download) silently keeps the
  current build.
- Never interrupts an edit: if any dialog is open, this launch is skipped
  and the update lands on a later launch.
- Only released builds update: source runs (not frozen) never touch this.
"""
import os
import re
import hashlib
import shutil
import subprocess
import sys
import threading
import time
import tkinter as tk

from shared import constants as C
from shared import pathutils
from shared.applog import get_logger

log = get_logger(__name__)

PENDING_SUFFIX = ".pending.exe"
BACKUP_SUFFIX = ".bak"
NOTICE_FILENAME = "updated_from.txt"
MANIFEST_FILENAME = "manifest.txt"
MIN_EXE_BYTES = 1024 * 1024
HASH_CHUNK = 1024 * 1024


def sha256_of(path):
    """Streaming SHA-256 of a file, upper-case hex (matches the manifest
    build.bat writes, so plain string comparison works)."""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(HASH_CHUNK), b""):
            h.update(chunk)
    return h.hexdigest().upper()


def _parse_manifest(text):
    """'<version>|<size>|<sha256>' lines -> {(maj,...): (size, sha)}.
    Anything malformed is ignored; an empty result just means 'no
    integrity data available', which callers treat as size-only."""
    entries = {}
    for line in (text or "").splitlines():
        parts = [p.strip() for p in line.split("|")]
        if len(parts) != 3:
            continue
        ver = _parse_version(parts[0])
        try:
            size = int(parts[1])
        except ValueError:
            continue
        sha = parts[2].upper()
        if ver is None or size <= 0 or len(sha) != 64:
            continue
        entries[ver] = (size, sha)
    return entries


def _release_folder(dist_folder=None):
    """Folder holding the staged release. An explicit `dist_folder` is used
    as given; otherwise the shared "dist" subfolder wins, and the legacy folder
    one level up is used only when "dist" has no readable version.txt."""
    if dist_folder:
        return pathutils.resolve_existing_dir(dist_folder)
    first = None
    for candidate in (C.UPDATE_DIST_FOLDER, C.UPDATE_FALLBACK_FOLDER):
        folder = pathutils.resolve_existing_dir(candidate)
        first = first or folder
        try:
            if os.path.isfile(os.path.join(folder, C.UPDATE_VERSION_FILENAME)):
                return folder
        except OSError:
            continue
    return first


def read_manifest(dist_folder=None):
    """Integrity table staged next to the share exe, or {} when the file
    is missing/offline/unreadable (older releases predate it)."""
    folder = _release_folder(dist_folder)
    try:
        path = os.path.join(folder, MANIFEST_FILENAME)
        with open(path, "r", encoding="utf-8") as f:
            text = f.read(4096)
    except (OSError, TypeError):
        return {}
    return _parse_manifest(text)


def _parse_version(text):
    """'2.1.0' -> (2, 1, 0). Returns None for anything not starting with
    a dotted-number release tag, so garbage can never look 'newer'."""
    if not text:
        return None
    m = re.match(r"\s*v?(\d+(?:\.\d+)*)", str(text))
    if not m:
        return None
    try:
        return tuple(int(p) for p in m.group(1).split("."))
    except ValueError:
        return None


def is_newer(current, staged):
    """True when `staged` is a strictly newer release than `current`.
    Unparseable staged versions are never newer; an unparseable current
    version loses to any parseable staged one."""
    s = _parse_version(staged)
    if s is None:
        return False
    c = _parse_version(current)
    if c is None:
        return True
    width = max(len(s), len(c))
    s = s + (0,) * (width - len(s))
    c = c + (0,) * (width - len(c))
    return s > c


def read_staged_version(dist_folder=None):
    """The staged release tag from the shared folder, or None when there
    is nothing usable to compare against (offline, missing, corrupt)."""
    folder = _release_folder(dist_folder)
    try:
        if not folder or not os.path.isdir(folder):
            return None
        with open(os.path.join(folder, C.UPDATE_VERSION_FILENAME),
                  "r", encoding="utf-8") as f:
            text = f.read().strip()
        if not text or len(text) > 32 or _parse_version(text) is None:
            return None
        return text.strip()
    except OSError:
        return None


def install_dir():
    """Folder holding the currently running exe when frozen; the standard
    per-user install folder otherwise (also where updates land)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return os.path.join(base, C.LOCAL_APP_FOLDER_NAME)


def _busy_with_dialogs(app):
    """True when any modal-ish dialog is open - an update restart now
    would trash unsaved Add/Edit input, so the update waits."""
    try:
        return any(isinstance(w, tk.Toplevel) and bool(w.winfo_viewable())
                   for w in app.winfo_children())
    except tk.TclError:
        return True


def _stage_files(app, dist_folder, staged_version=None):
    """Copies the staged exe (+ admin_links.json when present) next to the
    running one. Returns (target, pending) paths, or None on any problem.

    The copy is verified twice: against the share file itself, and (when
    manifest.txt covers this release) against its recorded SHA-256, both
    before and after the local copy. A truncated download is refused here
    so the swap can never install a half-written exe."""
    try:
        target = os.path.join(install_dir(), C.UPDATE_EXE_FILENAME)
        staged_exe = os.path.join(dist_folder, C.UPDATE_EXE_FILENAME)
        if not os.path.isfile(staged_exe):
            return None
        staged_size = os.path.getsize(staged_exe)
        if staged_size < MIN_EXE_BYTES:
            return None
        want = None
        ver = _parse_version(staged_version) if staged_version else None
        if ver is not None:
            want = read_manifest(dist_folder).get(ver)
        if want is not None:
            want_size, want_sha = want
            if staged_size != want_size:
                return None
            if sha256_of(staged_exe) != want_sha:
                return None
        pending = target + PENDING_SUFFIX
        shutil.copyfile(staged_exe, pending)
        if os.path.getsize(pending) != staged_size:
            try:
                os.remove(pending)
            except OSError:
                pass
            return None
        if want is not None and sha256_of(pending) != want[1]:
            try:
                os.remove(pending)
            except OSError:
                pass
            return None
        staged_links = os.path.join(dist_folder, "admin_links.json")
        if os.path.isfile(staged_links):
            try:
                shutil.copyfile(staged_links,
                                os.path.join(install_dir(), "admin_links.json"))
            except OSError:
                pass
        return target, pending
    except OSError:
        return None


def cleanup_stale_pending(folder=None, max_age_hours=24):
    """Deletes .pending.exe files old enough that no live updater run
    could own them. A pending file outlives its run only when a past
    update attempt died mid-swap - leaving it around lets a future
    stale handoff copy it over a newer install. Returns count removed.
    Only ever touches our own PENDING_SUFFIX files, nothing else."""
    try:
        folder = folder or install_dir()
        cutoff = time.time() - max_age_hours * 3600
        removed = 0
        for fname in os.listdir(folder):
            if not fname.endswith(PENDING_SUFFIX):
                continue
            try:
                if os.path.getmtime(os.path.join(folder, fname)) < cutoff:
                    os.remove(os.path.join(folder, fname))
                    removed += 1
            except OSError:
                pass
        return removed
    except OSError:
        return 0


_UPDATER_BAT = """@echo off
setlocal
set "PYINSTALLER_RESET_ENVIRONMENT=1"
for /f "delims==" %%V in ('set _PYI_ 2^>nul') do set "%%V="
set "TARGET=%~1"
set "PENDING=%~2"
set "BACKUP=%~3"
set "NOTICE=%~4"
set "OLDVER=%~5"
set "PID=%~6"
set "WANT=%~7"
set "WAITS=0"
:waitloop
tasklist /FI "PID eq %PID%" /FO CSV /NH 2>nul | findstr /R /C:"\\\",\\\"%PID%\\\",\\\"" >nul
if errorlevel 1 goto :swapped
set /a WAITS+=1
if %WAITS% GEQ 30 goto :giveup
ping -n 2 127.0.0.1 >nul
goto :waitloop
:giveup
REM The app is hung and never exited: close it so the update still applies.
taskkill /F /PID %PID% >nul 2>&1
ping -n 3 127.0.0.1 >nul
:swapped
REM Rename instead of copy: a rename either happens or it doesn't, so a
REM locked/quarantined target can never leave a half-written exe behind
REM (that produced 'Could not load PyInstaller's embedded PKG archive').
if not exist "%PENDING%" goto :relaunch
if "%WANT%"=="" goto :do_swap
for %%A in ("%PENDING%") do set "GOT=%%~zA"
if not "%GOT%"=="%WANT%" goto :relaunch
:do_swap
if exist "%TARGET%" copy /Y "%TARGET%" "%BACKUP%" >nul
set "TRIES=0"
:moveloop
move /Y "%PENDING%" "%TARGET%" >nul 2>&1
if not exist "%PENDING%" goto :moved
set /a TRIES+=1
if %TRIES% GEQ 10 goto :relaunch
ping -n 2 127.0.0.1 >nul
goto :moveloop
:moved
if not exist "%TARGET%" goto :relaunch
if "%WANT%"=="" goto :accept
for %%A in ("%TARGET%") do set "NEW=%%~zA"
if not "%NEW%"=="%WANT%" goto :relaunch
:accept
del "%PENDING%" >nul 2>&1
echo %OLDVER%>"%NOTICE%"
:relaunch
start "" "%TARGET%"
(goto) 2>nul & del "%~f0"
"""


def _relaunch_through_updater(app, target, pending):
    """Hands off to the updater bat and exits this process. The bat does
    the locked-file swap once we are gone, then starts the new build."""
    try:
        folder = os.path.dirname(target)
        bat_path = os.path.join(folder, "dea_updater.bat")
        notice = os.path.join(folder, NOTICE_FILENAME)
        backup = target + BACKUP_SUFFIX
        with open(bat_path, "w", encoding="utf-8") as f:
            f.write(_UPDATER_BAT)
        try:
            want = str(os.path.getsize(pending))
        except OSError:
            want = ""
        subprocess.Popen(
            ["cmd", "/c", bat_path, target, pending, backup, notice,
             C.APP_VERSION, str(os.getpid()), want],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            stdin=subprocess.DEVNULL, close_fds=True,
            env=pathutils.clean_child_env(),
            # CREATE_NO_WINDOW only: combined with DETACHED_PROCESS it is
            # ignored, cmd has no console, and every tasklist/findstr/timeout
            # it runs pops up its own (Windows Terminal) window.
            creationflags=(getattr(subprocess, "CREATE_NO_WINDOW", 0)
                           | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)),
        )
    except Exception:
        return False
    try:
        app.after(0, app._quit_app)
    except tk.TclError:
        pass
    return True


def _try_update(app, dist_folder=None):
    """One update attempt. Returns (applied, message): applied=True means
    this process is on its way out and the new build is coming up. Every
    outcome is logged so a 'nothing happened' report can be diagnosed."""
    applied, message = _try_update_inner(app, dist_folder)
    log.info("update check: applied=%s message=%r (running v%s)",
             applied, message, C.APP_VERSION)
    return applied, message


def _try_update_inner(app, dist_folder=None):
    if not getattr(sys, "frozen", False):
        return False, "Auto-update only applies to installed builds."
    try:
        if not app.winfo_exists():
            return False, ""
    except tk.TclError:
        return False, ""
    folder = _release_folder(dist_folder)
    staged = read_staged_version(folder)
    if staged is None:
        return False, "Could not reach the shared release folder."
    if not is_newer(C.APP_VERSION, staged):
        return False, (f"You are on the latest version (v{C.APP_VERSION}). "
                       f"The shared release folder has v{staged}.")
    if _busy_with_dialogs(app):
        return False, "Close open dialogs first, then check again."
    staged_paths = _stage_files(app, folder, staged)
    if not staged_paths:
        return False, "Download failed - keeping the current version."
    target, pending = staged_paths
    if _relaunch_through_updater(app, target, pending):
        return True, f"Updating to v{staged} - restarting..."
    return False, "Update failed to launch - keeping the current version."


def auto_check(app, delay_seconds=20, dist_folder=None):
    """Fire-and-forget startup check. Silent unless an update applies
    (the relaunch + arrival notice speak for themselves)."""
    def work():
        try:
            time.sleep(delay_seconds)
            _try_update(app, dist_folder)
        except Exception:
            pass

    threading.Thread(target=work, daemon=True).start()


def manual_check(app, dist_folder=None):
    """On-demand check for the tray item / header button. Returns a short
    status line for the app's status bar (empty when nothing to say)."""
    try:
        applied, message = _try_update(app, dist_folder)
        return "" if applied else message
    except Exception:
        log.exception("update check failed")
        return "Update check failed - keeping the current version."


def consume_update_notice(app):
    """If the updater left a just-updated marker, balloon it once and
    clear it. Call after the tray icon is up."""
    try:
        notice = os.path.join(install_dir(), NOTICE_FILENAME)
        if not os.path.isfile(notice):
            return
        with open(notice, "r", encoding="utf-8") as f:
            old = f.read().strip()
        try:
            os.remove(notice)
        except OSError:
            pass
        if old and getattr(app, "tray", None) is not None:
            app.tray.notify(
                C.APP_TITLE,
                f"Updated to v{C.APP_VERSION}" + (f" (was v{old})." if old else ".")
            )
    except Exception:
        pass
