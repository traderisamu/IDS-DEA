"""Status and tray commands shared with the Outlook scanner companion."""
import json
import os
import shutil
import subprocess
import sys
import threading
import time
import uuid
from datetime import datetime

from shared.pathutils import clean_child_env


APP_NAME = "Outlook Team Scanner"
CONTROL_NAME = "control.json"
STATUS_NAME = "status.json"
_STATUS_FRESH_SECONDS = 30


def _data_dir():
    base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
    return os.path.join(base, APP_NAME)


def read_status():
    try:
        with open(os.path.join(_data_dir(), STATUS_NAME), "r", encoding="utf-8") as stream:
            data = json.load(stream)
        updated = data.get("updated_at_unix")
        if not isinstance(updated, (int, float)):
            stamp = data.get("updated_at", 0)
            updated = datetime.fromisoformat(stamp).timestamp() if isinstance(stamp, str) else float(stamp)
        updated = float(updated)
    except (OSError, ValueError, TypeError, json.JSONDecodeError):
        return {"running": False, "scanning": False, "paused": False, "status": "Not running", "current_mailbox": ""}
    reported_status = str(data.get("status") or "").strip().casefold()
    running = (
        time.time() - updated <= _STATUS_FRESH_SECONDS
        and reported_status not in {"stopped", "stopped."}
    )
    data["running"] = running
    if not running:
        data["status"] = "Not running"
        data["scanning"] = False
    return data


def status_label():
    status = read_status()
    if not status["running"]:
        return "Not running"
    if status.get("paused"):
        return "Paused"
    if status.get("scanning"):
        return "Scanning now"
    detail = str(status.get("status") or "Running").strip()
    return detail[:42]


def is_paused():
    return bool(read_status().get("paused"))


def is_running():
    return bool(read_status().get("running"))


def current_mailbox():
    return str(read_status().get("current_mailbox") or "")


def _write_command(command):
    folder = _data_dir()
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, CONTROL_NAME)
    temporary = path + ".tmp"
    with open(temporary, "w", encoding="utf-8") as stream:
        json.dump({"id": uuid.uuid4().hex, "command": command, "created_at": time.time()}, stream)
    os.replace(temporary, path)


def _start_registered_scanner():
    base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
    folder = os.path.join(base, APP_NAME)
    os.makedirs(folder, exist_ok=True)

    # The standalone scanner is embedded as a resource inside the one-file
    # DEA release. Extract it per PC so deployments only need IDS_DEA_Logger.exe.
    bundled_root = getattr(sys, "_MEIPASS", "")
    bundled_scanner = os.path.join(bundled_root, "outlook_payload", "OutlookTeamScanner.exe")
    if os.path.isfile(bundled_scanner):
        from shared.constants import APP_VERSION
        executable = os.path.join(folder, f"OutlookTeamScanner-{APP_VERSION}.exe")
        if not os.path.isfile(executable):
            temporary = executable + ".tmp"
            shutil.copy2(bundled_scanner, temporary)
            os.replace(temporary, executable)
        flags = getattr(subprocess, "DETACHED_PROCESS", 0) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
        subprocess.Popen([executable, "--hidden"], close_fds=True, creationflags=flags,
                         env=clean_child_env())
        return True

    # Source checkouts and older installations can still use the legacy path.
    candidates = [os.path.join(folder, "OutlookTeamScanner.exe"),
                  os.path.join(os.path.dirname(os.path.abspath(sys.executable)), "OutlookTeamScanner.exe")]
    for executable in candidates:
        if os.path.isfile(executable):
            flags = getattr(subprocess, "DETACHED_PROCESS", 0) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
            subprocess.Popen([executable, "--hidden"], close_fds=True, creationflags=flags,
                         env=clean_child_env())
            return True
    return False


_replace_lock = threading.Lock()


def _expected_scanner_name():
    from shared.constants import APP_VERSION
    return f"OutlookTeamScanner-{APP_VERSION}.exe".casefold()


def _stale_scanner_pids(expected_name=None):
    """PIDs of running scanner processes that are not this DEA version's copy.

    Only meaningful for the one-file release (which extracts a versioned
    scanner); source checkouts return nothing so they are never touched.
    """
    if os.name != "nt" or not hasattr(sys, "_MEIPASS"):
        return []
    import ctypes
    from ctypes import wintypes

    expected = (expected_name or _expected_scanner_name()).casefold()

    class PROCESSENTRY32W(ctypes.Structure):
        _fields_ = [("dwSize", wintypes.DWORD), ("cntUsage", wintypes.DWORD),
                    ("th32ProcessID", wintypes.DWORD), ("th32DefaultHeapID", ctypes.c_size_t),
                    ("th32ModuleID", wintypes.DWORD), ("cntThreads", wintypes.DWORD),
                    ("th32ParentProcessID", wintypes.DWORD), ("pcPriClassBase", ctypes.c_long),
                    ("dwFlags", wintypes.DWORD), ("szExeFile", ctypes.c_wchar * 260)]

    kernel32 = ctypes.windll.kernel32
    kernel32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
    snapshot = kernel32.CreateToolhelp32Snapshot(0x2, 0)  # TH32CS_SNAPPROCESS
    if not snapshot or snapshot == wintypes.HANDLE(-1).value:
        return []
    pids = []
    try:
        entry = PROCESSENTRY32W()
        entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
        ok = kernel32.Process32FirstW(snapshot, ctypes.byref(entry))
        while ok:
            name = entry.szExeFile.casefold()
            if name.startswith("outlookteamscanner") and name.endswith(".exe") and name != expected:
                pids.append(int(entry.th32ProcessID))
            ok = kernel32.Process32NextW(snapshot, ctypes.byref(entry))
    finally:
        kernel32.CloseHandle(snapshot)
    return pids


def _terminate_pids(pids):
    import ctypes
    kernel32 = ctypes.windll.kernel32
    for pid in pids:
        handle = kernel32.OpenProcess(0x0001, False, pid)  # PROCESS_TERMINATE
        if handle:
            kernel32.TerminateProcess(handle, 1)
            kernel32.CloseHandle(handle)


def _replace_stale_scanner(command, stale):
    """Stop an out-of-date scanner and start this build's, then send `command`."""
    if not _replace_lock.acquire(blocking=False):
        return
    try:
        _write_command("quit")  # graceful: older scanners honour it too
        deadline = time.time() + 12
        while time.time() < deadline and any(p in _stale_scanner_pids() for p in stale):
            time.sleep(0.5)
        leftover = [p for p in _stale_scanner_pids() if p in stale]
        if leftover:
            _terminate_pids(leftover)
            time.sleep(1)
        for name in (CONTROL_NAME, STATUS_NAME):  # drop the stale quit / "running" status
            try:
                os.remove(os.path.join(_data_dir(), name))
            except OSError:
                pass
        _write_command(command)
        _start_registered_scanner()
    except Exception:
        pass
    finally:
        _replace_lock.release()


def request(command):
    """Queue a command; start the companion from its registered path if needed.

    A scanner left running from an older DEA build is replaced first, so the
    scanner always matches the installed DEA version.
    """
    stale = _stale_scanner_pids()
    if stale:
        threading.Thread(target=_replace_stale_scanner, args=(command, stale), daemon=True).start()
        return True
    _write_command(command)
    status = read_status()
    if status["running"]:
        return True
    return _start_registered_scanner()
