"""RefQuery inside DEA: sidebar search window + Knowledge Base admin tab.

RefQuery's code is bundled in refquery/ (a copy of the RefQuery project).
Its data - config.json, the index and its search log - stays in RefQuery's
own folder, found by find_data_dir(), so the standalone RefQuery exe and
DEA share one index.

One RefQuery window per DEA session. Closing it frees the index from
memory unless an index build is running or the admin tab is open.
"""
import glob
import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox

from client import local_settings as LS
from shared.applog import get_logger

log = get_logger("refquery")

SETTING_KEY = "refquery_dir"
_window = None


def is_refquery_user(employee_name):
    """RefQuery in DEA is for Mikael Umali only (same gate as the Filler Tool)."""
    name = (employee_name or "").lower()
    return "mikael" in name and "umali" in name


def _is_data_dir(path):
    return bool(path) and os.path.isfile(os.path.join(path, "config.json"))


def _candidates():
    saved = LS.get_flag(SETTING_KEY)
    if saved:
        yield saved
    if os.environ.get("REFQUERY_DIR"):
        yield os.environ["REFQUERY_DIR"]
    local = os.environ.get("LOCALAPPDATA") or ""
    if local:
        yield os.path.join(local, "RefQuery")
    # The RefQuery project next to DEA (its dist\ holds the exe's data).
    starts = [os.path.dirname(os.path.dirname(os.path.abspath(__file__)))]
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        starts += [exe_dir, os.path.dirname(exe_dir)]
    for start in starts:
        parent = os.path.dirname(start)
        for project in sorted(glob.glob(os.path.join(parent, "Project - refquery*"))):
            yield os.path.join(project, "dist")
            yield project


def find_data_dir(parent=None, ask=True):
    """RefQuery's data folder (holds config.json + index). Asks once if it
    can't be found, and remembers the answer in DEA's local settings."""
    for path in _candidates():
        if _is_data_dir(path):
            return os.path.abspath(path)
    if not ask:
        return None
    messagebox.showinfo(
        "RefQuery",
        "Select the RefQuery folder - the one that contains config.json and the "
        "index folder (normally the folder RefQueryApp.exe runs from).",
        parent=parent)
    chosen = filedialog.askdirectory(title="Select the RefQuery folder", parent=parent)
    if not chosen:
        return None
    if not _is_data_dir(chosen):
        messagebox.showerror("RefQuery", "That folder has no config.json - not a RefQuery folder.",
                             parent=parent)
        return None
    LS.set_flag(SETTING_KEY, os.path.abspath(chosen))
    return os.path.abspath(chosen)


def _alive(win):
    try:
        return win is not None and bool(win.winfo_exists())
    except tk.TclError:
        return False


def _get_window(master, show):
    """The session's RefQuery window, created on first use (None if the
    data folder can't be found or RefQuery fails to start)."""
    global _window
    if _alive(_window):
        return _window
    data_dir = find_data_dir(master)
    if not data_dir:
        return None
    import refquery  # noqa: F401  (puts the bundled modules on sys.path)
    import app as rq_app
    rq_app.set_data_dir(data_dir)
    log.info(f"starting embedded RefQuery, data folder: {data_dir}")
    win = rq_app.RefQueryWindow(master)
    if not show:
        win.withdraw()
    win.protocol("WM_DELETE_WINDOW", lambda w=win: _on_close(w))
    _window = win
    return win


def _busy(win):
    return bool(getattr(win, "indexing_in_progress", False)) or win.admin_panel_attached


def _on_close(win):
    global _window
    if _busy(win):
        win.withdraw()  # keep the build / admin tab alive
        return
    win.destroy()
    if _window is win:
        _window = None


def _release_if_idle(win):
    """After the admin tab closes: free the index if nothing else uses it."""
    if _alive(win) and win.state() == "withdrawn" and not _busy(win):
        _on_close(win)


def open_search(master):
    try:
        win = _get_window(master, show=True)
    except Exception as exc:
        log.error(f"RefQuery failed to open: {exc}", exc_info=True)
        messagebox.showerror("RefQuery", f"RefQuery could not start:\n{exc}", parent=master)
        return
    if win is None:
        return
    win.deiconify()
    win.lift()
    win.focus_force()


def attach_admin_panel(master, frame):
    """Build RefQuery's admin screens (Sources / Index / Vocabulary) in
    `frame`, a tab of DEA's Admin Dashboard. Returns False if unavailable."""
    try:
        win = _get_window(master, show=False)
        if win is None:
            return False
        win.attach_admin_panel(frame)
    except Exception as exc:
        log.error(f"RefQuery admin panel failed: {exc}", exc_info=True)
        messagebox.showerror("RefQuery", f"RefQuery admin could not load:\n{exc}", parent=frame)
        return False
    # RefQuery moves its screens out when the tab is destroyed (bound
    # first); then drop the index if nothing else needs it.
    frame.bind("<Destroy>", lambda e, f=frame, w=win: e.widget is f and w.after_idle(_release_if_idle, w),
               add="+")
    return True
