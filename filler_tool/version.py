"""
version.py
Single source of truth for the app name/version, plus the IDS vault debug
signature standard:

  * one-line startup banner on stderr (suppress with --quiet)
  * log-file header with app name, version (git SHA + build date), exe path,
    cwd and args
  * --version / --debug / --quiet flags
  * logs to %LocalAppData%\\IDS\\FillerGenerator\\logs\\FillerGenerator-YYYYMMDD.log

No GUI code lives here -- it is import-safe from the CLI as well.
"""
import os
import sys
import argparse
import getpass
import platform
from datetime import datetime

APP_NAME = "FillerGenerator"
APP_DISPLAY = "IDS / IES Filler Tool"
__version__ = "2.1.1"

# build.bat rewrites src/_build_info.py before each PyInstaller run.
try:
    from ._build_info import BUILD_DATE, GIT_SHA  # type: ignore
except Exception:  # running from source with no build info
    BUILD_DATE = "dev"
    GIT_SHA = "dev"


def version_string():
    return f"{__version__} ({GIT_SHA}, {BUILD_DATE})"


def exe_path():
    """Path of the running executable (or main.py when run from source)."""
    return os.path.abspath(sys.argv[0]) if getattr(sys, "frozen", False) else os.path.abspath(__file__)


def log_dir():
    base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
    return os.path.join(base, "IDS", "FillerGenerator", "logs")


class Logger:
    """Tiny append-only text log; never raises into the app."""

    def __init__(self, path):
        self.path = path

    def write(self, message):
        try:
            os.makedirs(os.path.dirname(self.path), exist_ok=True)
            with open(self.path, "a", encoding="utf-8", newline="\r\n") as f:
                f.write(f"{datetime.now():%Y-%m-%d %H:%M:%S}  {message}\n")
        except Exception:
            pass

    def header(self, args=None):
        self.write("=" * 78)
        self.write(f"App      : {APP_DISPLAY} ({APP_NAME})")
        self.write(f"Version  : {version_string()}")
        self.write(f"Exe      : {exe_path()}")
        self.write(f"Cwd      : {os.getcwd()}")
        self.write(f"Args     : {' '.join(sys.argv[1:]) or '(none)'}")
        if args is not None:
            self.write(f"Parsed   : {vars(args)}")
        self.write(f"User     : {getpass.getuser()} @ {platform.node()}")
        self.write(f"Platform : {platform.platform()}")
        self.write(f"Python   : {sys.version.split()[0]}")
        self.write("-" * 78)

    def error(self, message, exc_info=False):
        self.write("ERROR " + str(message))
        if exc_info:
            import traceback
            self.write(traceback.format_exc())


def init_logging(args=None):
    """Create the day's log file, write the header, return the Logger."""
    log = Logger(os.path.join(log_dir(), f"{APP_NAME}-{datetime.now():%Y%m%d}.log"))
    log.header(args)
    return log


def _console(name):
    """Return sys.stdout/sys.stderr only when it can actually be written to.

    A PyInstaller --windowed build has no console: sys.stderr is None (or a
    no-op writer). Writing the banner blindly would kill the app before it
    ever opened its log file, so every stream use goes through here.
    """
    stream = getattr(sys, name, None)
    if stream is None or not hasattr(stream, "write"):
        return None
    return stream


def emit_banner(args, quiet_flag="quiet"):
    """One-line startup banner on stderr, suppressed by --quiet."""
    quiet = bool(getattr(args, quiet_flag, False)) if args is not None else False
    if quiet:
        return
    out = _console("stderr")
    if out is None:
        return
    try:
        out.write(f"[{APP_DISPLAY} {version_string()}] starting\n")
        out.flush()
    except Exception:
        pass


def build_arg_parser():
    p = argparse.ArgumentParser(
        prog=APP_NAME,
        description=f"{APP_DISPLAY} - filler pages, package compile and transmittals.",
    )
    p.add_argument("--version", action="version", version=f"{APP_DISPLAY} {version_string()}")
    p.add_argument("--debug", action="store_true", help="verbose stderr output")
    p.add_argument("--quiet", action="store_true", help="suppress the startup banner")
    p.add_argument("--compile", metavar="FOLDER",
                   help="headless: compile the package in FOLDER to a bookmarked PDF")
    p.add_argument("--transmittal", metavar="FOLDER",
                   help="headless: generate a transmittal .docx for the package in FOLDER")
    p.add_argument("--scan", metavar="FOLDER",
                   help="headless: report what the package in FOLDER is missing")
    p.add_argument("--build", metavar="FOLDER",
                   help="headless: build the ticked outputs for the package in FOLDER")
    p.add_argument("--outputs", metavar="LIST",
                   default="package,toc,transmittal",
                   help="comma list for --build: package, cover, separators, toc, "
                        "transmittal, transmittal_pdf")
    p.add_argument("--save-dir", metavar="PATH",
                   help="where --build puts the package PDF and the transmittal")
    p.add_argument("--out", metavar="PATH", help="output path for --compile / --transmittal")
    p.add_argument("--nested", action="store_true",
                   help="nest bookmarks under section headings (default: flat)")
    p.add_argument("--dry-run", action="store_true",
                   help="show the compile plan without writing a PDF")
    return p
