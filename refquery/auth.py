"""
auth.py

Gates indexing controls (build/rebuild/stop) behind a simple admin
login, per the requirement that regular engineers can search and load a
pre-built shared index, but only an admin can trigger (re)indexing.

Credentials are read from the existing DEA_Config.xlsx used elsewhere
in this department's tooling, at:
    \\EgnyteDrive\\idsinc\\Shared\\Engineering\\ENGG PHL\\REPORTS\\
    16 Manhour Report LEADERBOARD\\DEA App\\DEA_Config.xlsx

Expected layout (any sheet, anywhere in the first couple columns): a
row with a label like "Username" next to the value, and a row with a
label like "Password" next to the value. For example:

    A1: Username     B1: admin
    A2: Password     B2: nimda

IMPORTANT HONESTY NOTE: this is a lightweight access gate, not a real
security control. The comparison is a plain, non-constant-time string
match, and the config file itself is unencrypted. It's meant to keep
casual/accidental clicks off the indexing controls, not to protect
against a determined bad actor. Don't rely on this to gate anything
truly sensitive.

If the config file can't be reached (e.g. the network drive isn't
mapped, or the machine is offline) or doesn't match the expected
layout, this falls back to the default admin/nimda credentials rather
than locking the tool out entirely. A network path that's simply slow
to respond (rather than cleanly absent) is handled with an explicit
timeout below - Windows can take a long time to give up on an
unreachable UNC path on its own, and that used to make credential
checks (and the whole app, since this used to run on the UI thread)
take unpredictably long. Now it just falls back to defaults quickly.
"""
import os
import concurrent.futures

DEA_CONFIG_PATH = (
    r"\\EgnyteDrive\idsinc\Shared\Engineering\ENGG PHL\REPORTS"
    r"\16 Manhour Report LEADERBOARD\DEA App\DEA_Config.xlsx"
)

DEFAULT_USERNAME = "admin"
DEFAULT_PASSWORD = "nimda"

# How long to wait for the network config file before giving up and
# falling back to the defaults. A merely-slow LAN read should still
# finish well within this; an unmapped/unreachable drive won't.
NETWORK_READ_TIMEOUT_SECONDS = 5

_USERNAME_LABELS = {"username", "admin username", "admin_username", "user"}
_PASSWORD_LABELS = {"password", "admin password", "admin_password", "pass"}


def _read_credentials_from_file(path):
    """The actual (potentially slow) file read - always run through the
    timeout wrapper in load_admin_credentials(), never called directly."""
    import openpyxl
    if not os.path.exists(path):
        return None

    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    username, password = None, None

    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            if not row or len(row) < 2 or row[0] is None:
                continue
            label = str(row[0]).strip().lower()
            value = row[1]
            if value is None:
                continue
            if label in _USERNAME_LABELS:
                username = str(value).strip()
            elif label in _PASSWORD_LABELS:
                password = str(value).strip()
        if username and password:
            break

    if username and password:
        return username, password
    return None


def load_admin_credentials(config_path=None, timeout=NETWORK_READ_TIMEOUT_SECONDS):
    """
    Returns (username, password) read from DEA_Config.xlsx, or the
    default admin/nimda if the file is unreachable, slow to respond
    (beyond `timeout` seconds), or doesn't match the expected
    label/value layout. Never raises, never blocks longer than timeout.
    """
    path = config_path or DEA_CONFIG_PATH

    # Deliberately NOT using the executor as a context manager: `with`
    # blocks on __exit__ until the worker thread finishes, which would
    # silently wait out the full network hang anyway and defeat this
    # timeout entirely. shutdown(wait=False) lets us walk away from a
    # still-hanging read immediately once the timeout fires; the
    # orphaned read finishes harmlessly on its own later (read-only,
    # no side effects).
    pool = concurrent.futures.ThreadPoolExecutor(max_workers=1)
    try:
        future = pool.submit(_read_credentials_from_file, path)
        try:
            result = future.result(timeout=timeout)
        except concurrent.futures.TimeoutError:
            return DEFAULT_USERNAME, DEFAULT_PASSWORD
    except Exception:
        return DEFAULT_USERNAME, DEFAULT_PASSWORD
    finally:
        pool.shutdown(wait=False)

    if result is not None:
        return result
    return DEFAULT_USERNAME, DEFAULT_PASSWORD


def verify_admin(username, password, config_path=None):
    """True if username/password match the configured (or default)
    admin credentials. Plain string comparison - see module docstring
    for why this is a lightweight gate, not real security."""
    real_username, real_password = load_admin_credentials(config_path)
    return username == real_username and password == real_password
