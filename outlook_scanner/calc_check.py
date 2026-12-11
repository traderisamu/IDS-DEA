"""Flags calc packages that were finished in a job's SENT CALCS folder but were
never emailed (EXPERIMENTAL).

A package is "ready" when a transmittal (*TRANS#NNN.doc/docx) was saved under
    <JOBS>\\<job>\\<CODE>_CALCS\\SENT CALCS\\...        (at most 3 levels deep)
It counts as "sent" when a mailbox email dated after that file names the job code
and CALC#NNN in its subject (the team 'posting' email, usually sent as the shared
Engineering Design Group mailbox with no attachment). Unsent packages get an Outlook to-do that stays until the
user marks it done; a task the scanner created is completed automatically if a
matching sent email shows up later.

Whose package is it? Egnyte does not expose the file owner, so only jobs whose
code appears (as an UPPERCASE token) in the subject of mail the user SENT in the
last 30 days are checked.
A job-owner/manager database can replace that later (see _my_job_codes).
"""
from __future__ import annotations

import json
import logging
import os
import re
import time
from datetime import datetime, timedelta
from pathlib import PureWindowsPath
from typing import Any

log = logging.getLogger("outlook_team_scanner.calc_check")

SENT_CODES_DAYS = 30      # sent mail that ties the user to a job
WINDOW_DAYS = 14          # how far back a saved transmittal still counts
GRACE_HOURS = 3           # give the engineer time to send before flagging
SEARCH_TIMEOUT = 40       # seconds to wait for the mailbox-wide subject search
SENT_SLACK_HOURS = 12     # a send slightly before the last save still counts
RUN_EVERY_SECONDS = 20 * 60
BUDGET_SECONDS = 75       # stop walking a slow share after this long
# Mailbox evidence cannot prove a package is unsent: someone else may have posted
# it without copying this user. Until job owners are known (owner/manager
# database) candidates are only REPORTED; set True to create Outlook to-dos.
# Switched off 2026-12-03: one run took 1,575 s (26 min) of Outlook COM/AdvancedSearch work and slowed
# Outlook for the user. Report-only anyway; turn back on only after it is made cheap.
ENABLED = False
CREATE_TASKS = False
TASK_PREFIX = "Calc package not sent:"
_PROP = "DEACalcPkg"

_TRANS_RE = re.compile(r"TRANS#\s*(\d+)", re.I)
_CALC_RE = re.compile(r"CALC#\s*(\d+)(?:\s*_?\s*REV\s*(\d+))?", re.I)
_TOKEN_RE = re.compile(r"[A-Za-z0-9]+")
_last_run = 0.0


def jobs_root(shared_path: str) -> str:
    """...\\ENGG PHL\\JOBS derived from the DEA share path (UNC-variant safe)."""
    try:
        parts = PureWindowsPath(shared_path).parts
        for index, part in enumerate(parts):
            if part.lower() == "engg phl":
                root = str(PureWindowsPath(*parts[: index + 1]) / "JOBS")
                return root if os.path.isdir(root) else ""
    except Exception:
        pass
    return ""


def _state_file():
    from settings_store import data_directory
    return data_directory() / "calc-check.json"


def _load_state() -> dict[str, Any]:
    try:
        return json.loads(_state_file().read_text(encoding="utf-8"))
    except Exception:
        return {}


def _save_state(state: dict[str, Any]) -> None:
    try:
        path = _state_file()
        tmp = path.with_suffix(".tmp")
        tmp.write_text(json.dumps(state, indent=1), encoding="utf-8")
        os.replace(tmp, path)
    except Exception:
        pass


def _my_job_codes(subjects: list[str]) -> set[str]:
    """UPPERCASE job-code tokens found in the user's own mail subjects."""
    tokens: set[str] = set()
    for subject in subjects:
        for token in _TOKEN_RE.findall(subject):
            if 2 <= len(token) <= 6 and token.isupper() and not token.isdigit():
                tokens.add(token)
    return tokens


def _recent_subjects(sent_folder: Any, groups: dict[str, list] | None, days: int) -> list[str]:
    """Subjects of mail the user sent in the last `days`, plus the recent
    mail the scanner already read (inbox copies of team postings)."""
    subjects: list[str] = []
    since = datetime.now() - timedelta(days=days)
    items = sent_folder.Items
    items.Sort("[SentOn]", True)
    for item in items:
        try:
            when = item.SentOn
            if datetime(when.year, when.month, when.day) < since:
                break
            subjects.append(str(item.Subject or ""))
        except Exception:
            continue
    for messages in (groups or {}).values():
        for ref in messages:
            try:
                subjects.append(str(ref.item.Subject or ""))
            except Exception:
                continue
    return subjects


def _job_code(job_dir: str) -> str:
    for entry in os.scandir(job_dir):
        if entry.is_dir() and entry.name.upper().endswith("_CALCS"):
            return entry.name[:-6].upper()
    return ""


def _scan_sent_calcs(sent_calcs: str, code: str, newest_ok: float, oldest_ok: float, deadline: float) -> list[dict]:
    found: list[dict] = []

    def consider(path: str, name: str, d1: str, d2: str) -> None:
        if name.startswith("~$") or not name.lower().endswith((".doc", ".docx")):
            return
        trans = _TRANS_RE.search(name)
        if not trans:
            return
        try:
            mtime = os.path.getmtime(path)
        except OSError:
            return
        if mtime < oldest_ok or mtime > newest_ok:
            return
        calc = rev = ""
        for text in (d2, d1):
            match = _CALC_RE.search(text or "")
            if match:
                calc, rev = match.group(1), match.group(2) or ""
                break
        found.append({"code": code, "calc": calc, "rev": rev, "trans": trans.group(1),
                      "path": path, "mtime": mtime})

    try:
        level0 = list(os.scandir(sent_calcs))
    except OSError:
        return found
    for e0 in level0:
        if time.monotonic() > deadline:
            break
        if e0.is_file():
            consider(e0.path, e0.name, "", "")
        elif e0.is_dir():
            try:
                level1 = list(os.scandir(e0.path))
            except OSError:
                continue
            for e1 in level1:
                if e1.is_file():
                    consider(e1.path, e1.name, e0.name, "")
                elif e1.is_dir():
                    try:
                        for e2 in os.scandir(e1.path):
                            if e2.is_file():
                                consider(e2.path, e2.name, e0.name, e1.name)
                    except OSError:
                        continue
    return found


def _norm(text: str) -> str:
    return re.sub(r"[\s_\-]+", "", text.upper())


class _SearchEvents:
    done: set = set()

    def OnAdvancedSearchComplete(self, search):  # noqa: N802 (Outlook event name)
        try:
            _SearchEvents.done.add(str(search.Tag))
        except Exception:
            pass


def _search_posts(outlook: Any, namespace: Any, wanted: set[tuple[str, str]]):
    """Mailbox-wide subject search (all folders, incl. shared-mailbox postings
    that reached the user by To/CC) for each (code, calc#). Returns
    {(code, calc): [(datetime, subject)]} or None when the search failed, so
    the caller never flags on missing evidence."""
    import pythoncom
    import win32com.client

    scope = "'" + namespace.GetDefaultFolder(6).Parent.FolderPath + "'"
    win32com.client.WithEvents(outlook, _SearchEvents)
    _SearchEvents.done = set()
    stamp = int(time.time())
    searches = {}
    for index, (code, calc) in enumerate(sorted(wanted)):
        tag = f"deacalc{stamp}_{index}"
        flt = "\"urn:schemas:httpmail:subject\" like '%CALC#" + calc + "%'"
        searches[tag] = ((code, calc), outlook.AdvancedSearch(scope, flt, True, tag))
    deadline = time.monotonic() + SEARCH_TIMEOUT
    while len(_SearchEvents.done) < len(searches) and time.monotonic() < deadline:
        pythoncom.PumpWaitingMessages()
        time.sleep(0.1)
    if len(_SearchEvents.done) < len(searches):
        return None
    posts: dict[tuple[str, str], list[tuple[datetime, str]]] = {}
    for key, search in searches.values():
        rows = posts.setdefault(key, [])
        for number, item in enumerate(search.Results):
            if number >= 300:
                break
            try:
                when = item.SentOn
                rows.append((datetime(when.year, when.month, when.day, when.hour, when.minute),
                             str(item.Subject or "")))
            except Exception:
                continue
    return posts


def _is_posted(pkg: dict, posts: list[tuple[datetime, str]]) -> bool:
    """A posting email names the job code and CALC#NNN in its subject, e.g.
    '252491_NCH_IDS CALC#023_REV00 (Seq 01)' or 'RE: 262654 YLA CALC#003 (...)'.
    If the subject states a REV it must match; a subject without REV counts."""
    floor = datetime.fromtimestamp(pkg["mtime"]) - timedelta(hours=SENT_SLACK_HOURS)
    code = pkg["code"].upper()
    for when, subject in posts:
        if when < floor:
            continue
        text = _norm(subject)
        if code not in text:
            continue
        match = re.search(r"CALC#(\d+)(?:REV(\d+))?", text)
        if not match or int(match.group(1)) != int(pkg["calc"]):
            continue
        if match.group(2) is not None and pkg["rev"] and int(match.group(2)) != int(pkg["rev"]):
            continue
        return True
    return False


def _existing_tasks(namespace: Any) -> dict[str, Any]:
    tasks: dict[str, Any] = {}
    folder = namespace.GetDefaultFolder(13)  # olFolderTasks
    items = folder.Items
    try:
        items = items.Restrict(
            "@SQL=\"urn:schemas:httpmail:subject\" like '%" + TASK_PREFIX.replace("'", "''") + "%'")
    except Exception:
        pass
    for item in items:
        try:
            prop = item.UserProperties.Find(_PROP)
            if prop is not None and prop.Value:
                tasks[str(prop.Value)] = item
        except Exception:
            continue
    return tasks


def _create_task(outlook: Any, pkg: dict, key: str) -> None:
    label = f"{pkg['code']} CALC#{pkg['calc'] or '?'}" + (f"_REV{pkg['rev']}" if pkg["rev"] else "")
    task = outlook.CreateItem(3)  # olTaskItem
    task.Subject = f"{TASK_PREFIX} {label} (TRANS#{pkg['trans']})"
    task.Body = (
        "Found a calc package transmittal in the job's SENT CALCS folder, but no posting "
        "email naming this package in your mailbox.\n\n"
        f"Transmittal: {pkg['path']}\n"
        f"Last saved: {datetime.fromtimestamp(pkg['mtime']):%Y-%m-%d %H:%M}\n\n"
        "Send the package, or mark this to-do done if it was sent another way.\n"
        "(Created by the DEA Outlook scanner - experimental.)"
    )
    task.ReminderSet = False
    task.UserProperties.Add(_PROP, 1, True).Value = key  # olText
    task.Save()


def run(outlook: Any, namespace: Any, shared_path: str, groups: dict[str, list] | None = None,
        force: bool = False) -> dict[str, Any]:
    """Never raises; returns counts for the scan log and share report."""
    global _last_run
    stats: dict[str, Any] = {"jobs_matched": 0, "packages": 0, "unsent": 0,
                             "created": 0, "completed": 0, "errors": 0, "skipped": ""}
    if not ENABLED and not force:
        stats["skipped"] = "disabled"
        return stats
    now_m = time.monotonic()
    if not force and _last_run and now_m - _last_run < RUN_EVERY_SECONDS:
        stats["skipped"] = "throttled"
        return stats
    _last_run = now_m
    started = time.monotonic()
    try:
        root = jobs_root(shared_path)
        if not root:
            stats["skipped"] = "jobs folder not reachable"
            return stats
        mine = _my_job_codes(_recent_subjects(namespace.GetDefaultFolder(5), groups, SENT_CODES_DAYS))
        if not mine:
            stats["skipped"] = "no job codes in recent mail"
            return stats
        deadline = started + BUDGET_SECONDS
        oldest = time.time() - WINDOW_DAYS * 86400
        newest = time.time() - GRACE_HOURS * 3600
        # Job folders are named "<yy> <CODE>-<spec> <fabricator>".
        jobs: list[tuple[str, str]] = []
        for entry in os.scandir(root):
            if not entry.is_dir():
                continue
            parts = entry.name.split()
            if len(parts) < 2:
                continue
            code = re.split(r"[-_]", parts[1])[0].upper()
            if code in mine:
                jobs.append((entry.path, code))
        stats["jobs_matched"] = len(jobs)
        packages: list[dict] = []
        if jobs:
            from concurrent.futures import ThreadPoolExecutor

            def walk(job: tuple[str, str]) -> list[dict]:
                path, code = job
                sent_calcs = os.path.join(path, f"{code}_CALCS", "SENT CALCS")
                if not os.path.isdir(sent_calcs):
                    return []
                return _scan_sent_calcs(sent_calcs, code, newest, oldest, deadline)

            with ThreadPoolExecutor(max_workers=8) as pool:  # the share is latency-bound
                for found in pool.map(walk, jobs):
                    packages += found
        if time.monotonic() > deadline:
            stats["skipped"] = "time budget reached"
        stats["packages"] = len(packages)
        if not packages:
            return stats

        packages = [p for p in packages if p["calc"]]  # no CALC# in the path: cannot match, never flag
        stats["packages"] = len(packages)
        if not packages:
            return stats
        posts = _search_posts(outlook, namespace, {(p["code"], p["calc"]) for p in packages})
        if posts is None:
            stats["skipped"] = "mail search timed out"
            return stats
        state = _load_state()
        created = state.setdefault("created", {})
        tasks = _existing_tasks(namespace)
        for pkg in packages:
            key = f"{pkg['code']}|{pkg['calc']}|{pkg['rev']}|{pkg['trans']}"
            try:
                sent = _is_posted(pkg, posts.get((pkg["code"], pkg["calc"]), []))
                task = tasks.get(key)
                if sent:
                    if task is not None and not task.Complete:
                        task.MarkComplete()
                        task.Save()
                        stats["completed"] += 1
                        log.info("calc_task_completed key=%s", key)
                    continue
                stats["unsent"] += 1
                if len(stats.setdefault("candidates", [])) < 20:
                    stats["candidates"].append(
                        {"job": pkg["code"], "calc": pkg["calc"], "rev": pkg["rev"], "trans": pkg["trans"],
                         "saved": datetime.fromtimestamp(pkg["mtime"]).strftime("%Y-%m-%d %H:%M")})
                if not CREATE_TASKS or task is not None or key in created:
                    continue  # report-only, or already flagged (done or deleted by the user)
                _create_task(outlook, pkg, key)
                created[key] = datetime.now().isoformat(timespec="minutes")
                stats["created"] += 1
                log.info("calc_task_created key=%s", key)
            except Exception as exc:
                stats["errors"] += 1
                log.error("calc_check_item_failed key=%s error_type=%s", key, type(exc).__name__)
        if stats["created"]:
            _save_state(state)
    except Exception as exc:
        stats["errors"] += 1
        stats["skipped"] = f"{type(exc).__name__}: {exc}"[:120]
        log.error("calc_check_failed error_type=%s", type(exc).__name__)
    finally:
        stats["seconds"] = round(time.monotonic() - started, 1)
    return stats
