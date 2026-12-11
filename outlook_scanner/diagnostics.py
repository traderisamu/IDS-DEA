"""Per-PC scan report written to the shared DEA App folder.

After every scan the scanner writes  <DEA App>\\Logs\\.scanner\\<Employee>.json
so an admin can see why a PC is (not) flagging without touching it.
Only counts, names of folders/stores and error types are recorded -
never message subjects, bodies or other people's addresses.
"""
from __future__ import annotations

import json
import os
import re
import socket
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

REPORT_SUBFOLDER = ".scanner"
DEEP_INTERVAL_SECONDS = 4 * 3600
_MAX_FOLDERS = 300
_MAX_THREADS = 150
_MAX_TODO = 600
_last_deep = 0.0
_last_deep_result: dict[str, Any] = {}

# Default folders that are not "where incoming mail lands": Deleted, Outbox,
# Sent, Inbox, Drafts, Conflicts, Sync Issues, Local/Server Failures, Junk, RSS.
_SPECIAL_FOLDER_IDS = (3, 4, 5, 6, 16, 19, 20, 21, 22, 23, 25)


def scanner_version() -> str:
    name = os.path.basename(sys.executable)
    match = re.search(r"(\d+\.\d+\.\d+)", name)
    return match.group(1) if match else "source"


def _safe_filename(name: str) -> str:
    return re.sub(r'[<>:"/\\|?*]', "_", name).strip() or "unknown"


def _err(exc: BaseException) -> str:
    text = f"{type(exc).__name__}: {exc}"
    return text[:200]


# ---------------------------------------------------------------- probes

def probe_access(namespace: Any, inbox: Any) -> dict[str, Any]:
    """Can we read a mail body and recipient addresses? A failure here is
    the Outlook security prompt being denied / timing out."""
    result: dict[str, Any] = {"body_read": "untested", "recipient_read": "untested"}
    try:
        items = inbox.Items
        items.Sort("[ReceivedTime]", True)
        item = items.GetFirst()
        while item is not None and int(getattr(item, "Class", 0)) != 43:
            item = items.GetNext()
        if item is None:
            result["body_read"] = "no mail in Inbox"
            return result
        try:
            _ = len(str(item.Body or ""))
            result["body_read"] = "ok"
        except Exception as exc:
            result["body_read"] = "FAILED " + _err(exc)
        try:
            recipients = item.Recipients
            if int(recipients.Count) > 0:
                entry = recipients.Item(1).AddressEntry
                _ = str(entry.Address or "")
            result["recipient_read"] = "ok"
        except Exception as exc:
            result["recipient_read"] = "FAILED " + _err(exc)
    except Exception as exc:
        result["body_read"] = "FAILED " + _err(exc)
    return result


def _stores_and_accounts(namespace: Any, inbox: Any) -> dict[str, Any]:
    out: dict[str, Any] = {"stores": [], "accounts": []}
    try:
        default_id = str(inbox.Parent.StoreID or inbox.StoreID or "")
    except Exception:
        default_id = ""
    try:
        for store in namespace.Stores:
            row: dict[str, Any] = {"name": str(store.DisplayName)}
            for attr, key in (("ExchangeStoreType", "exchange_type"),
                              ("IsCachedExchange", "cached"), ("FilePath", "file")):
                try:
                    value = getattr(store, attr)
                    row[key] = os.path.basename(str(value)) if key == "file" else value
                except Exception:
                    pass
            try:
                row["is_default"] = str(store.StoreID) == default_id
            except Exception:
                pass
            out["stores"].append(row)
    except Exception as exc:
        out["stores_error"] = _err(exc)
    try:
        for account in namespace.Accounts:
            row = {"smtp": str(getattr(account, "SmtpAddress", "") or "")}
            try:
                row["delivery_store"] = str(account.DeliveryStore.DisplayName)
            except Exception:
                pass
            out["accounts"].append(row)
    except Exception as exc:
        out["accounts_error"] = _err(exc)
    try:
        out["default_store"] = str(inbox.Parent.Name)
    except Exception:
        pass
    return out


def _newest_received(folder: Any) -> datetime | None:
    try:
        items = folder.Items
        if int(items.Count) == 0:
            return None
        items.Sort("[ReceivedTime]", True)
        first = items.GetFirst()
        value = getattr(first, "ReceivedTime", None)
        if isinstance(value, datetime):
            return value.replace(tzinfo=None)
    except Exception:
        return None
    return None


def _folders_outside_inbox(namespace: Any, inbox: Any, cutoff: datetime,
                           scanned_ids: set[str] | None = None) -> dict[str, Any]:
    """Mail folders in the default mailbox that the scanner does NOT read
    (anything not under the Inbox) and that received mail recently."""
    skip_ids = set()
    for folder_id in _SPECIAL_FOLDER_IDS:
        try:
            skip_ids.add(str(namespace.GetDefaultFolder(folder_id).EntryID))
        except Exception:
            pass
    found: list[dict[str, Any]] = []
    visited = 0

    def walk(folder: Any, path: str, depth: int) -> None:
        nonlocal visited
        try:
            children = list(folder.Folders)
        except Exception:
            return
        for sub in children:
            if visited >= _MAX_FOLDERS:
                return
            try:
                if str(sub.EntryID) in skip_ids or int(sub.DefaultItemType) != 0:
                    continue
                from outlook_scanner import _EXCLUDED_FOLDER_NAMES, _is_hidden_folder
                if str(sub.Name).strip().casefold() in _EXCLUDED_FOLDER_NAMES or _is_hidden_folder(sub):
                    continue
            except Exception:
                continue
            visited += 1
            sub_path = f"{path}/{sub.Name}"
            newest = _newest_received(sub)
            already = scanned_ids is not None and str(sub.EntryID) in scanned_ids
            if not already and newest is not None and newest >= cutoff:
                found.append({"folder": sub_path, "newest_mail": newest.strftime("%Y-%m-%d %H:%M")})
            if depth < 4:
                walk(sub, sub_path, depth + 1)

    try:
        walk(inbox.Parent, "", 1)
    except Exception as exc:
        return {"error": _err(exc)}
    return {"folders_checked": visited, "recent_mail_not_scanned": found[:40],
            "recent_folder_count": len(found)}


def _addressing(groups: dict[str, list[Any]], addresses: list[str], recipient_smtp) -> dict[str, int]:
    """How is the newest inbound mail of each thread addressed to this user?"""
    expected = {a.casefold() for a in addresses if a}
    tally = {"sole_to": 0, "to_with_others": 0, "cc_only": 0, "not_listed_dl_or_bcc": 0, "unreadable": 0}
    if not expected:
        tally["no_user_address_known"] = len(groups)
        return tally
    for messages in list(groups.values())[:_MAX_THREADS]:
        inbound = [m for m in messages if m.direction == "inbound"]
        if not inbound:
            continue
        item = max(inbound, key=lambda m: m.timestamp).item
        try:
            recipients = item.Recipients
            to_all, to_me, cc_me = 0, False, False
            for index in range(1, int(recipients.Count) + 1):
                recipient = recipients.Item(index)
                kind = int(recipient.Type)
                if kind == 1:
                    to_all += 1
                mine = recipient_smtp(recipient) in expected
                if mine and kind == 1:
                    to_me = True
                elif mine and kind == 2:
                    cc_me = True
            if to_me and to_all == 1:
                tally["sole_to"] += 1
            elif to_me:
                tally["to_with_others"] += 1
            elif cc_me:
                tally["cc_only"] += 1
            else:
                tally["not_listed_dl_or_bcc"] += 1
        except Exception:
            tally["unreadable"] += 1
    return tally


def _todo_flags(namespace: Any) -> dict[str, Any]:
    """Open flagged mail in the To-Do list; overdue ones block new flags
    on the same thread (one open to-do per thread)."""
    out = {"open_flagged_mail": 0, "overdue_flagged_mail": 0, "open_tasks": 0}
    try:
        items = namespace.GetDefaultFolder(28).Items  # olFolderToDo
        today = datetime.now().date()
        for index, item in enumerate(items):
            if index >= _MAX_TODO:
                out["truncated_at"] = _MAX_TODO
                break
            try:
                kind = int(item.Class)
                if kind == 48:  # olTask
                    if not bool(getattr(item, "Complete", False)):
                        out["open_tasks"] += 1
                    continue
                if kind != 43 or not bool(item.IsMarkedAsTask):
                    continue
                completed = getattr(item, "TaskCompletedDate", None)
                if isinstance(completed, datetime) and 1900 < completed.year < 4000:
                    continue
                out["open_flagged_mail"] += 1
                due = getattr(item, "TaskDueDate", None)
                if isinstance(due, datetime) and 1900 < due.year < 4000 and due.date() < today:
                    out["overdue_flagged_mail"] += 1
            except Exception:
                continue
    except Exception as exc:
        out["error"] = _err(exc)
    return out


def collect(namespace: Any, inbox: Any, groups: dict[str, list[Any]], cutoff: datetime,
            receiver_addresses: list[str], recipient_smtp, force_deep: bool = False,
            scanned_ids: set[str] | None = None) -> dict[str, Any]:
    """Light checks every scan; heavy ones at most every 4 hours."""
    global _last_deep, _last_deep_result
    diag: dict[str, Any] = {"access": probe_access(namespace, inbox)}
    try:
        diag["outlook_version"] = str(namespace.Application.Version)
    except Exception:
        pass
    diag.update(_stores_and_accounts(namespace, inbox))
    now = time.time()
    if force_deep or now - _last_deep >= DEEP_INTERVAL_SECONDS or not _last_deep_result:
        deep: dict[str, Any] = {"collected_at": datetime.now().strftime("%Y-%m-%d %H:%M")}
        for key, func in (
            ("folders_outside_inbox", lambda: _folders_outside_inbox(namespace, inbox, cutoff, scanned_ids)),
            ("addressing_of_threads", lambda: _addressing(groups, receiver_addresses, recipient_smtp)),
            ("todo_list", lambda: _todo_flags(namespace)),
        ):
            try:
                deep[key] = func()
            except Exception as exc:
                deep[key] = {"error": _err(exc)}
        _last_deep, _last_deep_result = now, deep
    diag["deep"] = _last_deep_result
    return diag


# ---------------------------------------------------------------- report

def _hints(report: dict[str, Any]) -> list[str]:
    """Plain-language list of the likely reasons this PC is not flagging."""
    hints: list[str] = []
    counts = report.get("counts") or {}
    diag = report.get("diagnostics") or {}
    access = diag.get("access") or {}
    deep = diag.get("deep") or {}
    if report.get("profile_status"):
        hints.append("Scan skipped: " + str(report["profile_status"]))
    if report.get("error"):
        hints.append("Scan failed: " + str(report["error"]))
    if str(access.get("body_read", "")).startswith("FAILED") or counts.get("body_read_errors"):
        hints.append("Outlook blocked reading mail (security prompt denied/timed out or no antivirus).")
    if str(access.get("recipient_read", "")).startswith("FAILED"):
        hints.append("Outlook blocked reading recipients (security prompt).")
    mailbox = (report.get("mailbox") or {})
    if not mailbox.get("detected"):
        hints.append("Could not detect this PC's Outlook mailbox address.")
    elif mailbox.get("configured") and not mailbox.get("detected_matches_config"):
        hints.append("Outlook default mailbox differs from the SMTP address in DEA_Config.")
    outside = deep.get("folders_outside_inbox") or {}
    if outside.get("recent_folder_count"):
        hints.append(f"{outside['recent_folder_count']} folder(s) got recent mail but were not scanned "
                     "(folder limit reached or not a normal mail folder).")
    todo = deep.get("todo_list") or {}
    if todo.get("overdue_flagged_mail"):
        hints.append(f"{todo['overdue_flagged_mail']} overdue flagged mail(s) in To-Do; threads with an "
                     "open flag do not get a second flag - mark old ones done.")
    if counts.get("already_flagged"):
        hints.append(f"{counts['already_flagged']} matching thread(s) skipped because they already "
                     "have an open flag.")
    addressing = deep.get("addressing_of_threads") or {}
    listed = sum(addressing.get(k, 0) for k in ("sole_to", "to_with_others", "cc_only"))
    if addressing.get("not_listed_dl_or_bcc", 0) > listed:
        hints.append("Most mail reaches this user via a group/distribution list or Bcc, so only "
                     "greetings/team phrases can match.")
    if counts.get("messages_scanned", 0) == 0 and not report.get("error") and not report.get("profile_status"):
        hints.append("No messages found in the lookback window.")
    if (counts.get("open_threads", 0) > 0 and counts.get("matching_threads", 0) == 0
            and not hints):
        hints.append("Threads were read but none matched the names/team terms - check the "
                     "Employees sheet keywords (col E) for how people address this user.")
    return hints


def write_report(profile: dict[str, Any] | None, counts: dict[str, Any] | None,
                 error: str = "", status: str = "") -> str:
    """Write the report next to DEA's Logs. Never raises; returns the path or ''."""
    try:
        profile = profile or {}
        employee = str(profile.get("employee") or "").strip()
        shared = str(profile.get("shared_path") or "").strip()
        if not employee or not shared:
            return ""
        counts = dict(counts or {})
        diagnostics = counts.pop("diagnostics", None) or {}
        reasons = counts.pop("match_reasons", None) or {}
        calc_check = counts.pop("calc_check", None) or {}
        configured = [a for a in profile.get("recipient_addresses", []) if a]
        detected = str(counts.get("current_mailbox") or "")
        report: dict[str, Any] = {
            "employee": employee,
            "pc": socket.gethostname(),
            "windows_user": os.environ.get("USERNAME", ""),
            "scanner_version": scanner_version(),
            "written_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "status": status,
            "error": error,
            "profile_status": counts.get("profile_status", "") or profile.get("reason", ""),
            "settings": {
                "enabled": profile.get("enabled"),
                "lookback_days": profile.get("lookback_days"),
                "employee_terms": profile.get("employee_terms", []),
                "outlook_name_terms": counts.pop("display_name_terms", []),
                "global_terms": profile.get("global_terms", []),
                "terms_require_greeting": profile.get("team_terms_require_comma", []),
            },
            "mailbox": {
                "detected": detected,
                "configured": configured,
                "detected_matches_config": (detected.casefold() in {a.casefold() for a in configured})
                if detected and configured else None,
            },
            "counts": {k: v for k, v in counts.items()
                       if isinstance(v, (int, float, str)) and k not in ("current_mailbox", "profile_status")},
            "match_reasons": reasons,
            "calc_check": calc_check,
            "diagnostics": diagnostics,
        }
        report["likely_causes"] = _hints(report)
        folder = Path(shared) / "Logs" / REPORT_SUBFOLDER
        folder.mkdir(parents=True, exist_ok=True)
        target = folder / f"{_safe_filename(employee)}.json"
        temporary = target.with_suffix(".json.tmp")
        with temporary.open("w", encoding="utf-8") as stream:
            json.dump(report, stream, ensure_ascii=False, indent=2, default=str)
        os.replace(temporary, target)
        return str(target)
    except Exception:
        return ""
