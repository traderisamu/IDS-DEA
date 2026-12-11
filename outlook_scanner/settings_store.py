from __future__ import annotations

import json
import os
import subprocess
import sys
import uuid
from pathlib import Path
from typing import Any

import winreg

APP_NAME = "Outlook Team Scanner"
RUN_VALUE_NAME = "Outlook Team Scanner"
RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"
_LEGACY_SIGNATURE_MARKERS = {"mikael umali | pem", "www.ids-inc.net"}

_DEFAULTS: dict[str, Any] = {
    "lookback_days": 1,
    # Employee-specific keywords are published by DEA in the shared folder.
    # There is deliberately no generic fallback: common signature text must
    # not cause mail to be flagged for everyone.
    "team_terms": [],
    "recipient_addresses": [],
    "signature_markers": [
        "--",
        "Regards,",
        "Best regards,",
        "Sincerely,",
        "Sent from my",
    ],
    "start_with_windows": False,
}


def data_directory() -> Path:
    base = os.environ.get("LOCALAPPDATA")
    root = Path(base) if base else Path.home() / "AppData" / "Local"
    path = root / APP_NAME
    path.mkdir(parents=True, exist_ok=True)
    return path


def settings_path() -> Path:
    return data_directory() / "settings.json"


DEFAULT_SCAN_INTERVAL_MINUTES = 60
MIN_SCAN_INTERVAL_MINUTES = 5
MAX_SCAN_INTERVAL_MINUTES = 1440


def scan_interval_minutes() -> int:
    """Minutes between automatic scans: the per-PC value DEA saves in its
    identity file (Outlook Settings...), default 60. Read fresh each time so
    a change in DEA applies from the next timer tick without a restart."""
    appdata = os.environ.get("APPDATA")
    if appdata:
        try:
            with (Path(appdata) / "IDS_DEA_Logger" / "dea_app_settings.json").open(
                "r", encoding="utf-8"
            ) as stream:
                value = json.load(stream).get("outlook_scan_interval_minutes")
        except (OSError, ValueError, AttributeError):
            value = None
        if isinstance(value, int) and not isinstance(value, bool):
            return min(MAX_SCAN_INTERVAL_MINUTES, max(MIN_SCAN_INTERVAL_MINUTES, value))
    return DEFAULT_SCAN_INTERVAL_MINUTES


def dea_scanner_profile() -> dict[str, Any]:
    """Return the shared DEA scanner settings for this Windows profile.

    DEA pins an employee and resolved shared path in its per-user settings.
    Missing identity/configuration fails closed; an omitted toggle defaults
    enabled to allow staged rollout while the admin sets explicit choices.
    """
    appdata = os.environ.get("APPDATA")
    if not appdata:
        return {"available": False, "reason": "DEA identity is unavailable."}
    identity_path = Path(appdata) / "IDS_DEA_Logger" / "dea_app_settings.json"
    try:
        with identity_path.open("r", encoding="utf-8") as stream:
            identity = json.load(stream)
    except (OSError, json.JSONDecodeError):
        return {"available": False, "reason": "DEA identity is unavailable."}
    if not isinstance(identity, dict):
        return {"available": False, "reason": "DEA identity is unavailable."}
    employee = str(identity.get("employee_name") or "").strip()
    shared_path = str(identity.get("shared_path") or "").strip()
    if not employee or not shared_path:
        return {"available": False, "reason": "Choose your employee in DEA first."}

    # DEA is authoritative when it has these keys. Older per-PC companion
    # settings remain a migration fallback only when a DEA key is absent.
    legacy = load_settings()
    if "outlook_lookback_days" in identity:
        days = identity.get("outlook_lookback_days")
        if isinstance(days, bool) or not isinstance(days, int):
            days = 1
        days = min(3650, max(1, days))
    else:
        days = legacy["lookback_days"]
    if "outlook_recipient_addresses" in identity:
        addresses = _string_list(identity.get("outlook_recipient_addresses"), [])
    else:
        addresses = list(legacy["recipient_addresses"])

    try:
        with (Path(shared_path) / "outlook_team_scanner.json").open(
            "r", encoding="utf-8"
        ) as stream:
            config = json.load(stream)
    except (OSError, json.JSONDecodeError):
        return {"available": False, "reason": "DEA Outlook settings are unavailable.",
                "employee": employee, "shared_path": shared_path}
    if not isinstance(config, dict):
        return {"available": False, "reason": "DEA Outlook settings are invalid.",
                "employee": employee, "shared_path": shared_path}

    toggles = config.get("enabled_by_employee")
    keywords = config.get("keywords_by_employee")
    if not isinstance(toggles, dict) or not isinstance(keywords, dict):
        return {"available": False, "reason": "DEA Outlook settings are invalid.",
                "employee": employee, "shared_path": shared_path}
    employee_key = next(
        (key for key in toggles if str(key).casefold() == employee.casefold()), None
    )
    enabled = toggles.get(employee_key, True) if employee_key is not None else True
    if not isinstance(enabled, bool):
        enabled = False
    reminders_by_employee = config.get("reminders_enabled_by_employee", {})
    if not isinstance(reminders_by_employee, dict):
        reminders_by_employee = {}
    reminder_key = next(
        (key for key in reminders_by_employee if str(key).casefold() == employee.casefold()), None
    )
    reminders_enabled = (
        reminders_by_employee.get(reminder_key, True) if reminder_key is not None else True
    )
    if not isinstance(reminders_enabled, bool):
        reminders_enabled = True
    keyword_key = next(
        (key for key in keywords if str(key).casefold() == employee.casefold()), None
    )
    employee_terms = (
        _string_list(keywords.get(keyword_key), []) if keyword_key is not None else []
    )
    smtp_by_employee = config.get("smtp_addresses_by_employee", {})
    if not isinstance(smtp_by_employee, dict):
        smtp_by_employee = {}
    smtp_key = next(
        (key for key in smtp_by_employee if str(key).casefold() == employee.casefold()), None
    )
    addresses = (
        _string_list(smtp_by_employee.get(smtp_key), [])
        if smtp_key is not None else addresses
    )
    global_terms = _string_list(
        config.get("team_terms", ["Engineering", "Design", "Eng'g"]), []
    )
    comma_terms = _string_list(
        config.get("team_terms_require_comma", ["Engg"]), ["Engg"]
    )
    terms = []
    seen_terms = set()
    for term in [*global_terms, *employee_terms]:
        if term.casefold() not in seen_terms:
            seen_terms.add(term.casefold())
            terms.append(term)
    return {
        "available": True,
        "employee": employee,
        "shared_path": shared_path,
        "enabled": enabled,
        "reminders_enabled": reminders_enabled,
        "team_terms": terms,
        # Kept separate so the scanner can match team terms and personal
        # names with different strictness (see outlook_scanner).
        "global_terms": global_terms,
        "employee_terms": employee_terms,
        "recurring_todos": recurring_todos_for(employee, config.get("recurring_todos")),
        "team_terms_require_comma": comma_terms,
        "lookback_days": days,
        "recipient_addresses": addresses,
        "reason": "Scanner is turned off by the DEA administrator." if not enabled else "",
    }


def recurring_todos_for(employee: str, raw: Any) -> list[dict[str, Any]]:
    """The admin-published recurring To-Dos that apply to `employee`
    (users ["*"] or a name list), validated and with safe defaults."""
    if not isinstance(raw, list):
        return []
    mine = []
    for entry in raw:
        if not isinstance(entry, dict):
            continue
        todo_id = str(entry.get("id") or "").strip()
        title = str(entry.get("title") or "").strip()
        rec = entry.get("recurrence")
        if not todo_id or not title or not isinstance(rec, dict):
            continue
        users = entry.get("users")
        users = users if isinstance(users, list) else ["*"]
        if "*" not in users and not any(
            str(u).casefold() == employee.casefold() for u in users
        ):
            continue
        rtype = str(rec.get("type") or "daily").lower()
        if rtype not in {"daily", "weekly", "monthly"}:
            continue

        def _int(value: Any, low: int, high: int, default: int) -> int:
            try:
                return max(low, min(high, int(value)))
            except (TypeError, ValueError):
                return default

        weekdays = sorted({
            int(d) for d in (rec.get("weekdays") or [])
            if str(d).isdigit() and 0 <= int(d) <= 6
        }) or [0]
        mine.append({
            "id": todo_id,
            "title": title,
            "notes": str(entry.get("notes") or ""),
            "start_date": str(entry.get("start_date") or "")[:10],
            "recurrence": {
                "type": rtype,
                "interval": _int(rec.get("interval"), 1, 99, 1),
                "weekdays": weekdays,
                "day_of_month": _int(rec.get("day_of_month"), 1, 31, 1),
            },
        })
    return mine


def recurring_state_path() -> Path:
    return data_directory() / "recurring-todos.json"


def load_recurring_state() -> dict[str, dict[str, str]]:
    """{todo_id: {signature, entry_id, store_id}} for tasks this scanner made."""
    try:
        with recurring_state_path().open("r", encoding="utf-8") as stream:
            data = json.load(stream)
    except (OSError, json.JSONDecodeError):
        return {}
    return data if isinstance(data, dict) else {}


def save_recurring_state(state: dict[str, dict[str, str]]) -> None:
    target = recurring_state_path()
    temporary = target.with_name(target.name + ".tmp")
    with temporary.open("w", encoding="utf-8") as stream:
        json.dump(state, stream, indent=2)
    temporary.replace(target)


def tracked_flags_path() -> Path:
    return data_directory() / "scanner-owned-flags.json"


def status_path() -> Path:
    return data_directory() / "status.json"


def control_path() -> Path:
    return data_directory() / "control.json"


def consume_control_command() -> dict[str, str] | None:
    """Claim and remove one command file without deleting a newer write."""
    source = control_path()
    claim = source.with_name(f"control.{uuid.uuid4().hex}.processing")
    try:
        source.replace(claim)
    except FileNotFoundError:
        return None
    except OSError:
        return None
    try:
        with claim.open("r", encoding="utf-8") as stream:
            command = json.load(stream)
        if not isinstance(command, dict):
            return None
        command_id = command.get("id")
        name = command.get("command")
        if not isinstance(command_id, str) or not isinstance(name, str):
            return None
        if name not in {"scan", "review", "toggle_pause"}:
            return None
        return {"id": command_id, "command": name}
    except (OSError, json.JSONDecodeError):
        return None
    finally:
        try:
            claim.unlink()
        except OSError:
            pass


def _string_list(value: Any, fallback: list[str]) -> list[str]:
    if not isinstance(value, list):
        return list(fallback)
    return [item.strip() for item in value if isinstance(item, str) and item.strip()]


def normalize_settings(value: Any) -> dict[str, Any]:
    source = value if isinstance(value, dict) else {}
    days = source.get("lookback_days", _DEFAULTS["lookback_days"])
    if isinstance(days, bool) or not isinstance(days, int):
        days = _DEFAULTS["lookback_days"]
    days = min(3650, max(1, days))
    if "signature_markers" in source and isinstance(source["signature_markers"], list):
        markers = [
            marker
            for marker in _string_list(source["signature_markers"], [])
            if marker.casefold() not in _LEGACY_SIGNATURE_MARKERS
        ]
    else:
        markers = list(_DEFAULTS["signature_markers"])
    startup = source.get("start_with_windows", False)
    return {
        "lookback_days": days,
        "team_terms": _string_list(source.get("team_terms"), _DEFAULTS["team_terms"]),
        "recipient_addresses": _string_list(
            source.get("recipient_addresses"), _DEFAULTS["recipient_addresses"]
        ),
        "signature_markers": markers,
        "start_with_windows": startup if isinstance(startup, bool) else False,
    }


def load_settings() -> dict[str, Any]:
    try:
        with settings_path().open("r", encoding="utf-8") as stream:
            stored = json.load(stream)
    except (OSError, json.JSONDecodeError):
        return normalize_settings(_DEFAULTS)
    normalized = normalize_settings(stored)
    if isinstance(stored, dict) and stored.get("signature_markers") != normalized["signature_markers"]:
        try:
            save_settings(normalized)
        except OSError:
            pass
    return normalized


def save_settings(value: dict[str, Any]) -> None:
    normalized = normalize_settings(value)
    target = settings_path()
    temporary = target.with_suffix(".json.tmp")
    with temporary.open("w", encoding="utf-8") as stream:
        json.dump(normalized, stream, indent=2, ensure_ascii=False)
        stream.write("\n")
    temporary.replace(target)


def load_tracked_flags() -> list[dict[str, str]]:
    try:
        with tracked_flags_path().open("r", encoding="utf-8") as stream:
            stored = json.load(stream)
    except (OSError, json.JSONDecodeError):
        return []
    if not isinstance(stored, list):
        return []
    result = []
    seen = set()
    for item in stored:
        if not isinstance(item, dict):
            continue
        entry_id = item.get("entry_id")
        store_id = item.get("store_id")
        if not isinstance(entry_id, str) or not isinstance(store_id, str):
            continue
        if not entry_id or not store_id or (entry_id, store_id) in seen:
            continue
        seen.add((entry_id, store_id))
        result.append({"entry_id": entry_id, "store_id": store_id})
    return result


def save_tracked_flags(flags: list[dict[str, str]]) -> None:
    cleaned = []
    seen = set()
    for item in flags:
        entry_id = str(item.get("entry_id", ""))
        store_id = str(item.get("store_id", ""))
        if not entry_id or not store_id or (entry_id, store_id) in seen:
            continue
        seen.add((entry_id, store_id))
        cleaned.append({"entry_id": entry_id, "store_id": store_id})
    target = tracked_flags_path()
    temporary = target.with_suffix(".json.tmp")
    with temporary.open("w", encoding="utf-8") as stream:
        json.dump(cleaned, stream, ensure_ascii=False)
        stream.write("\n")
    temporary.replace(target)


def add_tracked_flag(entry_id: str, store_id: str) -> None:
    if not entry_id or not store_id:
        raise ValueError("Both Outlook item and store IDs are required for ownership tracking.")
    records = load_tracked_flags()
    key = (entry_id, store_id)
    if any((record["entry_id"], record["store_id"]) == key for record in records):
        return
    records.append({"entry_id": entry_id, "store_id": store_id})
    save_tracked_flags(records)


def remove_tracked_flags(keys: list[tuple[str, str]]) -> None:
    removed = set(keys)
    if not removed:
        return
    records = load_tracked_flags()
    save_tracked_flags(
        [
            record
            for record in records
            if (record["entry_id"], record["store_id"]) not in removed
        ]
    )


def _startup_command() -> str:
    parts = [sys.executable]
    if not getattr(sys, "frozen", False):
        parts.append(str(Path(__file__).with_name("main.py").resolve()))
    parts.append("--hidden")
    return subprocess.list2cmdline(parts)


def set_start_with_windows(enabled: bool) -> None:
    if enabled:
        with winreg.CreateKeyEx(
            winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_SET_VALUE
        ) as key:
            winreg.SetValueEx(key, RUN_VALUE_NAME, 0, winreg.REG_SZ, _startup_command())
        return

    try:
        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_SET_VALUE
        ) as key:
            winreg.DeleteValue(key, RUN_VALUE_NAME)
    except FileNotFoundError:
        pass
