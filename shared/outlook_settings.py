"""Shared controls consumed by the Outlook Team Scanner companion."""
import json
import os


FILENAME = "outlook_team_scanner.json"

RECURRENCE_TYPES = ("daily", "weekly", "monthly")


def path_for(shared_path):
    return os.path.join(shared_path, FILENAME)


def normalize_recurring_todo(item):
    """A clean recurring-To-Do dict, or None when `item` is unusable.

    Shape (published for the scanner on every PC):
      id, title, notes, start_date ("YYYY-MM-DD"), users (["*"] or names),
      recurrence {type: daily|weekly|monthly, interval >= 1,
                  weekdays [0=Mon..6=Sun] (weekly), day_of_month 1-31 (monthly)}
    """
    if not isinstance(item, dict):
        return None
    title = str(item.get("title") or "").strip()
    todo_id = str(item.get("id") or "").strip()
    if not title or not todo_id:
        return None
    rec = item.get("recurrence")
    rec = rec if isinstance(rec, dict) else {}
    rtype = str(rec.get("type") or "daily").lower()
    if rtype not in RECURRENCE_TYPES:
        rtype = "daily"
    try:
        interval = max(1, min(99, int(rec.get("interval", 1))))
    except (TypeError, ValueError):
        interval = 1
    weekdays = sorted({
        int(d) for d in (rec.get("weekdays") or [])
        if str(d).isdigit() and 0 <= int(d) <= 6
    })
    if rtype == "weekly" and not weekdays:
        weekdays = [0]
    try:
        day_of_month = max(1, min(31, int(rec.get("day_of_month", 1))))
    except (TypeError, ValueError):
        day_of_month = 1
    users = item.get("users")
    users = [str(u) for u in users if str(u).strip()] if isinstance(users, list) else []
    if not users or "*" in users:
        users = ["*"]
    return {
        "id": todo_id,
        "title": title,
        "notes": str(item.get("notes") or ""),
        "start_date": str(item.get("start_date") or "")[:10],
        "users": users,
        "recurrence": {
            "type": rtype,
            "interval": interval,
            "weekdays": weekdays,
            "day_of_month": day_of_month,
        },
    }


def load(shared_path):
    try:
        with open(path_for(shared_path), "r", encoding="utf-8") as stream:
            value = json.load(stream)
    except (OSError, json.JSONDecodeError):
        value = {}
    if not isinstance(value, dict):
        value = {}
    enabled = value.get("enabled_by_employee", {})
    keywords = value.get("keywords_by_employee", {})
    smtp_addresses = value.get("smtp_addresses_by_employee", {})
    team_terms = value.get("team_terms", [])
    team_terms_require_comma = value.get("team_terms_require_comma", [])
    reminders = value.get("reminders_enabled_by_employee", {})
    recurring_raw = value.get("recurring_todos", [])
    recurring = [
        todo for todo in (
            normalize_recurring_todo(entry)
            for entry in (recurring_raw if isinstance(recurring_raw, list) else [])
        ) if todo is not None
    ]
    return {
        "recurring_todos": recurring,
        "enabled_by_employee": enabled if isinstance(enabled, dict) else {},
        "keywords_by_employee": keywords if isinstance(keywords, dict) else {},
        "smtp_addresses_by_employee": smtp_addresses if isinstance(smtp_addresses, dict) else {},
        "team_terms": team_terms if isinstance(team_terms, list) else [],
        "team_terms_require_comma": team_terms_require_comma if isinstance(team_terms_require_comma, list) else [],
        "reminders_enabled_by_employee": reminders if isinstance(reminders, dict) else {},
    }


def save(shared_path, config, enabled_by_employee, reminders_enabled_by_employee=None,
         recurring_todos=None):
    """Publish current DEA keywords and per-user enablement atomically.

    `recurring_todos=None` keeps whatever is already published, so every
    other caller (startup publish, per-user switches) carries them through."""
    target = path_for(shared_path)
    os.makedirs(shared_path, exist_ok=True)
    prior = load(shared_path)
    prior_reminders = prior["reminders_enabled_by_employee"]
    reminders = reminders_enabled_by_employee if reminders_enabled_by_employee is not None else prior_reminders
    if recurring_todos is None:
        recurring = prior["recurring_todos"]
    else:
        recurring = [t for t in (normalize_recurring_todo(e) for e in recurring_todos) if t]
    value = {
        "recurring_todos": recurring,
        "team_terms": config.outlook_team_terms(),
        "team_terms_require_comma": config.outlook_team_terms_require_comma(),
        "enabled_by_employee": {
            str(name): bool(enabled)
            for name, enabled in enabled_by_employee.items()
        },
        "keywords_by_employee": {
            str(name): list(keywords)
            for name, keywords in config.employee_outlook_keywords.items()
            if keywords
        },
        "smtp_addresses_by_employee": {
            str(name): list(addresses)
            for name, addresses in config.employee_outlook_smtp.items()
        },
        "reminders_enabled_by_employee": {
            str(name): bool(enabled)
            for name, enabled in reminders.items()
        },
    }
    temporary = target + ".tmp"
    with open(temporary, "w", encoding="utf-8") as stream:
        json.dump(value, stream, indent=2, ensure_ascii=False)
        stream.write("\n")
    os.replace(temporary, target)
    return target
