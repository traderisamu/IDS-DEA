from __future__ import annotations

import logging
import re
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import Any

from settings_store import (
    add_tracked_flag,
    load_recurring_state,
    load_tracked_flags,
    remove_tracked_flags,
    save_recurring_state,
)

_FILESYSTEM_PATH_RE = re.compile(
    r'"(?:[A-Za-z]:[\\/]|\\\\)[^"\r\n]*"'
    r'|(?<![\w])(?:[A-Za-z]:[\\/](?:[^\s\\/:*?"<>|]+[\\/])*[^\s\\/:*?"<>|]*'
    r'|\\\\[^\s\\/:*?"<>|]+[\\/][^\s\\/:*?"<>|]+(?:[\\/][^\s\\/:*?"<>|]+)*)'
)


class OutlookUnavailable(RuntimeError):
    """Raised when Classic Outlook is not already running."""


@dataclass
class MessageRef:
    item: Any
    timestamp: datetime
    direction: str


def _quote_or_signature_start(line: str, signature_markers: list[str]) -> bool:
    candidate = line.strip()
    lowered = candidate.casefold()
    if not candidate:
        return False

    if re.match(r"^-{2,}\s*(original|forwarded) message\s*-{2,}$", candidate, re.I):
        return True
    if re.match(r"^begin forwarded message\s*:", candidate, re.I):
        return True
    if re.match(r"^on .{1,240}\s+wrote\s*:\s*$", candidate, re.I):
        return True
    if re.match(r"^(from|sent|to|subject)\s*:\s+\S", candidate, re.I):
        return True

    built_in_signoffs = ("thanks,", "thank you,", "best,", "all the best,")
    return any(
        lowered.startswith(marker.strip().casefold())
        for marker in (*signature_markers, *built_in_signoffs)
        if marker.strip()
    )


def _contact_cues(line: str) -> set[str]:
    cues: set[str] = set()
    if re.search(r"[\w.+-]+@[\w.-]+\.[A-Za-z]{2,}", line):
        cues.add("email")
    if re.search(r"(?:https?://|www\.)\S+", line, re.IGNORECASE):
        cues.add("url")
    if sum(character.isdigit() for character in line) >= 7:
        cues.add("phone")
    if re.search(
        r"\b(?:P\.?\s*O\.?\s*Box|Suite|Ste\.?|Street|St\.?|Road|Rd\.?|Drive|Dr\.?|Boulevard|Blvd\.?|Avenue|Ave\.?|Lane|Ln\.?|Parkway|Pkwy)\b|\b[A-Z]{2}\s+\d{5}(?:-\d{4})?\b",
        line,
        re.IGNORECASE,
    ):
        cues.add("address")
    return cues


def _trailing_contact_signature_start(lines: list[str]) -> int | None:
    last_content = len(lines) - 1
    while last_content >= 0 and not lines[last_content].strip():
        last_content -= 1
    if last_content < 0:
        return None

    contact_start = last_content + 1
    cue_types: set[str] = set()
    cue_lines = 0
    for index in range(last_content, -1, -1):
        line = lines[index].strip()
        if not line:
            continue
        cues = _contact_cues(line)
        if not cues:
            break
        contact_start = index
        cue_lines += 1
        cue_types.update(cues)

    if cue_lines < 3 or len(cue_types) < 3:
        return None

    preceding_blank = next(
        (index for index in range(contact_start - 1, -1, -1) if not lines[index].strip()),
        None,
    )
    if preceding_blank is None:
        return None
    heading_lines = [line for line in lines[preceding_blank + 1:contact_start] if line.strip()]
    if len(heading_lines) > 2:
        return None
    # Include the short name/title heading before the contact lines: team
    # terms such as "Engineering" commonly appear in job titles there.
    return preceding_blank + 1


def _new_message_text(body: str, signature_markers: list[str]) -> str:
    lines = (body or "").replace("\r\n", "\n").replace("\r", "\n").split("\n")
    unquoted_lines = []
    for line in lines:
        if line.lstrip().startswith(">"):
            continue
        if _quote_or_signature_start(line, signature_markers):
            return "\n".join(unquoted_lines).strip()
        unquoted_lines.append(line)
    contact_start = _trailing_contact_signature_start(unquoted_lines)
    if contact_start is not None:
        return "\n".join(unquoted_lines[:contact_start]).strip()
    return "\n".join(unquoted_lines).strip()


# --- Team-term matching (two tiers) -------------------------------------
# Tier 1 (always flags): a team term or the user's name used as an ADDRESS -
#   "Engineering," / "Hi Engineering Team," / "Jay, Engineering:" at the start
#   of a line, "@engineering", or "Engineering team/dept/group" anywhere.
# Tier 2 (loose bare word): only when the user is not merely on Cc AND the
#   new text asks for something (question mark, please, review, ...).
# Bare weak words (e.g. "Design") never flag on their own, and the company
#   name is removed from the text first.
_WEAK_TERMS = {"design"}
_TITLE_RE = re.compile(
    r"(?:director|manager|supervisor|head|vp|vice\s+president|chief|lead|principal|coordinator)"
    r"\s+(?:of\s+)?(?:[\w&']+\s+){0,2}?(?:engineering|design|engg|eng'g)",
    re.IGNORECASE,
)
_SIG_LINE_RE = re.compile(
    r"^.*(?:\|.*\||(?:office|cell|mobile|tel|phone|fax)\s*:|\d{3}[-.\s]\d{3}[-.\s]\d{4}).*$",
    re.IGNORECASE | re.MULTILINE,
)
_LEAD_ADDRESSEE_RE = re.compile(
    r"\A\s*(?:(?:hi|hello|hey|dear)\s+)?([A-Z][\w'-]+(?:\s*(?:,|&|/|and)\s*[A-Z][\w'-]+){0,3})\s*[,:]"
)
_NOT_A_NAME = {"thanks", "thank", "please", "regards", "however", "also", "note", "fyi", "hi", "hello",
               "hey", "dear", "all", "team", "everyone", "sorry", "yes", "no", "ok", "okay", "good",
               "attached", "see", "per", "re", "fw", "fwd"}

_STOP_PHRASES = ("international design services", "ids-inc.net", "ids-inc.com")
_GREETING = r"(?:(?:hi|hello|hey|dear|good\s+(?:morning|afternoon|evening)|attn\.?|attention)\b[\s,:\-]*)?"
_LEAD_NAMES = r"(?:[\w'.&-]+\s*(?:,|&|/|\band\b)\s*){0,3}"
_TEAM_SUFFIX = r"(?:team|dept\.?|department|group|folks|guys|everyone|all)"
_LINE_END = r"\s*(?:[,:!–—\-]|$)"
_REQUEST_CUE_RE = re.compile(
    r"\?|\b(?:please|pls|kindly|can you|could you|would you|need(?:s|ed)?|review|"
    r"check|approve|confirm|advise|let me know|asap|urgent|deadline|due)\b",
    re.IGNORECASE,
)
_match_log = logging.getLogger("outlook_team_scanner.matcher")


def _term_pattern(term: str) -> str:
    return r"\s+".join(re.escape(word) for word in term.split())


def _clean_terms(values: list[str] | None) -> list[str]:
    seen: set[str] = set()
    cleaned = []
    for value in values or []:
        text = str(value).strip().rstrip(",").strip()
        if text and text.casefold() not in seen:
            seen.add(text.casefold())
            cleaned.append(text)
    return cleaned


def _team_term_reason(
    body: str,
    global_terms: list[str],
    names: list[str],
    signature_markers: list[str],
    require_comma_terms: list[str] | None = None,
    direct_to: Any = None,
) -> str:
    """Why this message text addresses the user/team, or "" when it does not.

    `direct_to` is an optional callable returning False when the user is only
    on Cc (evaluated lazily - it touches Outlook recipients)."""
    text = _new_message_text(body, signature_markers)
    text = _FILESYSTEM_PATH_RE.sub(" ", text)
    for phrase in _STOP_PHRASES:
        text = re.sub(re.escape(phrase), " ", text, flags=re.IGNORECASE)
    text = _SIG_LINE_RE.sub(" ", _TITLE_RE.sub(" ", text))
    if not text.strip():
        return ""

    strict_only = {value.casefold() for value in _clean_terms(require_comma_terms)}
    team = _clean_terms(global_terms)
    people = [name for name in _clean_terms(names) if len(name) >= 3]
    flags = re.IGNORECASE | re.MULTILINE

    def strong(term: str, is_team: bool) -> str:
        pat = _term_pattern(term)
        needs_suffix = term.casefold() in _WEAK_TERMS  # strict terms may stand alone as a greeting ("Engg,")
        if re.search(rf"(?<!\w)@{pat}(?!\w)", text, re.IGNORECASE):
            return f"@{term}"
        if is_team and re.search(
            rf"(?<!\w){pat}\s+(?:team|dept\.?|department|group)(?!\w)", text, re.IGNORECASE
        ):
            return f"team-phrase:{term}"
        suffix = rf"\s+{_TEAM_SUFFIX}" if needs_suffix else rf"(?:\s+{_TEAM_SUFFIX})?"
        if re.search(
            rf"^[ \t]*{_GREETING}{_LEAD_NAMES}(?<!\w){pat}{suffix}{_LINE_END}", text, flags
        ):
            return f"greeting:{term}"
        return ""

    for term in team:
        reason = strong(term, True)
        if reason:
            return reason
    for name in people:
        reason = strong(name, False)
        if reason:
            return "name-" + reason

    if not _REQUEST_CUE_RE.search(text):
        return ""
    lead = _LEAD_ADDRESSEE_RE.match(text)
    if lead:
        addressed = [w for w in re.split(r"\s*(?:,|&|/|and)\s*", lead.group(1)) if w]
        if addressed and all(w.casefold() not in _NOT_A_NAME for w in addressed):
            mine = {t.casefold() for t in people + team}
            if not any(w.casefold() in mine for w in addressed):
                return ""  # opens by greeting someone else: not a loose match for us
    if direct_to is not None:
        try:
            if not direct_to():
                return ""
        except Exception:
            pass
    for term in [t for t in team if t.casefold() not in _WEAK_TERMS and t.casefold() not in strict_only] + people:
        if re.search(rf"(?<!\w){_term_pattern(term)}(?!\w)", text, re.IGNORECASE):
            return f"loose:{term}+request"
    return ""


def _display_name_tokens(namespace: Any) -> list[str]:
    """Names this mailbox is actually written as in Outlook (e.g. the
    surname people use when DEA only knows another one). Best-effort."""
    try:
        raw = str(namespace.CurrentUser.Name or "").strip()
    except Exception:
        return []
    if not raw:
        return []
    parts = [piece.strip() for piece in re.split(r"[,\s]+", raw) if piece.strip()]
    tokens = [raw.replace(",", " ")] if len(parts) > 1 else []
    tokens.extend(piece for piece in parts if len(piece) >= 3)
    return _clean_terms(tokens)


def _user_is_cc_only(item: Any, addresses: list[str]) -> bool:
    """True when the user's address is among Cc recipients and not in To.
    Unknown/unresolvable => False, so a message is never skipped on doubt."""
    expected = {_normalize_address(address) for address in addresses}
    expected.discard("")
    if not expected:
        return False
    in_to = in_cc = False
    try:
        recipients = item.Recipients
        for index in range(1, int(recipients.Count) + 1):
            recipient = recipients.Item(index)
            kind = int(recipient.Type)
            if kind not in (1, 2):
                continue
            if _recipient_smtp_address(recipient) in expected:
                if kind == 1:
                    in_to = True
                else:
                    in_cc = True
    except Exception:
        return False
    return in_cc and not in_to


def _normalize_address(value: Any) -> str:
    address = str(value or "").strip().strip("<>")
    if address.casefold().startswith("smtp:"):
        address = address[5:]
    return address.casefold() if "@" in address else ""


def _recipient_smtp_address(recipient: Any) -> str:
    try:
        entry = recipient.AddressEntry
    except Exception:
        entry = None
    if entry is None:
        return _normalize_address(getattr(recipient, "Address", ""))

    try:
        if str(entry.Type).casefold() == "smtp":
            address = _normalize_address(entry.Address)
            if address:
                return address
    except Exception:
        pass

    for method_name in ("GetExchangeUser", "GetExchangeDistributionList"):
        try:
            exchange_entry = getattr(entry, method_name)()
            address = _normalize_address(exchange_entry.PrimarySmtpAddress)
            if address:
                return address
        except Exception:
            pass

    try:
        address = _normalize_address(
            entry.PropertyAccessor.GetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
            )
        )
        if address:
            return address
    except Exception:
        pass

    return _normalize_address(getattr(entry, "Address", ""))


def _matches_receiver_rule(item: Any, configured_addresses: list[str]) -> bool:
    expected = {_normalize_address(address) for address in configured_addresses}
    expected.discard("")
    if not expected:
        return False

    try:
        recipients = item.Recipients
        to_recipients = []
        for index in range(1, int(recipients.Count) + 1):
            recipient = recipients.Item(index)
            if int(recipient.Type) == 1:  # Outlook olTo
                to_recipients.append(recipient)
        if len(to_recipients) != 1:
            return False
        return _recipient_smtp_address(to_recipients[0]) in expected
    except Exception:
        return False


def _only_to_address(item: Any, expected_address: str) -> bool:
    expected = _normalize_address(expected_address)
    if not expected:
        return False
    try:
        recipients = item.Recipients
        if int(recipients.Count) != 1:
            return False
        recipient = recipients.Item(1)
        return int(recipient.Type) == 1 and _recipient_smtp_address(recipient) == expected
    except Exception:
        return False


def _current_mailbox_smtp(namespace: Any) -> str:
    try:
        return _recipient_smtp_address(namespace.CurrentUser)
    except Exception:
        return ""


def _normalize_local_time(value: Any) -> datetime | None:
    if not isinstance(value, datetime):
        return None
    if value.tzinfo is not None:
        return value.astimezone().replace(tzinfo=None)
    return value


def _clear_tracked_reminders(namespace: Any) -> int:
    """Clear only reminders attached to scanner-owned Outlook flags."""
    cleared = 0
    for record in load_tracked_flags():
        try:
            item = namespace.GetItemFromID(record["entry_id"], record["store_id"])
            if not bool(item.IsMarkedAsTask) or not bool(item.ReminderSet):
                continue
            item.ReminderSet = False
            item.Save()
            cleared += 1
        except Exception:
            continue
    return cleared


def _is_no_date_flag(item: Any) -> bool:
    try:
        due = item.TaskDueDate
    except Exception:
        return False
    if due is None:
        return True
    due = _normalize_local_time(due)
    return due is not None and (due.year <= 1900 or due.year >= 4000)


def _is_completed_task(item: Any) -> bool:
    try:
        completed = _normalize_local_time(item.TaskCompletedDate)
    except Exception:
        return False
    return completed is not None and 1900 < completed.year < 4000


def _review_row(item: Any, entry_id: str, store_id: str, date_value: Any, source: str) -> dict[str, Any]:
    timestamp = _normalize_local_time(date_value)
    return {
        "entry_id": entry_id,
        "store_id": store_id,
        "date": timestamp,
        "subject": str(getattr(item, "Subject", "(no subject)") or "(no subject)"),
        "source": source,
    }


def review_flag_candidates(settings: dict[str, Any], tracked_flags: list[dict[str, str]]) -> dict[str, Any]:
    from settings_store import dea_scanner_profile

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    try:
        try:
            outlook = win32com.client.GetActiveObject("Outlook.Application")
        except Exception as exc:
            raise OutlookUnavailable("Classic Outlook is not running.") from exc

        namespace = outlook.GetNamespace("MAPI")
        tracked_rows = []
        stale_tracked = []
        tracked_keys = set()
        for record in tracked_flags:
            entry_id = record["entry_id"]
            store_id = record["store_id"]
            key = (entry_id, store_id)
            tracked_keys.add(key)
            try:
                item = namespace.GetItemFromID(entry_id, store_id)
                if _is_completed_task(item):
                    stale_tracked.append(key)
                    continue
                if not bool(item.IsMarkedAsTask):
                    stale_tracked.append(key)
                    continue
                timestamp = _normalize_local_time(getattr(item, "ReceivedTime", None))
                if timestamp is None:
                    timestamp = _normalize_local_time(getattr(item, "SentOn", None))
                tracked_rows.append(
                    _review_row(item, entry_id, store_id, timestamp, "tracked")
                )
            except Exception:
                stale_tracked.append(key)

        counts = {
            "messages_scanned": 0,
            "open_threads": 0,
            "matching_threads": 0,
            "flagged": 0,
            "already_flagged": 0,
            "tracking_errors": 0,
            "missing_conversation_id": 0,
            "skipped_items": 0,
            "flag_errors": 0,
        }
        groups: dict[str, list[MessageRef]] = defaultdict(list)
        legacy_rows = []
        current_mailbox = _current_mailbox_smtp(namespace)
        cutoff = datetime.now() - timedelta(days=14)
        for folder in _inbox_folders(namespace.GetDefaultFolder(6), namespace):
            try:
                _collect_recent(folder, "ReceivedTime", "inbound", cutoff, groups, counts)
            except Exception:
                counts["skipped_items"] += 1
        _collect_recent(
            namespace.GetDefaultFolder(5), "SentOn", "outbound", cutoff, groups, counts
        )

        profile = settings.get("dea_profile")
        if not isinstance(profile, dict):
            profile = dea_scanner_profile()
        available = bool(profile.get("available"))
        global_terms = (
            profile.get("global_terms", profile.get("team_terms", [])) if available else []
        )
        person_names = [*profile.get("employee_terms", []), *_display_name_tokens(namespace)] if available else []
        receiver_addresses = profile.get(
            "recipient_addresses", settings.get("recipient_addresses", [])
        )
        if current_mailbox:
            receiver_addresses = [*receiver_addresses, current_mailbox]
        markers = settings["signature_markers"]
        for messages in groups.values():
            status, target = _select_flag_target(
                messages, global_terms, person_names, markers,
                profile.get("team_terms_require_comma", []),
                receiver_addresses, current_mailbox, ignore_marked=True,
            )
            if status != "match":
                continue
            latest = target["msg"]
            try:
                if not bool(latest.item.IsMarkedAsTask) or not _is_no_date_flag(latest.item):
                    continue
                entry_id = str(latest.item.EntryID or "")
                store_id = str(latest.item.Parent.StoreID or "")
                if not entry_id or not store_id or (entry_id, store_id) in tracked_keys:
                    continue
                legacy_rows.append(
                    _review_row(latest.item, entry_id, store_id, latest.timestamp, "legacy")
                )
            except Exception:
                continue

        return {
            "tracked": tracked_rows,
            "legacy": legacy_rows,
            "stale_tracked": stale_tracked,
            "mailbox_resolved": bool(current_mailbox),
            "messages_scanned": counts["messages_scanned"],
        }
    finally:
        pythoncom.CoUninitialize()


def _select_flag_target(
    messages: list[MessageRef],
    global_terms: list[str],
    person_names: list[str],
    markers: list[str],
    require_comma: list[str],
    receiver_addresses: list[str],
    current_mailbox: str,
    counts: dict[str, int] | None = None,
    ignore_marked: bool = False,
) -> tuple[str, dict[str, Any] | None]:
    """Choose the message in a thread that should carry the to-do flag.

    The newest *inbound* message that matches the team rules is the target,
    even if the user has replied since: a thread stays flagged until its
    to-do is marked done. Returns (status, target); status is one of
    skip / nomatch / completed / already_flagged / match.
    """
    ordered = sorted(messages, key=lambda message: message.timestamp, reverse=True)
    latest = ordered[0]
    inbound = [message for message in ordered if message.direction == "inbound"]
    self_addressed = (
        latest.direction == "outbound"
        and bool(current_mailbox)
        and _only_to_address(latest.item, current_mailbox)
    )
    if not inbound and not self_addressed:
        return "skip", None

    candidates = [(message, False) for message in inbound]
    if self_addressed:
        candidates.append((latest, True))

    for message, is_self in candidates:
        try:
            reason = _team_term_reason(
                message.item.Body, global_terms, person_names, markers, require_comma,
                direct_to=lambda item=message.item: not _user_is_cc_only(item, receiver_addresses),
            )
        except Exception as exc:
            if counts is not None:
                counts["skipped_items"] += 1
                counts["body_read_errors"] = counts.get("body_read_errors", 0) + 1
                counts["last_read_error"] = f"{type(exc).__name__}: {exc}"[:200]
            reason = ""
        if not reason and not is_self and _matches_receiver_rule(message.item, receiver_addresses):
            reason = "sole-to-recipient"
        if not reason:
            continue
        target = {
            "msg": message,
            "reason": reason,
            "self_addressed": is_self,
            "replied_after": any(
                other.direction == "outbound" and other.timestamp > message.timestamp
                for other in ordered
            ),
        }
        if _is_completed_task(message.item):
            return "completed", target
        if not ignore_marked:
            # One live to-do per thread: any open flag in it counts as flagged.
            for other in inbound:
                try:
                    if bool(other.item.IsMarkedAsTask) and not _is_completed_task(other.item):
                        return "already_flagged", target
                except Exception:
                    continue
        return "match", target
    return "nomatch", None


_MAX_SUBFOLDER_DEPTH = 6
_MAX_SUBFOLDERS = 600


# Folders never scanned for incoming mail (and their subfolders): Deleted,
# Outbox, Sent (read separately), Drafts, Conflicts, Sync Issues, Local and
# Server Failures, Junk, RSS.
_EXCLUDED_DEFAULT_FOLDERS = (3, 4, 5, 16, 19, 20, 21, 22, 23, 25)
# Outlook/Teams system folders that look like mail folders (Teams chats live in
# Conversation History) plus Archive (already handled mail).
_EXCLUDED_FOLDER_NAMES = {
    "archive", "conversation history", "conversation action settings",
    "eventcheckpoints", "files", "news feed", "quick step settings",
    "social activity notifications", "yammer root", "rss feeds", "rss subscriptions",
}
_PR_ATTR_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x10F4000B"


def _is_hidden_folder(folder: Any) -> bool:
    try:
        return bool(folder.PropertyAccessor.GetProperty(_PR_ATTR_HIDDEN))
    except Exception:
        return False


def _inbox_folders(inbox: Any, namespace: Any = None) -> list[Any]:
    """Every mail folder of the default mailbox that can hold incoming mail.

    People file job mail anywhere - under the Inbox or in folders at the
    mailbox's top level (e.g. /Bel/252483 SVC) - so the whole mailbox is
    walked, skipping Sent/Deleted/Junk/Drafts/Outbox and Outlook's sync
    folders. Without `namespace` only the Inbox subtree is walked.
    """
    excluded: set[str] = set()
    if namespace is not None:
        for folder_id in _EXCLUDED_DEFAULT_FOLDERS:
            try:
                excluded.add(str(namespace.GetDefaultFolder(folder_id).EntryID))
            except Exception:
                pass
    found = [inbox]
    try:
        inbox_id = str(inbox.EntryID)
    except Exception:
        inbox_id = ""

    def walk(folder: Any, depth: int) -> None:
        if depth > _MAX_SUBFOLDER_DEPTH:
            return
        try:
            subfolders = list(folder.Folders)
        except Exception:
            return
        for sub in subfolders:
            if len(found) >= _MAX_SUBFOLDERS:
                return
            try:
                entry_id = str(sub.EntryID)
                if entry_id in excluded:
                    continue
                if str(sub.Name).strip().casefold() in _EXCLUDED_FOLDER_NAMES:
                    continue
                if _is_hidden_folder(sub):
                    continue
                if int(sub.DefaultItemType) != 0:  # olMailItem only
                    continue
            except Exception:
                continue
            if entry_id != inbox_id:  # the Inbox is already in the list
                found.append(sub)
            walk(sub, depth + 1)

    root = None
    if namespace is not None:
        try:
            root = inbox.Parent
            _ = root.Folders  # the mailbox root has folders; a namespace does not
        except Exception:
            root = None
    walk(root if root is not None else inbox, 1)
    return found


def _collect_recent(folder: Any, date_property: str, direction: str, cutoff: datetime, groups: dict[str, list[MessageRef]], counts: dict[str, int]) -> None:
    items = folder.Items
    try:
        if items.Count == 0:
            return
    except Exception:
        pass
    # No Items.Restrict date filter: its date string is parsed with the PC's
    # regional format (d/m vs m/d) and gave no measurable speed-up anyway.
    items.Sort(f"[{date_property}]", True)

    for item in items:
        try:
            timestamp = getattr(item, date_property)
            if not isinstance(timestamp, datetime):
                counts["skipped_items"] += 1
                continue
            if timestamp.tzinfo is not None:
                timestamp = timestamp.astimezone().replace(tzinfo=None)
            if timestamp < cutoff:
                break
            if int(item.Class) != 43:  # Outlook olMail
                continue

            conversation_id = str(item.ConversationID or "").strip()
            if not conversation_id:
                counts["missing_conversation_id"] += 1
                continue
            groups[conversation_id].append(MessageRef(item, timestamp, direction))
            counts["messages_scanned"] += 1
        except Exception:
            counts["skipped_items"] += 1


_RECURRENCE_TYPE = {"daily": 0, "weekly": 1, "monthly": 2}  # olRecursDaily/Weekly/Monthly


def _todo_signature(todo: dict[str, Any]) -> str:
    import hashlib
    import json

    payload = {key: todo.get(key) for key in ("title", "notes", "start_date", "recurrence")}
    return hashlib.sha1(json.dumps(payload, sort_keys=True).encode("utf-8")).hexdigest()


def _delete_outlook_task(namespace: Any, record: dict[str, str]) -> None:
    try:
        namespace.GetItemFromID(record["entry_id"], record["store_id"]).Delete()
    except Exception:
        pass  # already deleted/completed by the user


def _create_recurring_task(outlook: Any, todo: dict[str, Any]) -> tuple[str, str]:
    rec = todo["recurrence"]
    try:
        start = datetime.strptime(todo.get("start_date") or "", "%Y-%m-%d").replace(hour=12)
    except ValueError:
        start = datetime.now().replace(hour=12, minute=0, second=0, microsecond=0)

    task = outlook.CreateItem(3)  # olTaskItem
    task.Subject = todo["title"]
    task.Body = todo.get("notes", "")
    task.Importance = 1  # olImportanceNormal - deliberately not a priority task
    marker = task.UserProperties.Add("DEARecurringId", 1, True)  # olText
    marker.Value = todo["id"]
    pattern = task.GetRecurrencePattern()
    pattern.RecurrenceType = _RECURRENCE_TYPE[rec["type"]]
    pattern.Interval = int(rec["interval"])
    if rec["type"] == "weekly":
        # Outlook mask: Sunday=1, Monday=2, Tuesday=4 ... Saturday=64
        mask = 0
        for day in rec["weekdays"]:
            mask |= 1 if day == 6 else 1 << (day + 1)
        pattern.DayOfWeekMask = mask
    elif rec["type"] == "monthly":
        pattern.DayOfMonth = int(rec["day_of_month"])
    pattern.PatternStartDate = start
    pattern.NoEndDate = True
    task.ReminderSet = False
    task.Save()
    return str(task.EntryID or ""), str(task.Parent.StoreID or "")


def sync_recurring_todos(outlook: Any, namespace: Any, todos: list[dict[str, Any]]) -> dict[str, int]:
    """Make this PC's Outlook tasks match the admin-published recurring
    To-Dos. Only tasks this scanner created (tracked in recurring-todos.json)
    are ever changed or deleted. An unchanged item that the user already
    completed or deleted is NOT recreated; an admin edit replaces it."""
    result = {"created": 0, "replaced": 0, "removed": 0, "errors": 0}
    state = load_recurring_state()
    wanted = {todo["id"]: todo for todo in todos}
    changed = False

    for todo_id in list(state):
        if todo_id not in wanted:
            _delete_outlook_task(namespace, state[todo_id])
            del state[todo_id]
            result["removed"] += 1
            changed = True

    for todo_id, todo in wanted.items():
        signature = _todo_signature(todo)
        record = state.get(todo_id)
        if record and record.get("signature") == signature:
            continue
        try:
            if record:
                _delete_outlook_task(namespace, record)
            entry_id, store_id = _create_recurring_task(outlook, todo)
            state[todo_id] = {"signature": signature, "entry_id": entry_id, "store_id": store_id}
            result["replaced" if record else "created"] += 1
            changed = True
        except Exception:
            result["errors"] += 1
    if changed:
        try:
            save_recurring_state(state)
        except OSError:
            result["errors"] += 1
    return result


def scan_open_conversations(settings: dict[str, Any]) -> dict[str, int]:
    from settings_store import dea_scanner_profile

    profile = settings.get("dea_profile")
    if not isinstance(profile, dict):
        profile = dea_scanner_profile()
    profile_status = ""
    if not profile.get("available"):
        profile_status = profile.get("reason") or "DEA identity is unavailable."
    elif not profile.get("enabled", True):
        profile_status = profile.get("reason") or "Scanner is disabled in DEA."

    counts = {
        "messages_scanned": 0,
        "open_threads": 0,
        "matching_threads": 0,
        "self_addressed_threads": 0,
        "self_mailbox_unresolved": 0,
        "flagged": 0,
        "already_flagged": 0,
        "tracking_errors": 0,
        "missing_conversation_id": 0,
        "skipped_items": 0,
        "flag_errors": 0,
        "reminders_cleared": 0,
        "profile_status": profile_status,
        "current_mailbox": "",
    }
    if profile_status:
        return counts

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    try:
        try:
            outlook = win32com.client.GetActiveObject("Outlook.Application")
        except Exception as exc:
            raise OutlookUnavailable("Classic Outlook is not running.") from exc

        namespace = outlook.GetNamespace("MAPI")
        try:
            recurring = sync_recurring_todos(outlook, namespace, profile.get("recurring_todos") or [])
            if any(recurring.values()):
                _match_log.info(
                    "recurring_todos created=%d replaced=%d removed=%d errors=%d",
                    recurring["created"], recurring["replaced"],
                    recurring["removed"], recurring["errors"],
                )
        except Exception as exc:
            _match_log.error("recurring_todos_failed error_type=%s", type(exc).__name__)
        if not profile.get("reminders_enabled", True):
            counts["reminders_cleared"] = _clear_tracked_reminders(namespace)
        current_mailbox = _current_mailbox_smtp(namespace)
        counts["current_mailbox"] = current_mailbox
        lookback_days = profile.get("lookback_days", settings.get("lookback_days", 1))
        cutoff = datetime.now() - timedelta(days=lookback_days)
        groups: dict[str, list[MessageRef]] = defaultdict(list)
        counts["self_mailbox_unresolved"] = int(not bool(current_mailbox))

        inbox = namespace.GetDefaultFolder(6)  # olFolderInbox
        sent_items = namespace.GetDefaultFolder(5)  # olFolderSentMail
        folders = _inbox_folders(inbox, namespace)
        counts["folders_scanned"] = len(folders)
        scanned_ids = set()
        for folder in folders:
            try:
                scanned_ids.add(str(folder.EntryID))
            except Exception:
                pass
        try:
            counts["cached_mode"] = int(bool(inbox.Store.IsCachedExchange))
        except Exception:
            counts["cached_mode"] = -1  # unknown
        for folder in folders:
            try:
                _collect_recent(folder, "ReceivedTime", "inbound", cutoff, groups, counts)
            except Exception:
                counts["skipped_items"] += 1
        _collect_recent(sent_items, "SentOn", "outbound", cutoff, groups, counts)

        terms = profile.get("team_terms", [])
        global_terms = profile.get("global_terms", terms)
        person_names = [*profile.get("employee_terms", []), *_display_name_tokens(namespace)]
        receiver_addresses = profile.get(
            "recipient_addresses", settings.get("recipient_addresses", [])
        )
        if current_mailbox:
            receiver_addresses = [*receiver_addresses, current_mailbox]
        markers = settings["signature_markers"]
        counts["display_name_terms"] = _display_name_tokens(namespace)

        def attach_diagnostics() -> None:
            try:
                import diagnostics
                counts["diagnostics"] = diagnostics.collect(
                    namespace, inbox, groups, cutoff, receiver_addresses, _recipient_smtp_address,
                    scanned_ids=scanned_ids,
                )
            except Exception as exc:
                counts["diagnostics"] = {"error": f"{type(exc).__name__}: {exc}"[:200]}

        def run_calc_check() -> None:
            try:
                import calc_check
                counts["calc_check"] = calc_check.run(
                    outlook, namespace, str(profile.get("shared_path") or ""), groups)
                stats = counts["calc_check"]
                if stats.get("created") or stats.get("completed") or stats.get("errors"):
                    _match_log.info(
                        "calc_check jobs=%s packages=%s unsent=%s created=%s completed=%s errors=%s",
                        stats.get("jobs_matched"), stats.get("packages"), stats.get("unsent"),
                        stats.get("created"), stats.get("completed"), stats.get("errors"))
            except Exception as exc:
                counts["calc_check"] = {"skipped": f"{type(exc).__name__}: {exc}"[:120]}

        if not terms and not person_names and not receiver_addresses:
            run_calc_check()
            attach_diagnostics()
            return counts

        for messages in groups.values():
            status, target = _select_flag_target(
                messages, global_terms, person_names, markers,
                profile.get("team_terms_require_comma", []),
                receiver_addresses, current_mailbox, counts,
            )
            if status == "skip":
                continue
            counts["open_threads"] += 1
            if target is not None and target["self_addressed"]:
                counts["self_addressed_threads"] += 1
            if status in ("nomatch", "completed"):
                continue
            counts["matching_threads"] += 1
            if status == "already_flagged":
                counts["already_flagged"] += 1
                continue
            latest = target["msg"]
            match_reason = target["reason"]
            reason_key = match_reason.split(":", 1)[0]
            tally = counts.setdefault("match_reasons", {})
            tally[reason_key] = tally.get(reason_key, 0) + 1
            try:
                entry_id = str(latest.item.EntryID or "")
                store_id = str(latest.item.Parent.StoreID or "")
                try:
                    add_tracked_flag(entry_id, store_id)
                except Exception:
                    counts["tracking_errors"] += 1
                    continue
                try:
                    latest.item.MarkAsTask(0)  # olMarkToday
                    if profile.get("reminders_enabled", True):
                        now = datetime.now()
                        reminder_time = now.replace(hour=15, minute=0, second=0, microsecond=0)
                        if reminder_time <= now:
                            reminder_time += timedelta(days=1)
                        latest.item.ReminderTime = reminder_time
                        latest.item.ReminderSet = True
                    else:
                        latest.item.ReminderSet = False
                    latest.item.Save()
                    counts["flagged"] += 1
                    _match_log.info(
                        "flag_reason reason=%s direction=%s message_time=%s replied_after=%s",
                        match_reason, latest.direction,
                        latest.timestamp.strftime("%Y-%m-%d %H:%M"),
                        target["replied_after"],
                    )
                except Exception:
                    counts["flag_errors"] += 1
                    try:
                        remove_tracked_flags([(entry_id, store_id)])
                    except Exception:
                        counts["tracking_errors"] += 1
            except Exception:
                counts["flag_errors"] += 1

        run_calc_check()
        attach_diagnostics()
        return counts
    finally:
        pythoncom.CoUninitialize()
