"""
pst_parser.py

Reads Outlook .pst/.ost mailbox archive files via pypff (libpff-python),
extracting each email as if it were its own small document, so RefQuery
can search inside a mailbox archive the same way it searches any other
reference file - per IDS's own experience, a lot of "how was this issue
actually resolved" context lives in email threads, not tidy SOP docs.

pypff is an OPTIONAL dependency (see requirements.txt). When it isn't
installed, PST_AVAILABLE is False and indexer.py skips .pst/.ost files
with a one-line warning instead of crashing - everything else in
RefQuery works normally either way.

WHY PSTs GET THEIR OWN INDEXING STRATEGY (see indexer.py for the code):
A .pst/.ost is a *container* of many small documents (emails), not one
document. Hashing the whole multi-GB file every time a single new email
arrives - the way every other file type is content-hashed for the
move/rename-dedup cache - would be slow AND useless: the file's mtime
and size change on essentially every mail delivery, so the normal
"unchanged, skip re-parsing" fast path would almost never fire for an
active mailbox archive. So PSTs are indexed at the EMAIL level instead:

  - each email gets its own content hash (over subject/sender/to/date/
    body/attachment names), independent of the PST's own mtime/size
  - each email's IDENTITY across rebuilds is tracked by
    (pypff message identifier, running counter) - NOT by the hash. The
    hash only answers "did the content in this slot change since last
    time", which for ordinary delivered mail is essentially never.
  - unchanged emails reuse their previously computed chunks directly;
    only genuinely new (or, rarely, edited-in-place) emails get
    re-parsed and re-chunked.

LOCKED FILES: Outlook holds the PST/OST it currently has open in a way
that usually prevents any other process (including pypff) from opening
it for reading. If pypff can't open the file at all, iter_pst_messages()
raises PSTLockedError - indexer.py catches that and, if this PST was
successfully indexed before, reuses that previous index as-is for this
run (with a logged tip to close Outlook or copy the file elsewhere) 
rather than treating a temporarily-locked file as deleted content.
"""
import os
import re
import hashlib
from email.message import EmailMessage

try:
    import pypff
    PST_AVAILABLE = True
    _PST_IMPORT_ERROR = None
except Exception as e:  # ImportError on most systems - pypff has no simple
    # cross-platform wheel; see requirements.txt for install notes.
    pypff = None
    PST_AVAILABLE = False
    _PST_IMPORT_ERROR = str(e)


# Outlook COM backend (pywin32): reads .pst/.ost through the desktop
# Outlook client instead of opening the file directly. No compiler is
# needed to install it (unlike pypff), and it can read PSTs/OSTs even
# while Outlook has them open (no file lock).
try:
    import win32com.client  # noqa: F401
    COM_AVAILABLE = True
    _COM_IMPORT_ERROR = None
except Exception as e:
    COM_AVAILABLE = False
    _COM_IMPORT_ERROR = str(e)

# PST_AVAILABLE means "some PST backend is usable" - pypff and/or Outlook COM.
# Kept as a single flag so indexer.py's `if not pst_parser.PST_AVAILABLE`
# check keeps working unchanged.
PST_AVAILABLE = PST_AVAILABLE or COM_AVAILABLE


def is_pypff_available():
    try:
        import pypff  # noqa: F401
        return True
    except ImportError:
        return False


def is_outlook_com_available():
    try:
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        return False


class PSTLockedError(Exception):
    """Raised when pypff can't open the .pst/.ost at all - almost always
    because Outlook currently has it open, or it's mid-write/corrupt."""
    pass


def pst_unavailable_reason():
    """Human-readable reason no PST backend is available, or None if one is."""
    if PST_AVAILABLE:
        return None
    reasons = []
    if _PST_IMPORT_ERROR:
        reasons.append(f"pypff: {_PST_IMPORT_ERROR}")
    if not COM_AVAILABLE and _COM_IMPORT_ERROR:
        reasons.append(f"Outlook COM (pywin32): {_COM_IMPORT_ERROR}")
    return "; ".join(reasons) or "no PST backend available"


def _safe(fn, default=None):
    try:
        val = fn()
        return val if val is not None else default
    except Exception:
        return default


def _clean(s):
    if not s:
        return ""
    if isinstance(s, bytes):
        s = s.decode("utf-8", errors="ignore")
    return s.replace("\x00", "").strip()


def _format_pst_date(message):
    for attr in ("delivery_time", "client_submit_time", "creation_time"):
        try:
            val = getattr(message, attr, None)
            if val:
                return val.strftime("%Y-%m-%d %H:%M")
        except Exception:
            continue
    return ""


def _message_recipients(message):
    """Best-effort 'To' line. pypff doesn't expose a clean recipients
    list on every build, so this falls back to parsing the raw
    transport headers when a direct recipients API isn't available."""
    headers = _safe(lambda: message.transport_headers)
    if headers:
        try:
            import email as _email
            parsed = _email.message_from_string(_clean(headers))
            to = parsed.get("To", "")
            if to:
                return to
        except Exception:
            pass
    # Some pypff builds expose recipients via a dedicated API instead.
    try:
        names = []
        count = _safe(lambda: message.number_of_recipients, 0) or 0
        for i in range(count):
            r = message.get_recipient(i)
            name = _safe(lambda: r.name) or _safe(lambda: r.email_address)
            if name:
                names.append(name)
        if names:
            return "; ".join(names)
    except Exception:
        pass
    return ""


def _message_attachments(message):
    names = []
    count = _safe(lambda: message.number_of_attachments, 0) or 0
    for i in range(count):
        try:
            att = message.get_attachment(i)
            name = _safe(lambda: att.get_name()) or _safe(lambda: att.name)
            if name:
                names.append(_clean(name))
        except Exception:
            continue
    return names


def _message_body(message):
    body = _safe(lambda: message.plain_text_body)
    if isinstance(body, bytes):
        body = body.decode("utf-8", errors="ignore")
    if body and body.strip():
        return body.strip()
    html = _safe(lambda: message.html_body)
    if isinstance(html, bytes):
        html = html.decode("utf-8", errors="ignore")
    if html:
        text = re.sub(r"<[^>]+>", " ", html)
        return re.sub(r"\s+", " ", text).strip()
    return ""


def _entry_key(message, counter):
    """Stable identity for one email within a PST, used to match it up
    across rebuilds - this is NOT the content hash (see module docstring:
    identity and "did it change" are tracked separately).

    Keyed by the pypff message identifier ALONE when one exists (it's
    already durable and unique within the PST) - NOT combined with the
    traversal-order counter. Appending the counter used to mean that if
    folder enumeration order ever shifted between rebuilds (new mail
    landing earlier in the walk, a rule moving a message, etc.) an
    unchanged email's key would change too, wrongly marking it "new" and
    defeating the whole point of per-email incremental reuse. The counter
    is now only used as a fallback identity when no real identifier is
    available at all (rare)."""
    entry_id = _safe(lambda: message.identifier)
    if entry_id is None:
        return f"noid:{counter}"
    return f"eid:{entry_id}"


def _entry_key_matches(current_key, target_key):
    """Accept the current stable key and, for backward compatibility,
    keys written by earlier builds. Retired formats were
    '{identifier}|{counter}' and 'noid-{counter}'; current formats are
    'eid:{identifier}' and 'noid:{counter}'."""
    if current_key == target_key:
        return True
    if "|" in target_key:
        legacy_id, _, _ = target_key.partition("|")
        return current_key == f"eid:{legacy_id}"
    if target_key.startswith("noid-"):
        suffix = target_key[len("noid-"):]
        return suffix.isdigit() and current_key == f"noid:{suffix}"
    return False


def _email_content_hash(subject, sender, to, date_str, body, attachment_names):
    h = hashlib.sha256()
    h.update("\x1f".join([
        subject or "", sender or "", to or "", date_str or "",
        body or "", ",".join(attachment_names),
    ]).encode("utf-8", errors="ignore"))
    return h.hexdigest()


def _iter_folder(folder, path_parts, counter_box):
    msg_count = _safe(lambda: folder.number_of_sub_messages, 0) or 0
    for i in range(msg_count):
        try:
            message = folder.get_sub_message(i)
        except Exception:
            continue
        counter_box[0] += 1
        yield message, "/".join(path_parts) or "(root)", counter_box[0]

    sub_count = _safe(lambda: folder.number_of_sub_folders, 0) or 0
    for i in range(sub_count):
        try:
            sub = folder.get_sub_folder(i)
        except Exception:
            continue
        sub_name = _safe(lambda: sub.name, f"folder_{i}")
        yield from _iter_folder(sub, path_parts + [sub_name], counter_box)


def _extract_entry(message, folder_path, counter):
    subject = _clean(_safe(lambda: message.subject))
    sender = _clean(_safe(lambda: message.sender_name))
    to = _clean(_message_recipients(message))
    date_str = _format_pst_date(message)
    body = _message_body(message)
    attachment_names = _message_attachments(message)
    content_hash = _email_content_hash(subject, sender, to, date_str, body, attachment_names)
    return {
        "entry_key": _entry_key(message, counter),
        "folder": folder_path,
        "subject": subject,
        "sender": sender,
        "to": to,
        "date_str": date_str,
        "body": body,
        "attachment_names": attachment_names,
        "content_hash": content_hash,
        # pypff exposes no transport headers or conversation ids, so
        # thread linking for these entries relies on the content
        # fallback in search_engine (participants + quoted body).
        "thread_msg_id": "",
        "thread_refs": [],
        "thread_conversation": "",
    }


def iter_pst_messages(pst_path):
    """
    Generator yielding one dict per email in the .pst/.ost:
        {entry_key, folder, subject, sender, to, date_str, body,
         attachment_names, content_hash, thread_msg_id, thread_refs,
         thread_conversation}

    Backend selection: pypff (libpff) if it can open the file; otherwise
    Outlook COM (pywin32) if desktop Outlook is installed - which also
    works while Outlook has the file open (no file lock). Raises
    PSTLockedError if neither backend could open the store, or
    RuntimeError if no PST backend is installed at all.
    """
    # pypff first (fastest, no Outlook dependency)
    if is_pypff_available():
        try:
            yield from _iter_pst_messages_pypff(pst_path)
            return
        except PSTLockedError:
            # locked by Outlook, or unreadable - fall through to COM below
            pass

    # Outlook COM fallback (works even for locked/in-use PSTs)
    if is_outlook_com_available():
        try:
            yield from _iter_pst_messages_com(pst_path)
            return
        except IOError:
            pass

    if is_pypff_available():
        raise PSTLockedError(
            "The PST/OST could not be opened - it is likely locked by Outlook, "
            "or the file is corrupt. Close Outlook (or copy the .pst/.ost "
            "elsewhere) and rebuild."
        )
    raise RuntimeError(f"pypff not installed: {_PST_IMPORT_ERROR}")


def _iter_pst_messages_pypff(pst_path):
    """The original pypff-based per-email iteration."""
    pst = pypff.file()
    try:
        pst.open(pst_path)
    except Exception as e:
        raise PSTLockedError(str(e)) from e

    try:
        root = pst.get_root_folder()
        counter_box = [0]
        for message, folder_path, counter in _iter_folder(root, [], counter_box):
            yield _extract_entry(message, folder_path, counter)
    finally:
        try:
            pst.close()
        except Exception:
            pass


def blocks_for_email(entry):
    """Turns one iter_pst_messages() entry into document_parser-style
    blocks ({"text","heading","page"}), matching the same header format
    used for .msg/.eml so results look consistent regardless of source.
    Both blocks carry the entry's email_content_key so the search engine
    can collapse the same email found via PST and via saved .msg/.eml.
    Thread-linking fields (message id, references, conversation,
    participants) ride along the same way for subject-independent
    thread grouping."""
    from chunker import (email_content_key, normalize_message_id,
                         parse_message_refs, normalize_participants)
    lines = []
    if entry["subject"]:
        lines.append(f"Subject: {entry['subject']}")
    if entry["sender"]:
        lines.append(f"From: {entry['sender']}")
    if entry["to"]:
        lines.append(f"To: {entry['to']}")
    if entry["date_str"]:
        lines.append(f"Date: {entry['date_str']}")
    if entry["attachment_names"]:
        lines.append(f"Attachments: {', '.join(entry['attachment_names'])}")
    header = "\n".join(lines)
    heading = f"Email: {entry['subject']}" if entry["subject"] else "Email"
    ekey = email_content_key(entry.get("subject"), entry.get("body"))
    msg_id = normalize_message_id(entry.get("thread_msg_id") or "") or None
    refs = list(entry.get("thread_refs") or []) or None
    conversation = (entry.get("thread_conversation") or "").strip() or None
    from_parts = normalize_participants(entry.get("sender") or "") or None
    to_parts = normalize_participants(entry.get("to") or "") or None

    blocks = []
    if header:
        blocks.append({"text": header, "heading": heading, "page": None,
                       "email_key": ekey,
                       "email_msg_id": msg_id, "email_refs": refs,
                       "email_from": from_parts, "email_to": to_parts,
                       "email_conversation": conversation})
    if entry["body"]:
        blocks.append({"text": entry["body"], "heading": heading, "page": None,
                       "email_key": ekey,
                       "email_msg_id": msg_id, "email_refs": refs,
                       "email_from": from_parts, "email_to": to_parts,
                       "email_conversation": conversation})
    return blocks


def _safe_filename_part(s, max_len=60):
    cleaned = "".join(c for c in s if c.isalnum() or c in " _-").strip()
    return cleaned[:max_len] or "message"


# ---------------- Backend 2: Outlook COM (pywin32) ----------------
# Reads a mounted PST/OST through the running Outlook client. Requires
# desktop Outlook with the store already added (or auto-mounts it).
# No compiler needed to install (unlike pypff), and it works even while
# Outlook holds the file open.

_OL_MAIL = 43  # Outlook OlObjectClass.olMail


def _get_outlook_ns(retries=3, delay=2):
    """Connect to Outlook COM with retries (Outlook may be temporarily busy)."""
    import time
    last_err = None
    for attempt in range(retries):
        try:
            app = win32com.client.Dispatch("Outlook.Application")
            return app, app.GetNamespace("MAPI")
        except Exception as e:
            last_err = e
            if attempt < retries - 1:
                time.sleep(delay)
    raise last_err


def _find_store_by_path(ns, target_path):
    target = os.path.normcase(os.path.abspath(target_path))
    for store in ns.Stores:
        try:
            fp = store.FilePath
        except Exception:
            fp = ""
        if fp and os.path.normcase(os.path.abspath(fp)) == target:
            return store
    return None


def _iter_folder_com(folder, path_parts, counter_box):
    """Yield (item, folder_path, counter) for every mail item, COM-style."""
    try:
        items = folder.Items
    except Exception:
        items = []
    for item in items:
        try:
            if getattr(item, "Class", None) != _OL_MAIL:
                continue
        except Exception:
            continue
        counter_box[0] += 1
        yield item, "/".join(path_parts) or "(root)", counter_box[0]
    try:
        for sub in folder.Folders:
            sub_name = _clean(getattr(sub, "Name", "") or f"folder")
            yield from _iter_folder_com(sub, path_parts + [sub_name], counter_box)
    except Exception:
        pass


def _safe_com_attr(item, *names):
    """Best-effort read of Outlook COM properties; returns "" on any
    failure so a missing property never breaks a PST walk."""
    for name in names:
        try:
            value = getattr(item, name, None)
        except Exception:
            continue
        if value:
            return _clean(value if isinstance(value, str) else str(value))
    return ""


def _com_thread_headers(item):
    """Best-effort Message-ID / In-Reply-To+References for one Outlook
    item via its PropertyAccessor (MAPI proptags). Returns
    (normalized_msg_id, [normalized refs]); empty when unavailable."""
    from chunker import normalize_message_id, parse_message_refs
    raw_id, raw_reply, raw_refs = "", "", ""
    try:
        pa = getattr(item, "PropertyAccessor", None)
    except Exception:
        pa = None
    if pa is not None:
        def _prop(tag):
            try:
                return pa.GetProperty(
                    f"http://schemas.microsoft.com/mapi/proptag/{tag}")
            except Exception:
                return ""
        raw_id = _prop("0x1035001F")
        raw_reply = _prop("0x1042001F")
        raw_refs = _prop("0x1039001F")
    if not raw_id:
        raw_id = _safe_com_attr(item, "InternetMessageId")
    return (normalize_message_id(raw_id),
            parse_message_refs(raw_reply, raw_refs))


def _extract_entry_com(item, folder_path, counter):
    """Same dict shape as _extract_entry(), but read via Outlook COM."""
    subject = _clean(getattr(item, "Subject", ""))
    sender = _clean(getattr(item, "SenderName", ""))
    to = _clean(getattr(item, "To", ""))
    rcv = None
    try:
        rcv = getattr(item, "ReceivedTime", None)
    except Exception:
        rcv = None
    date_str = rcv.strftime("%Y-%m-%d %H:%M") if rcv is not None else ""
    body = _clean(getattr(item, "Body", ""))
    attachment_names = []
    try:
        for att in item.Attachments:
            try:
                attachment_names.append(_clean(getattr(att, "FileName", "") or "attachment"))
            except Exception:
                pass
    except Exception:
        pass
    eid = _clean(getattr(item, "EntryID", "") or "")
    # Same rationale as _entry_key() above: key by the stable EntryID
    # alone (not combined with the traversal counter) so reordering
    # Outlook's folder enumeration between rebuilds doesn't wrongly
    # reclassify unchanged emails as new.
    entry_key = f"eid:{eid}" if eid else f"noid:{counter}"
    content_hash = _email_content_hash(subject, sender, to, date_str, body, attachment_names)
    # Outlook's own conversation tracking groups replies even when the
    # subject was rewritten; Message-ID/References come from the
    # transport headers when Outlook exposes them. All best-effort -
    # failures leave empty strings the search engine simply ignores.
    conversation = _clean(_safe_com_attr(item, "ConversationTopic", "ConversationID"))
    msg_id, refs = _com_thread_headers(item)
    return {
        "entry_key": entry_key,
        "folder": folder_path,
        "subject": subject,
        "sender": sender,
        "to": to,
        "date_str": date_str,
        "body": body,
        "attachment_names": attachment_names,
        "content_hash": content_hash,
        "thread_msg_id": msg_id,
        "thread_refs": refs,
        "thread_conversation": conversation,
    }


def _iter_pst_messages_com(pst_path):
    """COM-backed per-email iteration. Raises IOError if the store isn't
    available in Outlook and can't be mounted."""
    import pythoncom
    try:
        pythoncom.CoInitialize()
    except Exception:
        pass
    try:
        app, ns = _get_outlook_ns()
        store = _find_store_by_path(ns, pst_path)
        if store is None:
            try:
                ns.AddStore(pst_path)
                store = _find_store_by_path(ns, pst_path)
            except Exception:
                store = None
        if store is None:
            raise IOError(f"PST not found in Outlook stores and could not be mounted: {pst_path}")
        root = store.GetRootFolder()
        counter_box = [0]
        for item, folder_path, counter in _iter_folder_com(root, [], counter_box):
            yield _extract_entry_com(item, folder_path, counter)
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def extract_pst_message_to_eml(pst_path, entry_key, out_dir):
    """
    Re-opens the PST, finds the message matching entry_key, and writes
    it out as a standalone .eml file the OS can open with the user's
    default mail viewer - used by app.py's "Open source" button for
    PST-sourced results, since a single message inside a giant .pst
    can't be "opened" directly.

    Tries pypff first, then Outlook COM (which also works while Outlook
    has the file open). Returns the path to the written .eml/.msg.
    Raises PSTLockedError if the store can't be opened right now, or
    ValueError if that specific message can no longer be found (e.g. it
    was deleted, or the PST changed since this result was indexed).
    """
    if is_pypff_available():
        try:
            return _extract_pst_message_pypff(pst_path, entry_key, out_dir)
        except PSTLockedError:
            pass  # fall through to COM
    if is_outlook_com_available():
        try:
            return _extract_pst_message_com(pst_path, entry_key, out_dir)
        except IOError:
            pass
    if is_pypff_available():
        raise PSTLockedError(
            "The PST/OST could not be opened - it is likely locked by Outlook, "
            "or the file is corrupt. Close Outlook (or copy the .pst/.ost "
            "elsewhere) and try again."
        )
    raise RuntimeError(f"pypff not installed: {_PST_IMPORT_ERROR}")


def _extract_pst_message_pypff(pst_path, entry_key, out_dir):
    """The original pypff-based single-message extraction."""
    pst = pypff.file()
    try:
        pst.open(pst_path)
    except Exception as e:
        raise PSTLockedError(str(e)) from e

    try:
        root = pst.get_root_folder()
        counter_box = [0]
        target_entry = None
        for message, folder_path, counter in _iter_folder(root, [], counter_box):
            if _entry_key_matches(_entry_key(message, counter), entry_key):
                target_entry = _extract_entry(message, folder_path, counter)
                break

        if target_entry is None:
            raise ValueError(
                "That email could not be found in the PST/OST anymore "
                "(it may have been deleted, moved, or the file has changed)."
            )

        return _write_eml_from_entry(target_entry, entry_key, out_dir)
    finally:
        try:
            pst.close()
        except Exception:
            pass


def _write_eml_from_entry(target_entry, entry_key, out_dir):
    """Shared helper: write one email entry out as a standalone .eml."""
    eml = EmailMessage()
    eml["Subject"] = target_entry["subject"] or "(no subject)"
    if target_entry["sender"]:
        eml["From"] = target_entry["sender"]
    if target_entry["to"]:
        eml["To"] = target_entry["to"]
    if target_entry["date_str"]:
        # date_str is a plain "%Y-%m-%d %H:%M" display string (see
        # _format_pst_date) - EmailMessage's default policy validates
        # "Date" strictly as RFC 2822 and silently drops anything
        # else, so this reformats it properly rather than losing it.
        try:
            import datetime as _dt
            import email.utils as _eutils
            parsed = _dt.datetime.strptime(target_entry["date_str"], "%Y-%m-%d %H:%M")
            eml["Date"] = _eutils.format_datetime(parsed)
        except Exception:
            pass  # better to export without a Date header than fail entirely
    body = target_entry["body"] or "(no plain-text body could be extracted from this message)"
    if target_entry["attachment_names"]:
        body += "\n\n[Original attachments, not extracted: " + \
                ", ".join(target_entry["attachment_names"]) + "]"
    eml.set_content(body)

    os.makedirs(out_dir, exist_ok=True)
    safe_subject = _safe_filename_part(target_entry["subject"] or "message")
    short_hash = hashlib.sha256(entry_key.encode("utf-8")).hexdigest()[:10]
    out_path = os.path.join(out_dir, f"{safe_subject}_{short_hash}.eml")
    with open(out_path, "wb") as f:
        f.write(bytes(eml))
    return out_path


def _extract_pst_message_com(pst_path, entry_key, out_dir):
    """COM-backed single-message extraction: finds the mail item whose
    stable entry_key (see _extract_entry_com) matches and saves it as a
    .msg (native Outlook format) or a minimal .eml fallback."""
    import pythoncom
    try:
        pythoncom.CoInitialize()
    except Exception:
        pass
    try:
        app, ns = _get_outlook_ns()
        store = _find_store_by_path(ns, pst_path)
        if store is None:
            try:
                ns.AddStore(pst_path)
                store = _find_store_by_path(ns, pst_path)
            except Exception:
                store = None
        if store is None:
            raise IOError(f"PST not found in Outlook stores and could not be mounted: {pst_path}")

        root = store.GetRootFolder()
        counter_box = [0]

        for item, folder_path, counter in _iter_folder_com(root, [], counter_box):
            eid = _clean(getattr(item, "EntryID", "") or "")
            this_key = f"eid:{eid}" if eid else f"noid:{counter}"
            if _entry_key_matches(this_key, entry_key):
                entry = _extract_entry_com(item, folder_path, counter)
                # Prefer native .msg (opens in Outlook with full fidelity);
                # fall back to a plain .eml if SaveAs is unavailable.
                os.makedirs(out_dir, exist_ok=True)
                msg_path = os.path.join(out_dir, _safe_filename_part(entry["subject"] or "message") + "_" + hashlib.sha256(entry_key.encode("utf-8")).hexdigest()[:10] + ".msg")
                try:
                    item.SaveAs(msg_path, 3)  # olMSG = 3
                    return msg_path
                except Exception:
                    return _write_eml_from_entry(entry, entry_key, out_dir)
        raise ValueError(
            "That email could not be found in the PST/OST anymore "
            "(it may have been deleted, moved, or the file has changed)."
        )
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
