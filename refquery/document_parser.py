"""
document_parser.py

Extracts text content from the supported reference-document formats
(PDF, DOCX, XLSX, TXT, MD), along with light structural metadata
(headings, page numbers, sheet/row context) that the chunker uses to
produce topic-sized, well-labeled chunks.

Each parser returns a list of "blocks":
    {"text": str, "heading": str | None, "page": int | None}

Scanned/image-only PDFs are NOT handled here - per the PRD, OCR must
happen upstream before a file reaches this tool. A PDF that yields no
extractable text is flagged as such by the indexer.

.pst/.ost mailbox archives are listed in SUPPORTED_EXTENSIONS (so they
show up in file pickers, drag-drop, and folder scans) but are NOT
dispatched through parse_file() below - a PST is a *container* of many
small documents (one per email), not a single document, and needs its
own per-email incremental indexing strategy. See pst_parser.py and
indexer.py (_index_pst_file) for how those are actually handled.
"""
import os
import email
import datetime
from email import policy
from email.parser import BytesParser

from pypdf import PdfReader
from docx import Document as DocxDocument
import openpyxl
import extract_msg
from email.utils import parsedate_to_datetime
from chunker import email_content_key, normalize_message_id, parse_message_refs, normalize_participants


def email_date_iso(date_str):
    """Best-effort 'YYYY-MM-DD' for an email date. Accepts the datetime
    extract_msg returns, an RFC 2822 Date header, or an ISO string.
    '' when unparseable - callers fall back to file dates."""
    if isinstance(date_str, datetime.datetime):
        return date_str.strftime("%Y-%m-%d")
    if isinstance(date_str, datetime.date):
        return date_str.strftime("%Y-%m-%d")
    raw = str(date_str or "").strip()
    if not raw:
        return ""
    try:
        parsed = parsedate_to_datetime(raw)
        if parsed is not None:
            return parsed.strftime("%Y-%m-%d")
    except (TypeError, ValueError, OverflowError):
        pass
    try:
        return datetime.datetime.fromisoformat(raw).strftime("%Y-%m-%d")
    except (TypeError, ValueError):
        return ""

SUPPORTED_EXTENSIONS = {
    ".pdf", ".docx", ".xlsx", ".xls", ".xlsm", ".txt", ".md", ".msg", ".eml",
    ".pst", ".ost",
}
PST_EXTENSIONS = {".pst", ".ost"}


def parse_file(path):
    """Dispatch to the right parser based on extension. Returns list of blocks."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        return parse_pdf(path)
    elif ext == ".docx":
        return parse_docx(path)
    elif ext in (".xlsx", ".xlsm"):
        return parse_xlsx(path)
    elif ext == ".xls":
        return parse_xls_legacy(path)
    elif ext in (".txt", ".md"):
        return parse_text(path)
    elif ext == ".msg":
        return parse_msg(path)
    elif ext == ".eml":
        return parse_eml(path)
    elif ext in PST_EXTENSIONS:
        raise ValueError(
            f"{ext} files are handled directly by the indexer's PST path "
            f"(see pst_parser.py), not via parse_file()."
        )
    else:
        raise ValueError(f"Unsupported file type: {ext}")


def parse_pdf(path):
    blocks = []
    reader = PdfReader(path)
    for page_num, page in enumerate(reader.pages, start=1):
        text = page.extract_text() or ""
        text = text.strip()
        if text:
            blocks.append({"text": text, "heading": None, "page": page_num})
    return blocks


def parse_docx(path):
    """
    Walks paragraphs in order, tracking the current heading (based on
    Word's built-in Heading styles) so each body paragraph can be tagged
    with the section it belongs to.
    """
    doc = DocxDocument(path)
    blocks = []
    current_heading = None

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        style = (para.style.name or "").lower()
        if style.startswith("heading") or style.startswith("title"):
            current_heading = text
            continue
        blocks.append({"text": text, "heading": current_heading, "page": None})

    # Also pull table content (checklists are sometimes tables in docx)
    for table in doc.tables:
        rows_text = []
        for row in table.rows:
            cells = [c.text.strip() for c in row.cells]
            if any(cells):
                rows_text.append(" | ".join(cells))
        if rows_text:
            blocks.append({
                "text": "\n".join(rows_text),
                "heading": current_heading,
                "page": None,
            })

    return blocks


def parse_xlsx(path):
    """
    Each sheet becomes its own block set: header row + data rows are
    flattened into readable "column: value" lines so search can match
    on cell content, tagged with the sheet name as the "heading".
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    blocks = []
    for sheet in wb.worksheets:
        rows = list(sheet.iter_rows(values_only=True))
        if not rows:
            continue
        header = [str(h).strip() if h is not None else "" for h in rows[0]]
        lines = []
        for row in rows[1:]:
            if row is None or all(v is None for v in row):
                continue
            pairs = []
            for col_name, val in zip(header, row):
                if val is None or str(val).strip() == "":
                    continue
                pairs.append(f"{col_name}: {val}")
            if pairs:
                lines.append("; ".join(pairs))
        if lines:
            blocks.append({
                "text": "\n".join(lines),
                "heading": sheet.title,
                "page": None,
            })
    return blocks


def parse_xls_legacy(path):
    """
    Legacy .xls (pre-2007 binary Excel format). openpyxl can't read
    these at all, so this falls back to xlrd (an OPTIONAL dependency -
    see requirements.txt) purely for this older format; every other
    spreadsheet type uses openpyxl above. If xlrd isn't installed, this
    file type is skipped with a clear message rather than crashing the
    whole indexing run.
    """
    try:
        import xlrd
    except ImportError as e:
        raise ValueError(
            "Reading legacy .xls files requires the optional 'xlrd' package "
            "(pip install xlrd). This file was skipped."
        ) from e

    wb = xlrd.open_workbook(path)
    blocks = []
    for sheet in wb.sheets():
        if sheet.nrows == 0:
            continue
        header = [str(v).strip() if v not in (None, "") else "" for v in sheet.row_values(0)]
        lines = []
        for r in range(1, sheet.nrows):
            row = sheet.row_values(r)
            if all(v in (None, "") for v in row):
                continue
            pairs = []
            for col_name, val in zip(header, row):
                if val in (None, ""):
                    continue
                pairs.append(f"{col_name}: {val}")
            if pairs:
                lines.append("; ".join(pairs))
        if lines:
            blocks.append({
                "text": "\n".join(lines),
                "heading": sheet.name,
                "page": None,
            })
    return blocks


def parse_text(path):
    """
    Plain text / markdown. Markdown '#' headers are tracked as the
    current heading, same as docx heading styles.
    """
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        raw = f.read()

    blocks = []
    current_heading = None
    buffer = []

    def flush():
        text = "\n".join(buffer).strip()
        if text:
            blocks.append({"text": text, "heading": current_heading, "page": None})
        buffer.clear()

    for line in raw.splitlines():
        stripped = line.strip()
        is_md_header = stripped.startswith("#")
        is_plain_header = (
            stripped.isupper() and 3 <= len(stripped) <= 80 and stripped != ""
        )
        if is_md_header:
            flush()
            current_heading = stripped.lstrip("#").strip()
            continue
        if is_plain_header:
            flush()
            current_heading = stripped
            continue
        if stripped == "":
            flush()
            continue
        buffer.append(line)
    flush()
    return blocks


def _email_header_block(subject, sender, to, date_str, attachment_names):
    """Builds the standard header block shared by .msg and .eml parsing,
    so a search hit on an email always shows who/when/subject up front."""
    lines = []
    if subject:
        lines.append(f"Subject: {subject}")
    if sender:
        lines.append(f"From: {sender}")
    if to:
        lines.append(f"To: {to}")
    if date_str:
        lines.append(f"Date: {date_str}")
    if attachment_names:
        lines.append(f"Attachments: {', '.join(attachment_names)}")
    return "\n".join(lines)


def _clean_str(s):
    """Strips NUL-byte padding (common in OLE/CFBF string properties from
    older-format .msg files) and surrounding whitespace."""
    if not s:
        return ""
    return s.replace("\x00", "").strip()


def _probe_msg_attr(msg, *names):
    """Best-effort read of an extract_msg attribute under several
    possible names (the library's surface varies by version).
    Returns "" when nothing is found; never raises."""
    for name in names:
        try:
            value = getattr(msg, name, None)
        except Exception:
            continue
        if callable(value):
            try:
                value = value()
            except Exception:
                continue
        if value:
            return _clean_str(str(value))
    header = getattr(msg, "header", None)
    if header is not None:
        try:
            items = header.items() if hasattr(header, "items") else []
        except Exception:
            items = []
        lowered = {str(k).lower(): v for k, v in items}
        for name in names:
            for key in (name.lower(), name.lower().replace("_", "-")):
                if lowered.get(key):
                    return _clean_str(str(lowered[key]))
    return ""


def parse_msg(path):
    """
    Outlook .msg files. Per the PRD, raw emails are audit-trail /
    source-channel content rather than primary reference content -
    but if a .msg lands in an indexed folder, this extracts subject,
    sender, recipients, date, body text, and attachment file names
    (attachment *content* is not opened/extracted - only listed).
    """
    msg = extract_msg.openMsg(path)
    try:
        subject = _clean_str(msg.subject)
        sender = _clean_str(msg.sender)
        to = _clean_str(msg.to)
        date_str = _clean_str(str(msg.date)) if msg.date else ""
        body = _clean_str(msg.body)

        attachment_names = []
        try:
            for att in msg.attachments:
                name = _clean_str(att.getFilename())
                if name:
                    attachment_names.append(name)
        except Exception:
            pass  # attachment listing is best-effort, never fatal

        header = _email_header_block(subject, sender, to, date_str, attachment_names)
        heading = f"Email: {subject}" if subject else "Email"
        ekey = email_content_key(subject, body)
        edate = email_date_iso(msg.date) if msg.date else ""
        # Thread-linking identity (best-effort: extract_msg exposes a
        # varying subset of transport headers depending on version).
        msg_id = normalize_message_id(_probe_msg_attr(msg, "messageId", "message_id",
                                                      "messageID", "internetMessageId"))
        refs = parse_message_refs(_probe_msg_attr(msg, "inReplyTo", "in_reply_to"),
                                  _probe_msg_attr(msg, "references"))
        conversation = (_clean_str(_probe_msg_attr(msg, "conversationTopic", "conversation_topic"))
                        or None)

        blocks = []
        if header:
            blocks.append({"text": header, "heading": heading, "page": None,
                           "email_key": ekey, "email_date": edate,
                           "email_msg_id": msg_id or None, "email_refs": refs or None,
                           "email_from": normalize_participants(sender) or None,
                           "email_to": normalize_participants(to) or None,
                           "email_conversation": conversation})
        if body:
            blocks.append({"text": body, "heading": heading, "page": None,
                           "email_key": ekey, "email_date": edate,
                           "email_msg_id": msg_id or None, "email_refs": refs or None,
                           "email_from": normalize_participants(sender) or None,
                           "email_to": normalize_participants(to) or None,
                           "email_conversation": conversation})
        return blocks
    finally:
        msg.close()


def parse_eml(path):
    """
    Standard .eml files (RFC 822), e.g. exported from Outlook, Gmail, or
    any other mail client. Uses Python's built-in email module - no
    extra dependency needed.
    """
    with open(path, "rb") as f:
        msg = BytesParser(policy=policy.default).parse(f)

    subject = msg.get("subject", "") or ""
    sender = msg.get("from", "") or ""
    to = msg.get("to", "") or ""
    date_str = msg.get("date", "") or ""

    body = ""
    try:
        body_part = msg.get_body(preferencelist=("plain", "html"))
        if body_part is not None:
            body = body_part.get_content()
            if body_part.get_content_type() == "text/html":
                # Very light tag stripping - good enough for search
                # indexing; not meant to be a full HTML renderer.
                import re as _re
                body = _re.sub(r"<[^>]+>", " ", body)
                body = _re.sub(r"\s+", " ", body).strip()
    except Exception:
        body = ""

    attachment_names = []
    try:
        for part in msg.iter_attachments():
            name = part.get_filename()
            if name:
                attachment_names.append(name)
    except Exception:
        pass

    header = _email_header_block(subject, sender, to, date_str, attachment_names)
    heading = f"Email: {subject}" if subject else "Email"
    ekey = email_content_key(subject, body)
    edate = email_date_iso(date_str)
    # Thread-linking identity straight from the RFC 822 headers, so
    # saved .eml replies group with their thread even when the subject
    # was rewritten.
    msg_id = normalize_message_id(msg.get("message-id", "") or "")
    refs = parse_message_refs(msg.get("in-reply-to", "") or "",
                              msg.get("references", "") or "")

    blocks = []
    if header:
        blocks.append({"text": header, "heading": heading, "page": None,
                       "email_key": ekey, "email_date": edate,
                       "email_msg_id": msg_id or None, "email_refs": refs or None,
                       "email_from": normalize_participants(sender) or None,
                       "email_to": normalize_participants(to) or None})
    if body:
        blocks.append({"text": body.strip(), "heading": heading, "page": None,
                       "email_key": ekey, "email_date": edate,
                       "email_msg_id": msg_id or None, "email_refs": refs or None,
                       "email_from": normalize_participants(sender) or None,
                       "email_to": normalize_participants(to) or None})
    return blocks
