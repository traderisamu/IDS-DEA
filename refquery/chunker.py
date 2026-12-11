"""
chunker.py

Turns parsed "blocks" (from document_parser) into topic-sized chunks
suitable for indexing, per PRD 6.2: chunks (not whole-document blobs),
each carrying enough metadata for the search UI to show a verifiable
source reference.

Strategy: blocks that share a heading are grouped together and packed
into chunks up to MAX_WORDS. A single long block (e.g., one huge PDF
page) is split further using a sliding window of paragraphs. Small
blocks are merged so we don't end up with tiny, low-context chunks.
"""
import hashlib
import re

MAX_WORDS = 220     # target upper bound for a chunk's body text
MIN_WORDS = 25       # merge chunks smaller than this with a neighbor

# Search-tokenizer version. Bumped when tokenize_for_search() changes so
# already-built BM25 indexes (which store their tokenized corpus) can be
# detected as stale - a changed query/corpus tokenization would silently
# degrade keyword matching (see search_engine._CategoryIndex).
TOKENIZER_VERSION = 3


def _word_count(text):
    return len(text.split())


def stem_word(word):
    """Porter stemmer (public-domain algorithm): reduced suffix-stripping
    so morphological variants share one index term - 'holes'/'hole',
    'slotted'/'slot', 'connections'/'connection'. Numbers and short
    tokens pass through untouched."""
    w = word.lower()
    if len(w) <= 2 or not w.isalpha():
        return w
    # Step 1a
    if w.endswith("sses"):
        w = w[:-2]
    elif w.endswith("ies"):
        w = w[:-2]
    elif w.endswith("ss"):
        pass
    elif w.endswith("s"):
        w = w[:-1]
    # Step 1b
    flag = False
    if w.endswith("eed"):
        stem = w[:-3]
        if _measure(stem) > 0:
            w = w[:-1]
    elif w.endswith("ed"):
        stem = w[:-2]
        if _has_vowel(stem):
            w = stem
            flag = True
    elif w.endswith("ing"):
        stem = w[:-3]
        if _has_vowel(stem):
            w = stem
            flag = True
    if flag:
        if w.endswith(("at", "bl", "iz")):
            w += "e"
        elif _double_consonant(w) and w[-1] not in "lsz":
            w = w[:-1]
        elif _measure(w) == 1 and _cvc(w):
            w += "e"
    # Step 1c
    if w.endswith("y"):
        stem = w[:-1]
        if _has_vowel(stem):
            w = stem + "i"
    # Step 2 (common mappings only)
    step2 = {
        "ational": "ate", "tional": "tion", "enci": "ence", "anci": "ance",
        "izer": "ize", "bli": "ble", "alli": "al", "entli": "ent",
        "eli": "e", "ousli": "ous", "ization": "ize", "ation": "ate",
        "ator": "ate", "alism": "al", "iveness": "ive", "fulness": "ful",
        "ousness": "ous", "aliti": "al", "iviti": "ive", "biliti": "ble",
    }
    for suffix, rep in step2.items():
        if w.endswith(suffix):
            stem = w[:-len(suffix)]
            if _measure(stem) > 0:
                w = stem + rep
            break
    # Step 3 (common mappings only)
    step3 = {
        "icate": "ic", "ative": "", "alize": "al", "iciti": "ic",
        "ical": "ic", "ful": "", "ness": "",
    }
    for suffix, rep in step3.items():
        if w.endswith(suffix):
            stem = w[:-len(suffix)]
            if _measure(stem) > 0:
                w = stem + rep
            break
    # Step 4
    for suffix in ("al", "ance", "ence", "er", "ic", "able", "ible",
                   "ant", "ement", "ment", "ent", "ion", "ou", "ism",
                   "ate", "iti", "ous", "ive", "ize"):
        if w.endswith(suffix):
            stem = w[:-len(suffix)]
            if _measure(stem) > 1:
                if suffix == "ion" and stem and stem[-1] not in "st":
                    break
                w = stem
            break
    # Step 5a/5b
    if w.endswith("e"):
        stem = w[:-1]
        if _measure(stem) > 1 or (_measure(stem) == 1 and not _cvc(stem)):
            w = stem
    if _measure(w) > 1 and _double_consonant(w) and w.endswith("l"):
        w = w[:-1]
    return w


def _is_consonant(w, i):
    if i < 0:
        i += len(w)
    if i < 0 or i >= len(w):
        return True
    c = w[i]
    if c in "aeiou":
        return False
    if c == "y":
        return True if i == 0 else not _is_consonant(w, i - 1)
    return True


def _measure(w):
    n, i = 0, 0
    while i < len(w):
        while i < len(w) and _is_consonant(w, i):
            i += 1
        if i >= len(w):
            break
        n += 1
        while i < len(w) and not _is_consonant(w, i):
            i += 1
    return n


def _has_vowel(stem):
    return any(not _is_consonant(stem, i) for i in range(len(stem)))


def _double_consonant(w):
    return len(w) >= 2 and w[-1] == w[-2] and _is_consonant(w, len(w) - 1)


def _cvc(w):
    if len(w) < 3 or not _is_consonant(w, -1) or _is_consonant(w, -2) or not _is_consonant(w, -3):
        return False
    return w[-1] not in "wxy"


def tokenize_for_search(text):
    """Query/corpus tokenizer shared by the BM25 index and search queries:
    lowercase alphanumeric words of 3+ characters (2-letter tokens are
    overwhelmingly equation fragments, initials, and abbreviations in
    engineering documents - real abbreviations are handled explicitly via
    the query-expansion map instead), plus any token containing a digit
    ('J3', '221B1'), all stemmed so 'holes' matches 'hole'."""
    out = []
    for w in re.findall(r"[a-z0-9']+", str(text or "").lower()):
        if len(w) >= 3 or any(ch.isdigit() for ch in w):
            out.append(stem_word(w))
    return out


def _normalize_email_text(s):
    return re.sub(r"\s+", " ", (s or "").replace("\x00", "").casefold()).strip()


def email_content_key(subject, body):
    """Strict cross-format email identity: same normalized subject + body
    means the same email, whether it came from a PST, a saved .msg, or an
    .eml. Subject alone never identifies (RE:/FW: threads collide), and
    forwarded or edited replies have different bodies so they correctly
    stay separate. Returns None for body-less items."""
    body_norm = _normalize_email_text(body)
    if not body_norm:
        return None
    return hashlib.sha1(
        (_normalize_email_text(subject) + "\n" + body_norm).encode("utf-8", errors="ignore")
    ).hexdigest()


def normalize_message_id(value):
    """Normalizes one Message-ID-ish value for thread linking: strips
    angle brackets, surrounding whitespace, and casefolds. Returns ""
    for missing values."""
    s = str(value or "").strip()
    if s.startswith("<") and s.endswith(">") and len(s) >= 2:
        s = s[1:-1]
    return s.strip().casefold()


def parse_message_refs(*values):
    """Collects normalized message ids from In-Reply-To / References
    header values (which may hold several space/comma-separated ids).
    Returns a deduplicated list, possibly empty."""
    out = []
    for value in values:
        for token in re.split(r"[\s,;]+", str(value or "")):
            norm = normalize_message_id(token)
            if norm and "@" in norm and norm not in out:
                out.append(norm)
    return out


def normalize_participants(value):
    """Normalizes a sender/recipient string into a sorted tuple of
    casefolded addresses/names, split on commas/semicolons. Returns ()
    for missing values."""
    parts = [p.strip().casefold() for p in re.split(r"[;,]+", str(value or ""))]
    return tuple(sorted(p for p in parts if p))


def _split_long_text(text, max_words):
    """Split a long block of text into ~max_words pieces on sentence
    boundaries where possible."""
    sentences = re.split(r"(?<=[.!?])\s+", text)
    pieces, current, current_words = [], [], 0
    for sent in sentences:
        w = _word_count(sent)
        if current_words + w > max_words and current:
            pieces.append(" ".join(current))
            current, current_words = [], 0
        current.append(sent)
        current_words += w
    if current:
        pieces.append(" ".join(current))
    return pieces


def chunk_blocks(blocks):
    """
    blocks: list of {"text", "heading", "page"} from document_parser
    Returns list of CONTENT-ONLY chunk dicts:
        {"text": str, "heading": str | None, "page": int | None}

    File-instance metadata (source_file, source_path, category,
    last_modified, id) is intentionally NOT attached here - the indexer
    attaches that separately, so the same content-only chunks can be
    cached and reused by content hash if a file is later moved or
    renamed without its content changing (see indexer.py).
    """
    chunks = []
    buffer_text, buffer_heading, buffer_page, buffer_words = [], None, None, 0
    # Email identity shared by every block in this buffer (see
    # email_content_key): carried onto each merged chunk so search can
    # collapse identical emails and group threads.
    buffer_key = None
    buffer_date = None
    # Thread-linking identity shared by every block of one message (see
    # normalize_message_id): carried onto each merged chunk so search
    # can group thread members whose subjects were rewritten.
    buffer_msg_id = None
    buffer_refs = None
    buffer_from = None
    buffer_to = None
    buffer_conversation = None

    def flush():
        nonlocal buffer_text, buffer_heading, buffer_page, buffer_words
        nonlocal buffer_key, buffer_date
        nonlocal buffer_msg_id, buffer_refs, buffer_from, buffer_to
        nonlocal buffer_conversation
        if not buffer_text:
            return
        full_text = "\n".join(buffer_text).strip()
        if not full_text:
            buffer_text, buffer_words = [], 0
            return
        for piece in _split_long_text(full_text, MAX_WORDS):
            if not piece.strip():
                continue
            chunk = {
                "text": piece.strip(),
                "heading": buffer_heading,
                "page": buffer_page,
            }
            if buffer_key:
                chunk["email_key"] = buffer_key
                # Always present for emails, even when unknown: the
                # empty string is a sentinel that tells the indexer this
                # chunk already carries email_date metadata (see
                # indexer._email_dates_missing), so it never re-parses
                # the same file forever.
                chunk["email_date"] = buffer_date or ""
            if buffer_msg_id:
                chunk["email_msg_id"] = buffer_msg_id
            if buffer_refs:
                chunk["email_refs"] = list(buffer_refs)
            if buffer_from:
                chunk["email_from"] = list(buffer_from)
            if buffer_to:
                chunk["email_to"] = list(buffer_to)
            if buffer_conversation:
                chunk["email_conversation"] = buffer_conversation
            chunks.append(chunk)
        buffer_text, buffer_words = [], 0

    for block in blocks:
        text = block["text"].strip()
        if not text:
            continue
        heading = block.get("heading")
        page = block.get("page")
        w = _word_count(text)

        # Start a new chunk group when the heading changes, or the
        # running buffer is already large enough.
        heading_changed = heading != buffer_heading and buffer_text
        would_overflow = buffer_words + w > MAX_WORDS and buffer_words >= MIN_WORDS

        if heading_changed or would_overflow:
            flush()
            buffer_heading = heading
            buffer_page = page

        if not buffer_text:
            buffer_heading = heading
            buffer_page = page
            buffer_key = block.get("email_key")
            buffer_date = block.get("email_date")
            buffer_msg_id = block.get("email_msg_id")
            buffer_refs = block.get("email_refs")
            buffer_from = block.get("email_from")
            buffer_to = block.get("email_to")
            buffer_conversation = block.get("email_conversation")

        buffer_text.append(text)
        buffer_words += w

    flush()
    return chunks
