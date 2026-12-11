"""
search_engine.py

Loads a previously built index (see indexer.py, which now builds one
sub-index per category) and answers queries by combining BM25 keyword
scores with semantic similarity scores into a single ranked list of
chunks, each with full source metadata so the UI can show "where this
came from" per PRD 6.3.

IMPORTANT: scores are on a fixed ABSOLUTE 0..1 scale (BM25 relative to
the query's theoretical ceiling, cosine mapped over a fixed range), never
min-max normalized against the other candidates. Relative normalization
let a tiny category (say, 5 chunks) crown a mediocre match at 1.0 and
made every query's top hit read as ~100%. With absolute scores, results
from categories of any size merge fairly and the displayed match
percentage means the same thing for every query.

No AI/LLM calls happen here - this is the "keyword/semantic search
index returning source excerpts" mode described in PRD 6.4 for when the
AI answer layer is disabled (which it is, in this build).
"""
import os
import re
import json
import pickle
import hashlib
import datetime
import numpy as np

from semantic_index import SemanticIndex
from indexer import category_dir
from chunker import (stem_word, tokenize_for_search, TOKENIZER_VERSION,
                     normalize_message_id, normalize_participants)


def _normalize(scores):
    scores = np.array(scores, dtype=float)
    if scores.size == 0:
        return scores
    lo, hi = scores.min(), scores.max()
    if hi - lo < 1e-9:
        return np.zeros_like(scores)
    return (scores - lo) / (hi - lo)


_HIGHLIGHT_STOPWORDS = {
    "the", "a", "an", "is", "are", "was", "were", "be", "been", "to",
    "of", "in", "on", "for", "and", "or", "do", "does", "did", "i",
    "we", "you", "my", "our", "what", "when", "where", "how", "should",
    "can", "with", "at", "by", "it", "this", "that", "any", "if",
    "as", "no", "so", "up", "us", "he", "me", "am",
}


def expand_query(query, abbreviations):
    """Domain abbreviation expansion (classic query expansion, not a hack).

    An ALL-CAPS token of 2-6 characters that matches a user-owned
    abbreviation map expands to its phrase(s) - 'SC' -> 'slip critical'.
    One key may hold several meanings ('SC' -> 'slip critical' and
    'shear connection'); all are searched, and highlights show which
    meaning matched each hit. The case requirement keeps ordinary words
    literal, and expansion only ever ADDS query terms; it changes nothing
    in the index. Returns (applied, expansion_words) where applied maps
    'SC' -> 'slip critical; shear connection' for UI display.
    """
    applied = {}
    words = []
    if not abbreviations:
        return applied, words

    def _phrases(value):
        if isinstance(value, str):
            value = [p.strip() for p in value.split(",")]
        return [str(p or "").strip() for p in (value or []) if str(p or "").strip()]

    lookup = {str(k or "").upper(): _phrases(v) for k, v in abbreviations.items()}
    for token in re.findall(r"[A-Za-z0-9']+", str(query or "")):
        key = token.upper()
        if token.isupper() and 2 <= len(token) <= 6 and lookup.get(key):
            if key not in applied:
                applied[key] = "; ".join(lookup[key])
                for phrase in lookup[key]:
                    words.extend(re.findall(r"[a-z0-9']+", phrase.lower()))
    return applied, words


def expand_related_terms(query, related_map):
    """Related-term expansion: the user-owned companion to abbreviations
    for ordinary (non-ALL-CAPS) words - 'chevron' also searches
    'bracing', so the Design Guide 29 document (titled 'Vertical
    Bracing Connections', rarely saying 'chevron') is retrievable by
    its domain name. Keys match case-insensitively on whole query
    words of 3+ characters; like abbreviations, expansion only ever
    ADDS query terms and changes nothing in the index. Returns
    (applied, expansion_words) with applied mapping
    'chevron' -> 'bracing' for UI display."""
    applied = {}
    words = []
    if not related_map:
        return applied, words

    def _phrases(value):
        if isinstance(value, str):
            value = [p.strip() for p in value.split(",")]
        return [str(p or "").strip() for p in (value or []) if str(p or "").strip()]

    lookup = {str(k or "").lower(): _phrases(v) for k, v in related_map.items()}
    for token in re.findall(r"[A-Za-z0-9']+", str(query or "")):
        key = token.lower()
        if len(key) >= 3 and lookup.get(key):
            if key not in applied:
                applied[key] = "; ".join(lookup[key])
                for phrase in lookup[key]:
                    words.extend(re.findall(r"[a-z0-9']+", phrase.lower()))
    return applied, words


def _normalize_exact_phrase(phrase):
    return re.sub(r"\s+", " ", str(phrase or "")).strip().casefold()


def parse_fielded_query(query, today=None):
    """Splits a query into bare ranking terms plus hard field filters.

    Supported (case-insensitive field names):
      "exact phrase"      required literally (several = AND)
      from:ken / from:"Ken Smith"   sender name or address contains value
      to:lee               same for recipients
      after:YYYY-MM-DD / before:YYYY-MM-DD   inclusive date range
      last:30d | last:90d | last:1y | this-year   date presets
      subject:chevron      email subject contains value
      folder:inbox         mailbox folder or file path contains value
      filetype:pdf         file extension (emails also match msg/eml/email)
      has:attachments      message lists attachments

    Returns (bare_query, filters, warnings). Recognized field tokens
    are stripped from the bare query so they never pollute term
    scoring; unknown field-like tokens are left in the bare query
    rather than silently dropped. Invalid dates produce a warning and
    are ignored.
    """
    if today is None:
        today = datetime.date.today()
    text = str(query or "")
    warnings = []
    filters = {"exact": [], "from": [], "to": [], "after": None,
               "before": None, "subject": [], "folder": [],
               "filetype": [], "has_attachments": False}

    def _clean_value(raw):
        raw = (raw or "").strip()
        if len(raw) >= 2 and raw.startswith('"') and raw.endswith('"'):
            raw = raw[1:-1]
        return raw.strip()

    # One left-to-right pass: quoted spans are preserved untouched
    # (so from:"Ken Smith" keeps its value AND "say from:ken loudly"
    # stays one exact phrase), field tokens are extracted.
    token_pat = re.compile(
        r'"[^"]*"|\b(from|to|after|before|last|subject|folder|filetype|has)'
        r"\s*:\s*(\"[^\"]*\"|\S+)",
        re.IGNORECASE,
    )

    def _parse_date(value, field):
        try:
            datetime.datetime.strptime(value, "%Y-%m-%d")
            return value
        except ValueError:
            warnings.append(f"Ignored {field}:{value} - use YYYY-MM-DD.")
            return None

    def _replace(match):
        if match.group(1) is None:
            return match.group(0)  # quoted span - exact handling below
        field = match.group(1).lower()
        value = _clean_value(match.group(2))
        if field in ("from", "to", "subject", "folder"):
            if value:
                filters[field].append(value.casefold())
            else:
                warnings.append(f"Ignored empty {field}: filter.")
        elif field in ("after", "before"):
            if value == "this-year":
                value = f"{today.year}-01-01"
            parsed = _parse_date(value, field)
            if parsed:
                filters[field] = parsed
        elif field == "last":
            m = re.fullmatch(r"(\d+)\s*([dwy])", value.lower())
            if m:
                num, unit = int(m.group(1)), m.group(2)
                days = num * {"d": 1, "w": 7, "y": 365}[unit]
                filters["after"] = (today - datetime.timedelta(days=days)).isoformat()
            else:
                warnings.append("Ignored last:%s - use like last:30d, last:12w, last:1y." % value)
        elif field == "filetype":
            value = value.lower().lstrip(".")
            if value:
                filters["filetype"].append(value)
            else:
                warnings.append("Ignored empty filetype: filter.")
        elif field == "has":
            if value.lower() in ("attachments", "attachment", "yes", "true", "1", ""):
                filters["has_attachments"] = True
            else:
                warnings.append(f"Ignored has:{value} - did you mean has:attachments?")
        return " "

    remainder = token_pat.sub(_replace, text)
    # Leftover quoted spans are exact phrases (AND).
    for phrase in re.findall(r'"([^"]+)"', remainder):
        norm = _normalize_exact_phrase(phrase)
        if norm:
            filters["exact"].append(norm)
    bare = re.sub(r'"[^"]*"', " ", remainder)
    if re.search(r"\bthis-year\b", bare, re.IGNORECASE):
        filters["after"] = f"{today.year}-01-01"
        bare = re.sub(r"\bthis-year\b", " ", bare, flags=re.IGNORECASE)
    bare = re.sub(r"\s+", " ", bare).strip()
    return bare, filters, warnings


def _field_filters_active(filters):
    filters = filters or {}
    return bool(filters.get("exact") or filters.get("from") or filters.get("to")
                or filters.get("after") or filters.get("before")
                or filters.get("subject") or filters.get("folder")
                or filters.get("filetype") or filters.get("has_attachments"))


def describe_field_filters(filters):
    """Short human echo of active filters for status lines, e.g.
    exact("ibc 2021") + from:umali + after:2024-01-01."""
    filters = filters or {}
    parts = []
    for phrase in filters.get("exact") or []:
        parts.append(f'exact("{phrase}")')
    for field in ("from", "to", "subject", "folder", "filetype"):
        for value in filters.get(field) or []:
            if " " in value:
                parts.append(f'{field}:"{value}"')
            else:
                parts.append(f"{field}:{value}")
    if filters.get("after"):
        parts.append(f"after:{filters['after']}")
    if filters.get("before"):
        parts.append(f"before:{filters['before']}")
    if filters.get("has_attachments"):
        parts.append("has:attachments")
    return " + ".join(parts)


def _chunk_passes_field_filters(chunk, filters):
    """Hard AND over every active field filter (see parse_fielded_query)."""
    chunk = chunk or {}
    # Normalizing the full text is the expensive step on a large index, so
    # it only happens for the filters that read the text.
    text = None
    if filters.get("exact") or filters.get("has_attachments"):
        text = _normalize_exact_phrase(chunk.get("text"))
    for phrase in filters.get("exact") or []:
        if phrase not in text:
            return False
    if filters.get("from") or filters.get("to"):
        sender, recipients = _thread_participants(chunk)
        for value in filters.get("from") or []:
            if not any(value in part for part in sender):
                return False
        for value in filters.get("to") or []:
            if not any(value in part for part in recipients):
                return False
    if filters.get("after") or filters.get("before"):
        day = (chunk_email_date(chunk) or "")[:10]
        if not day:
            return False
        if filters.get("after") and day < filters["after"]:
            return False
        if filters.get("before") and day > filters["before"]:
            return False
    for value in filters.get("subject") or []:
        heading = str(chunk.get("heading") or "")
        if heading.lower().startswith("email:"):
            heading = heading[len("email:"):]
        if value not in heading.casefold():
            return False
    for value in filters.get("folder") or []:
        haystack = f"{chunk.get('pst_folder') or ''}\n{chunk.get('source_path') or ''}".casefold()
        if value not in haystack:
            return False
    for value in filters.get("filetype") or []:
        ext = os.path.splitext(str(chunk.get("source_path") or ""))[1].lower().lstrip(".")
        if ext == value:
            continue
        is_email = bool(chunk.get("is_pst") or chunk.get("email_key")
                        or str(chunk.get("source_path") or "").lower().endswith((".msg", ".eml")))
        if is_email and value in ("msg", "eml", "email", "mail"):
            continue
        return False
    if filters.get("has_attachments"):
        if "attachments:" not in text:
            return False
    return True


def thread_key_for_chunk(chunk):
    """Thread-grouping key for an email chunk, or None for non-emails.

    Same normalized subject = same thread, anywhere in the searched
    scope: RE:/FW:/FWD: prefixes stripped (repeatedly), casefolded,
    whitespace collapsed. This is only the FIRST pass - _merge_threads
    afterwards reunites replies whose subject was rewritten, using
    header chains and quoted-body overlap, so the thread badge makes
    the grouping visible and a bad merge is obvious rather than silent.
    """
    chunk = chunk or {}
    is_email = chunk.get("is_pst") or chunk.get("email_key")
    if not is_email:
        path = str(chunk.get("source_path") or "").lower()
        if not path.endswith((".msg", ".eml")):
            return None
    subject = str(chunk.get("heading") or "")
    if subject.lower().startswith("email:"):
        subject = subject[len("email:"):]
    subject = re.sub(r"\s+", " ", subject).strip().casefold()
    while True:
        for prefix in ("re:", "fw:", "fwd:"):
            if subject.startswith(prefix):
                subject = subject[len(prefix):].strip()
                break
        else:
            break
    # Recurring updates of one topic ('ISSUE#456 ... Update 2023-01-05' /
    # '... Update 2023-09-12', 'CALC#004_REV01' / 'REV02') are one thread:
    # full dates and REVn/vN don't split it (bare numbers still do).
    subject = re.sub(r"[_\-.]+", " ", subject)
    subject = _strip_version_noise(subject, file_name=False)
    subject = re.sub(r"\s+", " ", subject).strip()
    return subject if len(subject) >= 4 else None


def chunk_email_date(chunk):
    """Sortable email date for a chunk: the message date when the index
    has one, otherwise the displayed last-modified day."""
    return (chunk or {}).get("email_date") or (chunk or {}).get("last_modified") or ""


_HEADER_LINE_RE = re.compile(r"^(subject|from|to|date|attachments)\s*:", re.IGNORECASE)

# Quoted-reply containment floor: a shared span shorter than this is
# more likely a footer/signature than a quoted message.
_THREAD_QUOTE_MIN_CHARS = 200


def _thread_body_text(text):
    """Normalized body for thread-overlap comparison: header lines
    (Subject:/From:/To:...) dropped so participants don't inflate the
    overlap, quote markers stripped (both line-leading "> " and inline
    "> " from "On ... wrote: > quoted" replies), whitespace collapsed."""
    lines = []
    for line in str(text or "").splitlines():
        stripped = line.strip()
        if _HEADER_LINE_RE.match(stripped):
            continue
        stripped = re.sub(r"^(>\s*)+", "", stripped)
        if stripped:
            lines.append(stripped)
    text = " ".join(lines).replace(">", " ")
    return re.sub(r"\s+", " ", text).strip().casefold()


def _thread_participants(chunk):
    """(from_tuple, to_tuple) for an email chunk. New indexes carry
    normalized fields; legacy chunks fall back to parsing the header
    lines out of the chunk text."""
    chunk = chunk or {}
    frm = tuple(chunk.get("email_from") or ())
    to = tuple(chunk.get("email_to") or ())
    if frm or to:
        return frm, to
    sender, recipients = "", ""
    for line in str(chunk.get("text") or "").splitlines():
        stripped = line.strip()
        if stripped.lower().startswith("from:"):
            sender = stripped[5:]
        elif stripped.lower().startswith("to:"):
            recipients = stripped[3:]
    return normalize_participants(sender), normalize_participants(recipients)


def _chunk_thread_signals(chunk):
    """Header-chain + participant signals for one chunk."""
    chunk = chunk or {}
    refs = {normalize_message_id(r) for r in (chunk.get("email_refs") or [])}
    refs.discard("")
    msg_id = normalize_message_id(chunk.get("email_msg_id") or "")
    conversation = str(chunk.get("email_conversation") or "").strip().casefold()
    return {
        "msg_id": msg_id,
        "refs": refs,
        "conversation": conversation,
        "participants": _thread_participants(chunk),
        "body": _thread_body_text(chunk.get("text")),
    }


def _member_thread_signals(member):
    refs = {normalize_message_id(r) for r in (member.get("refs") or [])}
    refs.discard("")
    return {
        "msg_id": normalize_message_id(member.get("msg_id") or ""),
        "refs": refs,
        "conversation": str(member.get("conversation") or "").strip().casefold(),
        "participants": (tuple(member.get("sender") or ()),
                         tuple(member.get("recipients") or ())),
        "body": _thread_body_text(member.get("text")),
    }


def _group_thread_signals(card):
    """Union of thread signals across a thread card's representative
    chunk and every member, so a rewritten-subject reply merged by
    subject still contributes its headers to the next merge pass."""
    signals = [_chunk_thread_signals(card)]
    signals.extend(_member_thread_signals(m)
                   for m in card.get("thread", {}).get("members", []))
    ids, conversations, bodies = set(), set(), []
    participants = set()
    for sig in signals:
        if sig["msg_id"]:
            ids.add(sig["msg_id"])
        ids.update(sig["refs"])
        if sig["conversation"]:
            conversations.add(sig["conversation"])
        # Direction-insensitive: a reply swaps sender/recipients, so
        # the participant SET is the thread signal, not who sent.
        people = frozenset(sig["participants"][0]) | frozenset(sig["participants"][1])
        if people:
            participants.add(people)
        if sig["body"]:
            bodies.append(sig["body"])
    return {"ids": ids, "conversations": conversations,
            "participants": participants, "bodies": bodies}


def _bodies_overlap(bodies_a, bodies_b):
    """True when any body of one group contains a substantial span of
    the other's: >= 200 chars and >= 30% of the longer text, so shared
    footers/signatures alone never merge threads."""
    for a in bodies_a:
        for b in bodies_b:
            if not a or not b or a == b:
                continue
            shorter, longer = (a, b) if len(a) <= len(b) else (b, a)
            if len(shorter) < _THREAD_QUOTE_MIN_CHARS:
                continue
            if shorter not in longer:
                continue
            if len(shorter) >= 0.3 * len(longer):
                return shorter
    return None


RECENCY_BAND = 0.06  # near-tie width, relative to the group leader's score


def _recency_sort(items, score_of, date_of):
    """Score-descending order, except that every run of near-equal
    scores is ordered newest-first.

    The run is defined by its LEADER (the highest score not yet placed):
    it extends while each next score stays within RECENCY_BAND of the
    leader. Leader-based grouping is what makes "near-equal" mean what
    it says - bucketing each score on its own (rounding) split items
    0.001 apart across a boundary while keeping items 0.029 apart in
    separate buckets.
    """
    ordered = sorted(items, key=score_of, reverse=True)
    out = []
    i = 0
    total = len(ordered)
    while i < total:
        leader = score_of(ordered[i])
        tol = abs(leader) * RECENCY_BAND
        j = i + 1
        while j < total and score_of(ordered[j]) >= leader - tol:
            j += 1
        out.extend(sorted(ordered[i:j], key=date_of, reverse=True))
        i = j
    return out


# Looser than VERSION_NEWEST_WITHIN: a short newer follow-up scores lower on
# "meaning" than a long older message even when its keywords match equally.
THREAD_NEWEST_WITHIN = 0.8


def _pick_thread_rep(cards):
    """Card that represents a thread: the newest message, provided it
    matches nearly as well (>= THREAD_NEWEST_WITHIN of the best score);
    otherwise the best match. A short newer follow-up ('Update 2025-10')
    should not hide behind a long older message that scores a bit higher."""
    best = max(c.get("score", 0) for c in cards)
    close = [c for c in cards if c.get("score", 0) >= best * THREAD_NEWEST_WITHIN]
    return max(close, key=lambda c: (chunk_email_date(c) or "", c.get("score", 0)))


def _merge_threads(cards):
    """Second thread-grouping pass over search-result cards: reunites
    groups the subject pass split because a reply rewrote the subject
    (or a saved .msg/.eml filename differs). Two groups merge when:

    - header chain: shared Message-ID / one side's id in the other's
      References / same Outlook conversation id; or
    - content fallback: identical participants AND one side's body
      contains a substantial span (>= 200 chars, >= 30% of the
      longer text) of the other's - i.e. a quoted reply.

    A shared span found in a THIRD group blocks the merge (it's a
    template/boilerplate quoted in many mails, not a reply). Single
    (uncollapsed) email cards merge the same way and gain a thread
    badge when joined."""
    groups = [c for c in cards if (c.get("thread") or {}).get("members")]
    if len(groups) < 2:
        return cards
    signals = [_group_thread_signals(c) for c in groups]
    parent = list(range(len(groups)))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    def union(i, j):
        ri, rj = find(i), find(j)
        if ri != rj:
            parent[rj] = ri

    def header_linked(a, b):
        if a["conversations"] and a["conversations"] & b["conversations"]:
            return True
        return bool(a["ids"] & b["ids"])

    for i in range(len(groups)):
        for j in range(i + 1, len(groups)):
            a, b = signals[i], signals[j]
            if header_linked(a, b):
                union(i, j)
                continue
            if not (a["participants"] and a["participants"] & b["participants"]):
                continue
            shared = _bodies_overlap(a["bodies"], b["bodies"])
            if not shared:
                continue
            # Template guard: the same span quoted in a third group is
            # boilerplate, not a reply link.
            third_party = any(
                k != i and k != j and shared in body
                for k in range(len(groups))
                for body in signals[k]["bodies"]
            )
            if not third_party:
                union(i, j)

    components = {}
    for i, card in enumerate(groups):
        components.setdefault(find(i), []).append(card)
    if all(len(c) == 1 for c in components.values()):
        return cards

    comp_rep = {}
    for comp in components.values():
        if len(comp) == 1:
            comp_rep[id(comp[0])] = comp[0]
            continue
        rep = _pick_thread_rep(comp)
        members, seen, latest = [], set(), ""
        for card in comp:
            for m in (card.get("thread") or {}).get("members", []):
                if m.get("email_id") in seen:
                    continue
                seen.add(m.get("email_id"))
                members.append(m)
                if (m.get("date") or "") > latest:
                    latest = m.get("date") or ""
        rep["thread"] = {"count": len(members), "members": members,
                         "latest": latest}
        for card in comp:
            comp_rep[id(card)] = rep
    # One card per component, emitted at its first original position;
    # ungrouped cards keep their slots.
    out, emitted = [], set()
    for card in cards:
        rep = comp_rep.get(id(card))
        if rep is None:
            out.append(card)
        elif id(rep) not in emitted:
            emitted.add(id(rep))
            out.append(rep)
    return out


def highlight_terms(query, extra_terms=None):
    """Ordered, de-duplicated highlight terms for a query.

    Single meaningful words plus the full query phrase (when it is more
    than one word), longest first so phrases win over their parts.
    """
    terms = []
    for token in re.findall(r"[a-z0-9']+", str(query or "").lower()):
        if len(token) >= 2 and token not in _HIGHLIGHT_STOPWORDS and token not in terms:
            terms.append(token)
    phrase = " ".join(str(query or "").lower().split())
    if " " in phrase and len(phrase) >= 5 and phrase not in terms:
        terms.append(phrase)
    for extra in extra_terms or []:
        token = str(extra or "").lower().strip()
        if len(token) >= 2 and token not in terms:
            terms.append(token)
    terms.sort(key=len, reverse=True)
    return terms


def highlight_spans(text, terms):
    """Non-overlapping (start, end) spans for terms in text.

    Longer terms are matched first and overlapping shorter matches are
    dropped, so a phrase highlight is never chopped up by its words.
    Matching is stem-aware: a query for 'holes' also highlights 'hole',
    mirroring the stemmed BM25 index (see chunker.tokenize_for_search).
    """
    spans = []
    occupied = []

    def claim(span):
        if any(span[0] < end and start < span[1] for start, end in occupied):
            return False
        occupied.append(span)
        spans.append(span)
        return True

    for term in sorted(set(terms or []), key=len, reverse=True):
        if not term:
            continue
        try:
            pattern = re.compile(r"(?<![a-z0-9'])" + re.escape(term) + r"(?![a-z0-9'])",
                                 re.IGNORECASE)
        except re.error:
            continue
        for match in pattern.finditer(text or ""):
            claim(match.span())

    stems = set()
    for term in terms or []:
        for word in re.findall(r"[a-z0-9']+", str(term).lower()):
            if len(word) >= 2 or word.isdigit():
                stems.add(stem_word(word))
    if stems:
        for match in re.finditer(r"[a-z0-9']+", text or "", re.IGNORECASE):
            if stem_word(match.group(0).lower()) in stems:
                claim(match.span())
    spans.sort()
    return spans


# Share of the theoretical BM25 ceiling (every query term saturated) that
# counts as a full keyword match. A chunk holding all query terms two or
# three times at average length lands near 0.55 of the ceiling.
BM25_FULL_MATCH_FRACTION = 0.85

# Raw cosine range mapped onto 0..1 for the semantic leg: at or below the
# floor is noise, at or above the ceiling is a full meaning match.
SEMANTIC_ABS_FLOOR = 0.15   # keep equal to SEMANTIC_SHORTLIST_FLOOR below
SEMANTIC_ABS_CEILING = 0.95

# Category size at which its own TF-IDF+SVD meaning model is trusted
# fully; smaller categories' semantic scores are damped (see
# _CategoryIndex.semantic_reliability).
SEMANTIC_RELIABLE_CHUNKS = 2000

# Weight of a full title match (every core query word in the file name or
# section heading / email subject) added to a chunk's score.
TITLE_WEIGHT = 0.25

# "Did you mean": words in fewer chunks than this are checked, and a
# suggestion must be this many times more common than the typed word.
SPELL_RARE_DF = 5
SPELL_COMMON_RATIO = 20

# rank_bm25's default term-saturation constant (the index is built with it).
BM25_K1 = 1.5

# Per-term corpus scans kept per category, so refining a query is fast.
TERM_CACHE_PER_CATEGORY = 24


def _absolute_bm25(bm25_raw, bm25_ceiling):
    """BM25 on a fixed 0..1 scale, independent of the other candidates."""
    raw = np.asarray(bm25_raw, dtype=float)
    if bm25_ceiling <= 1e-9:
        return np.zeros_like(raw)
    return np.clip(raw / (BM25_FULL_MATCH_FRACTION * bm25_ceiling), 0.0, 1.0)


def _absolute_semantic(sem_raw):
    """Cosine similarity on a fixed 0..1 scale, independent of the pool."""
    raw = np.asarray(sem_raw, dtype=float)
    span = SEMANTIC_ABS_CEILING - SEMANTIC_ABS_FLOOR
    return np.clip((raw - SEMANTIC_ABS_FLOOR) / span, 0.0, 1.0)


def _combined_scores(bm25_raw, sem_raw, mode, bm25_ceiling, sem_weight=1.0):
    """Keyword/semantic blend on an ABSOLUTE 0..1 scale.

    Scores are never min-max normalized against the other candidates: a
    candidate's score depends only on its own match strength, so the top
    hit of a poor query no longer reads as 100%, results don't reshuffle
    when an unrelated category is added to the scope, and a tiny category
    can't crown its least-bad chunk (see search())."""
    bm25_abs = _absolute_bm25(bm25_raw, bm25_ceiling)
    sem_abs = _absolute_semantic(sem_raw) * sem_weight
    if mode == "keyword":
        return bm25_abs
    if mode == "semantic":
        return sem_abs
    return 0.5 * bm25_abs + 0.5 * sem_abs


# Per-category shortlist size for merged searches. Each category
# contributes at most this many of its own best chunks to the final
# merged ranking - large enough that no genuinely good hit is cut,
# small enough that global normalization happens over hundreds of
# candidates instead of hundreds of thousands.
SHORTLIST_PER_CATEGORY = 50

# Wider shortlist for multi-term queries: with expansion words in play
# a chunk answering part of the query must survive the per-category
# cut to be ranked on its merits globally. Pooled ranking over a few
# hundred extra candidates is cheap (measured: no meaningful slowdown).
SHORTLIST_WIDE_PER_CATEGORY = 150

# Minimum raw semantic cosine for a chunk with zero keyword overlap to
# join a shortlist. TF-IDF+SVD noise hovers near zero, so 0.15 admits
# genuine meaning matches while keeping pure-noise chunks (which
# per-category normalization would otherwise crown at 1.0) out.
SEMANTIC_SHORTLIST_FLOOR = 0.15


def relative_top_segment(source_path, roots):
    """For a non-PST chunk's source_path, finds which configured folder
    root (if any) it lives under and returns the immediate next path
    segment under that root - e.g. root='C:/Docs', source_path=
    'C:/Docs/Structural/foo.pdf' -> 'Structural'; a file sitting
    directly in the root itself -> '(root)'. Returns None if the path
    isn't under any of the given roots (e.g. an individually-picked
    file with no folder root at all) - shared by app.py's "Suggest
    subcategories..." grouping and this module's virtual-subcategory
    matching, so both use exactly the same notion of "top subfolder"."""
    if not source_path or not roots:
        return None
    sp = os.path.normcase(os.path.abspath(source_path))
    for root in roots:
        if not root:
            continue
        r = os.path.normcase(os.path.abspath(root))
        if sp == r:
            return "(root)"
        if sp.startswith(r + os.sep):
            rel = os.path.relpath(source_path, root)
            parts = rel.split(os.sep)
            return parts[0] if len(parts) > 1 else "(root)"
    return None


def _path_segments(value):
    """Configured root -> comparable path segments.

    Accepts absolute Windows paths, '/'-separated paths, or a bare
    distinguishing tail such as 'Design References sorted by Topic'; drive
    letters are dropped so absolute and relative forms compare equal.
    """
    raw = str(value or "").replace("/", os.sep).replace("\\", os.sep)
    return [os.path.normcase(p) for p in raw.split(os.sep)
            if p and p != "." and not p.endswith(":")]


def split_pst_folder(value):
    """Split a stored mailbox path into display segments and a matching key.

    Outlook folder names are matched case-insensitively, while the first
    encountered display casing is retained for UI labels. ``(root)`` is
    treated as a single marker rather than a real hierarchy level.
    """
    raw_parts = [part.strip() for part in str(value or "").replace("\\", "/").split("/")]
    raw_parts = [part for part in raw_parts if part]
    if raw_parts == ["(root)"]:
        return ["(root)"], ("(root)",)
    return raw_parts, tuple(part.casefold() for part in raw_parts)


def normalize_pst_folder(value):
    """Matching key for a mailbox folder path."""
    return split_pst_folder(value)[1]


def display_pst_folder(value):
    """Display form for a mailbox folder path using ``/`` separators."""
    raw_parts, key = split_pst_folder(value)
    if not raw_parts:
        return "(root)"
    if key == ("(root)",):
        return "(root)"
    return "/".join(raw_parts)


def matches_virtual_rule(chunk, rule, parent_folders):
    """Does this chunk (from the virtual subcategory's PARENT category)
    belong under the given saved suggestion rule? Three rule types (see
    app.py's "Suggest subcategories..."):
      - pst_folder: chunk is PST-sourced and its top-level mailbox
        folder segment matches rule_value.
      - pst_folder_path: chunk is PST-sourced and its full mailbox path
        either equals rule_value or lives beneath it when the rule
        includes descendants.
      - source_subfolder: chunk is file-sourced and its top-level
        on-disk subfolder (relative to one of the parent's configured
        folder roots) matches rule_value.
      - term_group: the chunk's heading/source label/text contains any
        (or, when match == "all", every) term in rule["terms"] - works
        across PST and non-PST chunks alike.
      - inherit: no rule of its own - every chunk of the parent matches.
        Used for pure organizational nesting ("a subcategory under a
        subcategory") with no filter to define.
    """
    rule_type = rule.get("rule_type")
    value = rule.get("rule_value", "")
    if rule_type == "inherit":
        return True
    if rule_type == "pst_folder":
        if not chunk.get("is_pst"):
            return False
        top = normalize_pst_folder(chunk.get("pst_folder") or "")
        wanted = normalize_pst_folder(value)
        if not top or not wanted:
            return False
        if wanted == ("(root)",):
            return top == ("(root)",)
        return top[0] == wanted[0]
    if rule_type == "pst_folder_path":
        if not chunk.get("is_pst"):
            return False
        folder = normalize_pst_folder(chunk.get("pst_folder") or "")
        wanted = normalize_pst_folder(value)
        if not folder or not wanted:
            return False
        if rule.get("include_descendants", True):
            return folder[:len(wanted)] == wanted
        return folder == wanted
    if rule_type == "source_subfolder":
        if chunk.get("is_pst"):
            return False
        top = relative_top_segment(chunk.get("source_path", ""), parent_folders)
        return top == value
    if rule_type == "term_group":
        terms = [str(t or "").lower().strip() for t in (rule.get("terms") or [])]
        terms = [t for t in terms if len(t) >= 2]
        if not terms:
            return False
        haystack = " ".join([
            str(chunk.get("heading") or ""),
            str(chunk.get("source_file") or ""),
            str(chunk.get("text") or ""),
        ])
        if rule.get("match", "any") == "all":
            return all(re.search(r"(?<![a-z0-9'])" + re.escape(t) + r"(?![a-z0-9'])",
                                 haystack, re.IGNORECASE) for t in terms)
        return any(re.search(r"(?<![a-z0-9'])" + re.escape(t) + r"(?![a-z0-9'])",
                             haystack, re.IGNORECASE) for t in terms)
    return False


# Name noise that marks versions of one document. Applied after '_', '-'
# and '.' became spaces, so 'Log_2025-09-30' reads 'log 2025 09 30'.
# Full dates and revision marks: safe to drop from file names AND email
# subjects. Bare 4-digit numbers are NOT here - 'S-2001' / 'S-2045' sheets,
# 'ISSUE#2015' and 'PO 2031' are different documents, not versions.
_DATE_REV_NOISE = [re.compile(p) for p in (
    r"\b(19|20)\d{2}\s\d{1,2}\s\d{1,2}\b",     # 2025 09 30
    r"\b\d{1,2}\s\d{1,2}\s(19|20)\d{2}\b",     # 09 30 2025
    r"\b(19|20)\d{6}\b",                       # 20250930
    r"\brev(ision)?\s*\d+[a-z]?\b",             # REV0, rev 02, REV3b
    r"\bv\s*\d+(\s\d+)*\b",                     # v2, v 5 0 (from v.5.0)
)]

# File names only: copy counters and version words.
_FILE_COPY_NOISE = [re.compile(p) for p in (
    r"\(\s*\d+\s*\)",                           # (1290) copy counters
    r"\b(copy|updated|update|final|draft|latest)\b",
)]

# A trailing year ('Volume 4_2016', '... Update 2023') marks a version only
# when it is a plausible year and the last word, not a code after '#' or a
# single letter ('S 2001').
_TRAILING_YEAR = re.compile(r"(?<!#)(?<!\b[a-z] )\b((?:19|20)\d{2})\s*$")


def _strip_version_noise(name, file_name=True):
    """Drop date / revision noise from a space-separated, casefolded name."""
    for pattern in _DATE_REV_NOISE:
        name = pattern.sub(" ", name)
    if file_name:
        for pattern in _FILE_COPY_NOISE:
            name = pattern.sub(" ", name)
        name = re.sub(r"\s+", " ", name).strip()
        match = _TRAILING_YEAR.search(name)
        if match and 1980 <= int(match.group(1)) <= datetime.date.today().year + 1:
            name = name[:match.start()]
    return name

# Marks a file whose passages already belong to another card's version family.
_ABSORBED = object()

# Older versions within this share of the best version's score still give
# way to the newest one as the card.
VERSION_NEWEST_WITHIN = 0.9


def _restore_word_ending(typed, typed_stem, suggested_stem):
    """Index words are stems ('templat'); show a real word by giving the
    suggestion the ending the user typed ('tempates' -> 'templates'),
    accepted only when it stems back to the suggestion."""
    ending = typed[len(typed_stem):] if typed.startswith(typed_stem) else ""
    for candidate in (suggested_stem + ending, suggested_stem + "e" + ending,
                      suggested_stem[:-1] + "y" + ending if suggested_stem.endswith("i") else None):
        if candidate and stem_word(candidate) == suggested_stem:
            return candidate
    return suggested_stem


def version_family_key(chunk):
    """(folder, name without version noise) for a file chunk, or None.

    'ISSUE#255 ... Update 2023-03-27.pdf' and '... Update 2026-06-10.pdf'
    in one folder share a key, as do 'Procedure v.4.0' / 'v.5.0'. Emails
    are grouped as threads instead, and files in different folders never
    merge (same-named files in different job folders are different).
    """
    chunk = chunk or {}
    path = str(chunk.get("source_path") or "")
    if (not path or chunk.get("is_pst") or chunk.get("email_key")
            or path.lower().endswith((".msg", ".eml"))):
        return None
    name = os.path.splitext(os.path.basename(path))[0].casefold()
    name = re.sub(r"[_\-.]+", " ", name)
    name = _strip_version_noise(name)
    name = re.sub(r"[^a-z0-9#]+", " ", name).strip()
    if len(name.replace(" ", "")) < 6:
        return None
    folder = os.path.normcase(os.path.dirname(os.path.abspath(path)))
    return folder, name


def _resolve_family(card):
    """Collapse a card's absorbed versions: the newest version whose score
    is within VERSION_NEWEST_WITHIN of the best becomes the card; the rest
    are listed under 'versions' (newest first)."""
    family = card.pop("_family", None)
    if not family:
        return card
    members = [card] + family
    best = max(m["score"] for m in members)
    eligible = [m for m in members if m["score"] >= VERSION_NEWEST_WITHIN * best]
    rep = max(eligible, key=lambda m: (m.get("last_modified") or "", m["score"]))
    if rep is not card:
        rep = dict(rep)
        rep.pop("more_matches", None)
        if card.get("also_in"):
            rep["also_in"] = list(card["also_in"])
    rep["versions"] = sorted(
        ({"source_file": m.get("source_file"), "source_path": m.get("source_path"),
          "last_modified": m.get("last_modified"), "category": m.get("category"),
          "score": m["score"]} for m in members if m is not rep and m.get("source_path") != rep.get("source_path")),
        key=lambda v: v.get("last_modified") or "", reverse=True)
    return rep


class _CategoryIndex:
    """Holds one category's chunks + BM25 + semantic index, loaded from
    index_dir/<category>/. Internal building block for SearchEngine
    below - not meant to be used standalone."""

    def __init__(self, category_dir, category_name):
        self.category_dir = category_dir
        self.category_name = category_name
        self.chunks = []
        self.bm25 = None
        self.semantic = None
        self.meta = {}
        self.loaded = False
        self.stale_format = False

    def load(self):
        chunks_path = os.path.join(self.category_dir, "chunks.json")
        bm25_path = os.path.join(self.category_dir, "bm25.pkl")
        semantic_path = os.path.join(self.category_dir, "semantic")
        meta_path = os.path.join(self.category_dir, "meta.json")

        if not (os.path.exists(chunks_path) and os.path.exists(bm25_path)):
            return False

        with open(chunks_path, "r", encoding="utf-8") as f:
            self.chunks = json.load(f)
        with open(bm25_path, "rb") as f:
            data = pickle.load(f)
            self.bm25 = data["bm25"]
        # A stemmed query against a pre-stemming tokenized corpus silently
        # degrades keyword matching, so flag it instead: the category
        # still loads (semantic search is unaffected), but the app tells
        # the owner a rebuild is due.
        self.stale_format = data.get("tokenizer_version", 1) != TOKENIZER_VERSION

        self.semantic = SemanticIndex()
        self.semantic.load(semantic_path)

        if os.path.exists(meta_path):
            with open(meta_path, "r", encoding="utf-8") as f:
                self.meta = json.load(f)

        self.loaded = bool(self.chunks)
        return self.loaded

    def doc_freq(self, term):
        """How many chunks of this category contain the term, recovered
        from the stored BM25 idf without scanning the corpus:
        idf = ln(N - n + 0.5) - ln(n + 0.5)  =>  n = (N + .5 - .5e^idf)/(e^idf + 1).
        rank_bm25 floors terms in more than half the chunks to
        epsilon * average_idf; those report 3/4 of the category."""
        idf = (getattr(self.bm25, "idf", {}) or {}).get(term)
        if idf is None:
            return 0.0
        n_docs = float(getattr(self.bm25, "corpus_size", len(self.chunks)) or 0)
        floor = (float(getattr(self.bm25, "epsilon", 0.25))
                 * float(getattr(self.bm25, "average_idf", 0.0)))
        if idf <= 0 or abs(idf - floor) < 1e-12:
            return 0.75 * n_docs
        e = float(np.exp(idf))
        return max(1.0, (n_docs + 0.5 - 0.5 * e) / (e + 1.0))

    def term_saturation(self, term):
        """Per-chunk BM25 term-frequency part for one term (the idf factor
        left out, so a search-wide idf can be applied - see
        SearchEngine._global_idf). Zero array when the term is absent.
        Cached: refining a query re-uses the expensive corpus scan."""
        cache = self.__dict__.setdefault("_tf_cache", {})
        if term in cache:
            cache[term] = cache.pop(term)  # most recently used last
            return cache[term]
        bm25 = self.bm25
        n = len(self.chunks)
        if term not in (getattr(bm25, "idf", {}) or {}):
            out = np.zeros(n, dtype=np.float32)
        else:
            k1, b = float(bm25.k1), float(bm25.b)
            doc_len = np.asarray(bm25.doc_len, dtype=float)
            q_freq = np.fromiter(((d.get(term) or 0) for d in bm25.doc_freqs),
                                 dtype=float, count=len(bm25.doc_freqs))
            out = (q_freq * (k1 + 1) /
                   (q_freq + k1 * (1 - b + b * doc_len / bm25.avgdl))).astype(np.float32)
        cache[term] = out
        while len(cache) > TERM_CACHE_PER_CATEGORY:
            cache.pop(next(iter(cache)))
        return out

    def bm25_scores(self, tokenized_query, idf_of):
        """BM25 for every chunk using a search-wide idf (idf_of(term)), so
        a chunk scores the same whichever categories are searched."""
        score = np.zeros(len(self.chunks), dtype=float)
        for term in tokenized_query:
            weight = idf_of(term)
            if weight > 0:
                score += weight * self.term_saturation(term)
        return score

    def semantic_reliability(self):
        """0.4..1 weight for this category's meaning scores: a TF-IDF+SVD
        model fitted on a few dozen chunks calls nearly everything similar,
        so a tiny category's cosines are damped instead of crowding out
        real matches (a 31-chunk sheet otherwise topped every query)."""
        n = max(len(self.chunks), 2)
        return float(np.clip(np.log(n) / np.log(SEMANTIC_RELIABLE_CHUNKS), 0.4, 1.0))

    def title_hits(self, stems):
        """Per-chunk fraction of `stems` found in the chunk's title field:
        file name (without extension) + section heading / email subject.
        Google weighs titles above body text; the BM25 index only holds
        body text, so titles are matched here from a lazily built
        title-stem -> chunk-index map."""
        stems = [s for s in dict.fromkeys(stems) if s]
        out = np.zeros(len(self.chunks), dtype=float)
        if not stems:
            return out
        index = self.__dict__.get("_title_index")
        if index is None:
            index, seen = {}, {}

            def title_tokens(text):
                toks = seen.get(text)
                if toks is None:
                    words = text.replace("_", " ")
                    toks = set(tokenize_for_search(words))
                    # 2-letter codes (CD, WT, MC) matter in titles; the body
                    # index drops them as noise.
                    toks.update(re.findall(r"(?<![a-z0-9'])[a-z0-9]{2}(?![a-z0-9'])",
                                           words.lower()))
                    seen[text] = toks
                return toks

            # File names and headings repeat across chunks, so each is
            # tokenized once, separately.
            for i, chunk in enumerate(self.chunks):
                toks = (title_tokens(os.path.splitext(str(chunk.get("source_file") or ""))[0])
                        | title_tokens(str(chunk.get("heading") or "")))
                for tok in toks:
                    index.setdefault(tok, []).append(i)
            index = {t: np.asarray(ix, dtype=np.int64) for t, ix in index.items()}
            self._title_index = index
        for stem in stems:
            ix = index.get(stem)
            if ix is not None:
                out[ix] += 1.0
        return out / len(stems)


class SearchEngine:
    """
    Loads every category sub-index under index_dir (per categories.json,
    written by indexer.build_index) and searches across all of them as
    one combined result set. If index_dir instead directly contains a
    single flat index (no categories.json - e.g. an older single-index
    build), it's loaded as one implicit category for backward
    compatibility.
    """

    def __init__(self, index_dir):
        self.index_dir = index_dir
        self.categories = {}   # name -> _CategoryIndex
        self.loaded = False
        self.meta = {}
        # Virtual subcategories (see app.py "Suggest subcategories..."):
        # name -> {"parent": ..., "rule_type": ..., "rule_value": ...}.
        # Populated by app.py via attach_virtual_subcategories() after
        # load() - not persisted here, since it's config-owned, not
        # part of the built index itself.
        self.virtual_subcategories = {}
        self._category_sources = {}
        self.stale_categories = []
        self.abbreviations = {}
        self.last_expansions = {}
        self.related_map = {}
        # Folder roots whose copy of a duplicated file should win the
        # result card (see dedupe_prefer_roots in config.json). The other
        # copies are still reported under "Also in".
        self.dedupe_prefer_roots = []
        self.last_related = {}
        self.last_field_filters = {}
        self.last_field_warnings = []
        self.last_browse = False
        self.last_suggestion = {}

    def _global_idf(self, term):
        """Search-wide idf: the term's rarity across EVERY loaded category
        (Lucene's always-positive form ln(1 + (N - n + .5)/(n + .5))).
        Independent of the search scope by design."""
        cache = self.__dict__.setdefault("_idf_cache", {})
        if term not in cache:
            total = sum(float(getattr(c.bm25, "corpus_size", len(c.chunks)) or 0)
                        for c in self.categories.values())
            df = sum(c.doc_freq(term) for c in self.categories.values())
            cache[term] = (float(np.log(1.0 + (total - df + 0.5) / (df + 0.5)))
                           if df > 0 else 0.0)
        return cache[term]

    def _spelling_vocabulary(self):
        """Index words common enough to suggest (in 3+ chunks of some
        category), bucketed by first letter; built once, lazily."""
        vocab = self.__dict__.get("_vocab")
        if vocab is None:
            vocab = {}
            for cat in self.categories.values():
                idf = getattr(cat.bm25, "idf", {}) or {}
                n = float(getattr(cat.bm25, "corpus_size", 0) or 0)
                if n < 4:
                    continue
                limit = np.log(n - 3 + 0.5) - np.log(3 + 0.5)  # idf at df == 3
                for word, value in idf.items():
                    if value <= limit and word.isalpha() and 3 <= len(word) <= 20:
                        vocab.setdefault((word[0], len(word)), set()).add(word)
            vocab = {k: sorted(v) for k, v in vocab.items()}
            self._vocab = vocab
        return vocab

    def suggest_spelling(self, bare_query):
        """'Did you mean' for words the index has never seen: each unknown
        word (4+ letters, not an abbreviation) is replaced by the closest
        common index word. Returns {typed word: suggestion}, empty if the
        index knows every word."""
        import difflib
        vocab = None
        fixes = {}
        for token in re.findall(r"\S+", str(bare_query or "")):
            word = token.lower()
            if len(word) < 4 or not word.isalpha() or token.isupper():
                continue
            if word in (self.related_map or {}):
                continue
            stem = stem_word(word)
            df = self._global_df(stem)
            if df >= SPELL_RARE_DF:
                continue
            if vocab is None:
                vocab = self._spelling_vocabulary()
            # Same first letter (or the 2nd, for a mistyped 1st) and a
            # length within 2 - keeps difflib to a few hundred candidates.
            pool = [w for first in (stem[0], stem[1]) for n in range(len(stem) - 2, len(stem) + 3)
                    for w in vocab.get((first, n), [])]
            # Unknown words take the closest common word; rare ones (a typo
            # that happens to occur a few times) only a far more common one.
            best, best_df = None, 0.0
            for cand in difflib.get_close_matches(stem, pool, n=3, cutoff=0.75):
                cand_df = self._global_df(cand)
                if cand != stem and cand_df > best_df:
                    best, best_df = cand, cand_df
            if best and best_df >= SPELL_COMMON_RATIO * max(df, 1.0):
                fixes[token] = _restore_word_ending(word, stem, best)
        return fixes

    def _global_df(self, term):
        """Chunks containing the term across every loaded category."""
        return sum(c.doc_freq(term) for c in self.categories.values())

    def _bm25_ceiling(self, tokenized_query):
        """Best BM25 score any chunk could reach for this query (every term
        saturated, search-wide idf) - the fixed scale for keyword scores."""
        return sum(self._global_idf(t) for t in tokenized_query) * (BM25_K1 + 1.0)

    def attach_virtual_subcategories(self, virtual_subcategories, category_sources):
        """Called by app.py after load() (and again after any config
        change) so search()/count_virtual() can resolve virtual
        subcategory filters without this module reading config.json
        itself."""
        self.virtual_subcategories = virtual_subcategories or {}
        self._category_sources = category_sources or {}

    def load(self):
        manifest_path = os.path.join(self.index_dir, "categories.json")

        if os.path.exists(manifest_path):
            with open(manifest_path, "r", encoding="utf-8") as f:
                manifest = json.load(f)
            category_names = manifest.get("categories", [])
        else:
            # Backward-compat: a flat, non-categorized index directly in index_dir.
            if os.path.exists(os.path.join(self.index_dir, "chunks.json")):
                category_names = [""]
            else:
                category_names = []

        any_loaded = False
        self.stale_categories = []
        self._idf_cache = {}
        for name in category_names:
            cat_dir = category_dir(self.index_dir, name) if name else self.index_dir
            cat = _CategoryIndex(cat_dir, name or "(all)")
            if cat.load():
                self.categories[name] = cat
                any_loaded = True
                if cat.stale_format:
                    self.stale_categories.append(name or "(all)")

        self.loaded = any_loaded
        self._refresh_meta()
        return self.loaded

    def _refresh_meta(self):
        total_chunks = sum(len(c.chunks) for c in self.categories.values())
        total_files = sum(c.meta.get("files_indexed", 0) for c in self.categories.values())
        backends = {c.meta.get("semantic_backend") for c in self.categories.values() if c.meta.get("semantic_backend")}
        self.meta = {
            "categories": list(self.categories.keys()),
            "category_count": len(self.categories),
            "chunk_count": total_chunks,
            "files_indexed": total_files,
            "semantic_backend": ", ".join(sorted(backends)) if backends else "n/a",
            "indexed_at": max(
                (c.meta.get("indexed_at", "") for c in self.categories.values()), default=""
            ),
        }

    @property
    def chunks(self):
        """Flat list of all chunks across all loaded categories - kept
        for any code that still expects a single combined list."""
        out = []
        for c in self.categories.values():
            out.extend(c.chunks)
        return out

    def matched_virtual_names(self, chunk, active_filter=None):
        """Every virtual subcategory containing this result chunk.

        Matching is always scoped to the chunk's real parent category, so
        identically named mailbox folders in different categories cannot
        leak across categories.
        """
        parent = (chunk or {}).get("category")
        if not parent:
            return []
        parent_folders = (self._category_sources.get(parent) or {}).get("folders", [])
        names = []
        for name, vdef in self.virtual_subcategories.items():
            if vdef.get("parent") != parent:
                continue
            if matches_virtual_rule(chunk, vdef, parent_folders):
                names.append(name)
        names = sorted(set(names))
        if active_filter in self.virtual_subcategories and active_filter not in names:
            # A filtered search necessarily returned this chunk through the
            # active virtual rule; label it even if the stored chunk copy
            # predates a recent rule edit.
            names.insert(0, active_filter)
        return names

    def count_virtual(self, name):
        """Live chunk/item counts for a virtual subcategory, computed
        on the fly against its parent's already-loaded chunks (a
        virtual subcategory has no independent index of its own - see
        attach_virtual_subcategories()). Returns None if the name isn't
        a known virtual subcategory or its parent isn't loaded."""
        vdef = self.virtual_subcategories.get(name)
        if not vdef:
            return None
        parent = vdef.get("parent")
        cat = self.categories.get(parent)
        if cat is None:
            return None
        parent_folders = (self._category_sources.get(parent) or {}).get("folders", [])
        matched = [c for c in cat.chunks if matches_virtual_rule(c, vdef, parent_folders)]
        if str(vdef.get("rule_type", "")).startswith("pst_folder"):
            items = len({c.get("pst_entry_key") for c in matched})
        elif vdef.get("rule_type") in ("term_group", "inherit"):
            items = len({c.get("pst_entry_key") or c.get("source_path") for c in matched})
        else:
            items = len({c.get("source_path") for c in matched})
        return {"chunks": len(matched), "items": items, "parent": parent}

    def related_terms(self, chunk, query_terms, limit=6):
        """Approximate 'why this matched semantically' terms for a chunk.

        Only available when the chunk's category uses the TF-IDF backend:
        the chunk is transformed with that category's own fitted
        vectorizer and its highest-weighted non-query terms are
        returned. Dense-embedding backends offer no faithful term-level
        attribution, so they return [] and the UI labels those hits as
        meaning-matched instead of inventing highlights.
        """
        try:
            cat = self.categories.get((chunk or {}).get("category"))
            sem = getattr(cat, "semantic", None)
            vectorizer = getattr(sem, "vectorizer", None)
            if sem is None or sem.backend != "tfidf_svd" or vectorizer is None:
                return []
            vec = vectorizer.transform([" ".join([
                str(chunk.get("heading") or ""),
                str(chunk.get("text") or ""),
            ])])
            names = list(vectorizer.get_feature_names_out())
            scores = vec.toarray()[0]
            query_set = {t.lower() for t in (query_terms or [])}
            query_words = set()
            for term in query_set:
                query_words.update(re.findall(r"[a-z0-9']+", term))
            ranked = sorted(range(len(names)), key=lambda i: scores[i], reverse=True)
            out = []
            for i in ranked:
                if scores[i] <= 0 or len(out) >= limit:
                    break
                term = names[i]
                words = set(re.findall(r"[a-z0-9']+", term.lower()))
                if len(term) < 3 or term.lower() in query_set or words & query_words:
                    continue
                if term.lower() in out:
                    continue
                out.append(term)
            return out
        except Exception:
            return []

    def path_is_preferred(self, path):
        """True when a file path sits under a configured
        dedupe_prefer_roots entry - the folder whose copy should be the
        result card (the topic tree, not the archive).

        Config values may be absolute paths or just the distinguishing
        tail ('Design References sorted by Topic'), so matching is done
        on whole path segments rather than raw string prefixes.
        """
        roots = self.dedupe_prefer_roots or []
        if not roots or not path:
            return False
        try:
            segments = [os.path.normcase(p) for p in os.path.abspath(path).split(os.sep) if p]
        except Exception:
            return False
        for root in roots:
            wanted = _path_segments(root)
            n = len(wanted)
            if not n or n > len(segments):
                continue
            if any(segments[i:i + n] == wanted for i in range(len(segments) - n + 1)):
                return True
        return False

    def _chunk_is_preferred(self, chunk):
        """path_is_preferred() for a chunk's source file."""
        return self.path_is_preferred((chunk or {}).get("source_path") or "")

    def folder_label(self, chunk):
        """Short human label for where a chunk physically lives.

        Drives the card's "Also in" line: a filed copy reads
        'Design References sorted by Topic/Misc - Stair' while the archive
        copy reads 'IDS Department Issues/E-MAILS', so a duplicate is both
        visible and locatable. Falls back to the containing folder's own
        name for individually-picked files with no configured root.
        """
        chunk = chunk or {}
        if chunk.get("is_pst"):
            mailbox = str(chunk.get("source_file") or "mailbox")
            folder = display_pst_folder(chunk.get("pst_folder"))
            return f"{mailbox} / {folder}" if folder and folder != "(root)" else mailbox
        path = chunk.get("source_path") or ""
        if not path:
            return ""
        try:
            parent = os.path.dirname(os.path.abspath(path))
        except Exception:
            return ""
        sources = (self._category_sources or {}).get(chunk.get("category") or "") or {}
        nparent = os.path.normcase(parent)
        for root in sources.get("folders") or []:
            if not root:
                continue
            try:
                root_abs = os.path.abspath(root)
            except Exception:
                continue
            nroot = os.path.normcase(root_abs)
            if nparent == nroot:
                return os.path.basename(root_abs)
            if nparent.startswith(nroot + os.sep):
                rel = os.path.relpath(parent, root_abs)
                parts = [p for p in rel.split(os.sep) if p and p != "."]
                if len(parts) > 2:
                    # Keep the topic folder (and its last nesting level)
                    # readable instead of echoing a five-deep path.
                    parts = parts[-2:]
                return "/".join([os.path.basename(root_abs)] + parts)
        return os.path.basename(parent)

    def search(self, query, top_k=8, mode="hybrid", category_filter=None, categories=None):
        """
        mode: "hybrid" (default), "keyword", or "semantic"
        category_filter: None/"" searches every loaded category (default);
            pass a specific category name to restrict the search to just
            that one category's sub-index, OR a virtual subcategory name
            (see attach_virtual_subcategories()) to search only the
            subset of its parent's chunks matching that saved rule.
        categories: alternative multi-select scope - a list of real
            and/or virtual names whose union is searched. None or empty
            means everything (same as no filter).
        Searches across every loaded category and returns a single
        ranked list, globally normalized (see module docstring for why
        that matters when merging categories of very different sizes).
        """
        if not self.loaded or not query.strip():
            return []

        # Fielded syntax first: field filters (from:/dates/...) are
        # stripped so they never pollute term scoring; exact-phrase
        # words rank as core intent alongside the bare terms (a quoted
        # "extension plate" must contain the literal AND rank best
        # where it appears most - otherwise exact-only queries degrade
        # to unranked browse and exact+term queries ignore half the
        # intent). Quoted text is literal-only for expansion.
        bare_query, field_filters, field_warnings = parse_fielded_query(query)
        self.last_suggestion = self.suggest_spelling(bare_query)
        self.last_field_filters = field_filters
        self.last_field_warnings = field_warnings
        filters_active = _field_filters_active(field_filters)

        exact_words = tokenize_for_search(" ".join(field_filters.get("exact") or []))
        tokenized_query = tokenize_for_search(bare_query) + exact_words
        self.last_expansions, expansion_words = expand_query(bare_query, self.abbreviations)
        if expansion_words:
            tokenized_query = tokenized_query + tokenize_for_search(" ".join(expansion_words))
        self.last_related, related_words = expand_related_terms(bare_query, self.related_map)
        if related_words:
            tokenized_query = tokenized_query + tokenize_for_search(" ".join(related_words))
        # The semantic leg sees the same expanded vocabulary as the
        # keyword leg: without this, e.g. 'bracing' helps BM25 but the
        # SVD leg still scores the raw words only, muting the expansion
        # to half effect. Original terms carry double weight so the
        # expansion lifts without steering (generic bracing docs must
        # not outrank chevron-specific ones).
        # Exact words weigh like bare terms (×2 when expansions are
        # present, ×1 otherwise - identical to bare-term handling).
        core_text = (bare_query + " " + " ".join(exact_words)).strip()
        semantic_text = core_text
        if expansion_words or related_words:
            semantic_text = (core_text + " " + core_text + " "
                             + " ".join(expansion_words + related_words))
        # Filters-only query (no bare terms): browse mode - every
        # filter-passing chunk is admitted and newest wins.
        self.last_browse = not tokenized_query and filters_active
        if not tokenized_query and not filters_active:
            # Query reduced to nothing (e.g. only short tokens with no
            # abbreviation mapping) - fall back to unfiltered stems rather
            # than returning no matches at all.
            tokenized_query = [stem_word(w) for w in
                               re.findall(r"[a-z0-9']+", bare_query.lower()) if len(w) >= 2]

        pooled_chunks = []
        pooled_bm25_raw = []
        pooled_sem_raw = []
        pooled_cat_scores = []
        pooled_bm25_cat = []
        pooled_sem_cat = []
        # Resolve the scope to concrete per-category runs: one entry per
        # real category (restricted to a virtual rule's subset when the
        # scope name is virtual). Single-filter and multi-select share
        # this path; unknown names yield nothing rather than silently
        # searching everything.
        scope_names = None
        if categories:
            scope_names = list(categories)
        elif category_filter:
            scope_names = [category_filter]
        category_runs = []  # (category object, virtual_rule or None, parent_folders)
        if not scope_names:
            category_runs = [(cat, None, []) for cat in self.categories.values()]
        else:
            for name in scope_names:
                if name in self.categories:
                    category_runs.append((self.categories[name], None, []))
                elif name in self.virtual_subcategories:
                    vdef = self.virtual_subcategories[name]
                    parent = vdef.get("parent")
                    if parent in self.categories:
                        category_runs.append((
                            self.categories[parent], vdef,
                            (self._category_sources.get(parent) or {}).get("folders", [])))
        # Search-wide term statistics, like one big index: a word's rarity
        # (idf) is measured over EVERY loaded category, not just the ones
        # in scope, so a chunk gets the same score whichever categories
        # are checked. (Per-category idf made a small category's hits
        # sink whenever a big category was searched alongside it.)
        ceiling = self._bm25_ceiling(tokenized_query)
        # Title field: core query words (or, for an abbreviation-only
        # query, its expansion) matched against file name + heading.
        title_stems = (tokenize_for_search(bare_query) + exact_words
                       + [t.lower() for t in re.findall(r"\b[A-Z0-9]{2}\b", bare_query)])
        if not title_stems:
            title_stems = tokenize_for_search(" ".join(expansion_words + related_words))
        pooled_title = []
        # Fair merged ranking (neutral between categories): each run ranks
        # its own chunks and contributes at most a shortlist of its best.
        for cat, virtual_rule, virtual_parent_folders in category_runs:
            if not cat.chunks:
                continue
            bm25_raw = cat.bm25_scores(tokenized_query, self._global_idf)
            sem_raw = np.array(cat.semantic.scores(semantic_text), dtype=float)
            title_raw = (cat.title_hits(title_stems) if not self.last_browse
                         else np.zeros(len(cat.chunks)))
            sem_weight = cat.semantic_reliability()
            chunks = cat.chunks
            # Hard field filters restrict to the matching subset BEFORE
            # normalization and the shortlist cut - same principle as
            # the virtual-rule subset below, so a filtered hit can
            # never be starved by either.
            keep = None
            if filters_active:
                keep = [i for i, c in enumerate(chunks)
                        if _chunk_passes_field_filters(c, field_filters)]
            if virtual_rule:
                # Restrict to the matching subset BEFORE normalization, so
                # ranking reflects competition only within that subset -
                # same principle as searching a smaller real category
                # (term-weighting itself still reflects the whole parent's
                # corpus statistics, a normal low-cost tradeoff vs. a
                # fully separate re-index).
                vkeep = [i for i, c in enumerate(chunks)
                         if matches_virtual_rule(c, virtual_rule, virtual_parent_folders)]
                if keep is not None:
                    keep_set = set(keep)
                    vkeep = [i for i in vkeep if i in keep_set]
                keep = vkeep
            if keep is not None:
                if not keep:
                    continue
                chunks = [chunks[i] for i in keep]
                bm25_raw = bm25_raw[keep]
                sem_raw = sem_raw[keep]
                title_raw = title_raw[keep]
            shortlist_scores = (_combined_scores(bm25_raw, sem_raw, mode, ceiling, sem_weight)
                                + TITLE_WEIGHT * title_raw)
            cat_bm25 = _absolute_bm25(bm25_raw, ceiling)
            cat_sem = _absolute_semantic(sem_raw) * sem_weight
            # Multi-term queries get the wide shortlist so expansion
            # recipients (e.g. bracing-heavy Design Guide chunks for a
            # chevron query) survive the per-category cut.
            shortlist_n = (SHORTLIST_WIDE_PER_CATEGORY if len(set(tokenized_query)) >= 2
                           else SHORTLIST_PER_CATEGORY)
            order = np.argsort(shortlist_scores)[::-1][:shortlist_n]
            for i in order:
                # Raw-signal relevance gate (NOT a normalized cutoff): any
                # keyword-stem overlap admits the chunk, as does semantic
                # similarity above the noise floor. This keeps pure-noise
                # chunks out (normalization would otherwise crown a
                # category's least-bad noise at 1.0) without excluding
                # degenerate categories - e.g. a single-chunk category
                # whose match normalizes to zero still passes on its raw
                # keyword hit. Browse mode (filters only, no terms)
                # bypasses the gate - admission was already decided by
                # the field filters above.
                if (bm25_raw[i] <= 0 and sem_raw[i] <= SEMANTIC_SHORTLIST_FLOOR
                        and title_raw[i] <= 0 and not self.last_browse):
                    continue
                pooled_chunks.append(chunks[i])
                pooled_bm25_raw.append(float(bm25_raw[i]))
                pooled_sem_raw.append(float(sem_raw[i]))
                pooled_cat_scores.append(float(shortlist_scores[i] - TITLE_WEIGHT * title_raw[i]))
                pooled_title.append(float(title_raw[i]))
                pooled_bm25_cat.append(float(cat_bm25[i]))
                pooled_sem_cat.append(float(cat_sem[i]))

        if not pooled_chunks:
            return []

        bm25_raw_all = np.array(pooled_bm25_raw, dtype=float)
        sem_raw_all = np.array(pooled_sem_raw, dtype=float)

        # Scores are already on a fixed absolute scale (see
        # _combined_scores), so merging categories needs no re-normalizing.
        combined = np.array(pooled_cat_scores, dtype=float)
        bm25_norm = np.array(pooled_bm25_cat, dtype=float)
        sem_norm = np.array(pooled_sem_cat, dtype=float)

        # Whole-query coverage: fraction of distinct query stems actually
        # present in each candidate. Rewards chunks that answer the entire
        # query rather than repeating one term, and damps the tiny-category
        # artifact where a weak partial match becomes that category's 1.0.
        # Measured over sliding 60-word windows (max), not the whole
        # chunk: a Frankenstein chunk stitched from unrelated rows must
        # not earn full coverage from stems scattered pages apart, while
        # a focused passage answering the query in one sentence scores 1.0.
        # Bounded influence - per-category relevance still dominates.
        query_stems = set(tokenized_query)

        def _windowed_coverage(words):
            if not words or not query_stems:
                return 0.0
            best = 0.0
            for start in range(0, len(words), 30):
                window = set(words[start:start + 60])
                coverage = len(query_stems & window) / len(query_stems)
                if coverage > best:
                    best = coverage
                    if best >= 1.0:
                        break
            return best

        def _phrase_run(words, seq):
            # Longest run of query stems appearing consecutively and in
            # order, scored QUADRATICALLY: a 3-word run ("long slot
            # hole") is commonplace and earns a whisper, while a 6-word
            # run means quoting the question nearly verbatim and earns a
            # shout. Rare exact quotations decisively outrank scattered
            # term matches without any per-query tuning.
            best = 0
            if len(seq) < 2 or not words:
                return 0.0
            for start in range(len(words)):
                run = 0
                while (run < len(seq) and start + run < len(words)
                       and words[start + run] == seq[run]):
                    run += 1
                if run > best:
                    best = run
                    if best >= len(seq):
                        break
            return 0.05 * best * best / len(seq)

        if query_stems:
            query_seq = tokenize_for_search(bare_query)
            coverage = []
            bonus = []
            for chunk in pooled_chunks:
                words = tokenize_for_search(chunk.get("text"))
                coverage.append(_windowed_coverage(words))
                bonus.append(_phrase_run(words, query_seq))
            # Deliberately NOT capped at 1.0: capping ties genuinely
            # different relevance levels and forces recency to decide
            # among them. Only the displayed percentage is clamped.
            combined = (0.75 * combined + 0.25 * np.array(coverage, dtype=float)
                        + np.array(bonus, dtype=float))
        title_all = np.array(pooled_title, dtype=float)
        combined = combined + TITLE_WEIGHT * title_all

        # Primary ranking: closeness of match. Among near-equal matches
        # (within RECENCY_BAND of the cluster leader), prefer the MOST
        # RECENT document - "prioritize closest match, then consider
        # most recent". The band keeps a genuinely-better match ahead of
        # a weak-but-recent one, while still letting recency break real
        # ties.
        ranked_idx = _recency_sort(
            range(len(pooled_chunks)),
            lambda i: float(combined[i]),
            lambda i: pooled_chunks[i].get("last_modified") or "",
        )

        query_terms = highlight_terms(bare_query)
        highlight_extras = list(expansion_words + related_words)
        # Exact phrases highlight literally (highlight_spans matches
        # multi-word terms verbatim, longest first).
        highlight_extras.extend(field_filters.get("exact") or [])
        if highlight_extras:
            query_terms = highlight_terms(bare_query, highlight_extras)
        # Gather a wider pool than top_k: content-dedupe, the per-file
        # cap, and thread grouping below all consume ranked candidates,
        # so cutting to top_k first would starve them.
        pool_size = max(top_k * 6, 30)
        candidates = []
        seen_content = {}
        file_cards = {}
        family_cards = {}
        for idx in ranked_idx:
            if len(candidates) >= pool_size:
                break
            score = float(combined[idx])
            # Browse mode (filters only) admits zero-score chunks -
            # admission was decided by the field filters, newest wins.
            if score <= 0 and not self.last_browse:
                continue
            chunk = dict(pooled_chunks[idx])
            keyword_hit = bool(pooled_bm25_cat[idx] > 0)
            meaning_hit = bool(pooled_sem_cat[idx] > 0)
            if self.last_browse:
                matched_by = "filter"
            elif keyword_hit and meaning_hit:
                matched_by = "keywords + meaning"
            elif keyword_hit:
                matched_by = "keywords"
            else:
                matched_by = "meaning"
            chunk["score"] = score
            chunk["bm25_score"] = float(bm25_norm[idx])
            chunk["semantic_score"] = float(sem_norm[idx])
            chunk["raw_bm25_score"] = float(bm25_raw_all[idx])
            chunk["raw_semantic_score"] = float(sem_raw_all[idx])
            chunk["query_terms"] = query_terms
            chunk["matched_by"] = matched_by
            chunk["has_exact_match"] = bool(highlight_spans(chunk.get("text") or "", query_terms))
            chunk["related_terms"] = self.related_terms(chunk, query_terms) if meaning_hit else []
            # Same content indexed in several places: show one card with an
            # "also in ..." note rather than repeated excerpts. email_key
            # collapses the same email found via PST and via saved
            # .msg/.eml (strict subject+body identity - replies and
            # forwards have different bodies and stay separate). Applied
            # in every scope, so the cards don't change with the boxes
            # checked.
            if chunk.get("email_key"):
                identity = ("email", chunk["email_key"])
            else:
                identity = (
                    os.path.normcase(os.path.abspath(chunk.get("source_path") or "")),
                    chunk.get("pst_entry_key") or hashlib.sha1(
                        (chunk.get("text") or "").encode("utf-8", errors="ignore")
                    ).hexdigest(),
                )
            prior = seen_content.get(identity)
            if prior is not None:
                # A filed copy (dedupe_prefer_roots) outranks the archive
                # copy for the card's own path, so "Open folder" lands in
                # the topic tree instead of the issues archive. The
                # losing path is still reported under "Also in" - which
                # now names folders, and is recorded even when both
                # copies share a category.
                if self._chunk_is_preferred(chunk) and not self._chunk_is_preferred(prior):
                    demoted = self.folder_label(prior)
                    for key in ("source_path", "source_file", "category",
                                "is_pst", "pst_folder", "pst_entry_key"):
                        if key in chunk:
                            prior[key] = chunk[key]
                        else:
                            prior.pop(key, None)
                    label = demoted
                else:
                    label = self.folder_label(chunk)
                prior_label = self.folder_label(prior)
                if label and label != prior_label:
                    also = prior.setdefault("also_in", [])
                    if label not in also:
                        also.append(label)
                        also.sort()
                continue
            seen_content[identity] = chunk
            # One card per document (Google shows a page once, not once per
            # paragraph): the best-matching passage is the card, further
            # matching passages only count toward "+N more matches".
            # Keyed by EMAIL for mailbox archives - a .pst/.ost is a
            # container of thousands of documents, not one document.
            if chunk.get("is_pst") and chunk.get("pst_entry_key"):
                file_key = ("pst-email", chunk["pst_entry_key"])
            else:
                file_key = ("file", os.path.normcase(
                    os.path.abspath(chunk.get("source_path") or "")))
            owner = file_cards.get(file_key)
            if owner is not None:
                if owner is not _ABSORBED:
                    owner["more_matches"] = owner.get("more_matches", 0) + 1
                continue
            # Versions of one document (same folder, same name apart from
            # dates / REVn / vN / copy counters) fold into one card.
            family = version_family_key(chunk)
            head = family_cards.get(family) if family else None
            if head is not None:
                head["_family"].append(chunk)
                file_cards[file_key] = _ABSORBED
                continue
            if family:
                chunk["_family"] = []
                family_cards[family] = chunk
            file_cards[file_key] = chunk
            candidates.append(chunk)

        candidates = [_resolve_family(c) for c in candidates]

        # Thread collapse: same normalized subject anywhere in scope =
        # one card showing the best-matching message; score ties broken
        # by latest email date. Members are distinct EMAILS (a header
        # chunk and body chunk of one message count once). Non-email
        # chunks pass through untouched. _merge_threads below then
        # reunites groups split by rewritten subjects.
        results = []
        threads = {}
        thread_cards = {}
        for chunk in candidates:
            tkey = thread_key_for_chunk(chunk)
            if not tkey:
                results.append(chunk)
                continue
            email_id = (chunk.get("email_key") or ("pst", chunk.get("pst_entry_key"))
                        or ("path", chunk.get("source_path")))
            sender, recipients = _thread_participants(chunk)
            member = {
                "date": chunk_email_date(chunk),
                "source": chunk.get("source_file") or "(untitled)",
                "category": chunk.get("category"),
                "source_path": chunk.get("source_path"),
                "pst_entry_key": chunk.get("pst_entry_key"),
                "is_pst": bool(chunk.get("is_pst")),
                "email_id": email_id,
                "heading": chunk.get("heading"),
                "text": chunk.get("text") or "",
                # Thread-linking signals for the subject-independent
                # merge pass below (rewritten subjects, odd filenames).
                "msg_id": normalize_message_id(chunk.get("email_msg_id") or ""),
                "refs": list(chunk.get("email_refs") or []),
                "conversation": chunk.get("email_conversation") or "",
                "sender": list(sender),
                "recipients": list(recipients),
            }
            group = threads.get(tkey)
            if group is None:
                chunk["thread"] = {"count": 1, "members": [member],
                                   "latest": member["date"]}
                threads[tkey] = chunk
                thread_cards[tkey] = [chunk]
                results.append(chunk)
                continue
            info = group["thread"]
            if any(m.get("email_id") == email_id for m in info["members"]):
                continue
            info["members"].append(member)
            info["count"] += 1
            thread_cards[tkey].append(chunk)
            if member["date"] > info["latest"]:
                info["latest"] = member["date"]
        # Representative per thread: newest message that matches nearly
        # as well as the best one (see _pick_thread_rep).
        for tkey, cards in thread_cards.items():
            if len(cards) < 2:
                continue
            old, new = threads[tkey], _pick_thread_rep(cards)
            if new is not old:
                new["thread"] = old["thread"]
                for i, card in enumerate(results):
                    if card is old:
                        results[i] = new
                        break
                threads[tkey] = new
        # Second pass: reunite groups the subject pass split because a
        # reply rewrote the subject (header chains / quoted bodies).
        results = _merge_threads(results)
        results = _recency_sort(
            results,
            lambda c: c["score"],
            lambda c: c.get("thread", {}).get("latest") or c.get("last_modified") or "",
        )

        self._last_sem_scores = sem_raw_all
        return results[:top_k]

    def top_score(self, query, mode="hybrid"):
        results = self.search(query, top_k=1, mode=mode)
        return results[0]["score"] if results else 0.0

    def is_no_good_match(self, query, results, all_semantic_scores=None):
        """
        Flags a query as a likely content gap (PRD 6.5) using two
        signals, both required to fire together (either alone is too
        noisy on a small corpus):

        1. No shared *meaningful* words at all between the query and the
           top result.
        2. The top result's raw semantic similarity isn't meaningfully
           better than a typical (median) chunk for this query, across
           the FULL merged candidate pool from every category searched.

        This is a heuristic, not a certainty - it exists to flag likely
        gaps for the KB owner to review, not to hide results from the user.
        Browse-mode (filters-only) queries never flag: with no ranking
        terms, "no shared words" is expected, not a gap.
        """
        if getattr(self, "last_browse", False):
            return False
        import re
        _STOPWORDS = {
            "the", "a", "an", "is", "are", "was", "were", "be", "been", "to",
            "of", "in", "on", "for", "and", "or", "do", "does", "did", "i",
            "we", "you", "my", "our", "what", "when", "where", "how", "should",
            "can", "with", "at", "by", "it", "this", "that", "any", "if",
        }

        if not results:
            return True

        top = results[0]
        query_words = {w for w in re.findall(r"[a-z0-9']+", query.lower()) if w not in _STOPWORDS}
        top_words = {w for w in re.findall(r"[a-z0-9']+", top["text"].lower())}
        heading_words = {w for w in re.findall(r"[a-z0-9']+", (top.get("heading") or "").lower())}
        has_word_overlap = bool(query_words & (top_words | heading_words))

        if all_semantic_scores is None:
            all_semantic_scores = getattr(self, "_last_sem_scores", None)

        if all_semantic_scores is None or len(all_semantic_scores) == 0:
            stands_out = True
        else:
            median = float(np.median(all_semantic_scores))
            stands_out = top["raw_semantic_score"] > median + 0.1

        return (not has_word_overlap) and (not stands_out)
