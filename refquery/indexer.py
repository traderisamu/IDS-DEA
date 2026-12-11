"""
indexer.py

Builds a search index for one or more user-defined categories, each
backed by an explicit list of source files and/or source folders (see
"Categories - user-defined only" in app.py: categories are no longer
auto-discovered from a folder's subdirectory structure - the KB owner
creates named categories and assigns whatever files/folders they want
to each one). Performance/robustness features on top of the basic
design:

1. PER-CATEGORY SUB-INDEXES. Each category gets its own index folder
   under index_dir/<category>/. Rebuilding one category never touches,
   re-reads, or re-times the others.

2. FILE-LEVEL CHANGE CACHING (fast path). Within a category, a file
   whose mtime+size hasn't changed since the last build is not
   re-parsed - its previously computed chunks are reused directly.

3. CONTENT-HASH DEDUP (move/rename detection). If a file's path OR
   mtime/size DID change, its content is hashed (cheap - just reading
   bytes, no parsing) before falling back to a full re-parse. If that
   hash matches a file already indexed anywhere (same category or a
   different one), its previously computed chunks are reused as-is,
   just re-labeled with the file's current name/path/category. Large
   files log progress while hashing (see _hash_file) so a multi-GB
   file doesn't look like a frozen app.

4. PST/OST PER-EMAIL INCREMENTAL REUSE. Mailbox archives don't fit the
   whole-file model above at all - see pst_parser.py's module docstring
   and _index_pst_file() below for why they get their own per-email
   identity + content-hash strategy instead.

5. COOPERATIVE CANCELLATION. build_index()/build_category_index() accept
   an optional threading.Event; if set mid-build, the category currently
   in progress is abandoned WITHOUT writing anything for it (the
   previous good index for that category, if any, is left untouched) -
   categories already fully completed earlier in this same call keep
   their new results.

Per PRD 6.2: index is stored locally, nothing leaves the machine during
indexing (no AI calls happen here at all).
"""
import os
import re
import json
import pickle
import hashlib
import shutil
import datetime

from rank_bm25 import BM25Okapi

from document_parser import parse_file, SUPPORTED_EXTENSIONS, PST_EXTENSIONS
from chunker import chunk_blocks, tokenize_for_search, email_content_key, TOKENIZER_VERSION
from semantic_index import SemanticIndex
import pst_parser

# File/folder names that are never indexed. Whole-token, case-insensitive
# matching on purpose: "void", "old" and "superseded" as substrings would
# also nuke "avoid", "cold", "folder" and "scaffold". "backup"/"backups"
# catch both *_backup.ext files and whole Backup folders (their subtree is
# pruned); "bak" catches hand-made copies that aren't .bak files;
# "unsorted" skips staging folders whose contents haven't been filed yet;
# "obsolete" skips retired documents.
EXCLUDED_NAME_TOKENS = frozenset({"void", "old", "superseded", "backup", "backups", "bak",
                                  "unsorted", "obsolete"})
EXCLUDED_REASON = "excluded by name filter"

EMAIL_EXTENSIONS = {".msg", ".eml"}


def is_excluded_name(name):
    """True when a file/folder name carries an exclusion token."""
    tokens = re.split(r"[^a-z0-9]+", (name or "").casefold())
    return any(t in EXCLUDED_NAME_TOKENS for t in tokens)

GLOBAL_CONTENT_CACHE_FILENAME = "_content_cache.json"
LOCKED_HASH_MARKER = "pst-locked-mtime-size"
LARGE_FILE_HASH_THRESHOLD = 200 * 1024 * 1024  # 200MB - start logging progress above this


def _tokenize(text):
    # Shared stemmed tokenizer (see chunker.tokenize_for_search) - the
    # query side in search_engine uses the exact same function, so
    # 'holes' matches 'hole' on both sides of the BM25 model.
    return tokenize_for_search(text)


def _human_size(n):
    n = float(n)
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if n < 1024 or unit == "TB":
            return f"{n:.1f}{unit}"
        n /= 1024
    return f"{n:.1f}TB"


def _hash_file(path, log=None, block_size=1024 * 1024):
    """SHA-256 of the raw file bytes - cheap (no parsing) so it's fast
    to check even for files that turn out to need a full re-parse.
    Logs progress for large files so hashing a multi-GB file doesn't
    look like the app has frozen."""
    size = os.path.getsize(path)
    large = size >= LARGE_FILE_HASH_THRESHOLD
    if large and log:
        log(f"Hashing large file ({os.path.basename(path)}, {_human_size(size)})...")

    h = hashlib.sha256()
    read = 0
    last_logged_pct = -1
    with open(path, "rb") as f:
        while True:
            block = f.read(block_size)
            if not block:
                break
            h.update(block)
            if large and log:
                read += len(block)
                pct = int(read * 100 / size) if size else 100
                if pct >= last_logged_pct + 20:
                    log(f"  ...hashing {os.path.basename(path)}: {pct}%")
                    last_logged_pct = pct
    return h.hexdigest()


def files_for_sources(files, folders, log=None, skipped=None):
    """
    Yields the full path of every supported file explicitly listed in
    `files`, plus every supported file found (recursively) under any
    folder in `folders`. This replaces the old "walk subfolders of one
    big source_folder" model - both files and folders are now picked
    directly by the KB owner per category (see app.py's source
    picker), and there's no assumption that folder structure implies
    category.

    Names carrying an exclusion token (see EXCLUDED_NAME_TOKENS) are
    never yielded: excluded files are skipped, excluded folders prune
    their entire subtree. Skips are logged and, when `skipped` is
    given, recorded as (path, reason) pairs for the skipped-files view.
    """
    seen = set()

    def note_excluded(path):
        if log:
            log(f"SKIPPED ({EXCLUDED_REASON}): {os.path.basename(path)}")
        if skipped is not None:
            skipped.append((path, EXCLUDED_REASON))

    for f in files or []:
        full = os.path.abspath(f)
        if is_excluded_name(os.path.basename(full)):
            note_excluded(full)
            continue
        if os.path.isfile(full) and os.path.splitext(full)[1].lower() in SUPPORTED_EXTENSIONS:
            if full not in seen:
                seen.add(full)
                yield full

    for folder in folders or []:
        if not os.path.isdir(folder):
            continue
        if is_excluded_name(os.path.basename(os.path.abspath(folder))):
            note_excluded(os.path.abspath(folder))
            continue
        for dirpath, dirnames, filenames in os.walk(folder):
            pruned = [d for d in dirnames if is_excluded_name(d)]
            for d in pruned:
                note_excluded(os.path.abspath(os.path.join(dirpath, d)))
            dirnames[:] = [d for d in dirnames if d not in pruned]
            for fname in filenames:
                if is_excluded_name(fname):
                    note_excluded(os.path.abspath(os.path.join(dirpath, fname)))
                    continue
                if os.path.splitext(fname)[1].lower() in SUPPORTED_EXTENSIONS:
                    full = os.path.abspath(os.path.join(dirpath, fname))
                    if full not in seen:
                        seen.add(full)
                        yield full


def _load_json(path, default):
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    return default


def category_dir(index_dir, category):
    """Maps a category name to its on-disk index folder. Category names
    may be hierarchical ('Parent/Child/...' - see app.py's subcategory
    support), so this splits on '/' and joins each segment properly
    rather than passing the raw name straight to os.path.join (which
    would embed a literal '/' in one path component instead of nesting
    real subdirectories)."""
    return os.path.join(index_dir, *category.split("/"))


def _materialize(content_chunks, source_file, source_path, category, last_modified):
    """Attaches current file-instance metadata to content-only chunks
    (from chunker.chunk_blocks or the content-hash cache). Email chunks
    prefer their own message date: a loose .msg/.eml file's mtime is
    just when it was exported/copied, which makes every email in a batch
    look equally fresh (and equally old for date filters)."""
    out = []
    for cc in content_chunks:
        c = dict(cc)
        c["source_file"] = source_file
        c["source_path"] = source_path
        c["category"] = category
        c["last_modified"] = cc.get("email_date") or last_modified
        out.append(c)
    return out


def _email_dates_missing(content_chunks, is_email):
    """True when these chunks belong to an email file but predate the
    email metadata entirely, so the file must be re-parsed once instead
    of reused. Chunks that carry any email field (or the empty-string
    email_date sentinel written by chunker.flush()) were already parsed
    with the current code - their date is simply unknown, and they must
    not be re-parsed again on every build."""
    if not is_email:
        return False

    def attempted(c):
        return ("email_date" in c or c.get("email_key") or c.get("email_msg_id")
                or c.get("email_from") or c.get("email_to"))

    return any(not attempted(c) for c in content_chunks)


def _content_only(chunks):
    """Strips file-instance metadata back off, leaving just {text,
    heading, page} - what gets stored in the content-hash cache so it's
    reusable regardless of which file/category it's attached to next.
    email_key survives because it is content-derived: identical content
    always yields the identical key, so cached reuse can never attach a
    wrong one (this is what lets the same email collapse across
    categories even when the second copy reuses the first's chunks).
    The thread-linking fields survive the same way: .eml bytes include
    their own headers, so identical file bytes always mean identical
    thread headers."""
    out = []
    for c in chunks:
        entry = {"text": c["text"], "heading": c.get("heading"), "page": c.get("page")}
        if "email_key" in c:
            entry["email_key"] = c["email_key"]
        if "email_date" in c:
            entry["email_date"] = c["email_date"]
        if c.get("email_msg_id"):
            entry["email_msg_id"] = c["email_msg_id"]
        if c.get("email_refs"):
            entry["email_refs"] = list(c["email_refs"])
        if c.get("email_from"):
            entry["email_from"] = list(c["email_from"])
        if c.get("email_to"):
            entry["email_to"] = list(c["email_to"])
        if c.get("email_conversation"):
            entry["email_conversation"] = c["email_conversation"]
        out.append(entry)
    return out


class IndexingCancelled(Exception):
    pass


def _index_pst_file(full_path, fname, category, stat, old_cache, old_pst_chunks_by_entry,
                      global_cache, log, cancel_event=None):
    """
    Indexes one .pst/.ost with per-email incremental reuse (see
    pst_parser.py's module docstring for why mailbox archives get their
    own strategy instead of the whole-file hash used for everything
    else).

    Returns (chunks: list[fully-materialized chunk dicts],
              cache_entry: dict to store in new_cache[full_path],
              stats: {"reused": int, "new": int, "locked": bool})
    or None if this PST should be skipped entirely this run (it's
    unreadable right now AND was never successfully indexed before).

    Messages stream incrementally (not materialized up front) so Stop
    stays responsive on multi-GB mailbox archives; a mid-file cancel
    abandons the whole category run via IndexingCancelled.
    """
    def cancelled():
        return cancel_event is not None and cancel_event.is_set()

    old_entry = old_cache.get(full_path, {})
    old_email_hashes = old_entry.get("email_hashes", {})
    last_modified_file = datetime.datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d")

    def locked_fallback():
        previous_chunks = old_pst_chunks_by_entry.get(full_path)
        if previous_chunks:
            log(f"still locked by Outlook (or otherwise unreadable) - reusing the "
                f"previous index for this PST as-is. Close Outlook or copy the "
                f"file elsewhere to pick up new mail: {fname}")
            cache_entry = {
                "mtime": stat.st_mtime, "size": stat.st_size, "is_pst": True,
                "hash": LOCKED_HASH_MARKER, "email_hashes": old_email_hashes,
            }
            flat = [c for chunks in previous_chunks.values() for c in chunks]
            return flat, cache_entry, {"reused": len(previous_chunks), "new": 0, "locked": True}

        log(f"SKIPPED (locked by Outlook / unreadable, never indexed before): {fname} "
            f"- close Outlook or copy the .pst/.ost elsewhere, then rebuild.")
        return None

    chunks_out = []
    new_email_hashes = {}
    reused, new_count, seen = 0, 0, 0

    try:
        entries = pst_parser.iter_pst_messages(full_path)
        for entry in entries:
            if cancelled():
                raise IndexingCancelled()
            seen += 1
            key = entry["entry_key"]
            content_hash = entry["content_hash"]
            new_email_hashes[key] = content_hash
            ekey = email_content_key(entry.get("subject"), entry.get("body"))
            edate = (entry.get("date_str") or "")[:10]
            from chunker import (normalize_message_id, normalize_participants)
            thread_fields = {
                "email_msg_id": normalize_message_id(entry.get("thread_msg_id") or "") or None,
                "email_refs": list(entry.get("thread_refs") or []) or None,
                "email_from": list(normalize_participants(entry.get("sender") or "")) or None,
                "email_to": list(normalize_participants(entry.get("to") or "")) or None,
                "email_conversation": (entry.get("thread_conversation") or "").strip() or None,
            }

            if old_email_hashes.get(key) == content_hash:
                reused_chunks = old_pst_chunks_by_entry.get(full_path, {}).get(key)
                if reused_chunks:
                    if ekey:
                        for rc in reused_chunks:
                            rc.setdefault("email_key", ekey)
                    if edate:
                        for rc in reused_chunks:
                            rc.setdefault("email_date", edate)
                    for rc in reused_chunks:
                        for field, value in thread_fields.items():
                            if value:
                                rc.setdefault(field, value)
                    chunks_out.extend(reused_chunks)
                    reused += 1
                    continue

            global_entry = global_cache.get(content_hash)
            if global_entry is not None:
                content_chunks = global_entry["chunks"]
            else:
                blocks = pst_parser.blocks_for_email(entry)
                if not blocks:
                    continue
                content_chunks = chunk_blocks(blocks)
                global_cache[content_hash] = {"chunks": content_chunks, "size": len(entry.get("body") or "")}

            email_last_modified = entry["date_str"][:10] if entry["date_str"] else last_modified_file
            subject_label = entry["subject"] or "(no subject)"
            for cc in content_chunks:
                c = dict(cc)
                c["source_file"] = f"{fname}: {subject_label}"
                c["source_path"] = full_path
                c["category"] = category
                c["last_modified"] = email_last_modified
                c["is_pst"] = True
                c["pst_entry_key"] = key
                c["pst_folder"] = entry["folder"]
                c["pst_hash"] = content_hash
                if ekey:
                    c.setdefault("email_key", ekey)
                if edate:
                    c.setdefault("email_date", edate)
                for field, value in thread_fields.items():
                    if value:
                        c.setdefault(field, value)
                chunks_out.append(c)
            new_count += 1
            if seen % 100 == 0:
                log(f"{fname}: checked {seen} email(s) so far ({reused} reused, {new_count} new/changed)...")
    except pst_parser.PSTLockedError:
        # A lock surfacing mid-stream discards this run's partial emails
        # and falls back to the previous complete index, if any.
        return locked_fallback()

    cache_entry = {
        "mtime": stat.st_mtime, "size": stat.st_size, "is_pst": True,
        "email_hashes": new_email_hashes,
    }
    return chunks_out, cache_entry, {"reused": reused, "new": new_count, "locked": False}


def build_category_index(sources, category, category_index_dir, index_root,
                          progress_callback=None, cancel_event=None,
                          progress=None, progress_base=0, progress_total=0):
    """
    Builds (or incrementally updates) the index for ONE category only.

    sources: {"files": [full paths...], "folders": [full paths...]} -
        the explicit list the KB owner assigned to this category (see
        app.py's per-category source picker).

    progress: optional detail callback progress(kind, done, total,
        label) - "file" is emitted as each source file starts (done =
        files already finished in the whole run, label = file name), so
        a UI can drive a determinate progress bar. progress_base /
        progress_total locate this category inside a multi-category
        run (see build_index below).

    Returns a meta dict for this category. If cancelled mid-build,
    returns {"cancelled": True, ...} and writes NOTHING for this
    category - whatever index existed before this call remains exactly
    as it was.
    """
    def log(msg):
        if progress_callback:
            progress_callback(f"[{category}] {msg}")

    def check_cancelled():
        if cancel_event is not None and cancel_event.is_set():
            raise IndexingCancelled()

    os.makedirs(category_index_dir, exist_ok=True)
    cache_path = os.path.join(category_index_dir, "file_cache.json")
    old_chunks_path = os.path.join(category_index_dir, "chunks.json")

    old_cache = _load_json(cache_path, {})            # path -> {mtime, size, hash, ...}
    old_chunks = _load_json(old_chunks_path, [])       # previous chunk list (this category)

    old_chunks_by_path = {}
    old_pst_chunks_by_entry = {}   # full_path -> {entry_key: [chunk dicts]}
    for c in old_chunks:
        if c.get("is_pst"):
            old_pst_chunks_by_entry.setdefault(c["source_path"], {}) \
                .setdefault(c["pst_entry_key"], []).append(c)
        else:
            old_chunks_by_path.setdefault(c["source_path"], []).append(c)

    global_cache_path = os.path.join(index_root, GLOBAL_CONTENT_CACHE_FILENAME)
    global_cache = _load_json(global_cache_path, {})   # hash -> {"chunks": [content-only], "size": int}
    global_cache_dirty = False

    new_cache = {}
    all_chunks = []
    files_reused_in_place = 0
    files_reused_by_hash = 0    # moved/renamed but content identical
    files_reparsed = 0
    pst_emails_reused = 0
    pst_emails_new = 0
    skipped_files = []

    try:
        files_seen = 0
        for full_path in files_for_sources(sources.get("files"), sources.get("folders"),
                                             log=log, skipped=skipped_files):
            check_cancelled()
            fname = os.path.basename(full_path)
            ext = os.path.splitext(fname)[1].lower()
            if progress is not None:
                try:
                    progress("file", progress_base + files_seen, progress_total, fname)
                except Exception:
                    pass
            files_seen += 1

            try:
                stat = os.stat(full_path)
            except OSError as e:
                skipped_files.append((full_path, f"couldn't read file: {e}"))
                continue

            last_modified = datetime.datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d")
            fingerprint_matches = (
                full_path in old_cache
                and old_cache[full_path].get("mtime") == stat.st_mtime
                and old_cache[full_path].get("size") == stat.st_size
            )

            if fingerprint_matches and full_path in old_chunks_by_path:
                # Fast path: same file, same place, unchanged - no hashing needed.
                content_chunks = _content_only(old_chunks_by_path[full_path])
                if not _email_dates_missing(content_chunks, ext in EMAIL_EXTENSIONS):
                    all_chunks.extend(_materialize(content_chunks, fname, full_path, category, last_modified))
                    new_cache[full_path] = old_cache[full_path]
                    files_reused_in_place += 1
                    continue
                # Indexed before email dates were captured - fall through
                # to re-parse so the file gets a real date once.

            if ext in PST_EXTENSIONS:
                if not pst_parser.PST_AVAILABLE:
                    skipped_files.append((full_path, "pypff not installed - can't index "
                                                       ".pst/.ost files (see requirements.txt)"))
                    log(f"SKIPPED (pypff missing): {fname}")
                    continue
                result = _index_pst_file(full_path, fname, category, stat, old_cache,
                                           old_pst_chunks_by_entry, global_cache, log,
                                           cancel_event=cancel_event)
                if result is None:
                    skipped_files.append((full_path, "locked by Outlook or unreadable, "
                                                       "and never indexed before"))
                    continue
                pst_chunks, cache_entry, stats = result
                all_chunks.extend(pst_chunks)
                new_cache[full_path] = cache_entry
                pst_emails_reused += stats["reused"]
                pst_emails_new += stats["new"]
                if stats["locked"] or stats["new"] == 0:
                    files_reused_in_place += 1
                else:
                    files_reparsed += 1
                    global_cache_dirty = True
                log(f"{fname}: {stats['reused']} email(s) reused, {stats['new']} new/changed")
                continue

            # New to this path, or mtime/size differs - hash the content
            # before assuming it needs a full re-parse.
            try:
                file_hash = _hash_file(full_path, log=log)
            except OSError as e:
                skipped_files.append((full_path, f"couldn't read file: {e}"))
                continue

            global_entry = global_cache.get(file_hash)
            if (global_entry is not None
                    and not _email_dates_missing(global_entry["chunks"], ext in EMAIL_EXTENSIONS)):
                # Identical content already indexed somewhere (this file
                # was moved, renamed, or copied) - reuse without re-parsing.
                content_chunks = global_entry["chunks"]
                all_chunks.extend(_materialize(content_chunks, fname, full_path, category, last_modified))
                new_cache[full_path] = {"mtime": stat.st_mtime, "size": stat.st_size, "hash": file_hash}
                files_reused_by_hash += 1
                log(f"moved/renamed, content unchanged (reused): {fname}")
                continue

            # Genuinely new or changed content.
            try:
                blocks = parse_file(full_path)
            except Exception as e:
                skipped_files.append((full_path, f"parse error: {e}"))
                log(f"SKIPPED (parse error): {fname} - {e}")
                continue

            if not blocks:
                skipped_files.append((full_path, "no extractable text (scanned/image PDF? empty file?)"))
                log(f"SKIPPED (no text found): {fname}")
                continue

            content_chunks = chunk_blocks(blocks)
            all_chunks.extend(_materialize(content_chunks, fname, full_path, category, last_modified))
            global_cache[file_hash] = {"chunks": content_chunks, "size": stat.st_size}
            global_cache_dirty = True
            new_cache[full_path] = {"mtime": stat.st_mtime, "size": stat.st_size, "hash": file_hash}
            files_reparsed += 1
            log(f"parsed: {fname} ({len(content_chunks)} chunks)")

    except IndexingCancelled:
        log("Cancelled - this category's previous index is left unchanged.")
        return {
            "category": category, "cancelled": True,
            "files_indexed": 0, "files_reused_from_cache": 0, "files_reparsed": 0,
            "files_skipped": 0, "chunk_count": 0, "skipped_files": [], "semantic_backend": None,
            "pst_emails_reused": 0, "pst_emails_new": 0,
        }

    for i, c in enumerate(all_chunks):
        c["id"] = i

    if progress is not None:
        try:
            progress("file", progress_base + files_seen, progress_total, "")
        except Exception:
            pass

    files_reused_total = files_reused_in_place + files_reused_by_hash

    if not all_chunks:
        log("No indexable content found in this category.")
        meta = {
            "category": category,
            "indexed_at": datetime.datetime.now().isoformat(timespec="seconds"),
            "files_indexed": 0, "files_reused_from_cache": 0, "files_reused_by_hash": 0,
            "files_reparsed": 0, "files_skipped": len(skipped_files), "chunk_count": 0,
            "skipped_files": skipped_files, "semantic_backend": None,
            "pst_emails_reused": pst_emails_reused, "pst_emails_new": pst_emails_new,
        }
        with open(os.path.join(category_index_dir, "meta.json"), "w", encoding="utf-8") as f:
            json.dump(meta, f, indent=2)
        # An emptied category must not keep serving stale chunks: clear
        # any previous artifacts best-effort (e.g. after moving every
        # source elsewhere). The manifest entry is dropped by
        # build_index below; a later rebuild re-adds it.
        for stale in (old_chunks_path,
                      os.path.join(category_index_dir, "bm25.pkl"),
                      os.path.join(category_index_dir, "semantic"),
                      cache_path):
            try:
                if os.path.isdir(stale) and not os.path.islink(stale):
                    shutil.rmtree(stale, ignore_errors=True)
                elif os.path.isfile(stale) or os.path.islink(stale):
                    os.remove(stale)
            except OSError:
                pass
        return meta

    log(f"Building keyword (BM25) index over {len(all_chunks)} chunks...")
    texts = [c["text"] for c in all_chunks]
    tokenized_corpus = [_tokenize(t) for t in texts]
    bm25 = BM25Okapi(tokenized_corpus)

    log("Building semantic index...")
    semantic = SemanticIndex()
    semantic.build(texts)
    log(f"Semantic backend in use: {semantic.backend}")

    with open(old_chunks_path, "w", encoding="utf-8") as f:
        json.dump(all_chunks, f, indent=2)
    with open(os.path.join(category_index_dir, "bm25.pkl"), "wb") as f:
        pickle.dump({"bm25": bm25, "tokenized_corpus": tokenized_corpus,
                     "tokenizer_version": TOKENIZER_VERSION}, f)
    semantic.save(os.path.join(category_index_dir, "semantic"))
    with open(cache_path, "w", encoding="utf-8") as f:
        json.dump(new_cache, f, indent=2)
    if global_cache_dirty:
        with open(global_cache_path, "w", encoding="utf-8") as f:
            json.dump(global_cache, f, indent=2)

    meta = {
        "category": category,
        "indexed_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "files_indexed": files_reused_total + files_reparsed,
        "files_reused_from_cache": files_reused_in_place,
        "files_reused_by_hash": files_reused_by_hash,
        "files_reparsed": files_reparsed,
        "files_skipped": len(skipped_files),
        "chunk_count": len(all_chunks),
        "skipped_files": skipped_files,
        "semantic_backend": semantic.backend,
        "pst_emails_reused": pst_emails_reused,
        "pst_emails_new": pst_emails_new,
    }
    with open(os.path.join(category_index_dir, "meta.json"), "w", encoding="utf-8") as f:
        json.dump(meta, f, indent=2)

    pst_note = ""
    if pst_emails_reused or pst_emails_new:
        pst_note = f", {pst_emails_reused} PST email(s) reused, {pst_emails_new} PST email(s) new"
    log(f"Done. {files_reused_in_place} unchanged, {files_reused_by_hash} moved/renamed "
        f"(reused), {files_reparsed} parsed, {len(all_chunks)} chunks, "
        f"{len(skipped_files)} skipped{pst_note}.")
    return meta


def build_index(category_sources, index_dir, categories=None, progress_callback=None,
                cancel_event=None, progress=None):
    """
    Builds/updates the index for one or more categories.

    progress: optional detail callback progress(kind, done, total,
        label) - "begin" fires once after a cheap pre-scan counted the
        source files (metadata walk only, nothing parsed), then "file"
        events stream per file (see build_category_index), so a UI can
        drive a determinate progress bar. All pre-existing callers
        passing only progress_callback are unaffected.

    category_sources: {category_name: {"files": [...], "folders": [...]}}
        - i.e. config_data["category_sources"], entirely user-defined
        (see app.py). categories=None means "build every category that
        has one"; pass a list to rebuild only that subset.

    If cancel_event is set partway through, the category currently in
    progress is abandoned (see build_category_index) and no further
    categories in this call are started; everything already fully
    completed earlier in this same call is kept.
    """
    def log(msg):
        if progress_callback:
            progress_callback(msg)

    os.makedirs(index_dir, exist_ok=True)
    manifest_path = os.path.join(index_dir, "categories.json")
    manifest = _load_json(manifest_path, {"categories": []})

    available = list(category_sources.keys())
    if categories is None:
        categories_to_build = available
    else:
        categories_to_build = [c for c in categories if c in available]
        missing = set(categories or []) - set(categories_to_build)
        for m in missing:
            log(f"WARNING: category '{m}' has no configured source files/folders, skipping.")

    if not categories_to_build:
        log("No categories with configured source files/folders to build.")
        return {"files_indexed": 0, "files_skipped": 0, "chunk_count": 0,
                "skipped_files": [], "categories_built": [], "cancelled": False,
                "pst_emails_reused": 0, "pst_emails_new": 0}

    # Cheap pre-scan: count source files per category (directory walk
    # only, nothing opened or parsed) so a progress bar can be
    # determinate. PST contents are NOT counted here - a .pst counts
    # as one file and its per-email progress streams through the log.
    file_counts, files_total = {}, 0
    for category in categories_to_build:
        if cancel_event is not None and cancel_event.is_set():
            break
        sources = category_sources.get(category, {"files": [], "folders": []})
        try:
            count = sum(1 for _ in files_for_sources(sources.get("files"),
                                                     sources.get("folders")))
        except Exception:
            count = 0
        file_counts[category] = count
        files_total += count
    if progress is not None:
        try:
            progress("begin", 0, files_total,
                     f"{files_total} file(s) across {len(categories_to_build)} categor"
                     f"{'y' if len(categories_to_build) == 1 else 'ies'}")
        except Exception:
            pass

    all_meta = []
    was_cancelled = False
    files_base = 0
    for category in categories_to_build:
        if cancel_event is not None and cancel_event.is_set():
            log(f"Cancelled before starting category: {category}")
            was_cancelled = True
            break
        log(f"=== Category: {category} ===")
        cat_dir = category_dir(index_dir, category)
        sources = category_sources.get(category, {"files": [], "folders": []})
        meta = build_category_index(sources, category, cat_dir, index_dir,
                                     progress_callback=progress_callback, cancel_event=cancel_event,
                                     progress=progress, progress_base=files_base,
                                     progress_total=files_total)
        files_base += file_counts.get(category, 0)
        all_meta.append(meta)
        if meta.get("cancelled"):
            was_cancelled = True
            break

    known = set(manifest.get("categories", [])) | {m["category"] for m in all_meta if not m.get("cancelled")}
    # Categories that rebuilt to zero chunks (emptied) leave the manifest
    # so the search engine stops loading them; rebuilding with content
    # re-adds them above.
    known = {c for c in known
             if not any(m.get("category") == c and not m.get("cancelled")
                        and m.get("chunk_count", 0) == 0 for m in all_meta)}
    manifest = {
        "categories": sorted(known),
        "last_build_touched": [m["category"] for m in all_meta if not m.get("cancelled")],
        "last_build_at": datetime.datetime.now().isoformat(timespec="seconds"),
    }
    with open(manifest_path, "w", encoding="utf-8") as f:
        json.dump(manifest, f, indent=2)

    completed_meta = [m for m in all_meta if not m.get("cancelled")]
    combined = {
        "files_indexed": sum(m.get("files_indexed", 0) for m in completed_meta),
        "files_reused_from_cache": sum(m.get("files_reused_from_cache", 0) for m in completed_meta),
        "files_reused_by_hash": sum(m.get("files_reused_by_hash", 0) for m in completed_meta),
        "files_reparsed": sum(m.get("files_reparsed", 0) for m in completed_meta),
        "files_skipped": sum(m.get("files_skipped", 0) for m in completed_meta),
        "chunk_count": sum(m.get("chunk_count", 0) for m in completed_meta),
        "pst_emails_reused": sum(m.get("pst_emails_reused", 0) for m in completed_meta),
        "pst_emails_new": sum(m.get("pst_emails_new", 0) for m in completed_meta),
        "skipped_files": [f for m in completed_meta for f in m.get("skipped_files", [])],
        "categories_built": [m["category"] for m in completed_meta],
        "per_category": completed_meta,
        "cancelled": was_cancelled,
    }
    status = "CANCELLED (partial)" if was_cancelled else "All done"
    pst_note = ""
    if combined["pst_emails_reused"] or combined["pst_emails_new"]:
        pst_note = (f", {combined['pst_emails_reused']} PST email(s) reused, "
                    f"{combined['pst_emails_new']} PST email(s) new")
    log(f"=== {status}. {combined['files_reused_from_cache']} unchanged, "
        f"{combined['files_reused_by_hash']} moved/renamed (reused), "
        f"{combined['files_reparsed']} (re)parsed, {combined['chunk_count']} total chunks"
        f"{pst_note} across {len(combined['categories_built'])} categor"
        f"{'y' if len(combined['categories_built']) == 1 else 'ies'}. ===")
    return combined


def remove_category_from_manifest(index_dir, category):
    """Used by app.py's 'Remove category' - after deleting
    index_dir/<category>/ on disk, this drops it from categories.json
    too so the search dropdown doesn't keep offering a category whose
    index no longer exists."""
    manifest_path = os.path.join(index_dir, "categories.json")
    manifest = _load_json(manifest_path, {"categories": []})
    manifest["categories"] = [c for c in manifest.get("categories", []) if c != category]
    with open(manifest_path, "w", encoding="utf-8") as f:
        json.dump(manifest, f, indent=2)


def rename_category_in_manifest(index_dir, renames):
    """Used by app.py's 'Rename category...' (see app.py: renaming a
    category cascades to every nested child sharing its '/' prefix).
    renames: {old_name: new_name} for every affected real category.
    Rewrites categories.json's flat name list in place; the actual
    on-disk directory move (which carries all nested children with it
    in one shutil.move, since hierarchical names are physically nested)
    is done by the caller before this is called."""
    manifest_path = os.path.join(index_dir, "categories.json")
    manifest = _load_json(manifest_path, {"categories": []})
    manifest["categories"] = sorted({
        renames.get(c, c) for c in manifest.get("categories", [])
    })
    with open(manifest_path, "w", encoding="utf-8") as f:
        json.dump(manifest, f, indent=2)
