"""
ai_export.py

One-way export of the built index into plain Markdown files for external
AI tools (e.g. NotebookLM), which cannot read .pst archives or RefQuery's
internal index format.

Design points (see the owner's decisions):
- Whole-index export, not per-search: one .md per category (split only
  when a category exceeds WORDS_PER_FILE), packed to sit under
  NotebookLM's per-source caps with as FEW files as possible against the
  per-notebook file budget.
- Snapshot semantics: files carry an exported-at stamp; re-export after
  rebuilding the index. Nothing here syncs automatically.
- Source fidelity: chunks are regrouped back into per-source documents in
  authored order, each headed with its source path + date, so citations
  survive the trip.
"""
import os
import re
import datetime

# Conservative defaults under NotebookLM Standard's published caps
# (50 sources/notebook, 500k words or 200MB per source). Kept as function
# arguments - not hardcoded promises, since Google changes tiers.
DEFAULT_WORDS_PER_FILE = 450000
DEFAULT_FILE_BUDGET = 50


def _sanitize_filename(name):
    cleaned = "".join(c for c in (name or "") if c not in '\\/:*?"<>|').strip(" .")
    cleaned = " ".join(cleaned.split())
    return cleaned[:80] or "export"


def _word_count(text):
    return len((text or "").split())


def _render_source(category, source_file, chunks):
    """One source's chunks back into a readable document section."""
    first = chunks[0]
    lines = [
        f"## Source: {source_file}",
        f"Category: {category}",
        f"Original path: {first.get('source_path', '?')}",
        f"Date: {first.get('last_modified', '?')}",
        "",
    ]
    if first.get("is_pst") and first.get("pst_folder"):
        lines.insert(3, f"Mailbox folder: {first.get('pst_folder')}")
    for chunk in chunks:
        heading = chunk.get("heading")
        if heading and heading != f"Email: {source_file}":
            lines.append(f"### {heading}")
        lines.append(chunk.get("text") or "")
        lines.append("")
    return "\n".join(lines).strip() + "\n"


def estimate_export(engine, categories):
    """Word/file budget preview without writing anything. Returns
    {"parts": [(category, words, files_needed)], "total_files": int,
    "total_words": int}."""
    parts = []
    total_words = 0
    for name in categories:
        cat = engine.categories.get(name)
        if cat is None:
            continue
        words = sum(_word_count(c.get("text")) for c in cat.chunks)
        # +10% headroom for headers/separators.
        files_needed = max(1, -(-int(words * 1.1) // DEFAULT_WORDS_PER_FILE))
        parts.append({"category": name, "words": words, "files": files_needed})
        total_words += words
    return {"parts": parts, "total_words": total_words,
            "total_files": sum(p["files"] for p in parts)}


def export_index(engine, categories, out_dir, words_per_file=DEFAULT_WORDS_PER_FILE,
                 progress_callback=None):
    """Write packed per-category Markdown. Returns list of written paths."""
    os.makedirs(out_dir, exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    written = []
    file_counter = 0
    for name in categories:
        cat = engine.categories.get(name)
        if cat is None or not cat.chunks:
            continue
        # Regroup chunks into per-source documents in authored order.
        sources = {}
        order = []
        for chunk in sorted(cat.chunks, key=lambda c: c.get("id", 0)):
            key = chunk.get("source_path") or chunk.get("source_file") or "?"
            if key not in sources:
                sources[key] = []
                order.append(key)
            sources[key].append(chunk)
        part_no = 0
        current = []
        current_words = 0

        def flush():
            nonlocal part_no, current, current_words, file_counter
            if not current:
                return
            part_no += 1
            file_counter += 1
            fname = f"{file_counter:02d}_{_sanitize_filename(name)}_part{part_no}.md"
            path = os.path.join(out_dir, fname)
            header = (
                f"# RefQuery export — {name} (part {part_no})\n\n"
                f"Exported {stamp} from the RefQuery index. Snapshot only - "
                f"re-export after rebuilding the index.\n\n---\n\n"
            )
            with open(path, "w", encoding="utf-8") as f:
                f.write(header + "\n\n".join(current))
            written.append(path)
            if progress_callback:
                progress_callback(f"wrote {os.path.basename(path)}")
            current = []
            current_words = 0

        for key in order:
            section = _render_source(name, sources[key][0].get("source_file") or key,
                                     sources[key])
            words = _word_count(section)
            if current and current_words + words > words_per_file:
                flush()
            current.append(section)
            current_words += words
        flush()
    return written
