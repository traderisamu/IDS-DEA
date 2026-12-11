"""
package_engine.py
Scan a calc-package folder, build an ordered merge plan, and compile one
bookmarked PDF from the fillers + calc/map files.

Folder shape this understands (SPS_IDS CALC#003_REV00 is a real example):

    <root>\\                                        e.g. SPS_IDS CALC#003_REV00
        <PkgName>\\<PkgName>.pdf                     compiled output (may not exist yet)
        <PkgName> - subfolders\\FILLER\\*.pdf        01 Cover, 02 TOC, 03 SC Maps, ...
        <PkgName> - subfolders\\CALCS & MAPS\\SC\\*.pdf
        <PkgName> - subfolders\\CALCS & MAPS\\BS\\*.pdf
        <PkgName> - subfolders\\CALC REFERENCES\\    (working refs -- ignored)
        *_TRANS#NNN.docx

Ordering rule (verified against a real Bluebeam-assembled package):
fillers sort by their numeric prefix (01, 02, 02b, 03 ... 07); after a
filler named "<GROUP> Maps" / "<GROUP> Calc" that group's files are injected
in filename order. " MAP" in a filename means map, otherwise calc.

Bookmarks are flat by default (one per file, titled with the filename stem)
to match existing packages exactly; nested mode adds a parent per section.

No GUI code lives here.
"""
import os
import re
import json
import shutil
import tempfile
from datetime import datetime

from pypdf import PdfReader, PdfWriter

from . import pdf_engine as engine

TRANS_RE = re.compile(r"TRANS\s*#\s*(\d+)", re.IGNORECASE)
MAP_FILE_RE = re.compile(r"\bMAP\s*0?\d", re.IGNORECASE)
PREFIX_RE = re.compile(r"^(\d+)([A-Za-z])?(?=[\s._-]|$)")
STRIP_PREFIX_RE = re.compile(r"^\d+[A-Za-z]?[\s._-]*")
REV_RE = re.compile(r"_REV\s*(\d+)", re.IGNORECASE)
CALC_RE = re.compile(r"CALC\s*#\s*(\d+)", re.IGNORECASE)
GROUP_CODE_RE = re.compile(r"^[A-Z][A-Z0-9]{0,4}$")

_KIND_WORDS = {
    "map": "MAP", "maps": "MAP",
    "calc": "CALC", "calcs": "CALC", "calculation": "CALC", "calculations": "CALC",
}

# human phrases used to suggest transmittal remarks
GROUP_PHRASES = {
    "SC": "SHEAR",
    "BS": "BEAM SPLICE",
    "MC": "MOMENT",
    "VB": "VERTICAL BRACE",
    "SP": "SHEAR PLATE",
    "BM": "BEAM",
    "COL": "COLUMN",
    "BASE": "BASE PLATE",
}


# ---------------------------------------------------------------------------
# small helpers
# ---------------------------------------------------------------------------
def clean(text):
    """Collapse runs of whitespace and strip."""
    return re.sub(r"\s+", " ", (text or "")).strip()


def pdf_page_count(path):
    try:
        return len(PdfReader(path, strict=False).pages)
    except Exception:
        return 0


def _natural(name):
    """Sort key that behaves like Explorer: MAP2 before MAP10, S2E-A2 before SC02."""
    key = []
    for part in re.split(r"(\d+)", (name or "").lower()):
        if not part:
            continue
        if part.isdigit():
            key.append((1, int(part), ""))
        else:
            key.append((0, 0, part))
    return key


def prefix_key(stem):
    m = PREFIX_RE.match(stem)
    if not m:
        return (9999, "", stem.lower())
    return (int(m.group(1)), (m.group(2) or "").lower(), stem.lower())


def strip_prefix(stem):
    """'03 SC Maps (IDS)' -> 'SC Maps' (the 'SC' must survive)."""
    s = STRIP_PREFIX_RE.sub("", stem or "").strip()
    return s or (stem or "")


def clean_title(stem):
    """Human title with company tag and separators removed."""
    s = strip_prefix(stem)
    s = re.sub(r"\((IDS|IES)\)", "", s, flags=re.IGNORECASE)
    s = s.replace("_", " ").strip(" -_")
    return clean(s)


def classify_name(stem):
    """Return (kind, group) for a filler filename stem.

    kind is 'MAP', 'CALC' or 'OTHER'; group is the short code that precedes
    the kind word ('SC' in '03 SC Maps'), or None.
    """
    s = strip_prefix(stem)
    s = re.sub(r"\((IDS|IES)\)", "", s, flags=re.IGNORECASE)
    words = re.split(r"[\s_\-]+", s.strip())
    words = [w for w in words if w]
    if not words:
        return "OTHER", None
    kind = _KIND_WORDS.get(words[-1].lower().rstrip("."))
    if not kind:
        return "OTHER", None
    group = None
    if len(words) >= 2:
        cand = words[-2].upper()
        if GROUP_CODE_RE.match(cand):
            group = cand
    return kind, group


def is_map_file(path):
    return bool(MAP_FILE_RE.search(os.path.splitext(os.path.basename(path))[0]))


# ---------------------------------------------------------------------------
# cover sheet / TOC mining
# ---------------------------------------------------------------------------
_MONTHS = ("JANUARY|FEBRUARY|MARCH|APRIL|MAY|JUNE|JULY|AUGUST|"
           "SEPTEMBER|OCTOBER|NOVEMBER|DECEMBER")


def cover_fields(pdf_path):
    """Pull job info off our own generated cover sheet (best effort)."""
    out = {}
    if not pdf_path or not os.path.exists(pdf_path):
        return out
    try:
        reader = PdfReader(pdf_path, strict=False)
        text = reader.pages[0].extract_text() or ""
    except Exception:
        return out
    lines = [clean(ln) for ln in text.splitlines()]
    lines = [ln for ln in lines if ln]
    name_idx = None
    calc_idx = None

    for i, ln in enumerate(lines):
        m = re.fullmatch(r"\(CALC#\s*(.+?)\)", ln, re.IGNORECASE)
        if m:
            out["calc_no"] = m.group(1).strip()
            calc_idx = i
        m = re.fullmatch(r"\(SEQUENCE\s*(.+?)\)", ln, re.IGNORECASE)
        if m:
            out["sequence"] = m.group(1).strip()
            # the description sits on the line just above the (SEQUENCE ...) line
            for j in range(i - 1, -1, -1):
                prev = lines[j]
                if prev.startswith("(") or not prev:
                    continue
                out["description"] = prev
                break
        m = re.fullmatch(r"\((.+)\)", ln)
        if m and name_idx is None and "calc#" not in ln.lower() \
                and not m.group(1).lower().startswith("sequence"):
            out["job_name"] = m.group(1).strip()
            name_idx = i
        if re.fullmatch(rf"({_MONTHS})\s+\d{{4}}", ln, re.IGNORECASE):
            out.setdefault("date", ln)
        m = re.match(r"^(.+?)\s+Job\s*#\s*:?\s*([A-Za-z0-9._-]+)", ln, re.IGNORECASE)
        if m:
            out["fabricator_name"] = clean(m.group(1))
            out["fabricator_job_no"] = m.group(2)
        m = re.search(r"IDS\s+Job\s+No\.?\s*([0-9A-Za-z._-]+)", ln, re.IGNORECASE)
        if m:
            out["ids_job_no"] = m.group(1)

    # the big bold job code sits directly above the "(Job Name)" line
    if name_idx is not None and "job_code" not in out:
        for j in range(name_idx - 1, -1, -1):
            cand = lines[j]
            if not cand or cand.startswith("("):
                continue
            out["job_code"] = cand
            break

    # the optional "reason" line sits directly under "(CALC#...)"
    if calc_idx is not None and "calc_reason" not in out:
        for j in range(calc_idx + 1, min(calc_idx + 3, len(lines))):
            cand = lines[j]
            if not cand or cand.startswith("("):
                break
            if re.fullmatch(rf"({_MONTHS})\s+\d{{4}}", cand, re.IGNORECASE):
                break
            if re.match(r"^.+?\s+Job\s*#", cand, re.IGNORECASE):
                break
            out["calc_reason"] = cand
            break
    return out


def toc_sections_from_pdf(pdf_path):
    """Read back a generated TOC PDF (not used by default; kept for parity checks)."""
    if not pdf_path or not os.path.exists(pdf_path):
        return []
    try:
        reader = PdfReader(pdf_path, strict=False)
    except Exception:
        return []
    text = "\n".join((p.extract_text() or "") for p in reader.pages)
    return [{"raw_text": text}]


# ---------------------------------------------------------------------------
# scanning
# ---------------------------------------------------------------------------
def _find_subfolders_root(root, pkg_name, warnings):
    """Locate the '<PkgName> - subfolders' tree, tolerating renamed copies."""
    direct = os.path.join(root, f"{pkg_name} - subfolders")
    if os.path.isdir(direct):
        return direct
    try:
        entries = os.listdir(root)
    except OSError:
        return None
    cands = [e for e in entries
             if os.path.isdir(os.path.join(root, e)) and "subfolder" in e.lower()]
    if len(cands) == 1:
        warnings.append(f"Using renamed subfolder tree: {cands[0]}")
        return os.path.join(root, cands[0])
    if cands:
        warnings.append(f"Several '*subfolders*' folders found; using {sorted(cands)[0]}")
        return os.path.join(root, sorted(cands)[0])
    warnings.append("No '* - subfolders' folder found; scanning the package root instead.")
    return root


_SKIP_DIRS = re.compile(r"^(ref|refs|previous revision|old|archive|_|\.)", re.IGNORECASE)


def _pdfs_in(folder, recursive=True):
    found = []
    if not folder or not os.path.isdir(folder):
        return found
    if not recursive:
        for e in sorted(os.listdir(folder)):
            p = os.path.join(folder, e)
            if os.path.isfile(p) and e.lower().endswith(".pdf") and not e.startswith("~$"):
                found.append(p)
        return found
    for dirpath, dirnames, filenames in os.walk(folder):
        dirnames[:] = sorted(d for d in dirnames if not _SKIP_DIRS.match(d))
        for e in sorted(filenames):
            if e.lower().endswith(".pdf") and not e.startswith("~$"):
                found.append(os.path.join(dirpath, e))
    return found


def scan_package(root):
    """Inspect a package folder and return everything the UI/plan needs."""
    root = os.path.abspath(root)
    warnings = []
    pkg_name = os.path.basename(root.rstrip(os.sep))
    sub_root = _find_subfolders_root(root, pkg_name, warnings)

    filler_dir = None
    calcs_root = None
    if sub_root:
        for e in sorted(os.listdir(sub_root)):
            p = os.path.join(sub_root, e)
            if not os.path.isdir(p):
                continue
            up = e.upper()
            if up == "FILLER":
                filler_dir = p
            elif up.startswith("CALCS") or up.startswith("CALC &") or up.startswith("CALCS&"):
                calcs_root = p

    filler_paths = _pdfs_in(filler_dir, recursive=False)
    if not filler_paths:
        warnings.append("No filler PDFs found in the FILLER folder.")

    fillers = []
    for p in filler_paths:
        stem = os.path.splitext(os.path.basename(p))[0]
        kind, group = classify_name(stem)
        fillers.append({
            "path": p, "name": os.path.basename(p), "stem": stem,
            "bookmark": stem, "kind": kind, "group": group,
            "pages": pdf_page_count(p),
        })
    fillers.sort(key=lambda f: prefix_key(f["stem"]))

    groups = {}
    if calcs_root and os.path.isdir(calcs_root):
        for entry in sorted(os.listdir(calcs_root)):
            gdir = os.path.join(calcs_root, entry)
            if not os.path.isdir(gdir) or _SKIP_DIRS.match(entry):
                continue
            files = _pdfs_in(gdir, recursive=True)
            if not files:
                continue
            maps, calcs = [], []
            for p in files:
                stem = os.path.splitext(os.path.basename(p))[0]
                item = {
                    "path": p, "name": os.path.basename(p), "stem": stem,
                    "bookmark": stem,
                    "kind": "MAP" if is_map_file(p) else "CALC",
                    "group": entry.upper(),
                    "pages": pdf_page_count(p),
                }
                (maps if item["kind"] == "MAP" else calcs).append(item)
            key = entry.upper()
            maps.sort(key=lambda x: _natural(x["stem"]))
            calcs.sort(key=lambda x: _natural(x["stem"]))
            groups[key] = {"dir": gdir, "name": entry, "maps": maps, "calcs": calcs}
    if not groups:
        warnings.append("No 'CALCS & MAPS' group folders with PDFs were found.")

    # compiled output + transmittal + cover sheet metadata
    compiled = os.path.join(root, pkg_name, pkg_name + ".pdf")
    if not os.path.exists(compiled):
        compiled = None

    transmittal = None
    best = -1
    for e in os.listdir(root):
        if not e.lower().endswith(".docx") or e.startswith("~$"):
            continue
        m = TRANS_RE.search(e)
        if m and int(m.group(1)) > best:
            best = int(m.group(1))
            transmittal = os.path.join(root, e)

    cover_pdf = None
    for f in fillers:
        if re.match(r"^0?1\b", f["stem"]) and "cover" in f["stem"].lower():
            cover_pdf = f["path"]
            break
    if cover_pdf is None:
        for f in fillers:
            if "cover" in f["stem"].lower():
                cover_pdf = f["path"]
                break

    rev = REV_RE.search(pkg_name)
    rev_no = int(rev.group(1)) if rev else 0
    cover = cover_fields(cover_pdf)

    # The folder name is the fallback source for the cover sheet's own header:
    # 'SPS_IDS CALC#003_REV00' -> job code SPS, client IDS, CALC# 003_REV00.
    # That matters when 01 Cover Page is missing and has to be rebuilt.
    base = REV_RE.sub("", pkg_name).strip()
    code_part, _, client_part = base.partition("_")
    cover.setdefault("job_code", code_part.strip())
    cover.setdefault("logo", "IES" if re.search(r"\bIES\b", client_part) else "IDS")
    calc_m = CALC_RE.search(base)
    if calc_m:
        cover.setdefault("calc_no", f"{calc_m.group(1)}_REV{rev_no:02d}")

    return {
        "root": root,
        "pkg_name": pkg_name,
        "subfolders_root": sub_root,
        "filler_dir": filler_dir,
        "calcs_root": calcs_root,
        "fillers": fillers,
        "groups": groups,
        "compiled_pdf": compiled,
        "transmittal": transmittal,
        "cover_pdf": cover_pdf,
        "cover": cover,
        "rev": str(rev_no),
        "rev_no": rev_no,
        "calc_dir": os.path.dirname(root),
        "sheet_no": base,
        "warnings": warnings,
    }


# ---------------------------------------------------------------------------
# plan
# ---------------------------------------------------------------------------
def build_plan(scan):
    """Return (items, warnings). items is the final merge order."""
    warnings = list(scan.get("warnings", []))
    items = []
    used_groups = set()

    for f in scan["fillers"]:
        item = dict(f)
        item["is_section_head"] = False
        group = f.get("group")
        kind = f.get("kind")
        wants_group = kind in ("MAP", "CALC") and group in scan["groups"]
        if wants_group:
            item["is_section_head"] = True
            item["section_title"] = clean_title(f["stem"])
        items.append(item)

        if wants_group and group not in used_groups:
            g = scan["groups"][group]
            bucket = g["maps"] if kind == "MAP" else g["calcs"]
            for sub in bucket:
                new = dict(sub)
                new["is_section_head"] = False
                new["section"] = group
                items.append(new)
            used_groups.add((group, kind))
            if not bucket:
                warnings.append(
                    f"Separator '{f['stem']}' has no matching "
                    f"{'map' if kind == 'MAP' else 'calc'} files in group {group}.")
        elif kind in ("MAP", "CALC") and group not in scan["groups"]:
            warnings.append(f"Separator '{f['stem']}' has no matching '{group}' folder.")

    # anything left over (no separator, or an extra kind in a used group)
    leftovers = []
    for group, g in scan["groups"].items():
        for bucket_kind, bucket in (("MAP", g["maps"]), ("CALC", g["calcs"])):
            if (group, bucket_kind) in used_groups:
                continue
            for sub in bucket:
                new = dict(sub)
                new["is_section_head"] = False
                new["section"] = group
                leftovers.append(new)
    if leftovers:
        warnings.append(
            f"{len(leftovers)} file(s) had no separator and were appended at the end "
            f"({', '.join(sorted({i['group'] for i in leftovers}))}).")
        items.extend(leftovers)

    return items, warnings


def plan_stats(items):
    total = sum(i.get("pages", 0) for i in items)
    return {"files": len(items), "pages": total}


# ---------------------------------------------------------------------------
# merge
# ---------------------------------------------------------------------------
def merge_package(items, out_path, nested=False, progress=None, log=None):
    """Merge items into out_path with bookmarks. Returns (pages, errors)."""
    writer = PdfWriter()
    errors = []
    page_cursor = 0
    current_parent = None
    current_group = None

    # write next to the target then move, so a network share never sees a
    # half-written file and a locked target gives a clear error
    out_dir = os.path.dirname(os.path.abspath(out_path)) or "."
    fd, tmp = tempfile.mkstemp(prefix=".compile-", suffix=".pdf", dir=out_dir)
    os.close(fd)

    try:
        for idx, it in enumerate(items):
            name = it.get("name") or os.path.basename(it["path"])
            try:
                reader = PdfReader(it["path"], strict=False)
                if getattr(reader, "is_encrypted", False):
                    reader.decrypt("")
                count = len(reader.pages)
                if count == 0:
                    raise RuntimeError("no pages")
                for page in reader.pages:
                    writer.add_page(page)
            except Exception as exc:
                errors.append((name, str(exc)))
                if log:
                    log.error(f"merge failed for {name}: {exc}")
                if progress:
                    progress(idx + 1, len(items), name, error=str(exc))
                continue

            title = it.get("bookmark") or os.path.splitext(name)[0]
            parent = None
            if nested:
                if it.get("is_section_head"):
                    current_parent = writer.add_outline_item(title, page_cursor)
                    current_group = it.get("group")
                elif it.get("section") and current_group == it.get("section"):
                    parent = current_parent
            if not (nested and it.get("is_section_head")):
                writer.add_outline_item(title, page_cursor, parent=parent)

            page_cursor += count
            if progress:
                progress(idx + 1, len(items), name)

        writer.add_metadata({
            "/Title": os.path.splitext(os.path.basename(out_path))[0],
            "/Creator": "IDS / IES Filler Tool",
            "/Producer": "IDS / IES Filler Tool",
        })
        with open(tmp, "wb") as fh:
            writer.write(fh)
        if os.path.exists(out_path):
            os.remove(out_path)
        shutil.move(tmp, out_path)
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        try:
            writer.close()
        except Exception:
            pass

    return page_cursor, errors


# ---------------------------------------------------------------------------
# TOC regeneration
# ---------------------------------------------------------------------------
def toc_sections(items):
    """Turn a merge plan into generate_toc() sections, matching house style."""
    sections = []
    current = None
    for it in items:
        if it.get("is_section_head") and it.get("kind") in ("MAP", "CALC"):
            title = clean_title(it["stem"])
            if it["kind"] == "CALC" and not title.lower().endswith(("s", "calcs")):
                title = f"{title}s"
            current = {"title": title, "entries": []}
            sections.append(current)
            continue
        if it.get("kind") not in ("MAP", "CALC") or current is None:
            continue
        if it["kind"] == "MAP":
            text = engine.extract_map_entry(it["path"])
        else:
            text = engine.extract_calc_entry(it["path"])
        current["entries"].append({"type": it["kind"], "text": text})
    return [s for s in sections if s["entries"]]


# ---------------------------------------------------------------------------
# is the existing Table of Contents out of date?
# ---------------------------------------------------------------------------
def toc_filler(scan):
    """The 02 Table of Contents page, if the package has one."""
    for f in scan.get("fillers", []):
        stem = f["stem"].lower()
        if "content" in stem and re.match(r"^0?2\b", stem):
            return f
    for f in scan.get("fillers", []):
        if "content" in f["stem"].lower():
            return f
    return None


def toc_signature(sections):
    """Flat, comparable fingerprint of what a TOC page would say."""
    return [f"{s['title']}|{e['type']}|{clean(e['text'])}"
            for s in sections for e in s["entries"]]


def sidecar_dir(key_path):
    """Per-user folder for tool bookkeeping, so no hidden folder lands in a package.

    Keyed by a hash of the package/job path; lives under LocalAppData in IDS/FillerTool.
    """
    import hashlib
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    key = hashlib.sha1(os.path.abspath(key_path).lower().encode("utf-8")).hexdigest()[:16]
    return os.path.join(base, "IDS", "FillerTool", "sidecars", key)


def toc_sig_path(root):
    return os.path.join(sidecar_dir(root), "toc-source.json")


def _legacy_toc_sig_path(root):
    return os.path.join(root, ".filler", "toc-source.json")


def load_toc_signature(root):
    for path in (toc_sig_path(root), _legacy_toc_sig_path(root)):
        if not os.path.exists(path):
            continue
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            return list(data.get("signature") or [])
        except Exception:
            continue
    return None


def save_toc_signature(root, sections):
    path = toc_sig_path(root)
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump({"generated": f"{datetime.now():%Y-%m-%d %H:%M}",
                       "signature": toc_signature(sections)}, f, indent=2)
    except Exception:
        pass
    return path


def calc_header_fields(scan):
    """Job name / code / IDS job no. read off page 1 of the first calc or map PDF.

    The title block reads like: '<job name lines> ... 1 OF 65 ...' and
    'Job No. & Code ... 262729 _ LHS'. Best effort; returns {} if unreadable.
    """
    for gname in sorted(scan.get("groups", {})):
        g = scan["groups"][gname]
        for item in (g["calcs"] + g["maps"])[:1]:
            try:
                reader = PdfReader(item["path"], strict=False)
                text = reader.pages[0].extract_text() or ""
            except Exception:
                continue
            out = {}
            lines = [clean(ln) for ln in text.splitlines()]
            lines = [ln for ln in lines if ln and ln != "."]
            head = []
            for ln in lines:
                if re.search(r"\d+\s+OF\s+\d+", ln, re.IGNORECASE):
                    break
                head.append(ln.rstrip(" ."))
            name = clean(" ".join(head))
            if 2 < len(name) < 90:
                out["job_name"] = name
            m = re.search(r"(\d{6})\s*_\s*([A-Za-z0-9-]+)", text)
            if m:
                out["ids_job_no"], out["job_code"] = m.group(1), m.group(2).upper()
            if out:
                return out
    return {}


def _squash(text):
    return re.sub(r"[^A-Z0-9]", "", (text or "").upper())


def toc_state(scan, sections):
    """Return (state, note) with state in missing / stale / current / unknown.

    A sidecar written next to the package (``.filler\\toc-source.json``) makes
    this exact for TOCs this tool generated. Packages whose TOC came from
    somewhere else fall back to comparing the visible text.
    """
    filler = toc_filler(scan)
    if filler is None:
        return "missing", "No 02 Table of Contents page in the FILLER folder."
    expected = toc_signature(sections)
    if not expected:
        return "unknown", "No calc/map files to compare the TOC against."

    stored = load_toc_signature(scan["root"])
    if stored is not None:
        if stored == expected:
            return "current", f"{len(expected)} entries match the files on disk."
        old, new = set(stored), set(expected)
        return "stale", (f"TOC lists {len(old)} entries, the files on disk need "
                         f"{len(new)} ({len(new - old)} changed).")

    try:
        reader = PdfReader(filler["path"], strict=False)
        text = _squash("\n".join((p.extract_text() or "") for p in reader.pages))
    except Exception:
        return "unknown", "Could not read the existing TOC page."
    missing = [e for e in expected if _squash(e.split("|", 2)[-1]) not in text]
    if missing:
        return "stale", (f"{len(missing)} of {len(expected)} entries are not on the "
                         f"existing TOC page.")
    return "current", f"All {len(expected)} entries appear on the existing TOC page."


def plan_to_json(items):
    return json.dumps(
        [{"path": i["path"], "bookmark": i["bookmark"], "kind": i["kind"],
          "group": i.get("group"), "pages": i.get("pages")} for i in items],
        indent=2,
    )


# ---------------------------------------------------------------------------
# code-edition check (runs before packaging)
# ---------------------------------------------------------------------------
# (label, regex capturing the edition year, oldest acceptable year)
CODE_CHECKS = [
    ("ACI 318", re.compile(r"ACI\s*318M?\s*[-\u2013\u2212 ]\s*((?:19|20)?\d{2})(?!\d)",
                           re.IGNORECASE), 2019),
]


# Words worth a human look before a calc leaves the office. They are only looked
# for in the calc's own verdict lines ("RESULT = ...") and in the rows of the
# summary boxes (Remarks column) - never in free text, legends or headings, where
# "Failed"/"CJP"/"PJP" are just labels.
TERM_CHECKS = [
    ("Not Good", re.compile(r"\bnot\s+good\b", re.IGNORECASE)),
    ("Not OK", re.compile(r"\bnot\s+ok(?:ay)?\b", re.IGNORECASE)),
    ("Fail", re.compile(r"\bfail(?:s|ed|ure|ing)?\b", re.IGNORECASE)),
    ("Verify", re.compile(r"\bverif(?:y|ied)\b", re.IGNORECASE)),
]
RESULT_RX = re.compile(r"\bRESULT\s*=\s*([^\n]*)", re.IGNORECASE)
# a summary-box row ends with its remark; only pages that carry the box headings count
SUMMARY_PAGE_RX = re.compile(r"(?=.*\bRemarks?\b)(?=.*(?:\bUCV\b|Variables\s+Checked))",
                             re.IGNORECASE | re.DOTALL)
SUMMARY_BAD_RX = re.compile(r"\s\*?(?:Fail(?:ed)?|Not\s+Good|Not\s+OK|NG)\s*$", re.IGNORECASE)
SUMMARY_LABEL = "Summary box"


def _edition_year(raw):
    y = int(raw)
    return y if y > 100 else (1900 + y if y >= 60 else 2000 + y)


def _code_cache_path(root):
    return os.path.join(sidecar_dir(root), "code-scan-v3.json")


def scan_code_editions(items, root, progress=None):
    """Find outdated code editions quoted in the calc/map PDFs.

    Returns [{"file", "code", "year", "pages": [..]}] for every edition older
    than the minimum in CODE_CHECKS. Results are cached per file (size+mtime).
    """
    cache_path = _code_cache_path(root)
    try:
        with open(cache_path, "r", encoding="utf-8") as f:
            cache = json.load(f)
    except Exception:
        cache = {}
    fresh, flags = {}, []
    files = [i for i in items if i.get("kind") in ("MAP", "CALC")]
    for n, item in enumerate(files):
        path = item["path"]
        try:
            st = os.stat(path)
            key = f"{path}|{st.st_size}|{int(st.st_mtime)}"
        except OSError:
            continue
        hits = cache.get(key)
        if hits is None:
            hits = {}
            try:
                reader = PdfReader(path, strict=False)
                for pno, page in enumerate(reader.pages, 1):
                    try:
                        text = page.extract_text() or ""
                    except Exception:
                        continue
                    verdicts = "\n".join(RESULT_RX.findall(text))
                    for label, rx in TERM_CHECKS:
                        if verdicts and rx.search(verdicts):
                            hits.setdefault(f"T:{label}|0", []).append(pno)
                    if SUMMARY_PAGE_RX.search(text) and any(
                            SUMMARY_BAD_RX.search(ln) and not ln.strip().lower().startswith(
                                ("failed", "legend"))
                            for ln in text.splitlines()):
                        hits.setdefault(f"T:{SUMMARY_LABEL}|0", []).append(pno)
                    for label, rx, _min in CODE_CHECKS:
                        for m in rx.finditer(text):
                            hits.setdefault(f"{label}|{_edition_year(m.group(1))}", []).append(pno)
            except Exception:
                hits = {}
        fresh[key] = hits
        for tag, pages in hits.items():
            label, year = tag.rsplit("|", 1)
            if label.startswith("T:"):
                flags.append({"file": item["name"], "code": label[2:], "year": 0,
                              "pages": sorted(set(pages)), "term": True})
                continue
            minimum = next(mn for lb, _rx, mn in CODE_CHECKS if lb == label)
            if int(year) < minimum:
                flags.append({"file": item["name"], "code": label, "year": int(year),
                              "pages": sorted(set(pages))})
        if progress:
            progress(n + 1, len(files))
    try:
        os.makedirs(os.path.dirname(cache_path), exist_ok=True)
        with open(cache_path, "w", encoding="utf-8") as f:
            json.dump(fresh, f)
    except Exception:
        pass
    return flags
