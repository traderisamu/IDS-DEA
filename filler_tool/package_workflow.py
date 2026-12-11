"""
package_workflow.py
"Build from folder": one package folder in, a diagnosis and a build out.

This is the brain behind the Build screen. It works out what a package is
missing (cover page, table of contents, separators, cover/transmittal data),
proposes the filler pages it can write itself, and then runs the build:
fillers -> re-scan -> TOC -> whole-package PDF -> transmittal .docx/.pdf.

No GUI code lives here, so every rule can be exercised from the CLI.

Public API
    analyze(root, assets_dir=None, tools_dir=None)  -> report dict
    candidate_packages(folder)                      -> [package folders]
    output_state(report, key)                       -> (state, note)
    plan_writes(report, choices)                    -> [planned filler writes]
    build(report, choices, save_dir, names, ...)    -> [result dicts]
    load_settings() / save_settings(patch)
"""
import os
import re
import json
import shutil
import subprocess
from datetime import datetime

from . import pdf_engine as engine
from . import package_engine as pe
from . import transmittal as tr

# ---------------------------------------------------------------------------
# constants
# ---------------------------------------------------------------------------
OUTPUTS = [
    ("package", "Whole package PDF"),
    ("cover", "Cover sheet"),
    ("separators", "Separator pages"),
    ("toc", "Table of contents"),
    ("transmittal", "Transmittal .docx"),
    ("transmittal_pdf", "Transmittal .pdf"),
]
OUTPUT_LABELS = dict(OUTPUTS)

DESCRIPTION_CHOICES = ["STEEL CONNECTION DESIGN", "MISCELLANEOUS STEEL DESIGN"]

COVER_FIELDS = [
    ("job_code", "Job code"),
    ("job_name", "Job name"),
    ("description", "Description"),
    ("sequence", "Sequence"),
    ("calc_no", "CALC #"),
    ("calc_reason", "Reason (optional)"),
    ("date", "Date"),
    ("fabricator_name", "Fabricator"),
    ("fabricator_job_no", "Fabricator job #"),
    ("ids_job_no", "IDS job #"),
]

TRANS_FIELDS = [
    ("trans_no", "Transmittal #"),
    ("date", "Date"),
    ("project_no", "Project #"),
    ("project", "Project"),
    ("to_name", "To"),
    ("addr1", "Address line 1"),
    ("addr2", "Address line 2"),
    ("attn", "Attn"),
    ("signer", "Signed by"),
    ("signer_title", "Title"),
]

# what a generated separator page says on it, before "MAPS"/"CALCULATIONS"
SEPARATOR_PHRASES = {
    "SC": "SHEAR CONNECTION",
    "BS": "BEAM SPLICE CONNECTION",
    "MC": "MOMENT CONNECTION",
    "VB": "VERTICAL BRACE CONNECTION",
    "SP": "SHEAR PLATE CONNECTION",
    "BM": "BEAM CONNECTION",
    "COL": "COLUMN CONNECTION",
    "BP": "BASE PLATE CONNECTION",
}

BACKUP_DIRNAME = "_previous"
LEVEL_ORDER = {"error": 0, "warn": 1, "info": 2, "ok": 3}


def clean(text):
    return re.sub(r"\s+", " ", str(text or "")).strip()


# ---------------------------------------------------------------------------
# settings
# ---------------------------------------------------------------------------
def settings_path():
    base = os.environ.get("LOCALAPPDATA") or os.path.join(
        os.path.expanduser("~"), "AppData", "Local")
    return os.path.join(base, "IDS", "FillerGenerator", "settings.json")


def load_settings():
    path = settings_path()
    data = {}
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
    except Exception:
        data = {}
    if not isinstance(data, dict):
        data = {}
    data.setdefault("recent", [])
    data.setdefault("outputs", {})
    data.setdefault("save_dir", "")
    data.setdefault("nested", False)
    return data


def save_settings(patch):
    data = load_settings()
    data.update(patch or {})
    try:
        os.makedirs(os.path.dirname(settings_path()), exist_ok=True)
        with open(settings_path(), "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2)
    except Exception:
        pass
    return data


def remember_folder(folder):
    data = load_settings()
    recent = [r for r in data.get("recent", []) if os.path.normcase(r) != os.path.normcase(folder)]
    recent.insert(0, folder)
    data["recent"] = recent[:8]
    save_settings(data)


# ---------------------------------------------------------------------------
# finding the package folder
# ---------------------------------------------------------------------------
def _looks_like_package(path):
    name = os.path.basename(path)
    if pe.REV_RE.search(name) and os.path.isdir(path):
        return True
    try:
        for child in os.listdir(path):
            if os.path.isdir(os.path.join(path, child)) and "subfolder" in child.lower():
                return True
    except OSError:
        pass
    return False


def _package_dirs(path):
    out = []
    try:
        children = sorted(os.listdir(path))
    except OSError:
        return out
    for child in children:
        cand = os.path.join(path, child)
        if os.path.isdir(cand) and _looks_like_package(cand):
            out.append(cand)
    return out


def candidate_packages(folder):
    """Package folders at or below `folder`.

    Understands a package folder, a CALC# folder holding _REVxx revisions, a
    job folder (SPS_CALCS\\SENT CALCS\\...) and plain browsing.
    """
    folder = os.path.abspath(folder)
    if not os.path.isdir(folder):
        return []
    if _looks_like_package(folder):
        return [folder]

    # a job folder: go straight to <CODE>_CALCS\SENT CALCS
    start = folder
    sent = tr.sent_calcs_root(folder)
    if sent and sent != folder:
        start = sent

    # walk down a few levels, collecting every package (names only: cheap on a share)
    out = []
    base_depth = start.rstrip(os.sep).count(os.sep)
    for dirpath, dirnames, _files in os.walk(start):
        dirnames[:] = sorted(d for d in dirnames if not d.startswith((".", "~")))
        if dirpath.count(os.sep) - base_depth >= 3:
            dirnames[:] = []
            continue
        keep = []
        for d in dirnames:
            if pe.REV_RE.search(d) and "subfolder" not in d.lower():
                out.append(os.path.join(dirpath, d))
            else:
                keep.append(d)
        dirnames[:] = keep
    return out


def describe_package(path):
    """One readable line for the package list, e.g.
    'LHS_IDS CALC#001_REV00      3 filler page(s)  -  1 group(s)'."""
    try:
        s = quick_summary(path)
    except Exception:
        return os.path.basename(path)
    fillers = f"{s['fillers']} filler page(s)" if s["fillers"] else "no filler pages yet"
    return f"{s['name']}      {fillers}  -  {s['groups']} group(s)"


# ---------------------------------------------------------------------------
# deriving the cover-sheet data
# ---------------------------------------------------------------------------
def _fill(target, key, value):
    if not clean(target.get(key)) and clean(value):
        target[key] = value


def previous_revision_cover(scan):
    """Cover-page fields from the newest lower revision of the same CALC#."""
    calc_dir = scan.get("calc_dir")
    rev_no = scan.get("rev_no", 0)
    if not calc_dir or not os.path.isdir(calc_dir):
        return {}
    best = None
    for name in os.listdir(calc_dir):
        full = os.path.join(calc_dir, name)
        m = pe.REV_RE.search(name)
        if not m or not os.path.isdir(full):
            continue
        num = int(m.group(1))
        if num >= rev_no:
            continue
        if best is None or num > best[0]:
            best = (num, full)
    if best is None:
        return {}

    base = best[1]
    for dirpath, dirnames, filenames in os.walk(base):
        depth = os.path.relpath(dirpath, base).count(os.sep)
        if depth > 1:
            dirnames[:] = []
            continue
        dirnames[:] = [d for d in dirnames if not d.startswith(".")]
        for name in sorted(filenames):
            low = name.lower()
            if low.endswith(".pdf") and "cover" in low:
                return pe.cover_fields(os.path.join(dirpath, name))
    return {}


def _sequence_from_text(text):
    m = re.search(r"SEQUENCE\s+([0-9]+(?:\s*(?:&|AND)\s*[0-9]+)*)", text or "", re.IGNORECASE)
    if not m:
        return ""
    return re.sub(r"\b0+(\d)", r"\1", clean(m.group(1)))


def derive_cover(scan, previous=None, info=None):
    """Cover fields: folder name -> previous revision -> transmittal -> job info."""
    previous = previous or {}
    info = info or {}
    cover = {k: v for k, v in (scan.get("cover") or {}).items() if v}

    # the title block of a calc PDF is the most reliable source for the job name/code
    header = pe.calc_header_fields(scan)
    for key in ("job_name", "ids_job_no"):
        _fill(cover, key, header.get(key, ""))
    if header.get("job_code") and tr.is_generic_code(cover.get("job_code")):
        cover["job_code"] = header["job_code"]
    _fill(cover, "job_code", header.get("job_code", ""))

    prev_cover = previous_revision_cover(scan)
    for key, value in prev_cover.items():
        _fill(cover, key, value)

    project = previous.get("project") or info.get("project") or ""
    if project:
        _fill(cover, "job_name", project.split(" - ", 1)[-1].strip())
        _fill(cover, "job_code", project.split(" - ", 1)[0].strip() if " - " in project else "")

    item = (previous.get("items") or [{}])[0] if previous.get("items") else {}
    item_desc = item.get("description", "")
    remarks = previous.get("remarks", "")
    _fill(cover, "sequence", _sequence_from_text(item_desc) or _sequence_from_text(remarks))
    if item_desc:
        stripped = re.sub(r"^\s*SEQUENCE\s+[0-9&\s]+", "", item_desc, flags=re.IGNORECASE).strip()
        _fill(cover, "description", stripped)

    for key, _label in COVER_FIELDS + [("logo", "Logo")]:
        _fill(cover, key, info.get(key, ""))
    _fill(cover, "logo", "IDS")
    # a new package is issued today: never carry the date of an older cover sheet
    cover["date"] = f"{datetime.now():%B %Y}".upper()
    _fill(cover, "description", DESCRIPTION_CHOICES[0])
    return cover


def derive_trans(scan, items, job_root, previous, info):
    return tr.build_data(scan, items, job_root, previous=previous, info=info)


# ---------------------------------------------------------------------------
# planned filler pages
# ---------------------------------------------------------------------------
def separator_title(group):
    return SEPARATOR_PHRASES.get((group or "").upper(), f"{(group or '').upper()} CONNECTION")


def _next_number_allocator(scan):
    """Next free filler number, never reusing 01 (cover) or 02 (contents)."""
    numbers = [pe.prefix_key(f["stem"])[0] for f in scan.get("fillers", [])]
    state = {"next": max([n for n in numbers if n < 9000], default=0) + 1}

    def take():
        value = max(state["next"], 3)
        state["next"] = value + 1
        return value

    return take


def plan_generated(scan, cover, toc_st):
    """Filler pages this package is missing and this tool can write itself."""
    out = []
    filler_dir = scan.get("filler_dir")
    if not filler_dir:
        return out
    logo = (cover.get("logo") or "IDS").upper()
    take = _next_number_allocator(scan)

    if not scan.get("cover_pdf"):
        name = f"01 Cover Page ({logo}).pdf"
        out.append({
            "kind": "cover", "label": "Cover page", "name": name,
            "path": os.path.join(filler_dir, name), "pages": 1,
            "detail": "generated from the cover fields",
        })

    if toc_st == "missing":
        name = f"02_Table_of_Contents_{logo}.pdf"
        out.append({
            "kind": "toc", "label": "Table of contents", "name": name,
            "path": os.path.join(filler_dir, name), "pages": None,
            "detail": "built after the separators are in place",
        })

    have = {(f.get("group"), f.get("kind")) for f in scan.get("fillers", [])
            if f.get("kind") in ("MAP", "CALC")}
    for group in sorted(scan.get("groups", {})):
        data = scan["groups"][group]
        for kind, suffix, category, bucket in (
            ("MAP", "Maps", "MAPS", data.get("maps") or []),
            ("CALC", "Calc", "CALCULATIONS", data.get("calcs") or []),
        ):
            if (group, kind) in have or not bucket:
                continue
            name = f"{take():02d} {group} {suffix} ({logo}).pdf"
            out.append({
                "kind": "separator", "label": f"{group} {suffix} separator",
                "name": name, "path": os.path.join(filler_dir, name),
                "title": separator_title(group), "category": category,
                "group": group, "pages": 1,
                "detail": f"{len(bucket)} {suffix.lower()} file(s) behind it",
            })
    return out


def cover_write_item(scan, cover):
    """The cover page write, used when the user asks to regenerate an existing one."""
    filler_dir = scan.get("filler_dir") or scan["root"]
    existing = scan.get("cover_pdf")
    name = os.path.basename(existing) if existing else f"01 Cover Page ({(cover.get('logo') or 'IDS').upper()}).pdf"
    return {"kind": "cover", "label": "Cover page", "name": name,
            "path": existing or os.path.join(filler_dir, name), "pages": 1,
            "detail": "regenerated from the cover fields"}


def toc_write_item(scan, cover):

    filler_dir = scan.get("filler_dir") or scan["root"]
    existing = pe.toc_filler(scan)
    logo = (cover.get("logo") or "IDS").upper()
    name = os.path.basename(existing["path"]) if existing else f"02_Table_of_Contents_{logo}.pdf"
    return {"kind": "toc", "label": "Table of contents", "name": name,
            "path": existing["path"] if existing else os.path.join(filler_dir, name),
            "pages": None, "detail": "rebuilt from the current files"}


# ---------------------------------------------------------------------------
# diagnosis
# ---------------------------------------------------------------------------
RISA_EXTS = (".r3d", ".rsa", ".ifc", ".r2d")


def _workflow_checks(scan, items, cover):
    """Rows (level, area, message) for rules from the Standard Workflow emails."""
    rows = []
    root = scan["root"]

    # RISA / IFC files must stay in the subfolders, never in the package or its main folder
    stray = []
    inner = os.path.join(root, scan["pkg_name"])
    for folder in (root, inner):
        try:
            for name in os.listdir(folder):
                if name.lower().endswith(RISA_EXTS):
                    stray.append(name)
        except OSError:
            pass
    if stray:
        rows.append(("error", "Workflow",
                     "RISA/IFC file(s) outside the subfolders: " + ", ".join(sorted(stray)[:4])
                     + " - move them into the '- subfolders' folder (never sent to the "
                       "fabricator or EOR)."))

    # 'RECORD SET' only for closed jobs; otherwise bump the REV number
    texts = [scan["pkg_name"]] + [f["name"] for f in scan.get("fillers", [])] \
        + [i["name"] for i in items] + [str(v) for v in cover.values() if v]
    if any(re.search(r"RECORD\s*SET", t, re.IGNORECASE) for t in texts):
        rows.append(("warn", "Workflow",
                     "'RECORD SET' is used - only valid for a closed job; before close "
                     "bump the REV number instead."))

    # calc log should sit with the package (updated whenever a package is built)
    try:
        has_log = any("calc log" in n.lower() for n in os.listdir(root))
    except OSError:
        has_log = True
    if not has_log:
        rows.append(("warn", "Workflow", "No CALC LOG file in the package folder."))
    rows.append(("info", "Workflow",
                 "After packaging: update the Calc Status Report and attach the calc log."))
    return rows


def _diagnose(scan, items, cover, trans_data, toc_st, toc_note, generated, code_flags=()):
    rows = []

    def add(level, area, message, blocks=None):
        rows.append({"level": level, "area": area, "message": message,
                     "blocks": list(blocks or [])})

    sub = scan.get("subfolders_root")
    if not sub or os.path.abspath(sub) == os.path.abspath(scan["root"]):
        add("error", "Structure",
            "No '<name> - subfolders' folder, so fillers and calcs cannot be told apart.",
            ["package", "cover", "separators", "toc"])
    if not scan.get("filler_dir"):
        add("error", "Structure", "No FILLER folder inside the package.",
            ["package", "cover", "separators", "toc"])
    if not scan.get("calcs_root"):
        add("error", "Structure", "No 'CALCS & MAPS' folder inside the package.",
            ["package", "separators", "toc"])
    if not scan.get("groups"):
        add("error", "Structure", "No group folders with PDFs (SC, BS, ...).",
            ["package", "separators", "toc"])

    have = {(f.get("group"), f.get("kind")) for f in scan.get("fillers", [])
            if f.get("kind") in ("MAP", "CALC")}
    for group in sorted(scan.get("groups", {})):
        data = scan["groups"][group]
        for kind, suffix, noun, bucket in (
            ("MAP", "Maps", "map", data.get("maps") or []),
            ("CALC", "Calc", "calc", data.get("calcs") or []),
        ):
            if (group, kind) in have:
                if not bucket:
                    add("warn", "Fillers",
                        f"The {group} {suffix} separator has no {noun} files behind it.")
                continue
            if not bucket:
                continue
            add("warn", "Fillers",
                f"No {group} {suffix} separator - {len(bucket)} {noun} file(s) would be "
                f"appended at the end of the package.", ["package"])

    for filler in scan.get("fillers", []):
        if filler.get("kind") not in ("MAP", "CALC"):
            continue
        group = filler.get("group")
        if group not in scan.get("groups", {}):
            add("error", "Fillers",
                f"Separator '{filler['stem']}' has no '{group}' folder to pull files from.",
                ["package"])

    unreadable = [f for f in scan.get("fillers", []) if not f.get("pages")]
    for bad in unreadable:
        add("error", "Fillers", f"'{bad['name']}' has no readable pages.", ["package"])
    for bad in items:
        if bad.get("kind") in ("MAP", "CALC") and not bad.get("pages"):
            add("error", "Calcs", f"'{bad['name']}' has no readable pages.", ["package"])

    # per-file findings: outdated code editions + verdict/summary-box failures,
    # grouped so one file's warnings sit together
    per_file, levels = {}, {}
    for flag in code_flags:
        pages = ", ".join(str(p) for p in flag["pages"][:8])
        more = "..." if len(flag["pages"]) > 8 else ""
        if flag.get("term"):
            text = f"'{flag['code']}' in {'summary box' if flag['code'] == 'Summary box' else 'RESULT line'}, p.{pages}{more}"
            level = "info" if flag["code"] == "Verify" else "warn"
        else:
            text = (f"{flag['code']}-{flag['year'] % 100:02d} quoted, p.{pages}{more} "
                    f"(older than ACI 318-19)")
            level = "warn"
        per_file.setdefault(flag["file"], []).append(text)
        if levels.get(flag["file"]) != "warn":
            levels[flag["file"]] = level
    for fname in sorted(per_file, key=str.lower):
        pad = " " * 14
        add(levels[fname], "Check text",
            fname + "".join(f"\n{pad}- {t}" for t in per_file[fname]))

    # standard-workflow checks (see Standard Workflow emails)
    for row in _workflow_checks(scan, items, cover):
        add(*row)

    # cover sheet
    optional = {"calc_reason"}
    missing = [label for key, label in COVER_FIELDS
               if key not in optional and not clean(cover.get(key))]
    if not scan.get("cover_pdf"):
        add("warn", "Cover", "No 01 Cover Page in the package - it will be generated.",
            ["cover"])
    if missing:
        add("warn", "Cover", "Cover sheet still needs: " + ", ".join(missing) + ".",
            ["cover", "package"])
    if not missing:
        add("ok", "Cover", f"{clean(cover.get('job_code'))} · {clean(cover.get('job_name'))} "
                           f"· CALC#{clean(cover.get('calc_no'))} · {clean(cover.get('date'))}")

    # table of contents
    if toc_st == "missing":
        add("warn", "Contents", "No 02 Table of Contents - it will be generated.", ["toc"])
    elif toc_st == "stale":
        add("warn", "Contents", toc_note, ["toc"])
    elif toc_st == "unknown":
        add("info", "Contents", toc_note)
    else:
        add("ok", "Contents", toc_note)

    # transmittal
    missing_t = [label for key, label in TRANS_FIELDS
                 if key not in ("trans_no", "date")
                 and not clean(trans_data.get(key))]
    if missing_t:
        add("warn", "Transmittal",
            "Transmittal still needs: " + ", ".join(missing_t) + ".",
            ["transmittal", "transmittal_pdf"])
    else:
        add("ok", "Transmittal",
            f"#{clean(trans_data.get('trans_no'))} · {clean(trans_data.get('project'))} "
            f"· {clean(trans_data.get('to_name'))}")

    if scan.get("transmittal"):
        add("info", "Transmittal",
            f"{os.path.basename(scan['transmittal'])} already exists for this revision.")

    rows.sort(key=lambda r: LEVEL_ORDER.get(r["level"], 9))
    return rows


# ---------------------------------------------------------------------------
# the report
# ---------------------------------------------------------------------------
def _defaults(scan, trans_data, job_root):
    pkg_dir = os.path.join(scan["root"], scan["pkg_name"])
    docx = os.path.join(scan["root"],
                        tr.suggest_filename(scan, job_root, trans_data.get("trans_no", "1")))
    return {
        "package": os.path.join(pkg_dir, scan["pkg_name"] + ".pdf"),
        "transmittal": docx,
        "transmittal_pdf": os.path.splitext(docx)[0] + ".pdf",
        "folder": pkg_dir,
        "transmittal_dir": scan["root"],
    }


def analyze(root, assets_dir=None, tools_dir=None, template_path=None):
    """Everything the Build screen needs for one package folder."""
    root = os.path.abspath(root)
    scan = pe.scan_package(root)
    items, _plan_warnings = pe.build_plan(scan)
    job_root = tr.job_root_from(root)

    prev_path, prev_no = tr.find_previous_transmittal(job_root)
    previous = {}
    if prev_path:
        try:
            from . import docx_engine
            previous = docx_engine.read_transmittal(prev_path)
        except Exception:
            previous = {}
    info = tr.load_job_info(job_root)

    cover = derive_cover(scan, previous, info)
    scan["cover"] = dict(cover)  # transmittal naming/prefill uses the completed cover
    trans_data = derive_trans(scan, items, job_root, previous, info)
    sections = pe.toc_sections(items)
    toc_st, toc_note = pe.toc_state(scan, sections)
    generated = plan_generated(scan, cover, toc_st)
    try:
        code_flags = pe.scan_code_editions(items, root)
    except Exception:
        code_flags = []
    inputs = _diagnose(scan, items, cover, trans_data, toc_st, toc_note, generated,
                       code_flags)

    report = {
        "root": root,
        "scan": scan,
        "items": items,
        "sections": sections,
        "cover": cover,
        "trans": trans_data,
        "previous": previous,
        "prev_path": prev_path,
        "prev_no": prev_no,
        "job_root": job_root,
        "toc_state": toc_st,
        "toc_note": toc_note,
        "generated": generated,
        "inputs": inputs,
        "code_flags": code_flags,
        "defaults": _defaults(scan, trans_data, job_root),
        "assets_dir": assets_dir,
        "tools_dir": tools_dir,
        "template_path": template_path,
        "template_ok": bool(template_path and os.path.exists(template_path)),
        "word_ok": bool(tools_dir and os.path.exists(
            os.path.join(tools_dir, "Convert-DocxToPdf.vbs"))),
        "summary": {
            "files": len(items),
            "pages": sum(i.get("pages") or 0 for i in items),
            "groups": sorted(scan.get("groups", {})),
            "fillers": len(scan.get("fillers", [])),
        },
    }
    return report


def quick_summary(folder):
    """Cheap header text for the folder picker (no PDF is opened)."""
    name = os.path.basename(os.path.abspath(folder))
    base = pe.REV_RE.sub("", name).strip()
    code, _sep, client = base.partition("_")
    logo = "IES" if re.search(r"\bIES\b", client) else "IDS"
    calc_m = pe.CALC_RE.search(base)
    rev_m = pe.REV_RE.search(name)
    rev = f"{int(rev_m.group(1)):02d}" if rev_m else "00"
    calc = f"{calc_m.group(1)}_REV{rev}" if calc_m else base

    sub = os.path.join(folder, f"{name} - subfolders")
    if not os.path.isdir(sub):
        sub = folder
    fillers = 0
    filler_dir = os.path.join(sub, "FILLER")
    if os.path.isdir(filler_dir):
        fillers = len([f for f in os.listdir(filler_dir) if f.lower().endswith(".pdf")])
    groups = 0
    calcs = os.path.join(sub, "CALCS & MAPS")
    if os.path.isdir(calcs):
        groups = len([d for d in os.listdir(calcs)
                      if os.path.isdir(os.path.join(calcs, d))])
    return {"job_code": code.strip(), "logo": logo, "calc_no": calc,
            "rev": rev, "fillers": fillers, "groups": groups, "name": name}


# ---------------------------------------------------------------------------
# output readiness
# ---------------------------------------------------------------------------
def output_state(report, key):
    """Return (state, note); state is ready / generate / blocked."""
    scan = report["scan"]
    kinds = {g["kind"] for g in report["generated"]}

    if key == "package":
        if not report["items"]:
            return "blocked", "nothing to merge"
        if any(not i.get("pages") for i in report["items"]):
            return "blocked", "unreadable files"
        note = f"{report['summary']['pages']} pages, {report['summary']['files']} files"
        if kinds:
            note += f" (+{len(kinds)} filler page(s) first)"
        return "ready", note

    if key == "cover":
        if "cover" in kinds:
            return "generate", "will be generated"
        if scan.get("cover_pdf"):
            return "ready", "exists (tick to regenerate)"
        return "blocked", "cannot generate"

    if key == "separators":
        if not scan.get("groups"):
            return "blocked", "no group folders"
        seps = [g for g in report["generated"] if g["kind"] == "separator"]
        if seps:
            return "generate", f"{len(seps)} missing separator(s)"
        return "ready", "nothing to add"

    if key == "toc":
        if report["toc_state"] == "missing":
            return "generate", "will be generated"
        if report["toc_state"] == "stale":
            return "generate", "out of date"
        if report["toc_state"] == "unknown":
            return "ready", "cannot tell - tick to rebuild"
        return "ready", "up to date"

    if key == "transmittal":
        if not report.get("template_ok", True):
            return "blocked", "template missing"
        return "ready", f"#{clean(report['trans'].get('trans_no'))}"

    if key == "transmittal_pdf":
        if not report.get("word_ok", True):
            return "blocked", "Microsoft Word not available"
        return "ready", "exported through Word"

    return "ready", ""


def default_choices(report):
    """What a fresh analysis suggests ticking."""
    choices = {key: False for key, _label in OUTPUTS}
    choices["package"] = bool(report["items"])
    choices["cover"] = "cover" in {g["kind"] for g in report["generated"]}
    choices["separators"] = any(g["kind"] == "separator" for g in report["generated"])
    choices["toc"] = report["toc_state"] in ("missing", "stale")
    choices["transmittal"] = True
    choices["transmittal_pdf"] = bool(report.get("word_ok", True))
    return choices


# ---------------------------------------------------------------------------
# writes
# ---------------------------------------------------------------------------
def backup_existing(path, log=None, dest_dir=None):
    """Move an existing filler into FILLER\\_previous before it is replaced."""
    if not path or not os.path.exists(path):
        return None
    folder = dest_dir or os.path.dirname(path)
    backup_dir = os.path.join(folder, BACKUP_DIRNAME)
    try:
        os.makedirs(backup_dir, exist_ok=True)
        stem, ext = os.path.splitext(os.path.basename(path))
        target = os.path.join(backup_dir, f"{stem}.{datetime.now():%Y%m%d-%H%M%S}{ext}")
        shutil.move(path, target)
        if log:
            log.write(f"backed up {path} -> {target}")
        return target
    except Exception as exc:
        if log:
            log.error(f"could not back up {path}: {exc}")
        raise


def plan_writes(report, choices):
    """Filler files this build will write, in order (TOC is added at run time)."""
    scan = report["scan"]
    generated = {(g["kind"], g.get("group")): g for g in report["generated"]}
    writes = []

    cover_missing = ("cover", None) in generated
    if choices.get("cover") or (choices.get("package") and cover_missing):
        item = generated.get(("cover", None)) or cover_write_item(scan, report["cover"])
        writes.append(dict(item, replaces=bool(scan.get("cover_pdf"))))

    if choices.get("separators") or choices.get("package"):
        for gen in report["generated"]:
            if gen["kind"] == "separator":
                writes.append(dict(gen, replaces=os.path.exists(gen["path"])))
    return writes


def want_toc(report, choices):
    return bool(choices.get("toc")) or (
        bool(choices.get("package")) and report["toc_state"] in ("missing", "stale"))


def plan_all_writes(report, choices):
    """Everything the build writes into the package, including the TOC."""
    writes = plan_writes(report, choices)
    if want_toc(report, choices):
        item = toc_write_item(report["scan"], report["cover"])
        writes.append(dict(item, replaces=bool(pe.toc_filler(report["scan"]))))
    return writes


def plan_outputs(report, choices, save_dir, trans_dir, names):
    """Every file the build will write: filler pages plus package and transmittal.

    Rows are dicts {label, path, replaces, kind}."""
    rows = [dict(w) for w in plan_all_writes(report, choices)]
    d = report["defaults"]
    if choices.get("package"):
        path = _target(names.get("package"), d["package"], save_dir)
        rows.append({"label": "Whole package PDF", "path": path, "kind": "package",
                     "replaces": os.path.exists(path)})
    docx = None
    if choices.get("transmittal") or choices.get("transmittal_pdf"):
        docx = _target(names.get("transmittal"), d["transmittal"], trans_dir)
    if choices.get("transmittal") and docx:
        rows.append({"label": "Transmittal .docx", "path": docx, "kind": "transmittal",
                     "replaces": os.path.exists(docx)})
    if choices.get("transmittal_pdf") and docx:
        name = names.get("transmittal_pdf")
        pdf = name if name and os.path.isabs(name) else os.path.join(
            os.path.dirname(docx), name or os.path.splitext(os.path.basename(docx))[0] + ".pdf")
        rows.append({"label": "Transmittal .pdf", "path": pdf, "kind": "transmittal_pdf",
                     "replaces": os.path.exists(pdf)})
    return rows


_GENERIC_LEAD = re.compile(r"^JOB(?=[_\s])", re.IGNORECASE)


def plan_job_rename(report):
    """Folders/files that still say the generic 'JOB' instead of the real job code.

    Returns (code, [(old, new), ...]) ordered deepest first, so the list can be
    applied in order. The list is empty when nothing needs renaming."""
    scan = report["scan"]
    code = (report["cover"].get("job_code") or "").strip().upper()
    root, pkg = scan["root"], scan["pkg_name"]
    if not code or tr.is_generic_code(code) or not _GENERIC_LEAD.match(pkg):
        return code, []

    def fix(name):
        return _GENERIC_LEAD.sub(code, name, count=1)

    new_pkg = fix(pkg)
    inner = os.path.join(root, pkg)
    pairs = []
    if os.path.isdir(inner):
        for f in sorted(os.listdir(inner)):
            if _GENERIC_LEAD.match(f):
                pairs.append((os.path.join(inner, f), os.path.join(inner, fix(f))))
    sub = os.path.join(root, f"{pkg} - subfolders")
    pairs.append((sub, os.path.join(root, f"{new_pkg} - subfolders")))
    pairs.append((inner, os.path.join(root, new_pkg)))
    calc_dir = os.path.dirname(root)
    pairs.append((root, os.path.join(calc_dir, new_pkg)))
    calc_name = os.path.basename(calc_dir)
    if _GENERIC_LEAD.match(calc_name):
        pairs.append((calc_dir, os.path.join(os.path.dirname(calc_dir), fix(calc_name))))
    return code, [(a, b) for a, b in pairs if os.path.exists(a) and not os.path.exists(b)]


def apply_job_rename(pairs, root, log=None):
    """Rename in order; returns where the package root (CALC#_REVxx folder) ended up."""
    mapping = []
    for old, new in pairs:
        for o, n in mapping:  # an earlier rename may have moved a parent
            if old.startswith(o + os.sep):
                old = n + old[len(o):]
                new = n + new[len(o):]
        os.rename(old, new)
        mapping.append((old, new))
        if log:
            log.write(f"renamed {old} -> {new}")
    for o, n in mapping:
        if root == o or root.startswith(o + os.sep):
            root = n + root[len(o):]
    return root


def _target(name, fallback, save_dir=None):
    """Resolve an output path: absolute name wins, else save_dir, else default."""
    if name and os.path.isabs(name):
        return name
    base = save_dir or os.path.dirname(fallback) or "."
    return os.path.join(base, name or os.path.basename(fallback))


def _write_filler(item, report, log):
    assets = report["assets_dir"] or ""
    if item["kind"] == "cover":
        engine.generate_cover_sheet(report["cover"], assets, item["path"])
    elif item["kind"] == "separator":
        engine.generate_separator(
            {"logo": (report["cover"].get("logo") or "IDS"),
             "title": item.get("title", ""),
             "category": item.get("category", "")},
            assets, item["path"])
    elif item["kind"] == "toc":
        engine.generate_toc(item["sections"], (report["cover"].get("logo") or "IDS"),
                            assets, item["path"])
    else:
        raise ValueError(f"unknown filler kind {item['kind']!r}")
    return item["path"]


def _export_pdf(docx_path, pdf_path, tools_dir, log):
    script = os.path.join(tools_dir or "", "Convert-DocxToPdf.vbs")
    if not os.path.exists(script):
        raise FileNotFoundError("Convert-DocxToPdf.vbs not found")
    proc = subprocess.run(["cscript", "//nologo", script, docx_path, pdf_path],
                          capture_output=True, text=True, timeout=300)
    if proc.returncode != 0 or not os.path.exists(pdf_path):
        raise RuntimeError((proc.stdout or proc.stderr or "Word could not export the file").strip())
    return pdf_path


def build(report, choices, save_dir=None, names=None, nested=False,
          progress=None, log=None, trans_data=None, cover_data=None, trans_dir=None):
    """Run the build. Returns a list of result dicts.

    Each result: {label, path, status: written/skipped/failed, detail}
    Failures are per-step; a failed transmittal does not lose the package PDF.
    """
    scan = report["scan"]
    root = scan["root"]
    names = names or {}
    save_dir = save_dir or report["defaults"]["folder"]
    trans_dir = trans_dir or report["defaults"]["transmittal_dir"]
    if cover_data:
        report["cover"] = cover_data
    if trans_data:
        report["trans"] = trans_data

    results = []

    def emit(label, path, status, detail=""):
        results.append({"label": label, "path": path, "status": status, "detail": detail})
        if progress:
            progress(label, status, detail)
        if log and status == "failed":
            log.error(f"{label} failed: {detail}")

    wrote_fillers = False

    def keep_old(path):
        """Move a replaced package/transmittal into the FILLER _previous folder (not beside it)."""
        if path and os.path.exists(path):
            backup_existing(path, log, dest_dir=scan.get("filler_dir") or os.path.dirname(path))

    # 1. cover + separators ---------------------------------------------------
    for item in plan_writes(report, choices):
        try:
            backup_existing(item["path"], log)
            _write_filler(item, report, log)
            wrote_fillers = True
            emit(item["label"], item["path"], "written",
                 "replaced the previous copy" if item.get("replaces") else "new file")
        except Exception as exc:
            emit(item["label"], item["path"], "failed", str(exc))

    # 2. re-scan so the plan (and the TOC) sees the new pages -----------------
    scan = pe.scan_package(root)
    items, _warnings = pe.build_plan(scan)
    report["scan"], report["items"] = scan, items

    # 3. table of contents ----------------------------------------------------
    want_toc = bool(choices.get("toc")) or (
        bool(choices.get("package")) and report["toc_state"] in ("missing", "stale"))
    if want_toc:
        try:
            sections = pe.toc_sections(items)
            if not sections:
                raise RuntimeError("no calc or map files to list")
            item = dict(toc_write_item(scan, report["cover"]), sections=sections)
            item["name"] = names.get("toc") or item["name"]
            item["path"] = os.path.join(scan.get("filler_dir") or root, item["name"])
            backup_existing(item["path"], log)
            _write_filler(item, report, log)
            pe.save_toc_signature(root, sections)
            wrote_fillers = True
            emit("Table of contents", item["path"], "written",
                 f"{len(sections)} sections")
        except Exception as exc:
            emit("Table of contents", "", "failed", str(exc))

    # 4. whole package --------------------------------------------------------
    if choices.get("package"):
        out = _target(names.get("package"), report["defaults"]["package"], save_dir)
        try:
            os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
            keep_old(out)
            pages, errors = pe.merge_package(items, out, nested=nested, log=log)
            if errors:
                detail = (f"{pages} pages, {len(errors)} file(s) skipped: "
                          + "; ".join(n for n, _e in errors[:4]))
                emit("Whole package PDF", out, "failed", detail)
            else:
                emit("Whole package PDF", out, "written", f"{pages} pages")
        except Exception as exc:
            emit("Whole package PDF", out, "failed", str(exc))

    # 5. transmittal ----------------------------------------------------------
    docx_path = None
    if choices.get("transmittal") or choices.get("transmittal_pdf"):
        docx_path = _target(names.get("transmittal"),
                            report["defaults"]["transmittal"], trans_dir)
        try:
            keep_old(docx_path)
            path, warnings = tr.generate(scan, report["trans"], report["job_root"],
                                         out_path=docx_path,
                                         template_path=report.get("template_path"))
            emit("Transmittal .docx", path, "written",
                 "; ".join(warnings) if warnings else "")
        except Exception as exc:
            docx_path = None
            emit("Transmittal .docx", docx_path or "", "failed", str(exc))

    if choices.get("transmittal_pdf") and docx_path:
        pdf_name = names.get("transmittal_pdf")
        pdf_path = (pdf_name if pdf_name and os.path.isabs(pdf_name) else os.path.join(
            os.path.dirname(docx_path),
            pdf_name or os.path.splitext(os.path.basename(docx_path))[0] + ".pdf"))
        try:
            keep_old(pdf_path)
            _export_pdf(docx_path, pdf_path, report.get("tools_dir"), log)
            emit("Transmittal .pdf", pdf_path, "written", "via Microsoft Word")
        except Exception as exc:
            emit("Transmittal .pdf", pdf_path, "failed", str(exc))

    return results


# ---------------------------------------------------------------------------
# CLI helpers
# ---------------------------------------------------------------------------
def format_report(report, choices=None):
    lines = []
    scan = report["scan"]
    lines.append(f"Package : {scan['root']}")
    lines.append(f"Files   : {report['summary']['files']} "
                 f"({report['summary']['pages']} pages), "
                 f"groups: {', '.join(report['summary']['groups']) or 'none'}")
    lines.append("")
    lines.append("Inputs")
    for row in report["inputs"]:
        mark = {"ok": "OK  ", "info": "INFO", "warn": "WARN", "error": "ERR "}[row["level"]]
        lines.append(f"  [{mark}] {row['area']:<12} {row['message']}")
    lines.append("")
    lines.append("Outputs")
    for key, label in OUTPUTS:
        state, note = output_state(report, key)
        lines.append(f"  [{state:<8}] {label:<20} {note}")
    writes = plan_all_writes(report, choices or default_choices(report))
    if writes:
        lines.append("")
        lines.append("Will write")
        for item in writes:
            action = "replace" if item.get("replaces") else "new"
            lines.append(f"  {action:<8} {item['label']:<22} {item['path']}")
    return "\n".join(lines)
