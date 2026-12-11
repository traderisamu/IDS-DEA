"""
transmittal.py
Works out what goes on a transmittal for a calc package, then hands the
field dict to docx_engine.fill_transmittal().

Prefill priority for the stable fields (user's choice):
    newest transmittal in the job  ->  per-job job-info.json  ->  derived/blank

Transmittal #, Date, Sheet No, Rev, Description and Remarks are always
derived fresh from the package. Everything is editable in the GUI before
generating, so these are suggestions, not commitments.
"""
import os
import re
import json
from datetime import datetime

from . import docx_engine

TRANS_RE = re.compile(r"TRANS\s*#\s*(\d+)", re.IGNORECASE)
JOB_FOLDER_RE = re.compile(r"^(\d{2})\s+(.+)$")
MONTHS = ["January", "February", "March", "April", "May", "June", "July",
          "August", "September", "October", "November", "December"]

GROUP_PHRASES = {
    "SC": "SHEAR",
    "BS": "BEAM SPLICE",
    "MC": "MOMENT",
    "VB": "VERTICAL BRACE",
    "SP": "SHEAR PLATE",
    "BM": "BEAM",
    "COL": "COLUMN",
    "BP": "BASE PLATE",
}


# ---------------------------------------------------------------------------
# job folder helpers
# ---------------------------------------------------------------------------
def job_root_from(path):
    """Walk up from a package folder to the '<YY> CODE-CLIENT' job folder."""
    cur = os.path.abspath(path)
    while True:
        name = os.path.basename(cur)
        if JOB_FOLDER_RE.match(name):
            return cur
        parent = os.path.dirname(cur)
        if parent == cur:
            return None
        cur = parent


def parse_job_folder(job_root):
    if not job_root:
        return {}
    m = JOB_FOLDER_RE.match(os.path.basename(job_root))
    if not m:
        return {}
    year, rest = m.group(1), m.group(2)
    parts = rest.split()
    return {
        "year": year,
        "code": parts[0] if parts else "",
        "client": " ".join(parts[1:]) if len(parts) > 1 else "",
        "folder": os.path.basename(job_root),
    }


def sent_calcs_root(job_root):
    if not job_root:
        return None
    try:
        for name in sorted(os.listdir(job_root)):
            p = os.path.join(job_root, name, "SENT CALCS")
            if name.upper().endswith("_CALCS") and os.path.isdir(p):
                return p
    except OSError:
        pass
    return job_root


def find_previous_transmittal(job_root):
    """Newest TRANS#NNN.docx anywhere in the job (bounded walk)."""
    root = sent_calcs_root(job_root)
    if not root:
        return None, -1
    best, best_path = -1, None
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if not d.startswith((".", "~$"))]
        for name in filenames:
            if not name.lower().endswith(".docx") or name.startswith("~$"):
                continue
            m = TRANS_RE.search(name)
            if m and int(m.group(1)) > best:
                best, best_path = int(m.group(1)), os.path.join(dirpath, name)
    return best_path, best


def next_trans_number(job_root):
    _, best = find_previous_transmittal(job_root)
    return (best + 1) if best >= 0 else 1


# ---------------------------------------------------------------------------
# per-job sidecar
# ---------------------------------------------------------------------------
def job_info_path(job_root):
    if not job_root:
        return None
    from . import package_engine
    return os.path.join(package_engine.sidecar_dir(job_root), "job-info.json")


def load_job_info(job_root):
    """Per-job defaults, kept per user (nothing is written into the job folder)."""
    if not job_root:
        return {}
    for path in (job_info_path(job_root),
                 os.path.join(job_root, ".filler", "job-info.json")):
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                continue
    return {}


def save_job_info(job_root, data):
    path = job_info_path(job_root)
    if not path:
        return None
    os.makedirs(os.path.dirname(path), exist_ok=True)
    keep = {k: data.get(k, "") for k in
            ("project", "project_no", "location", "to_name", "addr1", "addr2",
             "attn", "signer", "signer_title", "categories")}
    with open(path, "w", encoding="utf-8") as f:
        json.dump(keep, f, indent=2)
    return path


# ---------------------------------------------------------------------------
# field derivation
# ---------------------------------------------------------------------------
def date_text(dt=None):
    dt = dt or datetime.now()
    return f"{MONTHS[dt.month - 1]} {dt.day:02d}, {dt.year}"


def pad_sequence(seq):
    """'2 & 3' -> '02 & 03'; '1' -> '01'; '04' stays '04'."""
    if not seq:
        return ""
    def fix(m):
        return m.group(0).zfill(2)
    return re.sub(r"\b\d{1,2}\b", fix, str(seq)).strip()


def sequence_prefix(seq):
    s = pad_sequence(seq)
    return f"SEQUENCE {s} " if s else ""


def used_groups(items):
    """Group codes in plan order, e.g. ['SC', 'BS']."""
    out = []
    for it in items:
        g = it.get("group")
        if g and g not in out:
            out.append(g)
    return out


def remarks_text(sequence, groups, has_maps=True):
    """'SEQUENCE FEATURE STAIR CALCULATIONS' / 'SEQUENCE 02 SHEAR CONNECTION MAPS AND CALCULATIONS'.

    Only the known connection codes (SC, BS ...) add a '<phrase> CONNECTION';
    any other group name (STAIR) is already described by the sequence.
    """
    seq_up = (sequence or "").upper()
    phrases = [GROUP_PHRASES[g] for g in groups
               if g in GROUP_PHRASES and GROUP_PHRASES[g] not in seq_up]
    body = " AND ".join(phrases)
    if body:
        body = f"{body} CONNECTION"
    parts = [f"SEQUENCE {pad_sequence(sequence)}" if sequence else "", body,
             "MAPS AND CALCULATIONS" if has_maps else "CALCULATIONS"]
    return " ".join(p for p in parts if p).strip()


def description_text(sequence, description):
    desc = (description or "").strip()
    prefix = sequence_prefix(sequence)
    if not desc:
        return prefix.strip()
    if 0 < len(desc) <= 4 and "DESIGN" not in desc.upper():
        # leftover array marker such as 'A' -- ignore
        return prefix.strip()
    return f"{prefix}{desc}".strip()


def item_description(scan, items):
    cover = scan.get("cover", {})
    seq = cover.get("sequence", "")
    desc = cover.get("description", "")
    if not desc:
        # fall back to the package folder name: SPS_IDS CALC#003_REV00
        desc = "STEEL CONNECTION DESIGN"
    return description_text(seq, desc)


def build_data(scan, items=None, job_root=None, previous=None, info=None):
    """Assemble the transmittal field dict (all values are editable later)."""
    items = items or []
    cover = scan.get("cover", {})
    prev = previous or {}
    info = info or {}
    job = parse_job_folder(job_root)

    def pick(key, default=""):
        for source in (prev, info):
            val = (source or {}).get(key)
            if val:
                return val
        return default

    # a transmittal already sitting in this package is regenerated, not bumped
    existing = TRANS_RE.search(os.path.basename(scan.get("transmittal") or ""))
    trans_no = int(existing.group(1)) if existing else next_trans_number(job_root)
    groups = used_groups(items)
    sequence = cover.get("sequence", "")

    data = {
        "trans_no": f"{trans_no:03d}",
        "date": date_text(),
        "project_no": pick("project_no", cover.get("fabricator_job_no", "")),
        "project": pick("project", cover.get("job_name", "")),
        "location": pick("location", ""),
        "to_name": pick("to_name", ""),
        "addr1": pick("addr1", ""),
        "addr2": pick("addr2", ""),
        "attn": pick("attn", ""),
        "categories": pick("categories", ["Calculations"]),
        "status": prev.get("status") or ["For Approval"],
        "items": [{
            "copies": "1",
            "sheet": scan.get("sheet_no", scan.get("pkg_name", "")),
            "rev": scan.get("rev", "0"),
            "description": item_description(scan, items),
        }],
        "remarks": remarks_text(
            sequence, groups, has_maps=any(i.get("kind") == "MAP" for i in items)),
        "signer": pick("signer", ""),
        "signer_title": pick("signer_title", "Project Manager"),
    }
    if not data["remarks"]:
        data["remarks"] = "CALCULATIONS"
    return data


def suggest_filename(scan, job_root, trans_no):
    prefix = ""
    cover = scan.get("cover", {})
    ids_no = cover.get("ids_job_no", "")
    if ids_no:
        prefix = f"{ids_no}_"
    job = parse_job_folder(job_root)
    # the sheet prefix (SPS in 'SPS_IDS CALC#003') wins over the job folder
    # code ('SPS-ASD15'), matching files like 262645_SPS_TRANS#013.docx
    code = _pkg_code(scan.get("pkg_name", ""))
    if is_generic_code(code):
        code = cover.get("job_code") or job.get("code") or "JOB"
    m = re.search(r"\d+", str(trans_no))
    num = f"{int(m.group(0)):03d}" if m else str(trans_no)
    return f"{prefix}{code}_TRANS#{num}.docx"


def _pkg_code(pkg_name):
    """SPS_IDS CALC#003_REV00 -> SPS"""
    return (pkg_name.split("_")[0] or "JOB").upper()


def is_generic_code(code):
    return (code or "").strip().upper() in ("", "JOB", "JOBCODE", "JOB CODE", "XXX")


# ---------------------------------------------------------------------------
# generate
# ---------------------------------------------------------------------------
def generate(scan, data, job_root=None, out_path=None, template_path=None):
    """Write the transmittal .docx. Returns (out_path, warnings)."""
    if template_path is None:
        template_path = _default_template()
    out_path = out_path or os.path.join(
        scan["root"], suggest_filename(scan, job_root, data.get("trans_no", "1")))
    path, warnings = docx_engine.fill_transmittal(template_path, data, out_path)
    if job_root:
        save_job_info(job_root, data)
    return path, warnings


def _default_template():
    here = os.path.dirname(os.path.abspath(__file__))
    for base in (here, os.path.dirname(here)):
        cand = os.path.join(base, "templates", "transmittal_template.docx")
        if os.path.exists(cand):
            return cand
    import sys
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        cand = os.path.join(meipass, "templates", "transmittal_template.docx")
        if os.path.exists(cand):
            return cand
    raise FileNotFoundError("templates/transmittal_template.docx not found")
