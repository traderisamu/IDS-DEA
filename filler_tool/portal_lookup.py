"""
portal_lookup.py
Job details from PortalPull's daily workbook (Budgets sheet), read-only.

PortalPull writes PortalPull_YYYY-MM-DD.xlsx into the shared DEA App folder. The
Filler tool reads the newest one to prefill the cover sheet and transmittal, so
nobody has to sign in to the portal here. Everything fails soft: no workbook or
no matching job just returns None.
"""
import glob
import logging
import os
import re

log = logging.getLogger("dea.filler.portal_lookup")

_FALLBACK_DIRS = (
    r"T:\Shared\Engineering\ENGG PHL\REPORTS\16 Manhour Report LEADERBOARD\DEA App",
)
_cache = {}  # (path, size, mtime) -> rows


def _candidate_dirs():
    dirs = []
    try:
        from client import local_settings as LS
        dirs.append(LS.get_shared_path())
    except Exception:
        pass
    try:
        from shared import constants as C
        dirs.append(C.DEFAULT_SHARED_PATH)
    except Exception:
        pass
    dirs.extend(_FALLBACK_DIRS)
    seen, out = set(), []
    for d in dirs:
        if d and d.lower() not in seen:
            seen.add(d.lower())
            out.append(d)
    return out


def latest_workbook():
    for folder in _candidate_dirs():
        try:
            names = sorted(glob.glob(os.path.join(folder, "PortalPull_????-??-??.xlsx")))
        except OSError:
            continue
        if names:
            return names[-1]
    return None


def _clean(value):
    if value is None:
        return ""
    text = re.sub(r"<br\s*/?>", " / ", str(value), flags=re.IGNORECASE)
    text = text.replace("&nbsp;", " ").replace("\xa0", " ")
    text = re.sub(r"\s*/\s*(?:/\s*)+", " / ", text)
    return re.sub(r"\s+", " ", text).strip(" /")


def _rows(path):
    st = os.stat(path)
    key = (path, st.st_size, int(st.st_mtime))
    if key in _cache:
        return _cache[key]
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb["Budgets"]
        it = ws.iter_rows(values_only=True)
        header = [str(h or "").strip() for h in next(it)]
        rows = [dict(zip(header, r)) for r in it if r and r[0]]
    finally:
        wb.close()
    _cache.clear()
    _cache[key] = rows
    return rows


def lookup(ids_job_no="", job_code=""):
    """Return {"source", "date", "cover": {...}, "trans": {...}} or None."""
    path = latest_workbook()
    if not path:
        log.info("no PortalPull workbook found")
        return None
    try:
        rows = _rows(path)
    except Exception as exc:
        log.warning("could not read %s: %s", path, exc)
        return None
    no = re.sub(r"\D", "", str(ids_job_no or ""))
    code = str(job_code or "").strip().upper()
    hit = next((r for r in rows if no and _clean(r.get("Job No")) == no), None)
    if hit is None and code:
        same = [r for r in rows if _clean(r.get("Job Code")).upper() == code]
        hit = same[0] if len(same) == 1 else None
    if hit is None:
        log.info("job %s / %s not in %s", no, code, os.path.basename(path))
        return None
    g = lambda k: _clean(hit.get(k))
    desc, jcode, cust, cust_no = g("Description"), g("Job Code"), g("Customer"), g("Customer Job #")
    m = re.search(r"(\d{4}-\d{2}-\d{2})", os.path.basename(path))
    return {
        "source": os.path.basename(path),
        "date": m.group(1) if m else "",
        "cover": {"job_code": jcode, "job_name": desc, "fabricator_name": cust,
                  "fabricator_job_no": cust_no, "ids_job_no": g("Job No")},
        "trans": {"project": f"{jcode} - {desc}" if jcode and desc else desc,
                  "project_no": cust_no, "to_name": cust, "attn": g("Fab PM")},
    }
