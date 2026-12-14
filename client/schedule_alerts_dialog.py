"""Schedule alerts - calcs coming due, overdue, or whose EST date moved, for the jobs you handle.

Data comes from schedule_alerts.json, written by PortalPull's daily run into the shared DEA App folder.
  * The handler is the name(s) in the portal's EPM column for the job (several names are split on "/").
  * Handler's own EPM is looked up in the DEA config: an employee's Team is the first name of that
    team's EPM, so you also see your team's jobs when your name or Outlook keywords include that team.
  * Overdue shows only calcs with no % Complete yet. No-calc areas for ABM, embeds, anchor bolts,
    lintels and the paint-coded model are never alerted.
  * Struc vs misc: see item_kind(). Each calc goes only to the handler whose DEA_Config Scope covers it
    (struc / misc; both, dco and blank cover everything); unclear items go to every handler.
Read-only: nothing here changes the portal or the shared files.
"""
import datetime as dt
import html
import json
import logging
import os
import re
import tkinter as tk
from tkinter import ttk

from client import local_settings as LS
from client.experimental import experimental_banner

log = logging.getLogger("dea.schedule_alerts")

FILE_NAME = "schedule_alerts.json"
SOON_DAYS = 7
STALE_DAYS = 2
# When the portal's handler(s) don't cover an item's struc/misc scope, the portal may be missing the
# right handler, so this person is alerted too.
ESCALATE_TO = "Mikael Oliver Umali"


# ---------------------------------------------------------------- data
def load_alerts(shared_path):
    """Return the parsed alerts file, or None when it is missing/unreadable."""
    try:
        with open(os.path.join(shared_path, FILE_NAME), encoding="utf-8") as fh:
            data = json.load(fh)
    except Exception as exc:
        log.info("schedule alerts not available: %s", exc)
        return None
    data["_filled_seqs"], data["_no_misc_jobs"], data["_submitted"] = workbook_facts(shared_path)
    return data


# ---------------------------------------------------------------- filled-out sequences (from the workbook)
# schedule_alerts.json only lists calcs that are still open, so a sequence whose calc was already
# submitted is missing from it - and its repeated, empty 'Seq. 4M' area row then looks like work to do.
# The same-day PortalPull workbook ('Calc Submittals' sheet) still has the filled-out row; read it
# (read-only, cached locally by file name + size + mtime) to know which job + sequence is covered.
_WB_SHEET = "Calc Submittals"
_filled_cache = {}


def _latest_workbook(shared_path):
    try:
        names = sorted(n for n in os.listdir(shared_path)
                       if re.fullmatch(r"PortalPull_\d{4}-\d{2}-\d{2}\.xlsx", n))
    except OSError:
        return None
    return os.path.join(shared_path, names[-1]) if names else None


def _local_cache_path():
    try:
        from shared.pathutils import local_app_dir
        return os.path.join(local_app_dir(), "schedule_filled_seqs.json")
    except Exception:
        return None


def _no_misc_budget_jobs(wb):
    """Jobs whose Budgets row has 0 hours for BOTH Eng Bid Est M and Eng CD M: no misc engineering
    was sold, so nothing misc is due on them."""
    out = set()
    ws = wb["Budgets"]
    col = None
    for row in ws.iter_rows(values_only=True):
        if col is None:
            names = [str(c or "").strip() for c in row]
            need = ("Job No", "Job Code", "Eng Bid Est M", "Eng CD M")
            if set(need) <= set(names):
                col = {k: names.index(k) for k in need}
            continue
        def hrs(key):
            try:
                return float(row[col[key]] or 0)
            except (TypeError, ValueError):
                return None
        bid, cd = hrs("Eng Bid Est M"), hrs("Eng CD M")
        if bid == 0 and cd == 0:
            out.add("%s-%s" % (str(row[col["Job No"]] or "").strip(), str(row[col["Job Code"]] or "").strip()))
    return out


def workbook_facts(shared_path):
    """(filled, no_misc, submitted) from the latest PortalPull workbook: `filled` = {(job, seq token)}
    for every job + sequence with a real calc filled out (submitted or not); `no_misc` = jobs with 0
    misc Bid/CD hours; `submitted` = already-submitted calc rows (alert-item dicts) whose EST date is
    not yet past - schedule_alerts.json leaves those out, but they should still show as due soon so
    someone can check they really are done. Empty when the workbook cannot be read."""
    path = _latest_workbook(shared_path)
    if not path:
        return set(), set(), []
    try:
        st = os.stat(path)
    except OSError:
        return set(), set(), []
    stamp = "%s|%d|%d|v4" % (os.path.basename(path), st.st_size, int(st.st_mtime))
    if _filled_cache.get("stamp") == stamp:
        return _filled_cache["seqs"], _filled_cache["no_misc"], _filled_cache["submitted"]
    cache_file = _local_cache_path()
    if cache_file:
        try:
            with open(cache_file, encoding="utf-8") as fh:
                cached = json.load(fh)
            if cached.get("stamp") == stamp:
                seqs = {tuple(x) for x in cached.get("seqs", [])}
                no_misc = set(cached.get("no_misc", []))
                submitted = list(cached.get("submitted", []))
                _filled_cache.update(stamp=stamp, seqs=seqs, no_misc=no_misc, submitted=submitted)
                return seqs, no_misc, submitted
        except Exception:
            pass
    seqs, no_misc, submitted, seen_sub = set(), set(), [], set()
    today_iso = dt.date.today().isoformat()
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb[_WB_SHEET]
            col = None
            for row in ws.iter_rows(values_only=True):
                if col is None:
                    names = [str(c or "").strip() for c in row]
                    if {"Job No", "Job Code", "Seq", "Calc"} <= set(names):
                        col = {k: names.index(k) for k in ("Job No", "Job Code", "Seq", "Calc")}
                        for k in ("Description", "Job Status", "EPM", "Area", "EST Date from SR",
                                  "% Complete", "Submitted?", "Actual Submittal"):
                            if k in names:
                                col[k] = names.index(k)
                    continue
                calc = str(row[col["Calc"]] or "").strip()
                # an explicit 'NO CALC' entry counts as filled out too: the handler answered for that sequence
                if not calc or calc.lower() == "(no calc listed)" or calc.upper().startswith("REFER TO"):
                    continue
                job = "%s-%s" % (str(row[col["Job No"]] or "").strip(), str(row[col["Job Code"]] or "").strip())
                for tok in seq_tokens(row[col["Seq"]]):
                    seqs.add((job, tok))
                try:
                    sub = _submitted_item(row, col, job, calc, today_iso)
                except Exception:
                    sub = None
                if sub and sub["key"] not in seen_sub:  # the sheet repeats some rows
                    seen_sub.add(sub["key"])
                    submitted.append(sub)
            try:
                no_misc = _no_misc_budget_jobs(wb)
            except Exception:
                log.exception("could not read misc budgets")
        finally:
            wb.close()
    except Exception:
        log.exception("could not read the workbook facts from %s", path)
        return set(), set(), []
    log.info("workbook facts: %d filled sequences, %d jobs without misc hours (%s)",
             len(seqs), len(no_misc), os.path.basename(path))
    _filled_cache.update(stamp=stamp, seqs=seqs, no_misc=no_misc, submitted=submitted)
    if cache_file:
        try:
            with open(cache_file, "w", encoding="utf-8") as fh:
                json.dump({"stamp": stamp, "seqs": sorted(seqs), "no_misc": sorted(no_misc),
                           "submitted": submitted}, fh)
        except OSError:
            pass
    return seqs, no_misc, submitted


def _iso(value):
    if isinstance(value, dt.datetime):
        return value.date().isoformat()
    if isinstance(value, dt.date):
        return value.isoformat()
    text = str(value or "").strip()[:10]
    try:
        return dt.date.fromisoformat(text).isoformat()
    except ValueError:
        return None


def _submitted_item(row, col, job, calc, today_iso):
    """Alert-item dict for a submitted calc row whose EST date is today or later, else None."""
    def get(k):
        i = col.get(k)
        return row[i] if i is not None and i < len(row) else None
    actual = _iso(get("Actual Submittal"))
    if str(get("Submitted?") or "").strip().lower() != "yes" and not actual:
        return None
    if marked_no_calc(calc):
        return None
    est = _iso(get("EST Date from SR"))
    if not est or est < today_iso:
        return None  # past EST: already done, never shown as overdue
    area = str(get("Area") or "").strip()
    seq = str(get("Seq") or "").strip()
    pct = get("% Complete")
    return {"key": "%s|%s|%s|%s|submitted" % (job, area, seq, calc), "job": job,
            "description": str(get("Description") or "").strip(),
            "status": str(get("Job Status") or "").strip(), "epm": str(get("EPM") or "").strip(),
            "area": area, "seq": seq, "calc": calc, "est": est,
            "pct_complete": pct if isinstance(pct, (int, float)) else None,
            "submitted": True, "actual_submittal": actual, "no_calc": False, "change": ""}


def _tokens(name):
    return {t for t in re.split(r"[^a-z0-9]+", html.unescape(str(name)).casefold()) if t and t != "nbsp"}


def split_people(field):
    """'Abegail Lara Pamatmat / John Luer Suaiso' -> ['Abegail Lara Pamatmat', 'John Luer Suaiso']"""
    text = html.unescape(str(field or "")).replace("\xa0", " ")
    if text.strip().casefold() in ("n/a", "na", "none", "tbd", "-"):
        return []  # 'N/A' must not become the two handlers 'N' and 'A'
    return [p.strip() for p in re.split(r"[/&;,]", text) if p.strip() and p.strip().casefold() != "nbsp"]


def same_person(portal_name, dea_name):
    a, b = _tokens(portal_name), _tokens(dea_name)
    if not a or not b:
        return False
    if a == b:
        return True
    small, big = (a, b) if len(a) <= len(b) else (b, a)
    return len(small) >= 2 and small <= big


def teams_led_by(me, employees, keywords_by_employee):
    """Teams (first-name labels in the config's Team column) whose EPM is this person."""
    mine = _tokens(me)
    for kw in keywords_by_employee.get(me, []):
        mine |= _tokens(kw)
    teams = {t for _n, t in employees if t}
    return {t for t in teams if _tokens(t) and _tokens(t) <= mine}


def _pct(item):
    try:
        return float(item.get("pct_complete"))
    except (TypeError, ValueError):
        return 0.0


# Two different things in the Calc column:
#  * "(no calc listed)" - written by PortalPull when the portal Description is completely blank:
#    nobody has answered yet (shown only with 'Include areas with no calc listed').
#  * a handler's explicit answer that no calc is needed - "NO CALC", "No Calcs", "No Calculations",
#    "No special connection calc", "NO STRUCT CALC", "No required calc", "N/A", "NA (FULLY DESIGNED)",
#    "No Structural Eng'g Scope" ... - never alerted, and it counts as filling out that sequence.
NO_CALC_LISTED = "(no calc listed)"
_NO_CALC_TEXT = re.compile(
    r"\bno\s+(?:[\w'.]+\s+){0,2}calc"            # no calc / no struct calc / no special connection calc
    r"|\bno\s+special\s+connections?"
    r"|\bno\s+structural\s+eng"
    r"|^\s*n\s*/?\s*a\b",                         # N/A, NA, na, N/A (Railings)
    re.IGNORECASE)


def is_listed_blank(item):
    """Blank portal Description (PortalPull wrote '(no calc listed)')."""
    return str(item.get("calc") or "").strip().lower() == NO_CALC_LISTED


def marked_no_calc(calc):
    """True for an explicit 'no calc needed' answer; False for '(no calc listed)' and for real calcs."""
    text = str(calc or "").strip()
    return bool(text) and text.lower() != NO_CALC_LISTED and bool(_NO_CALC_TEXT.search(text))


def is_no_calc(item):
    """Either kind: blank (no calc listed) or explicitly marked no calc."""
    return bool(item.get("no_calc")) or is_listed_blank(item) or marked_no_calc(item.get("calc"))


def remark_for(item, tags):
    """What the handler should do about an overdue calc (the Remarks column)."""
    if item.get("submitted"):
        when = item.get("actual_submittal")
        return ("Submitted %s - check it is 100%% done." % when) if when else "Submitted - check it is 100% done."
    if "overdue" not in tags:
        return ""
    if _pct(item) >= 100:
        return "100% complete - enter the Actual Date of Submittal in the portal."
    return "Send the calcs to detailing and US."


# Areas with no calc listed that are not calcs at all (nothing to submit), so never alert on them.
_SKIP_NO_CALC = re.compile(r"\b(abm|embeds?|anchor\s*bolts?|lintels?|paint\s*coded\s*model)\b", re.IGNORECASE)


def classify(item, today, soon_days=SOON_DAYS):
    """Alert tags for one item, most urgent first: overdue / soon / new / moved."""
    tags = []
    try:
        est = dt.date.fromisoformat(item["est"])
    except (KeyError, ValueError, TypeError):
        return tags, None
    days = (est - today).days
    if days < 0:
        tags.append("overdue")
    elif days <= soon_days:
        tags.append("soon")
    if item.get("change") in ("new", "moved"):
        tags.append(item["change"])
    return tags, days


_MISC_SEQ = re.compile(r"^\s*\d+\s*M\s*$", re.IGNORECASE)
_STRUC_SEQ = re.compile(r"^\s*\d+\s*$")


def seq_kind(seq):
    """'01M' -> 'misc', '01' -> 'struc', anything else -> None (unclear)."""
    text = str(seq or "")
    if _MISC_SEQ.match(text):
        return "misc"
    if _STRUC_SEQ.match(text):
        return "struc"
    return None


def split_jobs(items):
    """Jobs whose sequences clearly include both struc (01) and misc (01M)."""
    kinds = {}
    for item in items:
        k = seq_kind(item.get("seq"))
        if k:
            kinds.setdefault(item.get("job"), set()).add(k)
    return {job for job, ks in kinds.items() if ks == {"struc", "misc"}}


# Steel items that are almost always miscellaneous scope, whatever the sequence says.
_MISC_WORDS = re.compile(r"\b(gates?|stair\w*|railings?|(?:hand\s?)?rails?|ladders?)\b", re.IGNORECASE)


_MISC_AREA = re.compile(r"\bmisc(ellaneous)?\b", re.IGNORECASE)
_STRUC_AREA = re.compile(r"\b(main\s+steel|main\s+structure|structural(\s+steel)?)\b", re.IGNORECASE)


def item_kind(item, split=None):
    """Order: gate/stair/railing/rail/ladder or a 'Miscellaneous' area => misc; a 'Main Steel' / 'Main
    Structure' / 'Structural Steel' area => struc; a sequence ending in M => misc; a plain digit
    sequence => struc ONLY on a job that has both 01 and 01M. Anything else (elevator steel, bridge,
    high roof framing...) is unclear, so None = both teams."""
    area = str(item.get("area") or "")
    text = " ".join(str(item.get(k) or "") for k in ("area", "description", "calc"))
    if _MISC_WORDS.search(text) or _MISC_AREA.search(area):
        return "misc"
    if _STRUC_AREA.search(area):
        return "struc"
    kind = seq_kind(item.get("seq"))
    if kind == "struc" and item.get("job") not in (split or ()):
        return None
    return kind


_SEQ_SPLIT = re.compile(r"\s*(?:&|,|/|\band\b)\s*", re.IGNORECASE)


def seq_tokens(seq):
    """'4M & 5M' -> {'4M', '5M'}; '4M' -> {'4M'} (case/space-insensitive; leading 'Seq.' dropped)."""
    text = re.sub(r"^\s*seq\.?\s*", "", str(seq or ""), flags=re.IGNORECASE)
    return {re.sub(r"\s+", "", t).upper() for t in _SEQ_SPLIT.split(text) if t.strip()}


def drop_repeated_empty_areas(items, filled=None):
    """The portal repeats a sequence ('Seq. 4M' listed twice): one row has the calc filled out, the other
    is empty. Filling out one covers the sequence, so drop empty (no-calc) rows whose job + sequence has a
    calc anywhere - in this file or in the workbook (`filled`, where submitted calcs still appear)."""
    covered = set(filled or ())
    filled_out = [i for i in items
                  if not is_no_calc(i) or marked_no_calc(i.get("calc"))]  # explicit NO CALC = answered
    covered |= {(i.get("job"), t) for i in filled_out for t in seq_tokens(i.get("seq"))}
    return [i for i in items
            if not (is_no_calc(i) and any((i.get("job"), t) in covered for t in seq_tokens(i.get("seq"))))]


def share_repeated_sequences(items):
    """Sequences repeat across rows of one job (e.g. 'Seq. 4M' and 'Seq. 4M & 5M'), but the portal
    often has only one of them filled out. Copy est / calc / % complete onto sibling rows that are
    blank, so filling out one covers all rows sharing a sequence."""
    donors = {}
    for it in items:
        if it.get("est"):
            for tok in seq_tokens(it.get("seq")):
                donors.setdefault((it.get("job"), tok), it)
    out = []
    for it in items:
        if not it.get("est"):
            donor = next((donors[(it.get("job"), t)] for t in sorted(seq_tokens(it.get("seq")))
                          if (it.get("job"), t) in donors), None)
            if donor:
                it = dict(it)
                for k in ("est", "pct_complete"):
                    if it.get(k) in (None, ""):
                        it[k] = donor.get(k)
                if not it.get("calc") or it.get("no_calc"):
                    it["calc"], it["no_calc"] = donor.get("calc"), donor.get("no_calc", False)
                it["shared_from"] = donor.get("seq")
        out.append(it)
    return out


def covers(scope, kind):
    return kind is None or scope not in ("struc", "misc") or scope == kind


def select_items(data, me, employees, keywords_by_employee, today=None, include_no_calc=False, view=None,
                 scopes=None):
    """Items for `me` (own jobs) and for the teams they lead, each with tags/days/handlers/scope.
    `view` only widens what is BROWSED: None = mine + my team, ("all",), ("team", T) or ("person", name).
    Returns (rows, leads_a_team)."""
    today = today or dt.date.today()
    led = teams_led_by(me, employees, keywords_by_employee)
    team_members = [n for n, t in employees if t in led and n != me]
    browse_all = bool(view) and view[0] == "all"
    browse_people = []
    if view and view[0] == "team":
        browse_people = [n for n, t in employees if t == view[1]]
    elif view and view[0] == "person":
        browse_people = [view[1]]
    scopes = scopes or {}
    names = [n for n, _t in employees]
    items_all = share_repeated_sequences(drop_repeated_empty_areas((data or {}).get("items", []),
                                                                       (data or {}).get("_filled_seqs")))
    items_all = items_all + list((data or {}).get("_submitted") or [])
    split = split_jobs(items_all)
    no_misc = (data or {}).get("_no_misc_jobs") or set()
    out = []
    seen = set()
    for item in items_all:
        ident = item.get("key") or (item.get("job"), item.get("area"), item.get("seq"), item.get("calc"))
        if ident in seen:  # the portal export lists many areas twice
            continue
        seen.add(ident)
        if marked_no_calc(item.get("calc")):
            continue  # explicitly marked 'NO CALC' / 'No Calcs' in the portal: nothing to submit, never alert
        if is_no_calc(item) and (not include_no_calc or _SKIP_NO_CALC.search(str(item.get("area") or ""))):
            continue
        kind = item_kind(item, split)
        handlers = split_people(item.get("epm"))
        if kind:
            fitting = []
            for h in handlers:
                dea = next((n for n in names if same_person(h, n)), None)
                if covers(scopes.get(dea, "") if dea else "", kind):
                    fitting.append(h)
            unmatched = bool(handlers) and not fitting
            handlers = fitting or handlers  # nobody's scope fits: keep everyone rather than drop it
            if unmatched and not any(same_person(h, ESCALATE_TO) for h in handlers):
                handlers = handlers + [ESCALATE_TO]  # the portal may be missing the struc/misc handler
        else:
            unmatched = False
        if item.get("job") in no_misc:
            # 0 misc Bid / CD hours were allocated: nothing misc is due, so misc work and misc handlers drop out
            if kind == "misc":
                continue
            handlers = [h for h in handlers if not any(
                same_person(h, n) and scopes.get(n, "") == "misc" for n in names)]
            if not handlers:
                continue
        tags, days = classify(item, today)
        if item.get("submitted"):
            # already submitted: only worth a look while still due soon, never overdue / new / moved
            tags = ["soon"] if "soon" in tags else []
        if not tags:
            continue
        for h in handlers or [""]:  # one row per handler, so two-person jobs are not crowded into one cell
            is_mine = bool(h) and same_person(h, me)
            is_team = (not is_mine) and any(same_person(h, m) for m in team_members)
            if view:
                if not (browse_all or is_mine or any(same_person(h, m) for m in browse_people)):
                    continue
            elif not (is_mine or is_team):
                continue
            row = dict(item)
            row.update(tags=tags, days=days, handlers=h, kind=kind, unmatched=unmatched,
                       remark=remark_for(item, tags),
                       scope="mine" if is_mine else ("team" if is_team else "other"))
            out.append(row)
    rank = {"overdue": 0, "soon": 1, "new": 2, "moved": 2}
    out.sort(key=lambda r: (rank[r["tags"][0]], r["days"] if r["days"] is not None else 9999, r["job"]))
    return out, bool(led)


def summary(rows):
    return {k: sum(1 for r in rows if k in r["tags"]) for k in ("overdue", "soon", "new", "moved")}


# ---------------------------------------------------------------- window
class ScheduleAlertsDialog(tk.Toplevel):
    VIEW_DEFAULT = "My jobs and my team"
    COLS = (("handler", "Handler", 190, True), ("job", "Job", 95, False),
            ("area", "Area / Seq", 240, True), ("type", "Type", 60, False), ("calc", "Calc", 160, True),
            ("est", "EST date", 85, False), ("days", "Days", 55, False), ("pct", "% Complete", 85, False),
            ("alert", "Alert", 170, True), ("remark", "Remarks", 420, True))

    def __init__(self, parent, employee_name, cfg, shared_path):
        super().__init__(parent)
        self.title("Schedule Alerts")
        self.geometry("1480x660")
        self.minsize(900, 400)
        self.transient(parent)
        self.employee_name, self.cfg, self.shared_path = employee_name, cfg, shared_path
        self.data = load_alerts(shared_path)
        self.show_team = tk.BooleanVar(value=True)
        self.show_nocalc = tk.BooleanVar(value=False)
        self.only = tk.StringVar(value="All alerts")
        self.view = tk.StringVar(value=self.VIEW_DEFAULT)
        self._views = {self.VIEW_DEFAULT: None, "Everyone": ("all",)}
        for team in sorted({t for _n, t in cfg.employees if t}):
            self._views["Team: " + team] = ("team", team)
        for name in sorted(n for n, _t in cfg.employees):
            self._views[name] = ("person", name)
        self._build()
        self.refresh()

    def _build(self):
        top = ttk.Frame(self, padding=(10, 8, 10, 2))
        top.pack(fill="x")
        self.head = ttk.Label(top, font=("Arial", 11, "bold"))
        self.head.pack(anchor="w")
        self.sub = ttk.Label(top, font=("Arial", 8), foreground="#888")
        self.sub.pack(anchor="w")
        experimental_banner(top, "Schedule alerts can be incomplete or wrong. Check the portal "
                                 "before acting on them.", wraplength=1100).pack(fill="x", pady=(4, 0))
        bar = ttk.Frame(self, padding=(10, 4))
        bar.pack(fill="x")
        ttk.Label(bar, text="View:").pack(side="left")
        vcombo = ttk.Combobox(bar, textvariable=self.view, state="readonly", width=26, values=list(self._views))
        vcombo.pack(side="left", padx=(4, 12))
        vcombo.bind("<<ComboboxSelected>>", lambda _e: self.refresh())
        ttk.Label(bar, text="Show:").pack(side="left")
        combo = ttk.Combobox(bar, textvariable=self.only, state="readonly", width=16,
                             values=("All alerts", "Overdue", "Due soon", "New / moved"))
        combo.pack(side="left", padx=(4, 12))
        combo.bind("<<ComboboxSelected>>", lambda _e: self.refresh())
        self.team_cb = ttk.Checkbutton(bar, text="My team's jobs", variable=self.show_team, command=self.refresh)
        self.team_cb.pack(side="left", padx=(0, 12))
        ttk.Checkbutton(bar, text="Include areas with no calc listed", variable=self.show_nocalc,
                        command=self.refresh).pack(side="left")
        ttk.Button(bar, text="Reload", command=self.reload).pack(side="right")
        ttk.Label(bar, text="Click a heading to sort  ·  Shift+click to add a 2nd / 3rd sort column",
                  font=("Arial", 8), foreground="#888").pack(side="right", padx=(0, 12))

        frame = ttk.Frame(self)
        frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.tree = ttk.Treeview(frame, columns=[c[0] for c in self.COLS], show="headings")
        self._sort = []  # up to MAX_SORT (column key, reverse) pairs, most important first
        for key, label, width, stretch in self.COLS:
            self.tree.heading(key, text=label, command=lambda k=key: self._sort_by(k))
            self.tree.column(key, width=width, minwidth=40, stretch=False,
                             anchor="center" if key in ("type", "days", "pct", "est") else "w")
        self.tree.bind("<Shift-Button-1>", self._on_shift_heading)
        sb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=sb.set, xscrollcommand=hsb.set)
        hsb.pack(side="bottom", fill="x")
        sb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.tag_configure("overdue", background="#fde2e2")
        self.tree.tag_configure("soon", background="#fff2cc")
        self.tree.tag_configure("changed", background="#e1ecfb")

    def reload(self):
        self.data = load_alerts(self.shared_path)
        self.refresh()

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        if not self.data:
            self.head.config(text="No schedule data yet")
            self.sub.config(text="PortalPull's daily run has not written schedule_alerts.json to the shared "
                                 "DEA App folder.")
            return
        rows, leads = select_items(self.data, self.employee_name, self.cfg.employees,
                                   self.cfg.employee_outlook_keywords, include_no_calc=self.show_nocalc.get(),
                                   view=self._views.get(self.view.get()),
                                   scopes=getattr(self.cfg, "employee_scope", {}))
        browsing = self._views.get(self.view.get()) is not None
        self.team_cb.state(["!disabled"] if leads and not browsing else ["disabled"])
        if not browsing and (not leads or not self.show_team.get()):
            rows = [r for r in rows if r["scope"] == "mine"]
        choice = self.only.get()
        if choice == "Overdue":
            shown = [r for r in rows if "overdue" in r["tags"]]
        elif choice == "Due soon":
            shown = [r for r in rows if "soon" in r["tags"]]
        elif choice == "New / moved":
            shown = [r for r in rows if "new" in r["tags"] or "moved" in r["tags"]]
        else:
            shown = rows
        s = summary(rows)
        self.head.config(text="%d overdue   |   %d due within %d days   |   %d new / moved"
                         % (s["overdue"], s["soon"], SOON_DAYS, s["new"] + s["moved"]))
        self.sub.config(text=self._age_text())
        for r in shown:
            self.tree.insert("", "end", values=self._values(r), tags=(self._color(r),))
        if not shown:
            self.tree.insert("", "end", values=("", "Nothing to show for this filter.") + ("",) * (len(self.COLS) - 2))
        self._fit_columns()
        self._apply_sort()

    MAX_SORT = 3

    def _sort_by(self, key):
        """Click a heading: sort by that column alone; click it again to reverse."""
        if len(self._sort) == 1 and self._sort[0][0] == key:
            self._sort = [(key, not self._sort[0][1])]
        else:
            self._sort = [(key, False)]
        self._apply_sort()

    def _on_shift_heading(self, event):
        """Shift+click a heading: add it as the next sort column (up to 3), or reverse it if already used."""
        if self.tree.identify_region(event.x, event.y) != "heading":
            return None
        col = self.tree.identify_column(event.x)  # '#1'..'#n'
        try:
            key = self.COLS[int(col.lstrip("#")) - 1][0]
        except (ValueError, IndexError):
            return "break"
        keys = [k for k, _r in self._sort]
        if key in keys:
            i = keys.index(key)
            self._sort[i] = (key, not self._sort[i][1])
        elif len(self._sort) < self.MAX_SORT:
            self._sort.append((key, False))
        else:
            self._sort[-1] = (key, False)  # already 3: replace the last one
        self._apply_sort()
        return "break"  # keep the plain-click handler from resetting to a single column

    def _apply_sort(self):
        keys = [c[0] for c in self.COLS]
        numbered = len(self._sort) > 1
        for k, label, _w, _s in self.COLS:
            arrow = ""
            for n, (sk, rev) in enumerate(self._sort, 1):
                if sk == k:
                    arrow = ("  ▼" if rev else "  ▲") + (str(n) if numbered else "")
            self.tree.heading(k, text=label + arrow)
        if not self._sort:
            return

        def value(iid, key):
            val = str(self.tree.item(iid, "values")[keys.index(key)]).strip()
            if key in ("days", "pct"):
                try:
                    return False, float(val.rstrip("%"))
                except ValueError:
                    return True, 0.0
            return (False, val.casefold()) if val else (True, "")

        ids = list(self.tree.get_children())
        # stable sort, least important column first; blanks always sink to the bottom of their group
        for key, reverse in reversed(self._sort):
            ids.sort(key=lambda i, k=key: value(i, k)[1], reverse=reverse)
            ids.sort(key=lambda i, k=key: value(i, k)[0])
        for pos, iid in enumerate(ids):
            self.tree.move(iid, "", pos)

    def _age_text(self):
        try:
            gen = dt.datetime.fromisoformat(self.data["generated"])
        except (KeyError, ValueError):
            return ""
        delta = dt.datetime.now() - gen
        mins = int(delta.total_seconds() // 60)
        ago = ("%d min ago" % mins if mins < 60 else
               "%dh %02dm ago" % (mins // 60, mins % 60) if mins < 1440 else "%d days ago" % delta.days)
        txt = "Data from PortalPull, updated %s (%s)" % (gen.strftime("%b %d, %I:%M %p").replace(" 0", " "), ago)
        if delta.days >= STALE_DAYS:
            txt += "  -  the daily pull may not be running"
        return txt

    @staticmethod
    def _color(r):
        return r["tags"][0] if r["tags"][0] in ("overdue", "soon") else "changed"

    @staticmethod
    def _values(r):
        label = []
        if "overdue" in r["tags"]:
            label.append("Overdue %dd" % -r["days"])
        if "soon" in r["tags"]:
            label.append("Due today" if r["days"] == 0 else "Due in %dd" % r["days"])
        if r.get("unmatched"):
            label.append("No %s handler in portal" % r.get("kind"))
        if "new" in r["tags"]:
            label.append("New")
        if "moved" in r["tags"]:
            label.append("Moved from %s" % (r.get("changed_from") or "?"))
        try:
            pct_txt = "%g%%" % float(r.get("pct_complete"))
        except (TypeError, ValueError):
            pct_txt = ""
        kind = {"struc": "Struc", "misc": "Misc"}.get(r.get("kind"), "Both")
        def one_line(v):  # portal cells can hold line breaks, which a table row would clip
            return " ".join(str(v if v is not None else "").split())
        return (one_line(r["handlers"]), r["job"],
                one_line("%s %s" % (r["area"], r["seq"])),
                kind, one_line(r["calc"]), r["est"], r["days"], pct_txt, ", ".join(label),
                r.get("remark", ""))

    def _fit_columns(self):
        """Widen each column to its longest value (bounded) so text is not cut off."""
        import tkinter.font as tkfont
        font = tkfont.nametofont("TkDefaultFont")
        for i, (key, label, width, _stretch) in enumerate(self.COLS):
            longest = font.measure(label) + 24
            for iid in self.tree.get_children():
                longest = max(longest, font.measure(str(self.tree.item(iid, "values")[i])) + 20)
            self.tree.column(key, width=min(max(width, longest), 520))


# ---------------------------------------------------------------- startup hook
def auto_open_if_needed(parent, employee_name, cfg, shared_path):
    """Once a day, open the window when the signed-in employee has overdue / due-soon / new-or-moved calcs."""
    try:
        today = dt.date.today().isoformat()
        if not employee_name or LS.get_flag("schedule_alerts_shown") == today:
            return
        data = load_alerts(shared_path)
        rows, _ = select_items(data, employee_name, cfg.employees, cfg.employee_outlook_keywords,
                               scopes=getattr(cfg, "employee_scope", {}))
        if not rows:
            return
        LS.set_flag("schedule_alerts_shown", today)
        ScheduleAlertsDialog(parent, employee_name, cfg, shared_path)
    except Exception:
        log.exception("schedule alerts auto-open failed")
