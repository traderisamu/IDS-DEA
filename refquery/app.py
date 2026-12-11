"""
app.py

Engineering Reference & Procedures Query Tool - Prototype (Phase 1 per PRD)

A single-window desktop app (Tkinter, ships with Python - no extra
install for end users) with two tabs:
  - Search: free-text query -> ranked source excerpts with citations
  - Manage Index: KB owner creates categories, assigns source files/
    folders to each (including .pst/.ost mailbox archives), and builds/
    rebuilds the index (admin login required). See stats, export the
    usage log.

No AI answer layer in this build (Phase 1 scope: keyword + semantic
search only, per the PRD's phased rollout). Every result shown is a
verifiable excerpt with its source file/section, never a generated
answer.

CATEGORIES ARE USER-DEFINED ONLY. Earlier prototypes auto-discovered
categories from a single source folder's subdirectory structure. That's
gone: the KB owner explicitly creates each category (New category...)
and assigns it whatever files and/or folders they want (Add files...,
Add folder..., or drag-and-drop) - there's no assumption that folder
layout implies category, and nothing is auto-seeded from sample_docs.
"""
import os
import re
import sys
import json
import shutil
import tempfile
import datetime
import threading
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext, simpledialog

from indexer import (
    build_index, remove_category_from_manifest, rename_category_in_manifest,
    category_dir, files_for_sources, is_excluded_name, _load_json,
)
from document_parser import PST_EXTENSIONS
from search_engine import SearchEngine, describe_field_filters, display_pst_folder, highlight_spans, highlight_terms, matches_virtual_rule, relative_top_segment
import query_log
import auth
import pst_parser

try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    _DND_AVAILABLE = True
    _BaseTk = TkinterDnD.Tk
except Exception:
    _DND_AVAILABLE = False
    _BaseTk = tk.Tk

APP_DIR = os.path.dirname(os.path.abspath(sys.executable)) if getattr(sys, "frozen", False) \
    else os.path.dirname(os.path.abspath(__file__))
DEFAULT_INDEX_DIR = os.path.join(APP_DIR, "index")
LOG_DIR = os.path.join(APP_DIR, "logs")
CONFIG_PATH = os.path.join(APP_DIR, "config.json")
ASSETS_DIR = os.path.join(APP_DIR, "assets")
ICON_ICO = os.path.join(ASSETS_DIR, "app_icon.ico")
ICON_PNG = os.path.join(ASSETS_DIR, "app_icon.png")
PST_TEMP_DIR = os.path.join(tempfile.gettempdir(), "RefQuery_PST")
ALL_CATEGORIES_LABEL = "All categories"
APP_INDEX_TOKEN = "@app"


def resolve_index_dir(raw, app_dir=None):
    """Resolve an index-location setting to an absolute path.

    Portable values beginning with ``@app/`` are resolved against the
    folder containing the running app/executable. Absolute values are
    preserved exactly so deliberately shared folders keep working.
    Anything else is treated as relative to the app folder, never the
    process working directory.
    """
    app_dir = app_dir or APP_DIR
    text = str(raw or "").strip().replace("\\", "/")
    if not text:
        return os.path.abspath(os.path.join(app_dir, "index"))
    if text == APP_INDEX_TOKEN:
        return os.path.abspath(app_dir)
    if text.startswith(APP_INDEX_TOKEN + "/"):
        rel = text[len(APP_INDEX_TOKEN) + 1:].lstrip("/")
        if not rel:
            return os.path.abspath(app_dir)
        return os.path.abspath(os.path.join(app_dir, rel))
    if os.path.isabs(text):
        return os.path.normpath(text)
    return os.path.abspath(os.path.join(app_dir, text))


def portable_index_dir(path, app_dir=None):
    """Convert an absolute index path to ``@app/...`` when it lives under
    the application folder; otherwise preserve the absolute path."""
    app_dir = app_dir or APP_DIR
    abs_path = os.path.abspath(path)
    app_path = os.path.abspath(app_dir)
    try:
        common = os.path.commonpath([app_path, abs_path])
    except ValueError:
        return abs_path
    if os.path.normcase(common) != os.path.normcase(app_path):
        return abs_path
    rel = os.path.relpath(abs_path, app_path)
    if rel == ".":
        return APP_INDEX_TOKEN
    return APP_INDEX_TOKEN + "/" + rel.replace(os.sep, "/")


def normalize_index_setting(raw, app_dir=None):
    """Normalize what is actually saved in config.json."""
    app_dir = app_dir or APP_DIR
    return portable_index_dir(resolve_index_dir(raw, app_dir), app_dir)


def index_location_state(raw, app_dir=None):
    """Describe both the saved setting and its resolved absolute path."""
    app_dir = app_dir or APP_DIR
    resolved = resolve_index_dir(raw, app_dir)
    app_path = os.path.abspath(app_dir)
    try:
        common = os.path.commonpath([app_path, resolved])
        is_app_relative = os.path.normcase(common) == os.path.normcase(app_path)
    except ValueError:
        is_app_relative = False
    return {
        "setting": normalize_index_setting(raw, app_dir),
        "resolved": resolved,
        "is_app_relative": is_app_relative,
        "exists": os.path.isdir(resolved),
    }


def set_data_dir(path):
    """Point RefQuery at a data folder (config.json, index, logs, assets).

    The standalone exe uses the folder it runs from. When RefQuery is
    embedded in another app (DEA), that app's exe lives elsewhere, so it
    calls this once - before creating a window - with RefQuery's own
    folder so both share one config, index and search log.
    """
    global APP_DIR, DEFAULT_INDEX_DIR, LOG_DIR, CONFIG_PATH, ASSETS_DIR, ICON_ICO, ICON_PNG
    APP_DIR = os.path.abspath(path)
    DEFAULT_INDEX_DIR = os.path.join(APP_DIR, "index")
    LOG_DIR = os.path.join(APP_DIR, "logs")
    CONFIG_PATH = os.path.join(APP_DIR, "config.json")
    ASSETS_DIR = os.path.join(APP_DIR, "assets")
    ICON_ICO = os.path.join(ASSETS_DIR, "app_icon.ico")
    ICON_PNG = os.path.join(ASSETS_DIR, "app_icon.png")


def load_config():
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, "r") as f:
            cfg = json.load(f)
    else:
        cfg = {}
    cfg.setdefault("index_dir", portable_index_dir(DEFAULT_INDEX_DIR))
    cfg.setdefault("custom_categories", [])
    cfg.setdefault("category_sources", {})
    # Domain abbreviations for query expansion (see search_engine.expand_query):
    # ALL-CAPS tokens in a query expand to their phrases, so "SC" also
    # matches "slip critical" and "shear connection". User-owned - one key
    # may hold several comma-separated meanings.
    cfg.setdefault("abbreviations", {"SC": ["slip critical", "shear connection"]})
    for _key, _val in list(cfg.get("abbreviations", {}).items()):
        if isinstance(_val, str):
            cfg["abbreviations"][_key] = [p.strip() for p in _val.split(",") if p.strip()]
    # Related search terms (see search_engine.expand_related_terms):
    # ordinary query words that also search their relatives, so
    # "chevron" matches "bracing"/"brace" and the Design Guide 29
    # document (titled "Vertical Bracing Connections") is retrievable
    # by its domain name. User-owned, same editing UI as abbreviations.
    cfg.setdefault("related_terms", {"chevron": ["bracing", "brace"]})
    for _key, _val in list(cfg.get("related_terms", {}).items()):
        if isinstance(_val, str):
            cfg["related_terms"][_key] = [p.strip() for p in _val.split(",") if p.strip()]
    # Folders whose copy of a duplicated file should win the result card
    # (see search_engine.SearchEngine._chunk_is_preferred). Set to the
    # topic tree so a filed copy is what "Open folder" opens; the archive
    # copy still shows up in the card's "Also in" line. Absolute paths and
    # bare distinguishing tails are both accepted.
    cfg.setdefault("dedupe_prefer_roots", ["Design References sorted by Topic"])
    # Virtual subcategories (see "Suggest subcategories..."): a saved
    # filter rule over an existing REAL category's already-built
    # chunks, evaluated live at search time - no separate index, no
    # extra rebuild cost. name -> {"parent", "rule_type", "rule_value"}.
    cfg.setdefault("virtual_subcategories", {})
    # Automatic daily recheck (see _recheck_tick): off by default, only
    # ever fires while the app is open and logged in as admin - no new
    # auth bypass, just an automatic trigger for the same manual build.
    # Migrates the retired minute-interval PST timer one time.
    if "daily_recheck_enabled" not in cfg and "recheck_enabled" in cfg:
        cfg["daily_recheck_enabled"] = bool(cfg.pop("recheck_enabled"))
    cfg.setdefault("daily_recheck_enabled", False)
    cfg.setdefault("last_daily_check", "")
    cfg.pop("recheck_enabled", None)
    cfg.pop("recheck_interval_minutes", None)

    # One-time migration for installs upgrading from the old single-
    # source-folder / auto-discovered-categories model: turn each
    # existing top-level subfolder into an explicit category pointing
    # at that same subfolder, so nothing has to be re-picked by hand.
    legacy_folder = cfg.pop("source_folder", None)
    if legacy_folder and not cfg["custom_categories"] and os.path.isdir(legacy_folder):
        try:
            for entry in sorted(os.listdir(legacy_folder)):
                full = os.path.join(legacy_folder, entry)
                if os.path.isdir(full):
                    cfg["custom_categories"].append(entry)
                    cfg["category_sources"][entry] = {"files": [], "folders": [full]}
            save_config(cfg)
        except OSError:
            pass

    return cfg


def save_config(cfg):
    with open(CONFIG_PATH, "w") as f:
        json.dump(cfg, f, indent=2)


def _sanitize_category_name(name):
    """Category names become directory names under index_dir/, so this
    strips characters that are illegal (or just asking for trouble) in
    Windows folder names."""
    name = (name or "").strip()
    name = "".join(c for c in name if c not in '\\/:*?"<>|')
    name = name.strip(" .")
    name = " ".join(name.split())  # collapse internal whitespace runs
    return name[:60]


CATEGORY_MAX_DEPTH = 6  # Parent/Child/... - caps runaway nesting


def _sanitize_category_path(raw):
    """Like _sanitize_category_name, but for a full hierarchical
    category path ('Parent/Child/...' - see indexer.category_dir and
    the subcategory design in the module docstring below). Splits on
    '/' (and '\\', treated the same), sanitizes each segment
    individually, drops empty segments, and caps total depth."""
    raw = (raw or "").replace("\\", "/")
    segments = [_sanitize_category_name(p) for p in raw.split("/")]
    segments = [s for s in segments if s][:CATEGORY_MAX_DEPTH]
    return "/".join(segments)


def _pypff_available():
    return pst_parser.PST_AVAILABLE


def open_file_externally(path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # noqa
        elif sys.platform == "darwin":
            subprocess.run(["open", path])
        else:
            subprocess.run(["xdg-open", path])
    except Exception as e:
        messagebox.showerror("Couldn't open file", f"{path}\n\n{e}")


def open_containing_folder(path):
    """Reveal a source in its folder. Windows selects the file itself;
    when the file is unavailable (e.g. an offline network drive) this
    falls back to opening the parent folder."""
    path = os.path.normpath(path or "")
    try:
        if sys.platform.startswith("win"):
            if os.path.exists(path):
                # Explorer always exits non-zero even on success.
                subprocess.run(["explorer", "/select,", path])
            else:
                parent = os.path.dirname(path)
                if not os.path.isdir(parent):
                    raise FileNotFoundError(parent)
                subprocess.run(["explorer", parent])
        else:
            parent = path if os.path.isdir(path) else os.path.dirname(path)
            if sys.platform == "darwin":
                subprocess.run(["open", parent])
            else:
                subprocess.run(["xdg-open", parent])
    except Exception as e:
        messagebox.showerror("Couldn't open folder", f"{path}\n\n{e}")


def open_chunk_externally(chunk):
    """Opens the source behind a search result. For an ordinary file,
    that's just the file itself. For a PST/OST-sourced result, a single
    email can't be "opened" directly out of a giant mailbox archive, so
    this re-extracts just that message to a standalone .eml first (see
    pst_parser.extract_pst_message_to_eml) and opens that instead."""
    if not chunk.get("is_pst"):
        open_file_externally(chunk["source_path"])
        return

    try:
        eml_path = pst_parser.extract_pst_message_to_eml(
            chunk["source_path"], chunk["pst_entry_key"], PST_TEMP_DIR
        )
        open_file_externally(eml_path)
    except pst_parser.PSTLockedError:
        messagebox.showerror(
            "PST/OST is locked",
            "This mailbox archive is currently open in Outlook (or otherwise "
            "unreadable). Close Outlook and try again."
        )
    except Exception as e:
        messagebox.showerror("Couldn't open message", str(e))


def _apply_text_highlights(widget, text, query_terms, related_terms):
    """Tag query-term hits yellow and related-term hits green in a Text widget."""
    widget.tag_configure("query_hit", background="#fff176")
    widget.tag_configure("related_hit", background="#c8e6c9")
    for start, end in highlight_spans(text, query_terms):
        widget.tag_add("query_hit", f"1.0+{start}c", f"1.0+{end}c")
    for start, end in highlight_spans(text, related_terms):
        widget.tag_add("related_hit", f"1.0+{start}c", f"1.0+{end}c")


class ResultCard(ttk.Frame):
    def __init__(self, parent, chunk, query_id, on_feedback, on_open, subcategories=None):
        super().__init__(parent, padding=10, relief="groove", borderwidth=1)

        query_terms = chunk.get("query_terms") or []
        related_terms = chunk.get("related_terms") or []

        header = ttk.Frame(self)
        header.pack(fill="x")

        if chunk.get("matched_by") == "filter":
            score_pct = "Filter match"
        else:
            score_pct = f"{min(chunk['score'], 1.0)*100:.0f}% match"
        title = f"{chunk['source_file']}"
        if chunk.get("heading"):
            title += f"  \u203a  {chunk['heading']}"
        if chunk.get("page"):
            title += f"  (page {chunk['page']})"

        title_box = tk.Text(header, height=max(1, min(3, len(title) // 70 + 1)),
                            wrap="word", relief="flat", bg="#f0f0f0",
                            font=("Segoe UI", 10, "bold"))
        title_box.insert("1.0", title)
        _apply_text_highlights(title_box, title, query_terms, related_terms)
        title_box.configure(state="disabled")
        title_box.pack(side="left", fill="x", expand=True)
        ttk.Label(header, text=score_pct, foreground="#555").pack(side="right")

        date_label = "Message date" if chunk.get("email_key") else "Last modified"
        meta = f"Category: {chunk['category']}  \u00b7  {date_label}: {chunk['last_modified']}"
        if subcategories:
            label = "Subcategory" if len(subcategories) == 1 else "Subcategories"
            meta += f"  \u00b7  {label}: {', '.join(subcategories)}"
        if chunk.get("also_in"):
            also = list(chunk["also_in"])
            shown = ", ".join(also[:3])
            if len(also) > 3:
                shown += f" +{len(also) - 3} more"
            meta += f"  \u00b7  Also in: {shown}"
        if chunk.get("more_matches"):
            n = chunk["more_matches"]
            meta += f"  \u00b7  +{n} more match{'es' if n != 1 else ''} in this document"
        if chunk.get("is_pst"):
            meta += f"  \u00b7  Mailbox folder: {chunk.get('pst_folder', '?')}"
        if chunk.get("matched_by"):
            meta += f"  \u00b7  Matched by: {chunk['matched_by']}"
        ttk.Label(self, text=meta, foreground="#777", wraplength=650).pack(anchor="w", pady=(0, 6))
        if chunk.get("matched_by") == "meaning" and not chunk.get("has_exact_match"):
            ttk.Label(self, text="(matched by meaning — no exact query words in this excerpt)",
                      foreground="#888").pack(anchor="w")
        if related_terms:
            ttk.Label(self, text=f"Related terms: {', '.join(related_terms)}",
                      foreground="#555", wraplength=650).pack(anchor="w", pady=(0, 4))
        thread = chunk.get("thread")
        if thread and thread.get("count", 1) > 1:
            members = sorted(thread.get("members", []),
                             key=lambda m: m.get("date") or "", reverse=True)
            dates = [m.get("date") for m in members if m.get("date")]
            span = f"{dates[-1]} – {dates[0]}" if len(dates) >= 2 else (dates[0] if dates else "?")
            ttk.Label(self, text=f"Thread: {thread['count']} messages · {span}",
                      foreground="#555").pack(anchor="w")
            thread_frame = ttk.Frame(self)
            thread_open = tk.BooleanVar(value=False)

            def _toggle_thread():
                if thread_open.get():
                    thread_frame.pack_forget()
                    thread_open.set(False)
                    thread_button.configure(text=f"Show thread ({thread['count']})")
                    return
                for widget in thread_frame.winfo_children():
                    widget.destroy()
                for member in members:
                    box = ttk.Frame(thread_frame, relief="groove", borderwidth=1)
                    box.pack(anchor="w", fill="x", pady=3)
                    head = ttk.Frame(box)
                    head.pack(fill="x")
                    ttk.Label(head,
                              text=f"{member.get('date') or '?'} — {member.get('source')}",
                              font=("Segoe UI", 9, "bold"),
                              wraplength=560).pack(side="left")
                    ttk.Button(head, text="Open",
                               command=lambda m=member: on_open({
                                   "is_pst": m.get("is_pst"),
                                   "source_path": m.get("source_path"),
                                   "pst_entry_key": m.get("pst_entry_key"),
                               })).pack(side="right")
                    ttk.Button(head, text="Folder",
                               command=lambda m=member: open_containing_folder(
                                   m.get("source_path"))).pack(side="right", padx=(0, 4))
                    excerpt = member.get("text") or ""
                    if len(excerpt) > 800:
                        excerpt = excerpt[:800].rsplit(" ", 1)[0] + "..."
                    excerpt_box = tk.Text(box, height=5, wrap="word", relief="flat",
                                          bg="#f7f7f7")
                    excerpt_box.insert("1.0", excerpt)
                    _apply_text_highlights(excerpt_box, excerpt, query_terms, related_terms)
                    excerpt_box.configure(state="disabled")
                    excerpt_box.pack(fill="x", padx=4, pady=(2, 4))
                thread_frame.pack(anchor="w", fill="x", pady=(2, 4))
                thread_open.set(True)
                thread_button.configure(text="Hide thread")

            thread_button = ttk.Button(self, text=f"Show thread ({thread['count']})",
                                       command=_toggle_thread)
            thread_button.pack(anchor="w", pady=(0, 4))

        versions = chunk.get("versions") or []
        if versions:
            versions_frame = ttk.Frame(self)
            versions_open = tk.BooleanVar(value=False)

            def _toggle_versions():
                if versions_open.get():
                    versions_frame.pack_forget()
                    versions_open.set(False)
                    versions_button.configure(text=f"Show other versions ({len(versions)})")
                    return
                for widget in versions_frame.winfo_children():
                    widget.destroy()
                for version in versions:
                    row = ttk.Frame(versions_frame)
                    row.pack(anchor="w", fill="x", pady=1)
                    ttk.Label(row, text=f"{version.get('last_modified') or '?'} — "
                                        f"{version.get('source_file')}",
                              wraplength=520).pack(side="left")
                    ttk.Button(row, text="Open",
                               command=lambda v=version: on_open({
                                   "is_pst": False,
                                   "source_path": v.get("source_path"),
                               })).pack(side="right")
                    ttk.Button(row, text="Folder",
                               command=lambda v=version: open_containing_folder(
                                   v.get("source_path"))).pack(side="right", padx=(0, 4))
                versions_frame.pack(anchor="w", fill="x", pady=(2, 4))
                versions_open.set(True)
                versions_button.configure(text="Hide other versions")

            ttk.Label(self, text=f"Newest matching version shown · {len(versions)} other "
                                 f"version{'s' if len(versions) != 1 else ''} of this document",
                      foreground="#555").pack(anchor="w")
            versions_button = ttk.Button(self, text=f"Show other versions ({len(versions)})",
                                         command=_toggle_versions)
            versions_button.pack(anchor="w", pady=(0, 4))

        snippet = chunk["text"]
        if len(snippet) > 600:
            snippet = snippet[:600].rsplit(" ", 1)[0] + "..."
        body = tk.Text(self, height=6, wrap="word", relief="flat", bg="#f7f7f7")
        body.insert("1.0", snippet)
        _apply_text_highlights(body, snippet, query_terms, related_terms)
        body.configure(state="disabled")
        body.pack(fill="x", pady=(0, 6))

        footer = ttk.Frame(self)
        footer.pack(fill="x")
        open_label = "Open email (.eml copy)" if chunk.get("is_pst") else "Open source file"
        ttk.Button(
            footer, text=open_label,
            command=lambda: on_open(chunk)
        ).pack(side="left")
        ttk.Button(
            footer, text="Open folder",
            command=lambda: open_containing_folder(chunk.get("source_path"))
        ).pack(side="left", padx=(6, 0))
        ttk.Button(
            footer, text="\U0001F44D Helpful",
            command=lambda: on_feedback(query_id, "up")
        ).pack(side="left", padx=(8, 0))
        ttk.Button(
            footer, text="\U0001F44E Not helpful",
            command=lambda: on_feedback(query_id, "down")
        ).pack(side="left", padx=(4, 0))


class RefQueryCore:
    """Everything the RefQuery window does. Mixed into a Tk root for the
    standalone app (RefQueryApp) or a Toplevel when embedded in another
    app (RefQueryWindow)."""

    embedded = False

    def _init_refquery(self):
        self.title("Engineering Reference & Procedures Query Tool (Prototype)")
        self.geometry("960x780")
        self._set_window_icon()

        self.config_data = load_config()
        self.current_index_dir = resolve_index_dir(self.config_data.get("index_dir"))
        self.engine = SearchEngine(self.current_index_dir)
        # Embedded: the host app must stay responsive, so the index loads
        # on a background thread (see _load_index_in_background).
        self.engine_loaded = False if self.embedded else self.engine.load()
        self._attach_virtual_defs()
        self.last_results = []

        self.is_admin = False
        self.cancel_event = None
        self.indexing_in_progress = False
        self._auto_build = False
        self._editing_category = None
        self._home_visible = False
        self._scope_popup = None
        self._scope_outside_funcid = None

        # The Search UI is the entire public window. Index management
        # lives in a separate admin-only window (see _open_manage_window)
        # that non-admin users never see.
        self.search_tab = ttk.Frame(self, padding=10)
        self.search_tab.pack(fill="both", expand=True)

        self.manage_window = tk.Toplevel(self)
        self.manage_window.title("RefQuery — Manage Index (admin)")
        self.manage_window.geometry("920x720")
        self.manage_window.protocol("WM_DELETE_WINDOW", self._hide_manage_window)
        self.manage_window.withdraw()
        self._admin_host = self.manage_window

        self._build_search_tab()
        self._build_manage_tab()
        self._update_admin_ui_state()
        self._refresh_index_status()
        self._refresh_search_category_dropdown()
        self._show_search_home()
        if self.embedded:
            # Admin is reached through the host app's own admin login.
            self.search_admin_button.pack_forget()
            self._load_index_in_background()

        # Daily recheck (see _recheck_tick): first poll a minute after
        # launch for catch-up, then every 30 minutes; only ever does
        # anything while enabled + admin is logged in this session.
        self.after(60_000, lambda: self._recheck_tick(first=True))

    def _load_index_in_background(self):
        self.status_label.configure(text="Loading the reference index... (first open takes a few seconds)")
        index_dir = self.current_index_dir

        result = {}

        def worker():
            engine = SearchEngine(index_dir)
            try:
                result["ok"] = engine.load()
            except Exception:
                result["ok"] = False
            result["engine"] = engine

        # Tk may only be touched from its own thread, so the main thread
        # polls for the worker's result instead of the worker calling in.
        def poll():
            try:
                if not self.winfo_exists():
                    return
            except tk.TclError:
                return
            if "engine" not in result:
                self.after(200, poll)
                return
            if index_dir != self.current_index_dir:
                return  # an admin switched index folders meanwhile
            self.engine, self.engine_loaded = result["engine"], result["ok"]
            self._attach_virtual_defs()
            self._refresh_index_status()
            self._refresh_search_category_dropdown()
            if getattr(self, "_home_visible", False):
                self._show_search_home()

        threading.Thread(target=worker, daemon=True).start()
        self.after(200, poll)

    def attach_admin_panel(self, parent):
        """Embedded only: build the Manage Index screens (header + Sources /
        Index / Vocabulary tabs) inside `parent`, a frame in the host app's
        admin window. The host has already checked admin credentials."""
        self.is_admin = True
        self.manage_window.withdraw()
        self._rebuild_admin_ui(parent)
        parent.bind("<Destroy>", lambda e, p=parent: e.widget is p and self._on_admin_host_destroyed(p),
                    add="+")

    def _on_admin_host_destroyed(self, host):
        # The host's admin window closed: move the admin screens back into
        # the hidden manage window so a running index build keeps live
        # widgets to report progress to.
        if self._admin_host is host:
            try:
                self._rebuild_admin_ui(self.manage_window)
            except tk.TclError:
                pass  # whole app shutting down

    def _rebuild_admin_ui(self, host):
        old = self._admin_host
        self._admin_host = host
        if old is not host and old.winfo_exists():
            for child in old.winfo_children():
                if not isinstance(child, tk.Toplevel):
                    try:
                        child.destroy()
                    except tk.TclError:
                        pass  # already going away with its host
        self._build_manage_tab(host)
        self._update_admin_ui_state()
        self._refresh_index_status()
        self._refresh_search_category_dropdown()

    def _dialog_owner(self):
        """Window dialogs attach to. Embedded with only the admin panel in
        use, this RefQuery window is hidden - a dialog made transient to a
        hidden window would be hidden too, so use the admin panel's window."""
        if self.admin_panel_attached and self.state() == "withdrawn":
            return self._admin_host.winfo_toplevel()
        return self

    @property
    def admin_panel_attached(self):
        return getattr(self, "_admin_host", None) is not getattr(self, "manage_window", None)

    def _attach_virtual_defs(self):
        """Keeps the loaded SearchEngine's view of virtual subcategories
        in sync with config - call this right after every
        `self.engine = SearchEngine(...); self.engine.load()`."""
        self.engine.attach_virtual_subcategories(
            self.config_data.get("virtual_subcategories", {}),
            self.config_data.get("category_sources", {}),
        )
        self.engine.abbreviations = self.config_data.get("abbreviations", {})
        self.engine.related_map = self.config_data.get("related_terms", {})
        self.engine.dedupe_prefer_roots = self.config_data.get("dedupe_prefer_roots", [])
        # Search scope: None means All categories. Always reset to All
        # (never persisted) - see _refresh_search_category_dropdown.
        self.search_scope = None

    def _set_window_icon(self):
        try:
            if sys.platform.startswith("win") and os.path.exists(ICON_ICO):
                if self.embedded:
                    self.iconbitmap(ICON_ICO)  # this window only, not the host's
                else:
                    self.iconbitmap(default=ICON_ICO)
                return
        except Exception:
            pass
        try:
            if os.path.exists(ICON_PNG):
                self._icon_image = tk.PhotoImage(file=ICON_PNG)  # keep a reference
                self.iconphoto(not self.embedded, self._icon_image)
        except Exception:
            pass  # no icon is a cosmetic-only failure, never block startup over it

    # ---------------- Search tab ----------------

    def _build_search_tab(self):
        top = ttk.Frame(self.search_tab)
        top.pack(fill="x")

        title_row = ttk.Frame(top)
        title_row.pack(fill="x")
        ttk.Label(title_row, text="Ask a question:", font=("Segoe UI", 11)).pack(side="left")
        self.search_admin_button = ttk.Button(title_row, text="Admin Login...",
                                              command=self._on_admin_button)
        self.search_admin_button.pack(side="right")

        query_row = ttk.Frame(top)
        query_row.pack(fill="x", pady=(4, 4))

        self.query_var = tk.StringVar()
        entry = ttk.Entry(query_row, textvariable=self.query_var, font=("Segoe UI", 11))
        entry.pack(side="left", fill="x", expand=True)
        entry.bind("<Return>", lambda e: self._run_search())
        self.query_entry = entry

        self.mode_var = tk.StringVar(value="Hybrid")
        mode_menu = ttk.Combobox(
            query_row, textvariable=self.mode_var, state="readonly",
            values=["Hybrid", "Keyword", "Semantic"], width=10
        )
        mode_menu.pack(side="left", padx=(6, 6))

        ttk.Label(query_row, text="Scope:").pack(side="left", padx=(4, 4))
        self.scope_button = ttk.Button(query_row, text="Scope: All",
                                       command=self._choose_scope, width=26)
        self.scope_button.pack(side="left", padx=(0, 6))

        ttk.Button(query_row, text="Search", command=self._run_search).pack(side="left")
        ttk.Button(query_row, text="Home", command=self._show_search_home).pack(side="left", padx=(6, 0))

        ttk.Label(self.search_tab,
                  text='Specialized search: "exact phrase"  from:ken  to:lee  after:2024-01-01  before:2024-12-31'
                       '  last:30d  subject:chevron  folder:inbox  filetype:pdf  has:attachments'
                       '  — document dates are file dates; email dates are message dates.',
                  foreground="#999", wraplength=900).pack(anchor="w")

        self.status_label = ttk.Label(self.search_tab, text="", foreground="#777")
        self.status_label.pack(anchor="w", pady=(2, 8))

        # Scrollable results area
        container = ttk.Frame(self.search_tab)
        container.pack(fill="both", expand=True)

        canvas = tk.Canvas(container, highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        self.results_frame = ttk.Frame(canvas)

        self.results_frame.bind(
            "<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=self.results_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self._canvas = canvas

    def _refresh_search_category_dropdown(self):
        # Rebuilds the scope model (parent followed by its indented
        # children, full depth) and resets the scope to All categories.
        real = sorted(self.engine.categories.keys()) if self.engine_loaded else []
        virtual_defs = self.config_data.get("virtual_subcategories", {}) if self.engine_loaded else {}
        items = []
        for parent in real:
            items.append((parent, parent.count("/") + 1, False))
            children = sorted(
                name for name, vdef in virtual_defs.items()
                if vdef.get("parent") == parent
            )
            for child in children:
                items.append((child, child.count("/") + 1, True))
        self._scope_items = items
        self.search_scope = None
        self._refresh_scope_button()

    def _refresh_scope_button(self):
        if not hasattr(self, "scope_button"):
            return
        if not self.search_scope:
            self.scope_button.configure(text="Scope: All")
            return
        names = sorted(self.search_scope)
        if len(names) == 1:
            self.scope_button.configure(text=f"Scope: {names[0]}")
        else:
            self.scope_button.configure(text=f"Scope: {names[0]} +{len(names) - 1} more")

    def _choose_scope(self):
        """Dropdown-style scope picker anchored under the Scope button:
        borderless, opens instantly, applies check/uncheck live (no
        OK/Cancel), and dismisses on click-outside, Escape, or a second
        click on the Scope button. Scope stays a union; all-checked or
        nothing-checked both mean All categories."""
        if not self.engine_loaded:
            messagebox.showwarning("No index yet", "Build or load an index first.")
            return
        items = getattr(self, "_scope_items", [])
        if not items:
            messagebox.showinfo("No categories", "No built categories to choose from yet.")
            return
        existing = getattr(self, "_scope_popup", None)
        if existing is not None and existing.winfo_exists():
            self._dismiss_scope_popup()
            return

        popup = tk.Toplevel(self)
        popup.overrideredirect(True)
        popup.attributes("-topmost", True)
        self._scope_popup = popup

        all_var = tk.BooleanVar(value=not self.search_scope)
        row_vars = {}

        def child_names(parent):
            prefix = parent + "/"
            return [name for name, _depth, _v in items if name.startswith(prefix)]

        def apply_live():
            if all_var.get() or not row_vars or all(v.get() for v in row_vars.values()):
                self.search_scope = None
            else:
                chosen = sorted(n for n, v in row_vars.items() if v.get())
                self.search_scope = chosen or None
                if not self.search_scope:
                    self.status_label.configure(
                        text="Nothing checked - searching All categories.")
            self._refresh_scope_button()

        def sync_master():
            all_var.set(bool(row_vars) and all(v.get() for v in row_vars.values()))

        def set_subtree(parent, value):
            for name in [parent] + child_names(parent):
                if name in row_vars:
                    row_vars[name].set(value)

        def on_row_toggle(changed):
            if not row_vars[changed].get():
                all_var.set(False)
            else:
                sync_master()
            apply_live()

        def on_all_toggle():
            for var in row_vars.values():
                var.set(all_var.get())
            apply_live()

        border = ttk.Frame(popup, relief="solid", borderwidth=1)
        border.pack(fill="both", expand=True)
        ttk.Checkbutton(border, text="All categories", variable=all_var,
                        command=on_all_toggle,
                        padding=(10, 8, 10, 2)).pack(anchor="w")
        body = ttk.Frame(border, padding=(10, 0, 10, 6))
        body.pack(fill="both", expand=True)
        canvas = tk.Canvas(body, highlightthickness=0, height=220)
        scrollbar = ttk.Scrollbar(body, orient="vertical", command=canvas.yview)
        rows_frame = ttk.Frame(canvas)
        rows_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=rows_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        for name, depth, _is_virtual in items:
            var = tk.BooleanVar(
                value=True if not self.search_scope else name in self.search_scope)
            indent = "    " * max(0, depth - 1)
            if "/" not in name:
                cb = ttk.Checkbutton(
                    rows_frame, text=f"{indent}{name.split('/')[-1]}", variable=var)
                cb.configure(command=lambda n=name, v=var: (set_subtree(n, v.get()),
                                                             on_row_toggle(n)))
            else:
                cb = ttk.Checkbutton(
                    rows_frame, text=f"{indent}{name.split('/')[-1]}", variable=var,
                    command=lambda n=name: on_row_toggle(n))
            cb.pack(anchor="w")
            row_vars[name] = var

        # Size to content (cap height), anchored under the Scope button.
        popup.update_idletasks()
        width = max(300, popup.winfo_reqwidth())
        height = min(popup.winfo_reqheight(), 340)
        x = self.scope_button.winfo_rootx()
        y = self.scope_button.winfo_rooty() + self.scope_button.winfo_height() + 2
        popup.geometry(f"{width}x{height}+{x}+{y}")

        popup.bind("<Escape>", lambda e: self._dismiss_scope_popup())
        self._scope_outside_funcid = self.bind(
            "<Button-1>", self._dismiss_scope_on_outside_click, add="+")
        popup.focus_set()

    def _dismiss_scope_popup(self):
        popup = getattr(self, "_scope_popup", None)
        self._scope_popup = None
        funcid = getattr(self, "_scope_outside_funcid", None)
        if funcid:
            try:
                self.unbind("<Button-1>", funcid)
            except Exception:
                pass
            self._scope_outside_funcid = None
        if popup is not None and popup.winfo_exists():
            popup.destroy()

    def _dismiss_scope_on_outside_click(self, event):
        popup = getattr(self, "_scope_popup", None)
        if popup is None or not popup.winfo_exists():
            return
        try:
            clicked = event.widget.winfo_toplevel() is popup
        except Exception:
            clicked = False
        if not clicked and event.widget is not self.scope_button:
            self._dismiss_scope_popup()

    def _show_search_home(self):
        """Home state for the results area: index at-a-glance chips,
        one-click recent searches, and a hint. Shown on launch, via the
        Home button, and when searching with an empty query."""
        for widget in self.results_frame.winfo_children():
            widget.destroy()
        if not self.engine_loaded:
            ttk.Label(self.results_frame,
                      text="No index yet — an admin can build one from Manage Index.",
                      foreground="#777", padding=10).pack(anchor="w")
            self.status_label.configure(text="")
            self._home_visible = True
            return
        ttk.Label(self.results_frame,
                  text="Ask in your own words — phrases, mailbox terms, and abbreviations like SC all work.",
                  foreground="#555", padding=(2, 6, 2, 2)).pack(anchor="w")

        ttk.Label(self.results_frame, text="Index at a glance — click a category to scope your next search:",
                  font=("Segoe UI", 10, "bold"), padding=(2, 8, 2, 4)).pack(anchor="w")
        chips = ttk.Frame(self.results_frame)
        chips.pack(fill="x", padx=2)
        for name in sorted(self.engine.categories):
            cat = self.engine.categories[name]
            built = (cat.meta.get("indexed_at", "?") or "?")[:10]
            btn = ttk.Button(
                chips, text=f"{name} · {len(cat.chunks)} chunks · {built}",
                command=lambda n=name: self._scope_home_to(n))
            btn.pack(side="left", padx=(0, 6), pady=2)

        head = ttk.Frame(self.results_frame)
        head.pack(fill="x", pady=(10, 2))
        ttk.Label(head, text="Recent searches:",
                  font=("Segoe UI", 10, "bold")).pack(side="left")
        if self.is_admin:
            ttk.Button(head, text="Clear",
                       command=self._clear_recent_searches).pack(side="left", padx=(8, 0))
        try:
            recents = query_log.recent_queries(LOG_DIR, limit=8)
        except Exception:
            recents = []
        if not recents:
            ttk.Label(self.results_frame, text="Nothing searched yet.",
                      foreground="#888", padding=(2, 2, 2, 2)).pack(anchor="w")
        for query in recents:
            ttk.Button(self.results_frame, text=query, width=60,
                       command=lambda q=query: self._rerun_home_query(q)).pack(anchor="w", pady=1)
        self.status_label.configure(text="Index ready.")
        self._home_visible = True

    def _scope_home_to(self, category):
        self.search_scope = [category]
        self._refresh_scope_button()
        self.query_var.set("")
        if hasattr(self, "query_entry"):
            self.query_entry.focus_set()
        self.status_label.configure(text=f"Scope set to '{category}' - type your question above.")

    def _rerun_home_query(self, query):
        self.query_var.set(query)
        self._run_search()

    def _clear_recent_searches(self):
        if not self.is_admin:
            messagebox.showerror("Admin login required",
                                 "Log in as admin to clear recent searches.")
            return
        try:
            query_log.clear_queries(LOG_DIR)
        except Exception as e:
            messagebox.showerror("Clear searches", str(e))
            return
        self._show_search_home()

    def _run_search(self):
        query = self.query_var.get().strip()
        if not query:
            self._show_search_home()
            return
        if not self.engine_loaded:
            messagebox.showwarning(
                "No index yet",
                "No index has been built yet. An admin can create categories, "
                "add source files/folders, and build the index from Manage Index."
            )
            return

        mode_map = {"Hybrid": "hybrid", "Keyword": "keyword", "Semantic": "semantic"}
        mode = mode_map[self.mode_var.get()]
        scope = self.search_scope  # None = All categories

        results = self.engine.search(query, top_k=8, mode=mode, categories=scope)
        active_virtual = None
        if scope is not None and len(scope) == 1:
            only = scope[0]
            if only in self.engine.virtual_subcategories:
                active_virtual = only
        active_terms = []
        if active_virtual:
            vdef = self.engine.virtual_subcategories.get(active_virtual, {})
            if vdef.get("rule_type") == "term_group":
                active_terms = [str(t) for t in (vdef.get("terms") or [])]
        no_match = self.engine.is_no_good_match(query, results)
        top_score = results[0]["score"] if results else 0.0
        top_source = results[0]["source_file"] if results else None

        query_id = query_log.log_query(LOG_DIR, query, top_score, no_match, top_source)

        self._home_visible = False
        for widget in self.results_frame.winfo_children():
            widget.destroy()

        # Shown before the no-results return: a typo that finds nothing is
        # exactly when the suggestion matters most.
        suggestion = getattr(self.engine, "last_suggestion", None)
        if suggestion:
            suggest_row = ttk.Frame(self.results_frame)
            suggest_row.pack(fill="x", pady=(0, 4), padx=2)
            ttk.Label(suggest_row, text="Did you mean:").pack(side="left")
            corrected = query
            for typed, fixed in suggestion.items():
                corrected = re.sub(r"(?<!\S)" + re.escape(typed) + r"(?!\S)",
                                   lambda _m, f=fixed: f, corrected, count=1)
            ttk.Button(suggest_row, text=corrected,
                       command=lambda q=corrected: (self.query_var.set(q), self._run_search())
                       ).pack(side="left", padx=(6, 0))

        if not results:
            if getattr(self.engine, "last_field_filters", None):
                echo = describe_field_filters(self.engine.last_field_filters)
                self.status_label.configure(
                    text=f"No matches with filters [{echo}] - try dropping one. "
                         "Logged for review."
                )
            else:
                self.status_label.configure(
                    text="No matches found. This question may need new reference content "
                         "-- it's been logged for review."
                )
            return

        if getattr(self.engine, "last_browse", False):
            self.status_label.configure(
                text=f"{len(results)} filter match(es), newest first.")
        elif no_match:
            self.status_label.configure(
                text=f"{len(results)} weak match(es) found -- verify carefully, or this "
                     f"may be a content gap. Logged for review."
            )
        else:
            self.status_label.configure(text=f"{len(results)} result(s) found.")

        for chunk in results:
            if active_terms:
                chunk["query_terms"] = highlight_terms(query, active_terms)
            subcategories = self.engine.matched_virtual_names(chunk, active_virtual)
            card = ResultCard(
                self.results_frame, chunk, query_id,
                on_feedback=self._on_feedback, on_open=open_chunk_externally,
                subcategories=subcategories,
            )
            card.pack(fill="x", pady=6, padx=2)

        if self.engine.last_expansions:
            note = "Query expanded: " + ", ".join(
                f"{key} → {phrase}" for key, phrase in self.engine.last_expansions.items())
            self.status_label.configure(text=f"{self.status_label.cget('text')} ({note})")
        if self.engine.last_related:
            note = "Related: " + ", ".join(
                f"{key} → {phrase}" for key, phrase in self.engine.last_related.items())
            self.status_label.configure(text=f"{self.status_label.cget('text')} ({note})")
        if getattr(self.engine, "last_field_filters", None):
            echo = describe_field_filters(self.engine.last_field_filters)
            if echo:
                self.status_label.configure(text=f"{self.status_label.cget('text')} [Filters: {echo}]")
        for warning in getattr(self.engine, "last_field_warnings", None) or []:
            self.status_label.configure(text=f"{self.status_label.cget('text')} ({warning})")

    def _on_feedback(self, query_id, feedback):
        query_log.record_feedback(LOG_DIR, query_id, feedback)
        messagebox.showinfo("Thanks", "Feedback recorded.")

    def _open_manage_window(self):
        """Show the admin-only management window (admins only - the only
        entry points check is_admin first)."""
        if not self.is_admin:
            return
        self._refresh_index_status()
        self._refresh_search_category_dropdown()
        if self.admin_panel_attached:
            host = self._admin_host.winfo_toplevel()
            host.deiconify()
            host.lift()
            return
        self.manage_window.deiconify()
        self.manage_window.lift()

    def _hide_manage_window(self):
        if not self.admin_panel_attached:
            self.manage_window.withdraw()

    def _on_admin_button(self):
        if self.is_admin:
            self._open_manage_window()
        else:
            self._show_admin_login()

    # ---------------- Manage Index window (admin only) ----------------

    def _build_manage_tab(self, host=None):
        # Fixed header (always visible): one-line index summary, admin
        # state, and the single primary action (Update Index) with its
        # progress. Everything else is split across three tabs so no
        # scrolling page is needed: Sources, Index, Vocabulary.
        self.category_var = tk.StringVar(value=ALL_CATEGORIES_LABEL)

        host = host or self.manage_window
        header = ttk.Frame(host, padding=(10, 8, 10, 0))
        header.pack(fill="x")

        top_row = ttk.Frame(header)
        top_row.pack(fill="x")
        self.index_summary_var = tk.StringVar(value="No index loaded.")
        ttk.Label(top_row, textvariable=self.index_summary_var,
                  font=("Segoe UI", 10, "bold")).pack(side="left")
        self.admin_logout_button = ttk.Button(top_row, text="Log Out",
                                              command=self._admin_logout, state="disabled")
        self.admin_logout_button.pack(side="right")
        self.admin_status_label = ttk.Label(top_row, text="", foreground="#a33")
        self.admin_status_label.pack(side="right", padx=(0, 10))
        # This window only opens for an admin, so there is no inline login
        # button; the widget stays (unpacked) for _update_admin_ui_state.
        self.admin_login_button = ttk.Button(top_row, text="Admin Login",
                                             command=self._show_admin_login)

        build_row = ttk.Frame(header)
        build_row.pack(fill="x", pady=(8, 0))
        self.build_button = ttk.Button(build_row, text="Update Index",
                                       command=self._start_indexing, state="disabled")
        self.build_button.pack(side="left")
        self.stop_button = ttk.Button(build_row, text="Stop", command=self._stop_indexing,
                                      state="disabled")
        self.stop_button.pack(side="left", padx=(6, 0))
        ttk.Label(build_row, text="Category:", foreground="#555").pack(side="left", padx=(12, 2))
        ttk.Label(build_row, textvariable=self.category_var).pack(side="left")
        self.build_progress_label = ttk.Label(build_row, text="Not built yet.", foreground="#555")
        self.build_progress_label.pack(side="right")

        self.build_progress = ttk.Progressbar(header, mode="determinate", maximum=1, value=0)
        self.build_progress.pack(fill="x", pady=(6, 0))

        notebook = ttk.Notebook(host)
        notebook.pack(fill="both", expand=True, padx=10, pady=(8, 10))
        sources_tab = ttk.Frame(notebook, padding=10)
        index_tab = ttk.Frame(notebook, padding=10)
        vocab_tab = ttk.Frame(notebook, padding=10)
        notebook.add(sources_tab, text="  Sources  ")
        notebook.add(index_tab, text="  Index  ")
        notebook.add(vocab_tab, text="  Vocabulary  ")

        # ---- Sources tab: where the index lives + categories & sources ----
        location_section = ttk.LabelFrame(sources_tab, text="Where the index lives", padding=8)
        location_section.pack(fill="x", pady=(0, 8))

        index_path_row = ttk.Frame(location_section)
        index_path_row.pack(fill="x", pady=(0, 2))

        self.index_dir_var = tk.StringVar(value=self.current_index_dir)
        ttk.Entry(index_path_row, textvariable=self.index_dir_var).pack(side="left", fill="x", expand=True)
        ttk.Button(index_path_row, text="Browse...", command=self._browse_index_dir).pack(side="left", padx=(6, 0))
        self.location_menubutton = ttk.Menubutton(index_path_row, text="Location...")
        location_menu = tk.Menu(self.location_menubutton, tearoff=False)
        location_menu.add_command(label="Use app folder", command=self._use_app_folder_index)
        location_menu.add_command(label="Load index from this location (no rebuild)",
                                  command=self._load_index_only)
        self.location_menubutton["menu"] = location_menu
        self.location_menubutton.pack(side="left", padx=(6, 0))
        self.index_location_label = ttk.Label(location_section, text="", foreground="#555", justify="left")
        self.index_location_label.pack(anchor="w", pady=(2, 0))

        category_section = ttk.LabelFrame(sources_tab, text="Categories & sources", padding=8)
        category_section.pack(fill="both", expand=True)

        category_row = ttk.Frame(category_section)
        category_row.pack(fill="x", pady=(0, 8))

        self.category_menu = ttk.Combobox(
            category_row, textvariable=self.category_var, state="readonly", width=32
        )
        self.category_menu.pack(side="left")
        self.category_menu.bind("<<ComboboxSelected>>", self._on_category_selected)
        ttk.Button(category_row, text="New category...", command=self._new_category).pack(side="left", padx=(6, 0))
        self.manage_menubutton = ttk.Menubutton(category_row, text="Advanced...")
        manage_menu = tk.Menu(self.manage_menubutton, tearoff=False)
        manage_menu.add_command(label="Rename category...", command=self._rename_category)
        manage_menu.add_command(label="Subcategories...", command=self._suggest_subcategories)
        manage_menu.add_command(label="Convert to independent index...",
                                command=self._convert_virtual_to_real)
        manage_menu.add_command(label="Clean up...", command=self._clean_up)
        manage_menu.add_separator()
        manage_menu.add_command(label="Remove category...", command=self._remove_category)
        self.manage_menubutton["menu"] = manage_menu
        self.manage_menubutton.pack(side="left", padx=(6, 0))

        source_box = ttk.LabelFrame(category_section, text="Sources for the category selected above")
        source_box.pack(fill="both", expand=True)

        self.source_listbox = tk.Listbox(source_box, height=6, selectmode=tk.EXTENDED)
        self.source_listbox.pack(fill="both", expand=True, padx=8, pady=(8, 4))
        if _DND_AVAILABLE:
            try:
                self.source_listbox.drop_target_register(DND_FILES)
                self.source_listbox.dnd_bind("<<Drop>>", self._on_source_drop)
            except tk.TclError:
                pass  # embedded in a host whose Tk root has no drag-and-drop support

        source_btn_row = ttk.Frame(source_box)
        source_btn_row.pack(fill="x", padx=8, pady=(0, 4))

        self.add_source_menubutton = ttk.Menubutton(source_btn_row, text="Add...")
        add_menu = tk.Menu(self.add_source_menubutton, tearoff=False)
        add_menu.add_command(label="Add files...", command=self._add_files)
        add_menu.add_command(label="Add folder...", command=self._add_folder)
        self.add_source_menubutton["menu"] = add_menu
        self.add_source_menubutton.pack(side="left")

        self.remove_source_button = ttk.Button(source_btn_row, text="Remove selected",
                                                 command=self._remove_selected_sources)
        self.remove_source_button.pack(side="left", padx=(6, 0))
        self.move_source_button = ttk.Button(source_btn_row, text="Move to...",
                                             command=self._move_selected_sources)
        self.move_source_button.pack(side="left", padx=(6, 0))

        self.source_count_label = ttk.Label(source_box, text="", foreground="#555")
        self.source_count_label.pack(anchor="w", padx=8, pady=(0, 8))
        if not _DND_AVAILABLE:
            ttk.Label(source_box, text="(install tkinterdnd2 for drag-and-drop)",
                      foreground="#999").pack(anchor="w", padx=8, pady=(0, 6))

        # ---- Index tab: status, automatic updates, log, reports ----
        status_section = ttk.LabelFrame(index_tab, text="Status", padding=8)
        status_section.pack(fill="x", pady=(0, 8))
        self.index_status_label = ttk.Label(status_section, text="", foreground="#333",
                                            justify="left", wraplength=840)
        self.index_status_label.pack(anchor="w")

        # One control for automatic updates (the old checkbox + separate
        # dialog duplicated each other). Rechecks run while the app is
        # open and admin is logged in; only changed categories rebuild.
        recheck_row = ttk.Frame(index_tab)
        recheck_row.pack(fill="x", pady=(0, 8))
        self.daily_var = tk.BooleanVar(value=bool(self.config_data.get("daily_recheck_enabled", False)))
        ttk.Checkbutton(
            recheck_row,
            text="Recheck all linked references every day",
            variable=self.daily_var,
            command=self._save_daily_setting,
        ).pack(side="left")
        self.daily_status_label = ttk.Label(recheck_row, text="", foreground="#555")
        self.daily_status_label.pack(side="left", padx=(8, 0))
        ttk.Button(recheck_row, text="PST coverage...",
                   command=self._show_pst_coverage).pack(side="right")
        ttk.Button(recheck_row, text="Check now",
                   command=self._check_now).pack(side="right", padx=(0, 6))
        self._refresh_daily_status()

        log_row = ttk.Frame(index_tab)
        log_row.pack(fill="x")
        ttk.Label(log_row, text="Indexing log:").pack(side="left")
        self.reports_menubutton = ttk.Menubutton(log_row, text="Reports...")
        reports_menu = tk.Menu(self.reports_menubutton, tearoff=False)
        reports_menu.add_command(label="Export usage log (CSV)", command=self._export_usage_log)
        reports_menu.add_command(label="Show top queries", command=self._show_top_queries)
        reports_menu.add_command(label="Show 'no good match' queries", command=self._show_no_match_queries)
        reports_menu.add_command(label="Skipped files...", command=self._show_skipped_files)
        reports_menu.add_separator()
        reports_menu.add_command(label="Export index for AI...", command=self._export_index_for_ai)
        self.reports_menubutton["menu"] = reports_menu
        self.reports_menubutton.pack(side="right")
        self.log_box = scrolledtext.ScrolledText(index_tab, height=12, state="disabled")
        self.log_box.pack(fill="both", expand=True, pady=(4, 0))

        # ---- Vocabulary tab (the expansion applies to every search) ----
        self._build_abbreviations_section(vocab_tab)

        self._refresh_category_list()

    def _build_abbreviations_section(self, parent):
        """Embedded query-vocabulary editors inside the Manage window
        (admin-only, so no extra gate needed): abbreviations (ALL-CAPS
        query tokens also search their phrases) and related terms
        (ordinary words also search their relatives, e.g. chevron
        also searches bracing)."""
        self._build_term_map_editor(
            parent, "abbreviations",
            "ALL-CAPS query words are also searched as their phrase(s):",
            "One abbreviation may hold several meanings, comma-separated.",
            key_transform=str.upper)
        ttk.Separator(parent, orient="horizontal").pack(fill="x", pady=(8, 8))
        self._build_term_map_editor(
            parent, "related_terms",
            "Ordinary query words are also searched as their relatives:",
            "Whole-word match, 3+ characters - e.g. chevron also searches bracing.",
            key_transform=str.lower)

    def _build_term_map_editor(self, parent, map_key, title, hint, key_transform):
        ttk.Label(parent, text=title).pack(anchor="w")
        ttk.Label(parent, text=hint, foreground="#555").pack(anchor="w")
        box = tk.Listbox(parent, height=5)
        box.pack(fill="x", pady=(4, 4))

        def _meanings(value):
            if isinstance(value, str):
                value = [p.strip() for p in value.split(",")]
            return [str(p or "").strip() for p in (value or []) if str(p or "").strip()]

        def refill():
            box.delete(0, "end")
            for key in sorted(self.config_data.get(map_key, {})):
                box.insert("end", f"{key}  →  {'; '.join(_meanings(self.config_data[map_key][key]))}")

        refill()

        entry_row = ttk.Frame(parent)
        entry_row.pack(fill="x")
        term_var = tk.StringVar()
        phrase_var = tk.StringVar()
        ttk.Entry(entry_row, textvariable=term_var, width=10).pack(side="left")
        ttk.Label(entry_row, text="→").pack(side="left", padx=4)
        ttk.Entry(entry_row, textvariable=phrase_var).pack(side="left", fill="x", expand=True)

        def save():
            save_config(self.config_data)
            self._attach_virtual_defs()
            refill()

        def on_add():
            key = key_transform(term_var.get().strip())
            meanings = [p.strip() for p in phrase_var.get().split(",") if p.strip()]
            if not key or not meanings:
                return
            self.config_data.setdefault(map_key, {})[key] = meanings
            term_var.set("")
            phrase_var.set("")
            save()

        def on_remove():
            for i in reversed(box.curselection()):
                key = box.get(i).split("  →  ")[0]
                self.config_data.get(map_key, {}).pop(key, None)
            save()

        btn_row = ttk.Frame(parent)
        btn_row.pack(fill="x", pady=(4, 0))
        ttk.Button(btn_row, text="Add", command=on_add).pack(side="left")
        ttk.Button(btn_row, text="Remove selected", command=on_remove).pack(side="left", padx=(6, 0))

    # ---- category management ----

    def _refresh_category_list(self):
        # Sorted so hierarchical names group naturally: a shorter name is
        # always a lexicographic prefix of its own children ("Emails" <
        # "Emails/Miko2"), so no separate tree widget is needed - see the
        # subcategory design notes in the module docstring above.
        cats = sorted(self.config_data.get("custom_categories", []))
        values = [ALL_CATEGORIES_LABEL] + cats
        self.category_menu["values"] = values
        if self.category_var.get() not in values:
            self.category_var.set(ALL_CATEGORIES_LABEL)
        self._log(f"[refresh] Categories: {', '.join(cats) if cats else '(none yet)'}")
        self._on_category_selected()

    def _new_category(self):
        raw_name = simpledialog.askstring(
            "New category",
            "Category name (use 'Parent/Child' to nest it under an existing category):",
            parent=self._dialog_owner(),
        )
        if not raw_name:
            return
        name = _sanitize_category_path(raw_name)
        if not name:
            messagebox.showerror("Invalid name", "That name has no usable characters.")
            return
        cats = self.config_data.setdefault("custom_categories", [])
        if name in cats:
            messagebox.showerror("Already exists", f"Category '{name}' already exists.")
            return
        cats.append(name)
        self.config_data.setdefault("category_sources", {})[name] = {"files": [], "folders": []}
        save_config(self.config_data)
        self._refresh_category_list()
        self.category_var.set(name)
        self._on_category_selected()

    def _descendants(self, name):
        """Every known category (real or virtual) that is `name` itself
        or nested under it ('name/...') - used by both Remove and
        Rename so deleting/renaming a parent always shows exactly what
        else it takes with it, never silently."""
        all_known = self.config_data.get("custom_categories", [])
        prefix = name + "/"
        return [c for c in all_known if c == name or c.startswith(prefix)]

    def _is_virtual(self, name):
        return name in self.config_data.get("virtual_subcategories", {})

    def _describe_virtual_rule(self, vdef):
        value = vdef.get("rule_value", "")
        if vdef.get("rule_type") == "pst_folder":
            return f"Rule: mailbox items whose top Outlook folder is '{value}'"
        if vdef.get("rule_type") == "pst_folder_path":
            mailbox_path = display_pst_folder(value)
            if vdef.get("include_descendants", True):
                return f"Rule: mailbox items in '{mailbox_path}' or its nested Outlook folders"
            return f"Rule: mailbox items directly in Outlook folder '{mailbox_path}'"
        if vdef.get("rule_type") == "term_group":
            terms = ", ".join(str(t) for t in (vdef.get("terms") or []))
            quant = "all" if vdef.get("match", "any") == "all" else "any"
            return f"Rule: items mentioning {quant} of: {terms}"
        if vdef.get("rule_type") == "inherit":
            return "No filter - everything under the parent"
        return f"Rule: files directly under top source subfolder '{value}'"

    def _update_virtual_count_label(self, name):
        vdef = self.config_data.get("virtual_subcategories", {}).get(name, {})
        parent = vdef.get("parent", "?")
        info = self.engine.count_virtual(name) if self.engine_loaded else None
        if info is None:
            self.source_count_label.configure(
                text=f"virtual subcategory of '{parent}' — parent index is not loaded"
            )
            return
        rule_type = str(vdef.get("rule_type", ""))
        if rule_type.startswith("pst_folder"):
            item_word = "emails"
        elif rule_type == "source_subfolder":
            item_word = "files"
        else:
            item_word = "items"
        self.source_count_label.configure(
            text=(f"virtual subcategory of '{parent}' — {info['chunks']} chunks "
                  f"from {info['items']} {item_word}, calculated from the parent's index")
        )

    def _cleanup_candidates(self):
        """Stale entries safe to remove: config categories with no sources
        and no built index, configured-but-never-built categories, and
        manifest names with no on-disk index folder. Sources on disk are
        never touched - only configuration and ghost manifest entries."""
        index_dir = resolve_index_dir(self.index_dir_var.get().strip() or self.current_index_dir)
        manifest_path = os.path.join(index_dir, "categories.json")
        try:
            with open(manifest_path, "r", encoding="utf-8") as f:
                manifest_names = json.load(f).get("categories", [])
        except (OSError, ValueError):
            manifest_names = []
        ghosts = [n for n in manifest_names
                  if not os.path.isdir(category_dir(index_dir, n))]
        stale_config = []
        never_built = []
        category_sources = self.config_data.get("category_sources", {})
        for name in sorted(self.config_data.get("custom_categories", [])):
            if self._is_virtual(name):
                continue
            sources = category_sources.get(name, {})
            has_sources = bool(sources.get("files") or sources.get("folders"))
            has_index = os.path.isdir(category_dir(index_dir, name))
            if not has_sources and not has_index:
                stale_config.append(name)
            elif has_sources and not has_index:
                never_built.append(name)
        return {"ghosts": ghosts, "stale_config": stale_config, "never_built": never_built}

    def _clean_up(self):
        found = self._cleanup_candidates()
        rows = ([("ghost index entry", n) for n in found["ghosts"]]
                + [("empty category (no sources, no index)", n) for n in found["stale_config"]]
                + [("configured but never built", n) for n in found["never_built"]])
        if not rows:
            messagebox.showinfo("Clean up", "Nothing stale found - configuration and index agree.")
            return
        dlg = tk.Toplevel(self)
        dlg.title("Clean up stale entries")
        dlg.geometry("560x420")
        dlg.transient(self._dialog_owner())
        dlg.grab_set()
        ttk.Label(dlg, text="Checked entries will be forgotten (sources on disk are never touched):",
                  padding=(10, 10, 10, 0), wraplength=520).pack(anchor="w")
        checks = []
        for kind, name in rows:
            var = tk.BooleanVar(value=True)
            ttk.Checkbutton(dlg, text=f"{name}  ({kind})", variable=var).pack(anchor="w", padx=10)
            checks.append((kind, name, var))

        def on_remove():
            chosen = [(k, n) for k, n, v in checks if v.get()]
            if not chosen:
                return
            if not messagebox.askyesno(
                    "Confirm cleanup",
                    "Forget these entries?\n\n" + "\n".join(f"  • {n} ({k})" for k, n in chosen),
                    parent=dlg):
                return
            index_dir = resolve_index_dir(self.index_dir_var.get().strip() or self.current_index_dir)
            cats = self.config_data.get("custom_categories", [])
            category_sources = self.config_data.get("category_sources", {})
            virtual_defs = self.config_data.get("virtual_subcategories", {})
            removed = []
            for kind, name in chosen:
                if kind != "ghost index entry":
                    if name in cats:
                        cats.remove(name)
                    category_sources.pop(name, None)
                    for vname in [v for v, vdef in virtual_defs.items()
                                  if vdef.get("parent") == name]:
                        virtual_defs.pop(vname, None)
                removed.append(name)
            save_config(self.config_data)
            manifest_path = os.path.join(index_dir, "categories.json")
            try:
                with open(manifest_path, "r", encoding="utf-8") as f:
                    manifest = json.load(f)
                removed_ghosts = {n for k, n in chosen if k == "ghost index entry"}
                manifest["categories"] = sorted(
                    c for c in manifest.get("categories", []) if c not in removed_ghosts)
                with open(manifest_path, "w", encoding="utf-8") as f:
                    json.dump(manifest, f, indent=2)
            except (OSError, ValueError) as e:
                messagebox.showerror("Manifest update failed", str(e))
                return
            self._refresh_category_list()
            self.engine = SearchEngine(self.current_index_dir)
            self.engine_loaded = self.engine.load()
            self._attach_virtual_defs()
            self._refresh_index_status()
            self._refresh_search_category_dropdown()
            self._log(f"[cleanup] Forgot: {', '.join(removed)}.")
            dlg.destroy()

        footer = ttk.Frame(dlg, padding=10)
        footer.pack(fill="x")
        ttk.Button(footer, text="Remove checked", command=on_remove).pack(side="right")
        ttk.Button(footer, text="Cancel", command=dlg.destroy).pack(side="right", padx=(6, 0))

    def _remove_category(self):
        selected = self.category_var.get()
        if selected == ALL_CATEGORIES_LABEL or not selected:
            messagebox.showinfo("Choose a category", "Select a specific category to remove first.")
            return

        affected = self._descendants(selected)
        lines = []
        for c in affected:
            kind = "virtual subcategory" if self._is_virtual(c) else "built index"
            detail = ""
            if not self._is_virtual(c) and self.engine_loaded and c in self.engine.categories:
                detail = f" — {len(self.engine.categories[c].chunks)} chunks"
            lines.append(f"  • {c}  ({kind}{detail})")
        extra_note = (
            "\n\nThese nested subcategories will be removed too:\n" + "\n".join(lines[1:])
            if len(affected) > 1 else ""
        )
        forgotten = [c for c in affected if not self._is_virtual(c)]
        forgotten_note = (
            "\n\nThese categories will also forget their assigned source files/folders "
            "(the files themselves stay on disk and can be re-assigned later):\n"
            + "\n".join(f"  • {c}" for c in forgotten)
            if forgotten else ""
        )
        if not messagebox.askyesno(
            "Remove category",
            f"Remove '{selected}'?\n\nGUARANTEES:\n"
            f"  • Source files/folders on disk are NEVER deleted.\n"
            f"  • Other categories and their indexes are NOT touched.\n"
            f"  • Only the built index(es) below and their saved filter rules go away.\n\n"
            f"Real categories: this deletes their BUILT INDEX only — source files/folders "
            f"on disk are not touched, and can be reassigned to a new category later. "
            f"Virtual subcategories are just a saved filter rule; removing one doesn't "
            f"touch their parent's index at all."
            f"{extra_note}"
            f"{forgotten_note}"
        ):
            return

        index_dir = resolve_index_dir(self.index_dir_var.get().strip() or self.current_index_dir)
        cats = self.config_data.get("custom_categories", [])
        category_sources = self.config_data.get("category_sources", {})
        virtual_subcategories = self.config_data.get("virtual_subcategories", {})

        for c in affected:
            if self._is_virtual(c):
                virtual_subcategories.pop(c, None)
            else:
                cat_dir = category_dir(index_dir, c)
                if os.path.isdir(cat_dir):
                    shutil.rmtree(cat_dir, ignore_errors=True)
                remove_category_from_manifest(index_dir, c)
                category_sources.pop(c, None)
            if c in cats:
                cats.remove(c)

        save_config(self.config_data)

        self._refresh_category_list()
        # The removed category's index is gone - refresh the loaded engine too.
        self.engine = SearchEngine(self.current_index_dir)
        self.engine_loaded = self.engine.load()
        self._attach_virtual_defs()
        self._refresh_index_status()
        self._refresh_search_category_dropdown()

    def _rename_category(self):
        selected = self.category_var.get()
        if selected == ALL_CATEGORIES_LABEL or not selected:
            messagebox.showinfo("Choose a category", "Select a specific category to rename first.")
            return

        raw_new = simpledialog.askstring(
            "Rename category", f"New name for '{selected}':", initialvalue=selected, parent=self._dialog_owner()
        )
        if not raw_new:
            return
        new_name = _sanitize_category_path(raw_new)
        if not new_name or new_name == selected:
            return

        affected = self._descendants(selected)
        renames = {c: new_name + c[len(selected):] for c in affected}

        all_known = set(self.config_data.get("custom_categories", []))
        untouched = all_known - set(affected)
        collisions = set(renames.values()) & untouched
        if collisions:
            messagebox.showerror(
                "Name already in use",
                f"Can't rename — this would collide with existing categor"
                f"{'y' if len(collisions) == 1 else 'ies'}: {', '.join(sorted(collisions))}"
            )
            return

        index_dir = resolve_index_dir(self.index_dir_var.get().strip() or self.current_index_dir)
        old_dir = category_dir(index_dir, selected)
        new_dir = category_dir(index_dir, new_name)
        if os.path.isdir(new_dir):
            messagebox.showerror(
                "Destination already exists",
                f"A folder already exists on disk at the new location:\n{new_dir}\n\n"
                f"Remove or rename it first."
            )
            return

        lines = "\n".join(f"  • {old} → {new}" for old, new in sorted(renames.items()))
        if not messagebox.askyesno("Rename category", f"Rename the following?\n\n{lines}"):
            return

        # A single disk move of the top-level directory carries every
        # nested child along automatically, since hierarchical names are
        # physically nested (category_dir("A/B") lives inside
        # category_dir("A")) - no need to move each child separately.
        if os.path.isdir(old_dir):
            os.makedirs(os.path.dirname(new_dir), exist_ok=True)
            try:
                shutil.move(old_dir, new_dir)
            except Exception as e:
                messagebox.showerror("Rename failed", f"Could not move the index folder:\n{e}")
                return

        real_renames = {old: new for old, new in renames.items() if not self._is_virtual(old)}
        if real_renames:
            rename_category_in_manifest(index_dir, real_renames)

        cats = self.config_data.get("custom_categories", [])
        category_sources = self.config_data.get("category_sources", {})
        virtual_subcategories = self.config_data.get("virtual_subcategories", {})

        for old, new in renames.items():
            if old in cats:
                cats[cats.index(old)] = new
            if old in category_sources:
                category_sources[new] = category_sources.pop(old)
            if old in virtual_subcategories:
                vdef = virtual_subcategories.pop(old)
                if vdef.get("parent") in renames:
                    vdef["parent"] = renames[vdef["parent"]]
                virtual_subcategories[new] = vdef

        save_config(self.config_data)

        self.category_var.set(new_name)
        self._refresh_category_list()
        self.engine = SearchEngine(self.current_index_dir)
        self.engine_loaded = self.engine.load()
        self._attach_virtual_defs()
        self._refresh_index_status()
        self._refresh_search_category_dropdown()

    def _real_category_ancestor(self, name):
        """Nearest real category above a (possibly virtual) category name."""
        seen = set()
        current = name
        while self._is_virtual(current):
            if current in seen:
                return None
            seen.add(current)
            current = self.config_data.get("virtual_subcategories", {}).get(current, {}).get("parent", "")
            if not current or current == ALL_CATEGORIES_LABEL:
                return None
        if current and current in self.config_data.get("custom_categories", []):
            return current
        return None

    def _create_virtual_subcategories(self, display_base, parent, items):
        """Validate and save new virtual subcategories.

        items: list of (raw_child_name, vdef_dict, fallback_label). The
        vdef's parent is forced to the real parent category. Returns True
        on success; shows a messagebox and returns False when nothing was
        chosen or validation fails.
        """
        if not items:
            messagebox.showinfo("Nothing selected", "Check at least one row to create.")
            return False
        invalid, collisions, creations = [], [], []
        known = set(self.config_data.get("custom_categories", []))
        for raw_child, vdef, fallback in items:
            child = _sanitize_category_name(raw_child)
            if not child:
                invalid.append(fallback)
                continue
            full = f"{display_base}/{child}"
            if full in known:
                collisions.append(full)
                continue
            known.add(full)
            vdef = dict(vdef)
            vdef["parent"] = parent
            creations.append((full, vdef))
        if invalid:
            messagebox.showerror(
                "Invalid name",
                "These rows have no usable characters after cleanup:\n" + "\n".join(sorted(invalid))
            )
            return False
        if collisions:
            messagebox.showerror(
                "Already exists",
                "These subcategories already exist - uncheck or rename them:\n"
                + "\n".join(sorted(collisions))
            )
            return False
        cats = self.config_data.get("custom_categories", [])
        virtual_defs = self.config_data.setdefault("virtual_subcategories", {})
        for full, vdef in creations:
            cats.append(full)
            virtual_defs[full] = vdef
        save_config(self.config_data)
        self._refresh_category_list()
        self._attach_virtual_defs()
        self._refresh_index_status()
        self._refresh_search_category_dropdown()
        self._log(f"[subcategories] Created under '{display_base}': {', '.join(full for full, _v in creations)}")
        return True

    def _convert_virtual_to_real(self):
        """Turn the selected virtual subcategory into an independent real
        category with the same name: drops the filter rule, starts with
        empty sources ready for manual assignment."""
        selected = self.category_var.get()
        if not selected or not self._is_virtual(selected):
            messagebox.showinfo("Convert to independent index",
                                "Select a virtual subcategory first.")
            return
        if not messagebox.askyesno(
                "Convert to independent index",
                f"'{selected}' will stop being a filter and become an independent "
                f"category with no sources yet. Assign its folders afterwards, then build.\n\n"
                f"The parent index is not touched. Continue?"):
            return
        self.config_data.get("virtual_subcategories", {}).pop(selected, None)
        self.config_data.setdefault("category_sources", {})[selected] = {"files": [], "folders": []}
        save_config(self.config_data)
        self._refresh_category_list()
        self.category_var.set(selected)
        self._on_category_selected()
        self._attach_virtual_defs()
        self._refresh_index_status()
        self._refresh_search_category_dropdown()
        self._log(f"[subcategories] Converted '{selected}' to an independent index.")
        return

    def _create_real_subcategory(self, display_base, child):
        """Create a nested REAL category (independent index, own folders)
        under display_base, then select it so sources can be assigned
        immediately. Returns True on success."""
        full = f"{display_base}/{child}"
        cats = self.config_data.setdefault("custom_categories", [])
        if full in cats:
            messagebox.showerror("Already exists", f"Category '{full}' already exists.")
            return False
        cats.append(full)
        self.config_data.setdefault("category_sources", {})[full] = {"files": [], "folders": []}
        save_config(self.config_data)
        self._refresh_category_list()
        self.category_var.set(full)
        self._on_category_selected()
        self._log(f"[subcategories] Created independent index '{full}' - assign its folders, then build.")
        return True

    def _suggest_subcategories(self):
        # Simple creation form only: pick a parent (a category or another
        # subcategory), type a name, optionally limit what it matches.
        # No preloaded suggestion lists.
        cats = self.config_data.get("custom_categories", [])
        if not cats:
            messagebox.showinfo("No categories", "Create a category first.")
            return
        initial = self.category_var.get()
        if not initial or initial == ALL_CATEGORIES_LABEL or initial not in cats:
            initial = cats[0]

        dlg = tk.Toplevel(self)
        dlg.title("New subcategory")
        dlg.geometry("560x460")
        dlg.transient(self._dialog_owner())
        dlg.grab_set()

        ttk.Label(dlg, text="Create a subcategory under a category - or under another subcategory.",
                  foreground="#555", padding=(10, 10, 10, 0), wraplength=520).pack(anchor="w")

        kind_var = tk.StringVar(value="filter")
        kind_row = ttk.Frame(dlg, padding=(10, 6, 10, 0))
        kind_row.pack(fill="x", anchor="w")
        ttk.Label(kind_row, text="Kind:").pack(side="left")
        ttk.Radiobutton(kind_row, text="Filter view (no rebuild)",
                        variable=kind_var, value="filter").pack(side="left", padx=(6, 0))
        ttk.Radiobutton(kind_row, text="Independent index (own folders, built separately)",
                        variable=kind_var, value="real").pack(side="left", padx=(6, 0))

        parent_row = ttk.Frame(dlg, padding=(10, 6, 10, 0))
        parent_row.pack(fill="x")
        ttk.Label(parent_row, text="Under:").pack(side="left")
        parent_var = tk.StringVar(value=initial)
        parent_combo = ttk.Combobox(parent_row, textvariable=parent_var,
                                    values=sorted(cats), state="readonly", width=40)
        parent_combo.pack(side="left", padx=(6, 0))

        name_row = ttk.Frame(dlg, padding=(10, 6, 10, 0))
        name_row.pack(fill="x")
        ttk.Label(name_row, text="Name:").pack(side="left")
        name_var = tk.StringVar()
        ttk.Entry(name_row, textvariable=name_var, width=40).pack(side="left", padx=(6, 0))
        full_var = tk.StringVar(value="")
        ttk.Label(dlg, textvariable=full_var, foreground="#555",
                  padding=(10, 0, 10, 0)).pack(anchor="w")

        limit_var = tk.StringVar(value="inherit")
        limit_row = ttk.Frame(dlg, padding=(10, 6, 10, 0))
        limit_row.pack(fill="x", anchor="w")
        ttk.Label(limit_row, text="Matches:").pack(side="left")
        for label, value in (("Everything under it", "inherit"),
                             ("Mailbox folder", "pst_folder_path"),
                             ("Source subfolder", "source_subfolder"),
                             ("Terms", "term_group")):
            ttk.Radiobutton(limit_row, text=label, variable=limit_var,
                            value=value).pack(side="left", padx=(6, 0))

        value_frame = ttk.Frame(dlg, padding=(10, 2, 10, 0))
        value_frame.pack(fill="x")
        mail_value_var = tk.StringVar()
        mail_desc_var = tk.BooleanVar(value=True)
        folder_value_var = tk.StringVar()
        terms_value_var = tk.StringVar()
        terms_match_var = tk.StringVar(value="any")
        value_widgets = []

        def clear_value_frame():
            for widget in value_frame.winfo_children():
                widget.destroy()
            value_widgets.clear()

        def state():
            """Resolve the picker to (display_base, real_parent) or (None, error)."""
            display_base = parent_var.get()
            if not display_base or display_base not in cats:
                return None, "Pick a parent first."
            if len(display_base.split("/")) >= CATEGORY_MAX_DEPTH:
                return None, f"'{display_base}' is already at maximum depth."
            real = self._real_category_ancestor(display_base)
            if not real:
                return None, f"'{display_base}' has no built parent category."
            if kind_var.get() != "real" and (
                    not self.engine_loaded or real not in self.engine.categories):
                return None, f"Build '{real}' first."
            return (display_base, real), None

        def current_vdef():
            resolved, _err = state()
            if resolved is None:
                return None
            _display_base, real = resolved
            kind = limit_var.get()
            if kind == "inherit":
                return {"rule_type": "inherit"}
            if kind == "pst_folder_path":
                path = mail_value_var.get().strip()
                if not path:
                    return None
                return {"rule_type": "pst_folder_path", "rule_value": path,
                        "include_descendants": bool(mail_desc_var.get())}
            if kind == "source_subfolder":
                if not folder_value_var.get():
                    return None
                return {"rule_type": "source_subfolder",
                        "rule_value": folder_value_var.get()}
            terms = [t.strip() for t in terms_value_var.get().split(",") if t.strip()]
            if not terms:
                return None
            return {"rule_type": "term_group", "terms": terms,
                    "match": terms_match_var.get()}

        preview_var = tk.StringVar(value="")
        ttk.Label(dlg, textvariable=preview_var, foreground="#2a6",
                  font=("Segoe UI", 10, "bold"),
                  padding=(10, 6, 10, 0), wraplength=520).pack(anchor="w")

        def refresh_preview(*_args):
            resolved, err = state()
            if resolved is None:
                full_var.set("")
                preview_var.set(err or "")
                return
            display_base, real = resolved
            child = _sanitize_category_name(name_var.get())
            full_var.set(f"Will create: {display_base}/{child}" if child
                         else f"Will create under: {display_base}/…")
            if kind_var.get() == "real":
                preview_var.set("Will hold its own folders - assign them in Manage, then build.")
                return
            vdef = current_vdef()
            if vdef is None:
                preview_var.set("Describe what it matches above to see the count.")
                return
            chunks = self.engine.categories[real].chunks
            roots = ((self.config_data.get("category_sources", {}).get(real) or {})
                     .get("folders", []))
            matched = [c for c in chunks if matches_virtual_rule(c, vdef, roots)]
            if vdef["rule_type"].startswith("pst_folder"):
                items = len({c.get("pst_entry_key") for c in matched})
                unit = "emails"
            elif vdef["rule_type"] == "term_group":
                items = len({c.get("pst_entry_key") or c.get("source_path") for c in matched})
                unit = "items"
            elif vdef["rule_type"] == "inherit":
                items = len({c.get("pst_entry_key") or c.get("source_path") for c in matched})
                unit = "items"
            else:
                items = len({c.get("source_path") for c in matched})
                unit = "files"
            preview_var.set(f"Matches {len(matched)} chunks from {items} {unit}.")

        def show_value_widgets(*_args):
            clear_value_frame()
            kind = limit_var.get()
            if kind == "pst_folder_path":
                ttk.Label(value_frame, text="Mailbox folder path:").pack(anchor="w")
                ttk.Entry(value_frame, textvariable=mail_value_var, width=60).pack(fill="x")
                ttk.Checkbutton(value_frame, text="Include mail from deeper nested folders",
                                variable=mail_desc_var).pack(anchor="w")
            elif kind == "source_subfolder":
                resolved, _err = state()
                options = []
                if resolved is not None:
                    _display_base, real = resolved
                    roots = ((self.config_data.get("category_sources", {}).get(real) or {})
                             .get("folders", []))
                    chunks = (self.engine.categories.get(real).chunks
                              if self.engine_loaded else [])
                    options = sorted({relative_top_segment(c.get("source_path", ""), roots)
                                      for c in chunks if not c.get("is_pst")} - {None})
                if options and folder_value_var.get() not in options:
                    folder_value_var.set(options[0])
                ttk.Label(value_frame, text="Top source subfolder:").pack(anchor="w")
                ttk.Combobox(value_frame, textvariable=folder_value_var,
                             values=options, width=58,
                             state="readonly" if options else "disabled").pack(fill="x")
            elif kind == "term_group":
                ttk.Label(value_frame, text="Terms (comma-separated):").pack(anchor="w")
                ttk.Entry(value_frame, textvariable=terms_value_var, width=60).pack(fill="x")
                match_row = ttk.Frame(value_frame)
                match_row.pack(anchor="w", pady=(2, 0))
                ttk.Radiobutton(match_row, text="Match ANY term",
                                variable=terms_match_var, value="any").pack(side="left")
                ttk.Radiobutton(match_row, text="Match ALL terms",
                                variable=terms_match_var, value="all").pack(side="left", padx=(12, 0))
            refresh_preview()

        def show_kind(*_args):
            if kind_var.get() == "real":
                limit_row.pack_forget()
                value_frame.pack_forget()
            else:
                limit_row.pack(fill="x", anchor="w")
                value_frame.pack(fill="x")
                show_value_widgets()
            refresh_preview()

        kind_var.trace_add("write", show_kind)

        parent_var.trace_add("write", lambda *_a: (show_value_widgets(), refresh_preview()))
        limit_var.trace_add("write", show_value_widgets)
        for var in (name_var, mail_value_var, folder_value_var,
                    terms_value_var, terms_match_var, mail_desc_var):
            var.trace_add("write", refresh_preview)
        show_value_widgets()

        def on_create():
            resolved, err = state()
            if resolved is None:
                messagebox.showinfo("Can't create", err or "Pick a parent first.")
                return
            display_base, real = resolved
            child = _sanitize_category_name(name_var.get())
            if not child:
                messagebox.showerror("Invalid name", "That name has no usable characters.")
                return
            if kind_var.get() == "real":
                if self._create_real_subcategory(display_base, child):
                    dlg.destroy()
                return
            vdef = current_vdef()
            if vdef is None:
                messagebox.showinfo("Nothing to match",
                                    "Describe what the subcategory matches first.")
                return
            label = {"inherit": "everything under it",
                     "pst_folder_path": vdef["rule_value"],
                     "source_subfolder": vdef["rule_value"],
                     "term_group": ", ".join(vdef["terms"])}[vdef["rule_type"]]
            if self._create_virtual_subcategories(display_base, real,
                                                  [(name_var.get(), vdef, label)]):
                dlg.destroy()

        footer = ttk.Frame(dlg, padding=10)
        footer.pack(fill="x")
        ttk.Button(footer, text="Create subcategory", command=on_create).pack(side="right")
        ttk.Button(footer, text="Cancel", command=dlg.destroy).pack(side="right", padx=(6, 0))

        # (Old tabbed suggestion dialog removed - see _suggest_subcategories above.)

    # ---- source files/folders picker (per selected category) ----

    def _on_category_selected(self, event=None):
        previous = self._editing_category
        if previous and previous != ALL_CATEGORIES_LABEL:
            self._save_listbox_to_category(previous)
        current = self.category_var.get()
        self._editing_category = current
        self._load_category_into_listbox(current)
        self._refresh_build_button()

    def _refresh_build_button(self):
        """The primary build action always names its target, so 'All
        categories' unambiguously means a full rebuild."""
        if not hasattr(self, "build_button"):
            return
        selected = self.category_var.get() if hasattr(self, "category_var") else ""
        if not selected or selected == ALL_CATEGORIES_LABEL:
            self.build_button.configure(text="Build All Categories")
        else:
            self.build_button.configure(text=f"Build '{selected}'")

    def _load_category_into_listbox(self, category):
        # Must (re-)enable BEFORE delete/insert: a disabled Listbox
        # silently ignores both, so switching straight from the
        # "All categories" placeholder into a real category would
        # otherwise leave that placeholder row stuck at the top forever.
        self.source_listbox.configure(state="normal")
        self.source_listbox.delete(0, "end")
        is_real_category = category and category != ALL_CATEGORIES_LABEL and not self._is_virtual(category)

        if not category or category == ALL_CATEGORIES_LABEL:
            self.source_listbox.insert(
                "end", "(select or create a specific category above to add its files/folders)"
            )
            self.source_listbox.configure(state="disabled")
            self.add_source_menubutton.configure(state="disabled")
            self.remove_source_button.configure(state="disabled")
            self.move_source_button.configure(state="disabled")
            self._update_source_count_label({"files": [], "folders": []})
            return

        if self._is_virtual(category):
            vdef = self.config_data.get("virtual_subcategories", {})[category]
            self.source_listbox.insert("end", f"(virtual subcategory — part of '{vdef.get('parent', '?')}')")
            self.source_listbox.insert("end", self._describe_virtual_rule(vdef))
            self.source_listbox.insert("end", "Select the parent category to change its sources or rebuild it.")
            self.source_listbox.insert("end", "Manage → Convert to independent index gives it its own folders.")
            self.source_listbox.configure(state="disabled")
            self.add_source_menubutton.configure(state="disabled")
            self.remove_source_button.configure(state="disabled")
            self.move_source_button.configure(state="disabled")
            self._update_virtual_count_label(category)
            return

        self.add_source_menubutton.configure(state="normal")
        self.remove_source_button.configure(state="normal")
        self.move_source_button.configure(state="normal")

        sources = self.config_data.get("category_sources", {}).get(category, {"files": [], "folders": []})
        for folder in sources.get("folders", []):
            self.source_listbox.insert("end", f"[folder] {folder}")
        for f in sources.get("files", []):
            self.source_listbox.insert("end", f"[file] {f}")
        self._update_source_count_label(sources, category)

    def _current_listbox_sources(self):
        files, folders = [], []
        for i in range(self.source_listbox.size()):
            entry = self.source_listbox.get(i)
            if entry.startswith("[folder] "):
                folders.append(entry[len("[folder] "):])
            elif entry.startswith("[file] "):
                files.append(entry[len("[file] "):])
        return {"files": files, "folders": folders}

    def _save_listbox_to_category(self, category):
        if not category or category == ALL_CATEGORIES_LABEL or self._is_virtual(category):
            return
        sources = self._current_listbox_sources()
        self.config_data.setdefault("category_sources", {})[category] = sources
        save_config(self.config_data)
        self._update_source_count_label(sources, category)

    def _categories_using_source(self, path):
        """Real categories (besides the caller's) a file/folder belongs to.

        The same reference file may back several categories at once - each
        category keeps its own independent sub-index, so rebuilding one
        never touches the others.
        """
        target = os.path.normcase(os.path.abspath(path))
        found = set()
        for category, sources in self.config_data.get("category_sources", {}).items():
            if self._is_virtual(category):
                continue
            for f in (sources or {}).get("files", []):
                if os.path.normcase(os.path.abspath(f)) == target:
                    found.add(category)
            for d in (sources or {}).get("folders", []):
                root = os.path.normcase(os.path.abspath(d))
                if target == root or target.startswith(root + os.sep):
                    found.add(category)
        return sorted(found)

    def _update_source_count_label(self, sources, category=None):
        files = sources.get("files", [])
        folders = sources.get("folders", [])
        pst_count = sum(1 for f in files if os.path.splitext(f)[1].lower() in PST_EXTENSIONS)
        text = f"folders: {len(folders)}   files: {len(files)}   .pst/.ost: {pst_count}"
        if pst_count and not _pypff_available():
            text += ("   \u26a0 no PST backend available - .pst/.ost won't be indexed until you install "
                     "libpff-python/pypff or pywin32 (see requirements.txt)")
        if category and category != ALL_CATEGORIES_LABEL and not self._is_virtual(category):
            shared = set()
            for path in list(files) + list(folders):
                shared.update(c for c in self._categories_using_source(path) if c != category)
            if shared:
                text += f"   Also assigned to: {', '.join(sorted(shared))}"
        self.source_count_label.configure(text=text)

    def _append_sources(self, files=None, folders=None):
        if self._editing_category in (None, ALL_CATEGORIES_LABEL):
            messagebox.showinfo("Choose a category", "Select or create a specific category first.")
            return
        if self._is_virtual(self._editing_category):
            messagebox.showinfo(
                "Virtual subcategory",
                "Virtual subcategories have no independent source list - select the "
                "parent category to change its files/folders."
            )
            return
        existing = {self.source_listbox.get(i) for i in range(self.source_listbox.size())}
        for f in files or []:
            row = f"[file] {f}"
            if row not in existing:
                self.source_listbox.insert("end", row)
                existing.add(row)
        for d in folders or []:
            row = f"[folder] {d}"
            if row not in existing:
                self.source_listbox.insert("end", row)
                existing.add(row)
        self._save_listbox_to_category(self._editing_category)

    def _add_files(self):
        paths = filedialog.askopenfilenames(title="Select reference file(s) to add")
        if paths:
            self._append_sources(files=list(paths))

    def _add_folder(self):
        path = filedialog.askdirectory(title="Select a folder to add")
        if path:
            self._append_sources(folders=[path])

    def _remove_selected_sources(self):
        if self._is_virtual(self._editing_category):
            messagebox.showinfo(
                "Virtual subcategory",
                "Virtual subcategories have no independent source list - select the "
                "parent category to change its files/folders."
            )
            return
        selection = list(self.source_listbox.curselection())
        for i in reversed(selection):
            self.source_listbox.delete(i)
        self._save_listbox_to_category(self._editing_category)

    def _move_selected_sources(self):
        """Move the selected source rows to another real category: removed
        here, added there, then both rebuilt on confirmation so the index
        follows the assignment."""
        src = self._editing_category
        if not src or src == ALL_CATEGORIES_LABEL or self._is_virtual(src):
            return
        selection = list(self.source_listbox.curselection())
        if not selection:
            messagebox.showinfo("Move to...", "Select source files/folders first.")
            return
        dests = sorted(c for c in self.config_data.get("custom_categories", [])
                       if c != src and not self._is_virtual(c))
        if not dests:
            messagebox.showinfo("Move to...", "No other real category to move to yet.")
            return
        dlg = tk.Toplevel(self)
        dlg.title(f"Move from '{src}'")
        dlg.geometry("420x140")
        dlg.transient(self._dialog_owner())
        dlg.grab_set()
        ttk.Label(dlg, text="Move the selected source(s) to:",
                  padding=(10, 10, 10, 0)).pack(anchor="w")
        dest_var = tk.StringVar(value=dests[0])
        ttk.Combobox(dlg, textvariable=dest_var, values=dests,
                     state="readonly", width=44).pack(fill="x", padx=10)

        def on_move():
            dest = dest_var.get()
            if not dest or dest == src:
                return
            rows = [self.source_listbox.get(i) for i in selection]
            files = [r[len("[file] "):] for r in rows if r.startswith("[file] ")]
            folders = [r[len("[folder] "):] for r in rows if r.startswith("[folder] ")]
            if not files and not folders:
                dlg.destroy()
                return
            for i in reversed(selection):
                self.source_listbox.delete(i)
            self._save_listbox_to_category(src)
            dest_sources = self.config_data.setdefault("category_sources", {}).setdefault(
                dest, {"files": [], "folders": []})
            for f in files:
                if f not in dest_sources.get("files", []):
                    dest_sources.setdefault("files", []).append(f)
            for d in folders:
                if d not in dest_sources.get("folders", []):
                    dest_sources.setdefault("folders", []).append(d)
            save_config(self.config_data)
            self._log(f"[sources] Moved {len(files)} file(s), {len(folders)} folder(s) "
                      f"from '{src}' to '{dest}'.")
            dlg.destroy()
            if messagebox.askyesno("Move to...",
                                   f"Moved to '{dest}'.\n\nRebuild both categories now so "
                                   f"search reflects the move?"):
                if not self.is_admin:
                    messagebox.showerror("Admin login required",
                                         "Log in as admin to rebuild.")
                    return
                self._run_build([src, dest], clear_log=False,
                                reroute_note=f"[build] Rebuilding after move: '{src}' + '{dest}'.")

        footer = ttk.Frame(dlg, padding=10)
        footer.pack(fill="x")
        ttk.Button(footer, text="Move", command=on_move).pack(side="right")
        ttk.Button(footer, text="Cancel", command=dlg.destroy).pack(side="right", padx=(6, 0))

    def _on_source_drop(self, event):
        if self._editing_category in (None, ALL_CATEGORIES_LABEL):
            messagebox.showinfo("Choose a category", "Select or create a specific category before dropping files.")
            return
        if self._is_virtual(self._editing_category):
            messagebox.showinfo(
                "Virtual subcategory",
                "Virtual subcategories have no independent source list - select the "
                "parent category before dropping files."
            )
            return
        raw_paths = self.tk.splitlist(event.data)
        files, folders = [], []
        for p in raw_paths:
            if os.path.isdir(p):
                folders.append(p)
            elif os.path.isfile(p):
                files.append(p)
        self._append_sources(files=files, folders=folders)

    def _index_setting_from_ui(self):
        """Normalize the index-location entry without saving it yet."""
        if hasattr(self, "index_dir_var"):
            text = self.index_dir_var.get().strip()
            if text:
                return normalize_index_setting(text)
        return normalize_index_setting(self.config_data.get("index_dir"))

    def _persist_index_setting(self, raw, reason=""):
        """Save a portable-or-absolute index setting and refresh runtime state."""
        setting = normalize_index_setting(raw)
        self.config_data["index_dir"] = setting
        save_config(self.config_data)
        self.current_index_dir = resolve_index_dir(setting)
        if hasattr(self, "index_dir_var"):
            self.index_dir_var.set(self.current_index_dir)
        self._refresh_index_location_label()
        if reason:
            self._log(reason)
        return self.current_index_dir

    def _refresh_index_location_label(self):
        if not hasattr(self, "index_location_label"):
            return
        if hasattr(self, "index_dir_var"):
            text = self.index_dir_var.get().strip()
            raw = text or self.config_data.get("index_dir")
        else:
            raw = self.config_data.get("index_dir")
        state = index_location_state(raw)
        if state["is_app_relative"]:
            scope = "App-folder index"
        else:
            scope = "Custom location outside app folder"
        existence = "folder found" if state["exists"] else "folder not found yet"
        self.index_location_label.configure(
            text=(f"Saved setting: {state['setting']}\n"
                  f"Resolved: {state['resolved']} ({scope}; {existence})")
        )
        if state["exists"]:
            self.index_location_label.configure(foreground="#555")
        else:
            self.index_location_label.configure(foreground="#a33")

    def _use_app_folder_index(self):
        self._persist_index_setting(
            portable_index_dir(os.path.join(APP_DIR, "index")),
            "Index location reset to the application folder.",
        )

    def _browse_index_dir(self):
        chosen = filedialog.askdirectory(title="Select where the index should be saved/read (can be a shared network folder)")
        if chosen:
            self.index_dir_var.set(chosen)
            self._refresh_index_location_label()

    # ---- admin login ----

    def _show_admin_login(self):
        dialog = tk.Toplevel(self)
        dialog.title("Admin Login")
        dialog.geometry("320x180")
        dialog.transient(self._dialog_owner())
        dialog.grab_set()

        ttk.Label(dialog, text="Username:").pack(anchor="w", padx=12, pady=(12, 0))
        user_var = tk.StringVar()
        user_entry = ttk.Entry(dialog, textvariable=user_var)
        user_entry.pack(fill="x", padx=12)

        ttk.Label(dialog, text="Password:").pack(anchor="w", padx=12, pady=(8, 0))
        pass_var = tk.StringVar()
        pass_entry = ttk.Entry(dialog, textvariable=pass_var, show="*")
        pass_entry.pack(fill="x", padx=12)

        status_label = ttk.Label(dialog, text="", foreground="#a33")
        status_label.pack(anchor="w", padx=12, pady=(4, 0))

        login_button = None  # set below, referenced inside submit()

        def submit():
            # Checking credentials reads DEA_Config.xlsx over the network
            # (a UNC path) - if that drive is slow or unreachable, this
            # can take a long time. Doing it on a background thread keeps
            # the whole app from freezing while it waits; the dialog just
            # shows "Checking..." until it resolves.
            username = user_var.get().strip()
            password = pass_var.get()
            login_button.configure(state="disabled")
            status_label.configure(
                text="Checking credentials... (this may take a moment if the "
                     "network config file is slow to reach)",
                foreground="#555",
            )

            def worker():
                ok = auth.verify_admin(username, password)
                dialog.after(0, on_result, ok)

            def on_result(ok):
                if not dialog.winfo_exists():
                    return  # user closed the dialog while the check was running
                if ok:
                    self.is_admin = True
                    self._update_admin_ui_state()
                    dialog.destroy()
                    self._open_manage_window()
                else:
                    login_button.configure(state="normal")
                    status_label.configure(text="Incorrect username or password.", foreground="#a33")

            threading.Thread(target=worker, daemon=True).start()

        pass_entry.bind("<Return>", lambda e: submit())
        button_row = ttk.Frame(dialog)
        button_row.pack(fill="x", padx=12, pady=(10, 0))
        login_button = ttk.Button(button_row, text="Log In", command=submit)
        login_button.pack(side="left")
        ttk.Button(button_row, text="Cancel", command=dialog.destroy).pack(side="left", padx=(6, 0))

        user_entry.focus_set()

    def _admin_logout(self):
        self.is_admin = False
        self._hide_manage_window()
        self._update_admin_ui_state()

    def _update_admin_ui_state(self):
        if self.is_admin:
            self.admin_status_label.configure(text="Admin", foreground="#2a6")
            self.admin_login_button.configure(state="disabled")
            self.admin_logout_button.configure(state="normal")
            if not self.indexing_in_progress:
                self.build_button.configure(state="normal")
            self.search_admin_button.configure(text="Manage Index...")
        else:
            self.admin_status_label.configure(text="Locked", foreground="#a33")
            self.admin_login_button.configure(state="normal")
            self.admin_logout_button.configure(state="disabled")
            self.build_button.configure(state="disabled")
            self.search_admin_button.configure(text="Admin Login...")
        # Stopping is always allowed while a build is running - even a
        # scheduled run outlives an admin logout - while starting a build
        # still requires admin above.
        self.stop_button.configure(state="normal" if self.indexing_in_progress else "disabled")
        # The home panel's Clear button is admin-only: refresh it so it
        # appears/disappears on login/logout without a restart.
        if getattr(self, "_home_visible", False) and hasattr(self, "results_frame"):
            self._show_search_home()

    def _log(self, msg):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", msg + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    # ---- scheduled PST/OST recheck ----

    # ---- automatic daily recheck ----

    def _save_daily_setting(self):
        self.config_data["daily_recheck_enabled"] = bool(self.daily_var.get())
        save_config(self.config_data)
        scope = "ON" if self.daily_var.get() else "OFF"
        self._log(f"[daily] Automatic daily rechecks {scope}.")
        self._refresh_daily_status()

    def _last_daily_check(self):
        try:
            return datetime.datetime.fromisoformat(
                self.config_data.get("last_daily_check", ""))
        except (ValueError, TypeError):
            return None

    def _refresh_daily_status(self):
        if not hasattr(self, "daily_status_label"):
            return
        enabled = bool(self.config_data.get("daily_recheck_enabled"))
        last = self._last_daily_check()
        when = last.strftime("%Y-%m-%d %H:%M") if last else "never"
        self.daily_status_label.configure(
            text=f"Daily recheck: {'on' if enabled else 'off'} · last checked {when}")

    def _category_changed_since_cache(self, category):
        """True if any assigned source is new, modified, or deleted versus
        the category's file cache. PSTs are judged by mtime/size only -
        Outlook is never opened just to decide. Returns None ("unknown")
        when a configured folder is unreachable, so a dropped network
        drive can never look like a mass deletion."""
        sources = self.config_data.get("category_sources", {}).get(category, {})
        for folder in sources.get("folders", []):
            if not os.path.isdir(folder):
                return None
        index_subdir = category_dir(self.current_index_dir, category)
        old_cache = _load_json(os.path.join(index_subdir, "file_cache.json"), {})
        seen = set()
        for full_path in files_for_sources(sources.get("files"), sources.get("folders")):
            key = os.path.normcase(full_path)
            seen.add(key)
            try:
                stat = os.stat(full_path)
            except OSError:
                return True
            old = old_cache.get(full_path)
            if old is None:
                return True
            if old.get("mtime") != stat.st_mtime or old.get("size") != stat.st_size:
                return True
        for cached_path in old_cache:
            if os.path.normcase(os.path.abspath(cached_path)) not in seen:
                return True
        return False

    def _run_daily_check(self):
        # Never let a scheduled check interrupt a build already in
        # progress (including one the daily timer itself started if
        # the previous polling tick somehow overlapped it).
        if self.indexing_in_progress:
            return
        if self._editing_category and self._editing_category != ALL_CATEGORIES_LABEL:
            self._save_listbox_to_category(self._editing_category)
        index_dir = resolve_index_dir(self.index_dir_var.get().strip() or self.current_index_dir)
        self._persist_index_setting(index_dir)
        self.config_data["last_daily_check"] = datetime.datetime.now().isoformat(timespec="seconds")
        save_config(self.config_data)
        self._refresh_daily_status()
        changed, skipped = [], []
        for category in sorted(self.config_data.get("custom_categories", [])):
            if self._is_virtual(category):
                continue
            sources = self.config_data.get("category_sources", {}).get(category, {})
            if not sources.get("files") and not sources.get("folders"):
                continue
            try:
                state = self._category_changed_since_cache(category)
            except OSError as e:
                self._log(f"[daily] {category}: could not check sources ({e}) - skipped.")
                skipped.append(category)
                continue
            if state is None:
                self._log(f"[daily] {category}: a source folder is unreachable - skipped, index kept as-is.")
                skipped.append(category)
            elif state:
                changed.append(category)
        if not changed:
            self._log(f"[daily] Checked all linked references - everything current, nothing rebuilt"
                      + (f" ({len(skipped)} categor{'y' if len(skipped) == 1 else 'ies'} unreachable, kept as-is)." if skipped else "."))
            return
        self._log(f"[daily] Starting rebuild of changed categories: {', '.join(changed)}")
        eligible = self._explicit_pst_files(changed)
        if eligible:
            self._log(f"[daily] Mailbox files included: {'; '.join(eligible)}")
        self._run_build(list(changed), clear_log=False)

    def _recheck_tick(self, first=False):
        # Keep polling regardless of outcome; admin/indexing checks mean
        # an ordinary closed or logged-out app never starts background
        # work on its own. First tick runs a minute after launch (catch-up
        # for missed days), then every 30 minutes.
        try:
            if (
                self.config_data.get("daily_recheck_enabled")
                and self.is_admin
                and not self.indexing_in_progress
            ):
                last = self._last_daily_check()
                if last is None or (datetime.datetime.now() - last).total_seconds() >= 24 * 3600:
                    self._run_daily_check()
        finally:
            self.after(60000 if first else 1800000, self._recheck_tick)

    def _category_indexed_at(self, category):
        """Most recent known build time for a real category, or None if
        it has never completed a build. Prefers the loaded engine's
        metadata so no extra disk reads are needed while polling."""
        indexed_at = ""
        if self.engine_loaded:
            cat = self.engine.categories.get(category)
            if cat is not None:
                indexed_at = cat.meta.get("indexed_at", "")
        if not indexed_at:
            meta_path = os.path.join(category_dir(self.current_index_dir, category), "meta.json")
            if os.path.exists(meta_path):
                try:
                    with open(meta_path, "r", encoding="utf-8") as f:
                        indexed_at = json.load(f).get("indexed_at", "")
                except (OSError, ValueError):
                    indexed_at = ""
        if not indexed_at:
            return None
        try:
            return datetime.datetime.fromisoformat(indexed_at)
        except ValueError:
            return None

    def _explicit_pst_files(self, categories=None):
        """Unique explicitly assigned PST/OST files for timer-eligible categories."""
        selected = set(categories) if categories is not None else None
        paths = set()
        for category in sorted(self.config_data.get("custom_categories", [])):
            if selected is not None and category not in selected:
                continue
            if self._is_virtual(category):
                continue
            sources = self.config_data.get("category_sources", {}).get(category, {})
            for path in sources.get("files", []):
                if os.path.splitext(path)[1].lower() in PST_EXTENSIONS:
                    paths.add(os.path.abspath(path))
        return sorted(paths)

    def _pst_coverage_rows(self):
        """Explicit mailbox assignments, all covered by the daily recheck."""
        rows = []
        for category in sorted(self.config_data.get("custom_categories", [])):
            if self._is_virtual(category):
                continue
            sources = self.config_data.get("category_sources", {}).get(category, {})
            for path in sources.get("files", []):
                if os.path.splitext(path)[1].lower() not in PST_EXTENSIONS:
                    continue
                last_built = self._category_indexed_at(category)
                if not os.path.isfile(path):
                    status = "source file missing"
                elif last_built is None:
                    status = "needs first build"
                else:
                    status = "covered by daily recheck"
                last_text = last_built.isoformat(timespec="seconds") if last_built else "never"
                rows.append((path, category, last_text, status))
        return rows

    def _show_pst_coverage(self):
        rows = self._pst_coverage_rows()
        if not rows:
            messagebox.showinfo(
                "PST coverage",
                "No explicitly assigned PST/OST files were found. Add a mailbox file to a "
                "real category - the daily recheck covers every assigned mailbox automatically."
            )
            return
        self._log(f"[daily] Coverage: {len(rows)} explicit mailbox assignment(s).")
        self._show_list_popup(
            "PST recheck coverage",
            ["PST/OST file", "Category", "Last built", "Status"],
            rows,
        )

    def _check_now(self):
        """Runs the daily recheck immediately (admin only, one build at a time)."""
        if self.indexing_in_progress:
            messagebox.showinfo("Automatic updates", "A build is already running.")
            return
        if not self.is_admin:
            messagebox.showerror("Admin login required", "Log in as admin to run the daily check.")
            return
        self._run_daily_check()

    # ---- indexing ----

    def _start_indexing(self):
        if not self.is_admin:
            messagebox.showerror("Admin login required", "Log in as admin to build or rebuild the index.")
            return

        # Make sure whatever's currently in the listbox is saved before we build.
        if self._editing_category and self._editing_category != ALL_CATEGORIES_LABEL:
            self._save_listbox_to_category(self._editing_category)

        if not self.config_data.get("custom_categories"):
            messagebox.showerror(
                "No categories yet",
                "Create at least one category (New category...) and add source "
                "files/folders to it before building."
            )
            return

        index_dir = resolve_index_dir(self.index_dir_var.get().strip() or self.current_index_dir)
        self.index_dir_var.set(index_dir)

        selected = self.category_var.get()
        reroute_note = ""
        if selected == ALL_CATEGORIES_LABEL:
            categories = None
        elif self._is_virtual(selected):
            parent = self.config_data.get("virtual_subcategories", {}).get(selected, {}).get("parent")
            if not parent or parent not in self.config_data.get("category_sources", {}):
                messagebox.showerror(
                    "Parent unavailable",
                    f"'{selected}' is a virtual subcategory, but its parent category "
                    f"has no configured sources to rebuild."
                )
                return
            categories = [parent]
            reroute_note = f"[build] '{selected}' is virtual — rebuilding its parent '{parent}' instead."
        else:
            categories = [selected]

        self._run_build(categories, clear_log=True, reroute_note=reroute_note)

    def _run_build(self, categories, clear_log=True, reroute_note=""):
        """Shared worker startup for manual and scheduled builds. The
        caller is responsible for translating the UI selection (which
        can include virtual subcategories or "All categories") into a
        concrete build_index() `categories` argument first."""
        index_dir = self._persist_index_setting(self.index_dir_var.get().strip() or self.current_index_dir)

        if clear_log:
            self.log_box.configure(state="normal")
            self.log_box.delete("1.0", "end")
            self.log_box.configure(state="disabled")
        if reroute_note:
            self._log(reroute_note)

        self.cancel_event = threading.Event()
        self.indexing_in_progress = True
        self._auto_build = not clear_log
        self.build_button.configure(state="disabled")
        self.stop_button.configure(state="normal")
        self.stop_button.configure(text="Stop Automatic Run" if self._auto_build else "Stop Indexing")
        self.build_progress.configure(maximum=1, value=0)
        self.build_progress_label.configure(text="Starting - counting files...")
        if self._auto_build:
            self._log("Stop Indexing will cancel this run and pause automatic rechecks.")

        category_sources = self.config_data.get("category_sources", {})

        def worker():
            def progress(msg):
                self.after(0, self._log, msg)

            def detail(kind, done, total, label):
                self.after(0, self._update_build_progress, kind, done, total, label)

            meta = build_index(category_sources, index_dir, categories=categories,
                                progress_callback=progress, progress=detail,
                                cancel_event=self.cancel_event)
            self.after(0, lambda: self._on_build_done(meta, auto=not clear_log))

        threading.Thread(target=worker, daemon=True).start()

    def _update_build_progress(self, kind, done, total, label):
        """Drives the determinate build bar from indexer progress events.
        Always runs on the UI thread (see _run_build.worker)."""
        try:
            if kind == "begin":
                self.build_progress.configure(maximum=max(int(total), 1), value=0)
                self.build_progress_label.configure(text=f"Indexing - {label}...")
            elif kind == "file":
                total = max(int(total), 1)
                self.build_progress.configure(maximum=total, value=min(int(done), total))
                if label:
                    self.build_progress_label.configure(text=f"File {done} of {total} - {label}")
        except Exception:
            pass

    def _on_build_done(self, meta, auto=False):
        self._finish_build_ui()
        if meta.get("cancelled"):
            self.build_progress_label.configure(text="Stopped early - partial results kept.")
        else:
            try:
                self.build_progress.configure(value=self.build_progress["maximum"])
            except Exception:
                pass
            self.build_progress_label.configure(text="Indexing complete.")
        if auto:
            self._log(f"[daily] Finished: {', '.join(meta.get('categories_built', [])) or '(none)'}")
        else:
            self._show_build_summary(meta)

    def _finish_build_ui(self):
        self.indexing_in_progress = False
        self._auto_build = False
        self.cancel_event = None
        self.stop_button.configure(state="disabled")
        self.stop_button.configure(text="Stop Indexing")
        if self.is_admin:
            self.build_button.configure(state="normal")

        self.engine = SearchEngine(self.current_index_dir)
        self.engine_loaded = self.engine.load()
        self._attach_virtual_defs()
        self._refresh_index_status()
        self._refresh_search_category_dropdown()

    def _show_build_summary(self, meta):
        cats = ", ".join(meta.get("categories_built", [])) or "(none)"
        title = "Indexing stopped" if meta.get("cancelled") else "Indexing complete"
        cancelled_note = "\n\n(Stopped early - only fully-completed categories above were saved.)" \
            if meta.get("cancelled") else ""
        pst_note = ""
        if meta.get("pst_emails_reused") or meta.get("pst_emails_new"):
            pst_note = (f"{meta.get('pst_emails_reused', 0)} PST/OST email(s) unchanged, skipped re-parsing\n"
                        f"{meta.get('pst_emails_new', 0)} PST/OST email(s) parsed (new/changed)\n")
        messagebox.showinfo(
            title,
            f"Categories built: {cats}\n\n"
            f"{meta.get('files_reused_from_cache', 0)} file(s) unchanged, skipped re-parsing\n"
            f"{meta.get('files_reused_by_hash', 0)} file(s) moved/renamed, reused (content unchanged)\n"
            f"{meta.get('files_reparsed', 0)} file(s) parsed (new/changed)\n"
            f"{pst_note}"
            f"{meta.get('chunk_count', 0)} total chunks indexed"
            f"{cancelled_note}"
        )

    def _stop_indexing(self):
        if self.cancel_event is not None:
            self.cancel_event.set()
            self.stop_button.configure(state="disabled")
            self._log(">>> Stop requested — finishing the current file, then halting. "
                       "Categories already completed this run are kept; the category "
                       "in progress is left as it was before this run. <<<")
            if self._auto_build:
                self.config_data["daily_recheck_enabled"] = False
                save_config(self.config_data)
                if hasattr(self, "daily_var"):
                    self.daily_var.set(False)
                self._refresh_daily_status()
                self._log(">>> Daily rechecks paused — re-enable the checkbox to resume. <<<")

    def _load_index_only(self):
        """For a user pointing at an index someone else already built
        (e.g. on a shared network drive) - loads it read-only, no
        admin login or rebuild needed."""
        index_dir = resolve_index_dir(self.index_dir_var.get().strip() or self.current_index_dir)
        if not os.path.isdir(index_dir):
            messagebox.showerror("Invalid index location", "Please choose a valid index folder.")
            return

        self._persist_index_setting(index_dir)

        self.engine = SearchEngine(index_dir)
        self.engine_loaded = self.engine.load()
        self._attach_virtual_defs()
        self._refresh_index_status()
        self._refresh_search_category_dropdown()

        if self.engine_loaded:
            messagebox.showinfo("Index loaded", "Index loaded successfully from that location.")
        else:
            messagebox.showerror("No index found", "That folder doesn't contain a built index yet.")

    def _refresh_index_status(self):
        self._refresh_index_location_label()
        if not self.engine_loaded or not self.engine.meta:
            self.index_summary_var.set("No index loaded yet")
            self.index_status_label.configure(
                text=f"No index found at: {self.current_index_dir}\n"
                     f"On the Sources tab, create a category, add source files/folders to it, "
                     f"then click 'Update Index' — or point 'Where the index lives' at a "
                     f"folder someone else already built and choose 'Load index from this location'."
            )
            self.status_label.configure(text="No index loaded -- go to 'Manage Index' to build or load one.")
            return

        m = self.engine.meta
        built = str(m.get("indexed_at", "") or "")[:16].replace("T", " ") or "?"
        self.index_summary_var.set(
            f"{m.get('chunk_count', 0):,} chunks · {m.get('files_indexed', 0):,} files · "
            f"{m.get('category_count', 0)} categories · last built {built}")
        text = (
            f"Index location: {self.current_index_dir}\n"
            f"Index status: {m.get('chunk_count', 0)} chunks from {m.get('files_indexed', 0)} files "
            f"across {m.get('category_count', 0)} categor{'y' if m.get('category_count') == 1 else 'ies'} "
            f"(last touched {m.get('indexed_at', '?')}).  "
            f"Semantic search backend: {m.get('semantic_backend', '?')}."
        )
        if self.engine.categories:
            per_cat_lines = []
            for name in sorted(self.engine.categories):
                cat = self.engine.categories[name]
                per_cat_lines.append(f"  • {name or '(all)'}: {len(cat.chunks)} chunks "
                                      f"({cat.meta.get('files_indexed', 0)} files, "
                                      f"last built {cat.meta.get('indexed_at', '?')})")
            text += "\n" + "\n".join(per_cat_lines)
        virtual_lines = []
        virtual_defs = self.config_data.get("virtual_subcategories", {})
        for name in sorted(virtual_defs):
            info = self.engine.count_virtual(name)
            if info is None:
                continue
            vrule_type = str(virtual_defs[name].get("rule_type", ""))
            if vrule_type.startswith("pst_folder"):
                unit = "emails"
            elif vrule_type == "source_subfolder":
                unit = "files"
            else:
                unit = "items"
            virtual_lines.append(f"  • {name}: {info['chunks']} chunks "
                                 f"({info['items']} {unit}) "
                                 f"(virtual, part of {info['parent']})")
        if virtual_lines:
            text += "\nVirtual subcategories:\n" + "\n".join(virtual_lines)
        total_skipped = sum(len(c.meta.get("skipped_files", [])) for c in self.engine.categories.values())
        if total_skipped:
            text += f"\n{total_skipped} file(s) skipped total (see log for reasons)."
        stale = getattr(self.engine, "stale_categories", [])
        if stale:
            text += ("\nStale search format — rebuild these categories so keyword "
                     f"search uses the current tokenizer: {', '.join(sorted(stale))}.")
        self.index_status_label.configure(text=text)
        self.status_label.configure(text="Index ready.")

    def _export_index_for_ai(self):
        """Whole-index Markdown export for external AI tools. Packs each
        category into as few files as fit under the per-source word cap so
        a 50-source notebook budget goes as far as possible."""
        import ai_export
        if not self.engine_loaded:
            messagebox.showinfo("No index", "Build or load an index first.")
            return
        dlg = tk.Toplevel(self)
        dlg.title("Export index for AI")
        dlg.geometry("560x480")
        dlg.transient(self._dialog_owner())
        dlg.grab_set()

        ttk.Label(dlg, text="Categories to export (one Markdown file per category, "
                            "split only past ~450k words):",
                  padding=(10, 10, 10, 0), wraplength=520).pack(anchor="w")
        checks = {}
        for name in sorted(self.engine.categories):
            var = tk.BooleanVar(value=True)
            cat = self.engine.categories[name]
            ttk.Checkbutton(dlg, text=f"{name} ({len(cat.chunks)} chunks)",
                            variable=var).pack(anchor="w", padx=10)
            checks[name] = var

        out_row = ttk.Frame(dlg, padding=(10, 6, 10, 0))
        out_row.pack(fill="x")
        out_var = tk.StringVar(value=os.path.join(os.path.expanduser("~"), "RefQuery-AI-export"))
        ttk.Entry(out_row, textvariable=out_var).pack(side="left", fill="x", expand=True)
        ttk.Button(out_row, text="Browse...",
                   command=lambda: out_var.set(
                       filedialog.askdirectory(title="Export folder") or out_var.get())
                   ).pack(side="left", padx=(6, 0))

        estimate_var = tk.StringVar(value="")
        ttk.Label(dlg, textvariable=estimate_var, foreground="#555",
                  padding=(10, 6, 10, 0), wraplength=520).pack(anchor="w")

        def refresh_estimate(*_args):
            chosen = [n for n, v in checks.items() if v.get()]
            est = ai_export.estimate_export(self.engine, chosen)
            estimate_var.set(
                f"{est['total_files']} file(s), ~{est['total_words']:,} words "
                f"(NotebookLM Standard budget: 50 sources/notebook, ~500k words each - "
                f"your tier may differ).")

        for var in checks.values():
            var.trace_add("write", refresh_estimate)
        refresh_estimate()

        def on_export():
            chosen = [n for n, v in checks.items() if v.get()]
            if not chosen:
                messagebox.showinfo("Nothing selected", "Check at least one category.")
                return
            try:
                written = ai_export.export_index(self.engine, chosen, out_var.get().strip())
            except OSError as e:
                messagebox.showerror("Export failed", str(e))
                return
            self._log(f"[export] Wrote {len(written)} file(s) to {out_var.get().strip()}.")
            messagebox.showinfo(
                "Export complete",
                f"Wrote {len(written)} Markdown file(s) to:\n{out_var.get().strip()}\n\n"
                "Upload them as NotebookLM sources. Snapshot only - re-export after rebuilding.")

        footer = ttk.Frame(dlg, padding=10)
        footer.pack(fill="x")
        ttk.Button(footer, text="Export", command=on_export).pack(side="right")
        ttk.Button(footer, text="Close", command=dlg.destroy).pack(side="right", padx=(6, 0))

    def _export_usage_log(self):
        out_path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            initialfile="query_log_export.csv",
            filetypes=[("CSV files", "*.csv")],
        )
        if not out_path:
            return
        query_log.export_csv(LOG_DIR, out_path)
        messagebox.showinfo("Exported", f"Usage log exported to:\n{out_path}")

    def _show_top_queries(self):
        rows = query_log.top_queries(LOG_DIR, limit=20)
        self._show_list_popup("Top queries", ["Query", "Count"], rows)

    def _show_no_match_queries(self):
        rows = query_log.no_match_queries(LOG_DIR, limit=50)
        self._show_list_popup("Queries with no good match", ["Time", "Query", "Top score"], rows)

    def _show_skipped_files(self):
        """Every file the last build couldn't parse - the 'invisible'
        files - with reasons, so they can be revisited later instead of
        silently missing from search."""
        rows = []
        if self.engine_loaded:
            for name in sorted(self.engine.categories):
                for entry in self.engine.categories[name].meta.get("skipped_files", []):
                    try:
                        path, reason = entry[0], entry[1]
                    except (TypeError, IndexError, ValueError):
                        continue
                    rows.append((name, path, reason))
        if not rows:
            messagebox.showinfo("Skipped files", "No skipped files recorded in the loaded index.")
            return
        dlg = tk.Toplevel(self)
        dlg.title(f"Skipped files ({len(rows)})")
        dlg.geometry("820x480")
        dlg.transient(self._dialog_owner())
        dlg.grab_set()
        tree = ttk.Treeview(dlg, columns=("category", "reason"), show="tree headings", height=18)
        tree.heading("#0", text="File")
        tree.column("#0", width=460)
        tree.heading("category", text="Category")
        tree.column("category", width=140)
        tree.heading("reason", text="Reason")
        tree.column("reason", width=180)
        for category, path, reason in rows:
            tree.insert("", "end", text=path, values=(category, reason))
        tree.pack(fill="both", expand=True, padx=10, pady=(10, 6))

        def on_open_folder():
            selected = tree.selection()
            if not selected:
                return
            folder = os.path.dirname(tree.item(selected[0], "text"))
            if folder and os.path.isdir(folder):
                open_file_externally(folder)
            else:
                messagebox.showinfo("Skipped files", "That folder is no longer reachable.")

        def on_export():
            out_path = filedialog.asksaveasfilename(
                defaultextension=".csv", initialfile="refquery_skipped_files.csv",
                filetypes=[("CSV files", "*.csv")])
            if not out_path:
                return
            import csv
            with open(out_path, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(["category", "file", "reason"])
                writer.writerows(rows)
            messagebox.showinfo("Skipped files", f"Exported {len(rows)} row(s) to:\n{out_path}")

        footer = ttk.Frame(dlg, padding=10)
        footer.pack(fill="x")
        ttk.Button(footer, text="Open folder", command=on_open_folder).pack(side="left")
        ttk.Button(footer, text="Export CSV", command=on_export).pack(side="left", padx=(6, 0))
        ttk.Button(footer, text="Close", command=dlg.destroy).pack(side="right")

    def _show_list_popup(self, title, columns, rows):
        win = tk.Toplevel(self)
        win.title(title)
        win.geometry("600x400")
        tree = ttk.Treeview(win, columns=columns, show="headings")
        for c in columns:
            tree.heading(c, text=c)
            tree.column(c, width=180)
        for row in rows:
            tree.insert("", "end", values=row)
        tree.pack(fill="both", expand=True)


class RefQueryApp(RefQueryCore, _BaseTk):
    """Standalone RefQuery: its own Tk root (RefQueryApp.exe)."""

    def __init__(self):
        _BaseTk.__init__(self)
        self._init_refquery()


class RefQueryWindow(RefQueryCore, tk.Toplevel):
    """RefQuery embedded in another Tk app (e.g. DEA's sidebar). Call
    set_data_dir() first so it finds RefQuery's config and index."""

    embedded = True

    def __init__(self, master):
        tk.Toplevel.__init__(self, master)
        self._init_refquery()


if __name__ == "__main__":
    app = RefQueryApp()
    app.mainloop()
