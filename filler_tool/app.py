"""
Embedded IDS/IES Filler Tool (window inside DEA). Generated from the standalone
project by migrate.py - edit the standalone source and re-run to resync.

IDS/IES Filler Tool
Windows desktop app for:
  * generating Cover Sheets, Separators and auto-built Table of Contents pages
    as standalone A4 PDFs
  * compiling a whole calc package into one bookmarked PDF
  * generating a 1:1 Word transmittal letter for that package

Run with: python main.py
Package to .exe with: build.bat   (see README.md)
"""
import os
import sys
import json
import queue
import re
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from datetime import datetime

from . import pdf_engine as engine
from . import package_engine
from . import transmittal as trans
from . import docx_engine
from . import version
from . import package_workflow as wf
from .preview import PagePreview, draw_cover_preview, draw_separator_preview, draw_toc_preview

# Drag-and-drop is optional -- app still works with "Add Files" button if
# tkinterdnd2 isn't installed.
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_AVAILABLE = True
except ImportError:
    DND_AVAILABLE = False


def resource_path(relative_path):
    """Bundled resource: <_MEIPASS>\\filler_assets when frozen, <DEA>\\filler_assets from source."""
    meipass = getattr(sys, "_MEIPASS", None)
    base = os.path.join(meipass, "filler_assets") if meipass else os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "filler_assets")
    return os.path.join(base, relative_path)


ASSETS_DIR = resource_path("assets")
TEMPLATES_DIR = resource_path("templates")
TEMPLATE_TRANSMITTAL = os.path.join(TEMPLATES_DIR, "transmittal_template.docx")
TOOLS_DIR = resource_path("Tools")
APP_TITLE = version.APP_DISPLAY
PROJECT_EXT = ".fillerproj"


def sanitize_filename(name):
    """Strip characters Windows won't allow in filenames."""
    name = (name or "").strip()
    name = re.sub(r'[<>:"/\\|?*]', "", name)
    name = re.sub(r"\s+", "_", name)
    return name or "Untitled"


# ---------------------------------------------------------------------------
# APP SHELL
# ---------------------------------------------------------------------------
class FillerWindow(tk.Toplevel):
    def __init__(self, parent, cli_args=None):
        super().__init__(parent)
        self.title(APP_TITLE)
        self.geometry("1180x720")
        self.minsize(1000, 640)

        self.log = version.init_logging(cli_args)
        self.log.write("GUI start")

        icon_path = os.path.join(ASSETS_DIR, "icon.ico")
        if os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except tk.TclError:
                pass

        self.current_project_path = None

        container = ttk.Frame(self)
        container.pack(fill="both", expand=True)
        self.container = container

        self.frames = {}
        for F in (HomePage, SourcePage, ReviewPage, CoverPage, SeparatorPage,
                  TocPage, CompilePage, TransmittalPage):
            frame = F(container, self)
            self.frames[F.__name__] = frame
            frame.grid(row=0, column=0, sticky="nsew")
        container.grid_rowconfigure(0, weight=1)
        container.grid_columnconfigure(0, weight=1)

        self.show_frame("SourcePage")

    def show_frame(self, name):
        self.frames[name].tkraise()
        if hasattr(self.frames[name], "on_show"):
            self.frames[name].on_show()

    # -- project save/load --------------------------------------------------
    def new_project(self, kind):
        self.current_project_path = None
        target = {"cover": "CoverPage", "separator": "SeparatorPage",
                  "toc": "TocPage"}[kind]
        self.frames[target].reset()
        self.show_frame(target)

    def save_project(self, page_name):
        page = self.frames[page_name]
        data = page.collect_state()
        path = self.current_project_path
        if not path:
            path = filedialog.asksaveasfilename(
                defaultextension=PROJECT_EXT,
                filetypes=[("Filler Project", f"*{PROJECT_EXT}")],
                title="Save Project As",
            )
            if not path:
                return
        with open(path, "w", encoding="utf-8") as f:
            json.dump({"page": page_name, "data": data}, f, indent=2)
        self.current_project_path = path
        messagebox.showinfo("Saved", f"Project saved to:\n{path}")

    def open_project(self):
        path = filedialog.askopenfilename(
            filetypes=[("Filler Project", f"*{PROJECT_EXT}"), ("All files", "*.*")],
            title="Open Project",
        )
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                payload = json.load(f)
        except Exception as e:
            messagebox.showerror("Error", f"Could not open project:\n{e}")
            return
        page_name = payload.get("page")
        if page_name not in self.frames:
            messagebox.showerror("Error", "Unrecognized project file.")
            return
        self.current_project_path = path
        self.frames[page_name].apply_state(payload.get("data", {}))
        self.show_frame(page_name)


# ---------------------------------------------------------------------------
# HOME PAGE
# ---------------------------------------------------------------------------
class HomePage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app

        ttk.Label(self, text=APP_TITLE, font=("Segoe UI", 20, "bold")).pack(pady=(30, 4))
        ttk.Label(self, text="Whole calc package in one pass, or one filler page at a time",
                   font=("Segoe UI", 11)).pack(pady=(0, 16))

        ttk.Button(self, text="Build from folder  \u2192  check, fill, compile, transmit",
                   width=58, command=lambda: app.show_frame("SourcePage")).pack(ipady=10)

        ttk.Separator(self, orient="horizontal").pack(fill="x", padx=120, pady=16)
        ttk.Label(self, text="Advanced: single filler tools", foreground="#6b7877",
                   font=("Segoe UI", 9, "bold")).pack(pady=(0, 6))

        btn_frame = ttk.Frame(self)
        btn_frame.pack()
        for label, kind in [
            ("Cover Sheet", "cover"),
            ("Separator", "separator"),
            ("Table of Contents", "toc"),
        ]:
            b = ttk.Button(btn_frame, text=label, width=28,
                            command=lambda k=kind: app.new_project(k))
            b.pack(pady=4, ipady=5)

        ttk.Label(self, text="Whole package only", foreground="#6b7877",
                   font=("Segoe UI", 9, "bold")).pack(pady=(12, 6))
        for label, frame, tip in [
            ("Compile Package  (fillers + calcs \u2192 one bookmarked PDF)",
             "CompilePage", "Merge the FILLER folder and the calcs/maps with PDF bookmarks"),
            ("Transmittal Letter  (1:1 Word document)",
             "TransmittalPage", "Fill the official transmittal template for this package"),
        ]:
            b = ttk.Button(btn_frame, text=label, width=58,
                            command=lambda f=frame: app.show_frame(f))
            b.pack(pady=4, ipady=5)

        ttk.Separator(self, orient="horizontal").pack(fill="x", padx=120, pady=12)
        ttk.Button(self, text="Open Existing Project", width=28,
                   command=app.open_project).pack(ipady=4)

        ttk.Label(self, text=f"v{version.version_string()}",
                  foreground="#6b7877").pack(side="bottom", pady=8)


# ---------------------------------------------------------------------------
# SHARED HELPERS
# ---------------------------------------------------------------------------
def labeled_entry(parent, row, label, width=45):
    ttk.Label(parent, text=label).grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    var = tk.StringVar()
    entry = ttk.Entry(parent, textvariable=var, width=width)
    entry.grid(row=row, column=1, sticky="w", pady=4)
    return var


def logo_picker(parent, row):
    ttk.Label(parent, text="Logo:").grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    var = tk.StringVar(value="IDS")
    frame = ttk.Frame(parent)
    frame.grid(row=row, column=1, sticky="w")
    ttk.Radiobutton(frame, text="IDS", variable=var, value="IDS").pack(side="left")
    ttk.Radiobutton(frame, text="IES", variable=var, value="IES").pack(side="left", padx=(10, 0))
    return var


def back_and_save_bar(parent, app, page_name):
    bar = ttk.Frame(parent)
    ttk.Button(bar, text="< Back to Home", command=lambda: app.show_frame("HomePage")).pack(side="left")
    ttk.Button(bar, text="Save Project", command=lambda: app.save_project(page_name)).pack(side="left", padx=8)
    return bar


def folder_row(parent, row, label, app, on_pick=None, width=96):
    ttk.Label(parent, text=label).grid(row=row, column=0, sticky="e", padx=(0, 8), pady=4)
    var = tk.StringVar()
    entry = ttk.Entry(parent, textvariable=var, width=width)
    entry.grid(row=row, column=1, sticky="w", pady=4)

    def browse():
        initial = var.get().strip() or r"T:\Shared\Engineering\ENGG PHL\JOBS"
        picked = filedialog.askdirectory(title=label, initialdir=initial)
        if picked:
            var.set(os.path.normpath(picked))
            if on_pick:
                on_pick()

    ttk.Button(parent, text="Browse...", command=browse).grid(row=row, column=2, padx=(6, 0))
    return var


# ---------------------------------------------------------------------------
# COVER SHEET PAGE
# ---------------------------------------------------------------------------
class CoverPage(ttk.Frame):
    DESCRIPTION_CHOICES = ["STEEL CONNECTION DESIGN", "MISCELLANEOUS DESIGN"]

    TEXT_FIELDS_TOP = [
        ("job_code", "Job Code (big bold word, e.g. NSO)"),
        ("job_name", "Job Name (parenthetical line under Job Code)"),
    ]
    TEXT_FIELDS_BOTTOM = [
        ("sequence", "Sequence"),
        ("calc_no", "CALC # (e.g. 001_REV00)"),
        ("calc_reason", "Reason for Calc (optional, shown under CALC#)"),
        ("date", "Date"),
        ("fabricator_name", "Fabricator Name"),
        ("fabricator_job_no", "Fabricator Job Number"),
        ("ids_job_no", "IDS Job Number"),
    ]

    def __init__(self, parent, app):
        super().__init__(parent, padding=30)
        self.app = app

        ttk.Label(self, text="Cover Sheet", font=("Segoe UI", 16, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 15))

        form = ttk.Frame(self)
        form.grid(row=1, column=0, sticky="nw")

        self.vars = {}
        self.vars["logo"] = logo_picker(form, 0)
        r = 1
        for key, label in self.TEXT_FIELDS_TOP:
            self.vars[key] = labeled_entry(form, r, label)
            r += 1

        # Small Description -- fixed choice, not free text
        ttk.Label(form, text="Small Description").grid(row=r, column=0, sticky="e", padx=(0, 8), pady=4)
        self.vars["description"] = tk.StringVar(value=self.DESCRIPTION_CHOICES[0])
        desc_combo = ttk.Combobox(form, textvariable=self.vars["description"],
                                   values=self.DESCRIPTION_CHOICES, state="readonly", width=42)
        desc_combo.grid(row=r, column=1, sticky="w", pady=4)
        r += 1

        for key, label in self.TEXT_FIELDS_BOTTOM:
            self.vars[key] = labeled_entry(form, r, label)
            r += 1

        # Date defaults to the current month/year, e.g. "AUGUST 2026"
        self.vars["date"].set(datetime.now().strftime("%B %Y").upper())

        for v in self.vars.values():
            v.trace_add("write", lambda *a: self.refresh_preview())

        preview_frame = ttk.LabelFrame(self, text="Preview", padding=10)
        preview_frame.grid(row=1, column=1, sticky="n", padx=(30, 0))
        self.preview = PagePreview(preview_frame)
        self.preview.pack()

        ttk.Button(self, text="Generate PDF", command=self.generate).grid(
            row=2, column=0, sticky="w", pady=(15, 0))

        bar = back_and_save_bar(self, app, "CoverPage")
        bar.grid(row=3, column=0, columnspan=2, sticky="w", pady=(15, 0))

        self.refresh_preview()

    def refresh_preview(self):
        draw_cover_preview(self.preview, self.collect_state())

    def reset(self):
        for key, var in self.vars.items():
            if key == "logo":
                var.set("IDS")
            elif key == "description":
                var.set(self.DESCRIPTION_CHOICES[0])
            elif key == "date":
                var.set(datetime.now().strftime("%B %Y").upper())
            else:
                var.set("")

    def collect_state(self):
        return {k: v.get() for k, v in self.vars.items()}

    def apply_state(self, data):
        for k, v in data.items():
            if k in self.vars:
                self.vars[k].set(v)
        self.refresh_preview()

    def generate(self):
        data = self.collect_state()
        if not data.get("job_code"):
            messagebox.showwarning("Missing info", "Please enter a Job Code before generating.")
            return
        default_name = f"01_Cover_Page_{sanitize_filename(data.get('job_code'))}.pdf"
        out = filedialog.asksaveasfilename(
            defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
            title="Save Cover Sheet As", initialfile=default_name)
        if not out:
            return
        try:
            engine.generate_cover_sheet(data, ASSETS_DIR, out)
        except Exception as e:
            self.app.log.error(f"cover sheet failed: {e}", exc_info=True)
            messagebox.showerror("Error", f"Failed to generate PDF:\n{e}")
            return
        messagebox.showinfo("Done", f"Cover sheet saved to:\n{out}")


# ---------------------------------------------------------------------------
# SEPARATOR PAGE
# ---------------------------------------------------------------------------
class SeparatorPage(ttk.Frame):
    CATEGORIES = ["Maps", "Calculations", "None"]

    def __init__(self, parent, app):
        super().__init__(parent, padding=30)
        self.app = app

        ttk.Label(self, text="Separator", font=("Segoe UI", 16, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 15))

        form = ttk.Frame(self)
        form.grid(row=1, column=0, sticky="nw")
        self.vars = {}
        self.vars["logo"] = logo_picker(form, 0)
        self.vars["title"] = labeled_entry(form, 1, "Separator Title / File Name")

        ttk.Label(form, text="Type:").grid(row=2, column=0, sticky="e", padx=(0, 8), pady=4)
        self.category_var = tk.StringVar(value="Maps")
        cat_frame = ttk.Frame(form)
        cat_frame.grid(row=2, column=1, sticky="w")
        for cat in self.CATEGORIES:
            ttk.Radiobutton(cat_frame, text=cat, variable=self.category_var, value=cat).pack(side="left", padx=(0, 10))

        self.vars["title"].trace_add("write", lambda *a: self.refresh_preview())
        self.vars["logo"].trace_add("write", lambda *a: self.refresh_preview())
        self.category_var.trace_add("write", lambda *a: self.refresh_preview())

        preview_frame = ttk.LabelFrame(self, text="Preview", padding=10)
        preview_frame.grid(row=1, column=1, sticky="n", padx=(30, 0))
        self.preview = PagePreview(preview_frame)
        self.preview.pack()

        ttk.Button(self, text="Generate PDF", command=self.generate).grid(
            row=2, column=0, sticky="w", pady=(15, 0))

        bar = back_and_save_bar(self, app, "SeparatorPage")
        bar.grid(row=3, column=0, columnspan=2, sticky="w", pady=(15, 0))

        self.refresh_preview()

    def refresh_preview(self):
        data = self.collect_state()
        draw_separator_preview(self.preview, data)

    def reset(self):
        self.vars["logo"].set("IDS")
        self.vars["title"].set("")
        self.category_var.set("Maps")

    def collect_state(self):
        data = {k: v.get() for k, v in self.vars.items()}
        data["category"] = self.category_var.get()
        return data

    def apply_state(self, data):
        for k, v in data.items():
            if k in self.vars:
                self.vars[k].set(v)
        self.category_var.set(data.get("category", "Maps"))
        self.refresh_preview()

    def generate(self):
        data = self.collect_state()
        if not data.get("title"):
            messagebox.showwarning("Missing info", "Please enter a title before generating.")
            return
        category = data.get("category", "")
        full_title = f"{data['title']} {category}".strip() if category and category != "None" else data["title"]
        default_name = f"{sanitize_filename(full_title)}.pdf"
        out = filedialog.asksaveasfilename(
            defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
            title="Save Separator As", initialfile=default_name)
        if not out:
            return
        try:
            engine.generate_separator(data, ASSETS_DIR, out)
        except Exception as e:
            self.app.log.error(f"separator failed: {e}", exc_info=True)
            messagebox.showerror("Error", f"Failed to generate PDF:\n{e}")
            return
        messagebox.showinfo("Done", f"Separator saved to:\n{out}")


# ---------------------------------------------------------------------------
# TABLE OF CONTENTS PAGE
# ---------------------------------------------------------------------------
class TocPage(ttk.Frame):
    """
    Sections list on the left (drag to reorder), each section holds a list
    of files. Files are typed as MAP (uses filename) or CALC (scans pages
    1-7 for a line starting with DESIGN OF / DETAIL OF).
    """

    def __init__(self, parent, app):
        super().__init__(parent, padding=20)
        self.app = app
        self.sections = []  # list of {"title": str, "entries": [{"type","path","text"}]}
        self.selected_section_idx = None

        ttk.Label(self, text="Table of Contents", font=("Segoe UI", 16, "bold")).grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 10))

        top_bar = ttk.Frame(self)
        top_bar.grid(row=1, column=0, columnspan=3, sticky="w", pady=(0, 10))
        self.logo_var = logo_picker(top_bar, 0)
        self.logo_var.trace_add("write", lambda *a: self.refresh_preview())

        # --- sections list (left column) ---
        left = ttk.LabelFrame(self, text="Sections", padding=10)
        left.grid(row=2, column=0, sticky="nsew", padx=(0, 10))
        self.section_listbox = tk.Listbox(left, height=14, width=28, exportselection=False)
        self.section_listbox.pack(fill="both", expand=True)
        self.section_listbox.bind("<<ListboxSelect>>", self.on_select_section)
        self.section_listbox.bind("<Button-1>", self.start_drag)
        self.section_listbox.bind("<B1-Motion>", self.do_drag)

        sec_btns = ttk.Frame(left)
        sec_btns.pack(fill="x", pady=(8, 0))
        ttk.Button(sec_btns, text="+ Add Section", command=self.add_section).pack(fill="x")
        ttk.Button(sec_btns, text="Rename", command=self.rename_section).pack(fill="x", pady=4)
        ttk.Button(sec_btns, text="Remove Section", command=self.remove_section).pack(fill="x")

        # --- entries list (middle column) ---
        mid = ttk.LabelFrame(self, text="Files in Section (drop PDFs here)", padding=10)
        mid.grid(row=2, column=1, sticky="nsew", padx=(0, 10))
        self.entry_listbox = tk.Listbox(mid, height=14, width=45, selectmode="extended")
        self.entry_listbox.pack(fill="both", expand=True)
        if DND_AVAILABLE:
            self.entry_listbox.drop_target_register(DND_FILES)
            self.entry_listbox.dnd_bind("<<Drop>>", self.on_drop_files)

        entry_btns = ttk.Frame(mid)
        entry_btns.pack(fill="x", pady=(8, 0))
        ttk.Button(entry_btns, text="Add Map PDF(s)...",
                   command=lambda: self.add_files_dialog("MAP")).pack(side="left")
        ttk.Button(entry_btns, text="Add Calc PDF(s)...",
                   command=lambda: self.add_files_dialog("CALC")).pack(side="left", padx=6)
        ttk.Button(entry_btns, text="Remove Selected", command=self.remove_entry).pack(side="left")
        ttk.Button(entry_btns, text="Clear All", command=self.clear_entries).pack(side="left", padx=6)
        ttk.Label(mid, foreground="#6b7877",
                  text="Tip: Ctrl+click or Shift+click to select multiple files to remove at once."
                  ).pack(anchor="w", pady=(6, 0))

        if not DND_AVAILABLE:
            ttk.Label(mid, foreground="#a05a00",
                      text="(Drag-and-drop needs the tkinterdnd2 package - use the Add buttons instead)"
                      ).pack(anchor="w", pady=(6, 0))

        # --- right column: preview / actions ---
        right = ttk.Frame(self)
        right.grid(row=2, column=2, sticky="n")
        preview_frame = ttk.LabelFrame(right, text="Preview", padding=8)
        preview_frame.pack()
        self.preview = PagePreview(preview_frame, scale=0.32)
        self.preview.pack()
        ttk.Button(right, text="Generate TOC PDF", command=self.generate, width=22).pack(pady=(10, 0), ipady=8)

        self.grid_columnconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=2)
        self.grid_rowconfigure(2, weight=1)

        bar = back_and_save_bar(self, app, "TocPage")
        bar.grid(row=3, column=0, columnspan=3, sticky="w", pady=(20, 0))

        self._drag_start_idx = None

    # -- section management --------------------------------------------------
    def refresh_preview(self):
        draw_toc_preview(self.preview, self.sections, self.logo_var.get())

    def reset(self):
        self.sections = []
        self.logo_var.set("IDS")
        self.refresh_section_list()
        self.refresh_entry_list()
        self.refresh_preview()

    def add_section(self):
        top = tk.Toplevel(self)
        top.title("New Section")
        ttk.Label(top, text="Section title:").pack(padx=10, pady=(10, 0))
        var = tk.StringVar()
        ttk.Entry(top, textvariable=var, width=40).pack(padx=10, pady=10)

        def confirm():
            title = var.get().strip()
            if title:
                self.sections.append({"title": title, "entries": []})
                self.refresh_section_list()
                self.section_listbox.selection_clear(0, "end")
                self.section_listbox.selection_set("end")
                self.on_select_section()
                self.refresh_preview()
            top.destroy()

        ttk.Button(top, text="Add", command=confirm).pack(pady=(0, 10))

    def rename_section(self):
        idx = self.selected_section_idx
        if idx is None:
            return
        top = tk.Toplevel(self)
        top.title("Rename Section")
        var = tk.StringVar(value=self.sections[idx]["title"])
        ttk.Entry(top, textvariable=var, width=40).pack(padx=10, pady=10)

        def confirm():
            self.sections[idx]["title"] = var.get().strip()
            self.refresh_section_list()
            self.refresh_preview()
            top.destroy()

        ttk.Button(top, text="Save", command=confirm).pack(pady=(0, 10))

    def remove_section(self):
        idx = self.selected_section_idx
        if idx is None:
            return
        del self.sections[idx]
        self.selected_section_idx = None
        self.refresh_section_list()
        self.refresh_entry_list()
        self.refresh_preview()

    def refresh_section_list(self):
        self.section_listbox.delete(0, "end")
        for i, s in enumerate(self.sections):
            roman = engine._ROMAN[i] if i < len(engine._ROMAN) else str(i + 1)
            self.section_listbox.insert("end", f"{roman}.  {s['title']}")

    def on_select_section(self, event=None):
        sel = self.section_listbox.curselection()
        self.selected_section_idx = sel[0] if sel else None
        self.refresh_entry_list()

    # simple drag-to-reorder for the section listbox
    def start_drag(self, event):
        self._drag_start_idx = self.section_listbox.nearest(event.y)

    def do_drag(self, event):
        if self._drag_start_idx is None:
            return
        new_idx = self.section_listbox.nearest(event.y)
        if new_idx != self._drag_start_idx and 0 <= new_idx < len(self.sections):
            self.sections[self._drag_start_idx], self.sections[new_idx] = (
                self.sections[new_idx], self.sections[self._drag_start_idx])
            self._drag_start_idx = new_idx
            self.refresh_section_list()
            self.section_listbox.selection_set(new_idx)
            self.selected_section_idx = new_idx
            self.refresh_preview()

    # -- entries management ---------------------------------------------------
    def refresh_entry_list(self):
        self.entry_listbox.delete(0, "end")
        if self.selected_section_idx is None:
            return
        for e in self.sections[self.selected_section_idx]["entries"]:
            self.entry_listbox.insert("end", f"[{e['type']}] {e['text']}")

    def _ensure_section_selected(self):
        if self.selected_section_idx is None:
            messagebox.showwarning("No section selected", "Add or select a section first.")
            return False
        return True

    def add_files_dialog(self, ftype):
        if not self._ensure_section_selected():
            return
        paths = filedialog.askopenfilenames(filetypes=[("PDF files", "*.pdf")])
        self._add_files(paths, ftype)

    def on_drop_files(self, event):
        if not self._ensure_section_selected():
            return
        paths = self.tk.splitlist(event.data)
        paths = [p for p in paths if p.lower().endswith(".pdf")]
        if not paths:
            return
        ftype = self._ask_file_type(len(paths))
        if ftype is None:
            return  # cancelled
        self._add_files(paths, ftype)

    def _ask_file_type(self, count):
        """Small modal asking whether dropped file(s) are Map or Calc type.
        Returns 'MAP', 'CALC', or None if cancelled."""
        result = {"value": None}
        top = tk.Toplevel(self)
        top.title("File type")
        top.transient(self.winfo_toplevel())
        top.grab_set()
        noun = "file" if count == 1 else "files"
        ttk.Label(top, text=f"Is this {count} {noun} a Map or a Calc?",
                  padding=(16, 16, 16, 8)).pack()
        btn_row = ttk.Frame(top, padding=(16, 0, 16, 16))
        btn_row.pack()

        def choose(value):
            result["value"] = value
            top.destroy()

        ttk.Button(btn_row, text="Map", command=lambda: choose("MAP"), width=12).pack(side="left", padx=6)
        ttk.Button(btn_row, text="Calc", command=lambda: choose("CALC"), width=12).pack(side="left", padx=6)
        ttk.Button(btn_row, text="Cancel", command=lambda: choose(None), width=10).pack(side="left", padx=6)
        top.protocol("WM_DELETE_WINDOW", lambda: choose(None))
        top.wait_window()
        return result["value"]

    def _add_files(self, paths, ftype):
        idx = self.selected_section_idx
        for p in paths:
            if ftype == "MAP":
                text = engine.extract_map_entry(p)
            else:
                text = engine.extract_calc_entry(p)
            self.sections[idx]["entries"].append({"type": ftype, "path": p, "text": text})
        self.refresh_entry_list()
        self.refresh_preview()

    def remove_entry(self):
        if self.selected_section_idx is None:
            return
        sel = self.entry_listbox.curselection()
        if not sel:
            return
        entries = self.sections[self.selected_section_idx]["entries"]
        # delete from highest index down so earlier indices stay valid
        for i in sorted(sel, reverse=True):
            del entries[i]
        self.refresh_entry_list()
        self.refresh_preview()

    def clear_entries(self):
        if self.selected_section_idx is None:
            return
        entries = self.sections[self.selected_section_idx]["entries"]
        if not entries:
            return
        if not messagebox.askyesno("Clear all files", f"Remove all {len(entries)} file(s) from this section?"):
            return
        entries.clear()
        self.refresh_entry_list()
        self.refresh_preview()

    # -- state / generate ------------------------------------------------------
    def collect_state(self):
        return {"logo": self.logo_var.get(), "sections": self.sections}

    def apply_state(self, data):
        self.logo_var.set(data.get("logo", "IDS"))
        self.sections = data.get("sections", [])
        self.refresh_section_list()
        self.selected_section_idx = None
        self.refresh_entry_list()
        self.refresh_preview()

    def generate(self):
        if not self.sections:
            messagebox.showwarning("Nothing to generate", "Add at least one section with files.")
            return
        default_name = f"02_Table_of_Contents_{sanitize_filename(self.logo_var.get())}.pdf"
        out = filedialog.asksaveasfilename(
            defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
            title="Save Table of Contents As", initialfile=default_name)
        if not out:
            return
        payload = [{"title": s["title"], "entries": [{"type": e["type"], "text": e["text"]} for e in s["entries"]]}
                   for s in self.sections]
        try:
            engine.generate_toc(payload, self.logo_var.get(), ASSETS_DIR, out)
        except Exception as e:
            self.app.log.error(f"toc failed: {e}", exc_info=True)
            messagebox.showerror("Error", f"Failed to generate PDF:\n{e}")
            return
        messagebox.showinfo("Done", f"Table of contents saved to:\n{out}")


# ---------------------------------------------------------------------------
# COMPILE PACKAGE PAGE
# ---------------------------------------------------------------------------
class CompilePage(ttk.Frame):
    """Scan a <CALC#>_REVxx folder, review the merge order, then build one
    bookmarked PDF from the fillers + calcs/maps."""

    def __init__(self, parent, app):
        super().__init__(parent, padding=16)
        self.app = app
        self.scan = None
        self.items = []
        self.include = []
        self.busy = False
        self.queue = queue.Queue()
        self.poll_scheduled = False

        ttk.Label(self, text="Compile Package", font=("Segoe UI", 16, "bold")).grid(
            row=0, column=0, columnspan=4, sticky="w", pady=(0, 2))
        ttk.Label(self, foreground="#6b7877",
                  text="Pick the <CALC#>_REVxx folder that holds '<name> - subfolders'. "
                       "Fillers are ordered by their number, and each Maps/Calc separator "
                       "pulls in its matching subfolder."
                  ).grid(row=1, column=0, columnspan=4, sticky="w", pady=(0, 10))

        self.folder_var = folder_row(self, 2, "Package folder", app, on_pick=self.do_scan)
        ttk.Button(self, text="Scan", command=self.do_scan, width=12).grid(row=2, column=3, padx=(6, 0))

        opts = ttk.Frame(self)
        opts.grid(row=3, column=0, columnspan=4, sticky="w", pady=(6, 8))
        self.toc_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(opts, text="Also regenerate the 02 Table of Contents from this scan",
                        variable=self.toc_var).pack(side="left")
        ttk.Label(opts, text="   Bookmarks:").pack(side="left")
        self.nested_var = tk.StringVar(value="flat")
        ttk.Radiobutton(opts, text="Flat (one per file)", variable=self.nested_var,
                        value="flat").pack(side="left")
        ttk.Radiobutton(opts, text="Nested by section", variable=self.nested_var,
                        value="nested").pack(side="left", padx=(8, 0))
        self.logo_var = tk.StringVar(value="IDS")
        ttk.Label(opts, text="   Logo:").pack(side="left")
        ttk.Radiobutton(opts, text="IDS", variable=self.logo_var, value="IDS").pack(side="left")
        ttk.Radiobutton(opts, text="IES", variable=self.logo_var, value="IES").pack(side="left", padx=(6, 0))

        tree_frame = ttk.LabelFrame(self, text="Merge order", padding=8)
        tree_frame.grid(row=4, column=0, columnspan=4, sticky="nsew")
        self.tree = ttk.Treeview(tree_frame, columns=("inc", "file", "kind", "pages"),
                                 show="headings", height=15, selectmode="extended")
        for col, text, width, anchor in (
            ("inc", "", 40, "center"), ("file", "File", 700, "w"),
            ("kind", "Type", 70, "center"), ("pages", "Pages", 60, "center"),
        ):
            self.tree.heading(col, text=text)
            self.tree.column(col, width=width, anchor=anchor,
                             stretch=(col == "file"))
        self.tree.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.tag_configure("head", background="#eaf3f1", font=("Segoe UI", 9, "bold"))
        self.tree.tag_configure("off", foreground="#a0a8a7")
        self.tree.bind("<Double-1>", lambda e: self.toggle_include())
        self.tree.bind("<space>", lambda e: self.toggle_include())

        tree_btns = ttk.Frame(self)
        tree_btns.grid(row=5, column=0, columnspan=4, sticky="w", pady=(8, 0))
        ttk.Button(tree_btns, text="Include / Exclude", command=self.toggle_include).pack(side="left")
        ttk.Button(tree_btns, text="Move Up", command=lambda: self.move(-1)).pack(side="left", padx=6)
        ttk.Button(tree_btns, text="Move Down", command=lambda: self.move(1)).pack(side="left")
        self.total_label = ttk.Label(tree_btns, text="No package scanned yet.", foreground="#6b7877")
        self.total_label.pack(side="left", padx=16)

        warn_frame = ttk.LabelFrame(self, text="Notes", padding=6)
        warn_frame.grid(row=6, column=0, columnspan=4, sticky="ew", pady=(8, 0))
        self.warn_text = tk.Text(warn_frame, height=3, wrap="word", relief="flat",
                                 background="#f7f9f8", foreground="#5a4a1a")
        self.warn_text.pack(fill="x")

        action = ttk.Frame(self)
        action.grid(row=7, column=0, columnspan=4, sticky="ew", pady=(10, 0))
        self.gen_btn = ttk.Button(action, text="Generate Package PDF", command=self.generate, width=26)
        self.gen_btn.pack(side="left", ipady=6)
        self.progress = ttk.Progressbar(action, mode="determinate", length=280)
        self.progress.pack(side="left", padx=12)
        self.status = ttk.Label(action, text="", foreground="#6b7877")
        self.status.pack(side="left")

        bar = ttk.Frame(self)
        bar.grid(row=8, column=0, columnspan=4, sticky="w", pady=(12, 0))
        ttk.Button(bar, text="< Back to Home",
                   command=lambda: app.show_frame("HomePage")).pack(side="left")

        self.grid_columnconfigure(3, weight=1)
        self.grid_rowconfigure(4, weight=1)

    # -- scanning ------------------------------------------------------------
    def on_show(self):
        if self.scan is None and not self.folder_var.get():
            pass

    def do_scan(self):
        folder = self.folder_var.get().strip().strip('"')
        if not folder:
            messagebox.showwarning("No folder", "Choose the package folder first.")
            return
        if not os.path.isdir(folder):
            messagebox.showerror("Not found", f"Folder not found:\n{folder}")
            return
        try:
            self.scan = package_engine.scan_package(folder)
            self.items, warns = package_engine.build_plan(self.scan)
        except Exception as e:
            self.app.log.error(f"scan failed: {e}", exc_info=True)
            messagebox.showerror("Scan failed", str(e))
            return
        self.include = [True] * len(self.items)
        self.refresh_tree()
        self.set_warnings(warns)
        self.folder_var.set(self.scan["root"])

    def set_warnings(self, warns):
        self.warn_text.delete("1.0", "end")
        if not warns:
            self.warn_text.insert("end", "No problems found.")
        else:
            for w in warns:
                self.warn_text.insert("end", f"- {w}\n")

    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        for i, it in enumerate(self.items):
            tags = []
            if it.get("is_section_head"):
                tags.append("head")
            if not self.include[i]:
                tags.append("off")
            self.tree.insert("", "end", iid=str(i), tags=tags, values=(
                "\u2713" if self.include[i] else "",
                f"   {it['bookmark']}" if it.get("is_section_head") else it["bookmark"],
                it["kind"], it.get("pages", ""),
            ))
        chosen = [it for it, inc in zip(self.items, self.include) if inc]
        pages = sum(i.get("pages", 0) for i in chosen)
        self.total_label.config(
            text=f"{len(chosen)} of {len(self.items)} files  \u2022  {pages} pages" if self.items
            else "No package scanned yet.")

    def toggle_include(self):
        sel = self.tree.selection()
        if not sel:
            return
        for iid in sel:
            i = int(iid)
            self.include[i] = not self.include[i]
        self.refresh_tree()

    def move(self, delta):
        sel = [int(i) for i in self.tree.selection()]
        if not sel:
            return
        idx = sel[0]
        new = idx + delta
        if not (0 <= new < len(self.items)):
            return
        self.items[idx], self.items[new] = self.items[new], self.items[idx]
        self.include[idx], self.include[new] = self.include[new], self.include[idx]
        self.refresh_tree()
        self.tree.selection_set(str(new))
        self.tree.see(str(new))

    # -- generation ----------------------------------------------------------
    def _toc_target(self):
        for it in self.items:
            stem = it["stem"].lower()
            if re.match(r"^0?2\b", stem) and "content" in stem:
                return it["path"]
        base = self.scan.get("filler_dir") or self.scan["root"]
        return os.path.join(base, f"02_Table_of_Contents_{self.logo_var.get()}.pdf")

    def regenerate_toc(self):
        sections = package_engine.toc_sections(self.items)
        if not sections:
            return None
        target = self._toc_target()
        if os.path.exists(target) and not messagebox.askyesno(
                "Replace TOC?", f"Regenerate and replace this file?\n\n{target}"):
            return None
        engine.generate_toc(sections, self.logo_var.get(), ASSETS_DIR, target)
        self.app.log.write(f"regenerated TOC -> {target}")
        return target

    def generate(self):
        if self.busy:
            return
        if not self.items:
            messagebox.showwarning("Nothing to compile", "Scan a package folder first.")
            return
        chosen = [it for it, inc in zip(self.items, self.include) if inc]
        if not chosen:
            messagebox.showwarning("Nothing selected", "Include at least one file.")
            return

        default_dir = os.path.join(self.scan["root"], self.scan["pkg_name"])
        default_name = self.scan["pkg_name"] + ".pdf"
        out = filedialog.asksaveasfilename(
            title="Save compiled package as",
            initialdir=default_dir if os.path.isdir(default_dir) else self.scan["root"],
            initialfile=default_name, defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")])
        if not out:
            return
        if os.path.exists(out) and not messagebox.askyesno(
                "Overwrite?", f"This file already exists:\n\n{out}\n\nReplace it?"):
            return

        if self.toc_var.get():
            try:
                if self.regenerate_toc() is None and self.toc_var.get():
                    pass
            except Exception as e:
                self.app.log.error(f"toc regen failed: {e}", exc_info=True)
                if not messagebox.askyesno(
                        "TOC failed", f"Could not regenerate the TOC:\n{e}\n\nCompile anyway?"):
                    return

        self.busy = True
        self.gen_btn.state(["disabled"])
        self.progress.configure(maximum=len(chosen), value=0)
        nested = self.nested_var.get() == "nested"
        args = (chosen, out, nested)
        threading.Thread(target=self._worker, args=args, daemon=True).start()
        if not self.poll_scheduled:
            self.poll_scheduled = True
            self.after(120, self._poll)

    def _worker(self, items, out, nested):
        def progress(done, total, name, error=None):
            self.queue.put(("progress", done, total, name, error))
        try:
            pages, errors = package_engine.merge_package(
                items, out, nested=nested, progress=progress, log=self.app.log)
            self.queue.put(("done", pages, errors, out))
        except Exception as e:
            self.app.log.error(f"compile failed: {e}", exc_info=True)
            self.queue.put(("error", str(e)))

    def _poll(self):
        finished = False
        try:
            while True:
                msg = self.queue.get_nowait()
                kind = msg[0]
                if kind == "progress":
                    _, done, total, name, error = msg
                    self.progress.configure(value=done, maximum=total)
                    self.status.config(
                        text=f"{done}/{total}  {name}" + ("  (skipped)" if error else ""))
                elif kind == "done":
                    _, pages, errors, out = msg
                    finished = True
                    self.busy = False
                    self.gen_btn.state(["!disabled"])
                    self.status.config(text=f"Done - {pages} pages")
                    if errors:
                        detail = "\n".join(f"- {n}: {e}" for n, e in errors[:8])
                        messagebox.showwarning(
                            "Compiled with problems",
                            f"Wrote {pages} pages to:\n{out}\n\n"
                            f"{len(errors)} file(s) could not be added:\n{detail}")
                    else:
                        messagebox.showinfo("Package compiled",
                                            f"{pages} pages written to:\n{out}")
                elif kind == "error":
                    finished = True
                    self.busy = False
                    self.gen_btn.state(["!disabled"])
                    self.status.config(text="Failed")
                    messagebox.showerror("Compile failed", msg[1])
        except queue.Empty:
            pass
        if not finished and self.busy:
            self.after(120, self._poll)
        else:
            self.poll_scheduled = False


# ---------------------------------------------------------------------------
# BUILD FROM FOLDER - screen 1: where are the structured files?
# ---------------------------------------------------------------------------
def step_bar(parent, current):
    """'1 Find package > 2 Review > 3 Build' header with the current step bold."""
    bar = ttk.Frame(parent)
    steps = ("1  Find package", "2  Review and fix", "3  Build")
    for i, text in enumerate(steps, 1):
        on = i == current
        ttk.Label(bar, text=text, foreground="#0b5d56" if on else "#8a9594",
                  font=("Segoe UI", 9, "bold" if on else "normal")).pack(side="left")
        if i < len(steps):
            ttk.Label(bar, text="   >   ", foreground="#b5bfbe").pack(side="left")
    return bar


class SourcePage(ttk.Frame):
    """Point at the package folder; the review screen does the rest."""

    def __init__(self, parent, app):
        super().__init__(parent, padding=16)
        self.app = app
        self.candidates = []
        self.busy = False
        self.queue = queue.Queue()
        self.poll_scheduled = False

        ttk.Label(self, text="Build from folder", font=("Segoe UI", 16, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w")
        step_bar(self, 1).grid(row=0, column=2, sticky="e")
        ttk.Label(self, foreground="#6b7877", text=(
            "Point at a package folder (a CALC# revision, or the job folder that holds it). "
            "Nothing is written until you press Build on the next screen."),
            wraplength=980, justify="left").grid(
            row=1, column=0, columnspan=3, sticky="w", pady=(2, 14))

        ttk.Label(self, text="Recent").grid(row=2, column=0, sticky="e", padx=(0, 8))
        self.recent_box = ttk.Combobox(self, width=88, state="readonly")
        self.recent_box.grid(row=2, column=1, columnspan=2, sticky="w")
        self.recent_box.bind("<<ComboboxSelected>>", self._on_recent)

        ttk.Label(self, text="Package folder").grid(
            row=3, column=0, sticky="e", padx=(0, 8), pady=(8, 0))
        self.folder_var = tk.StringVar()
        ttk.Entry(self, textvariable=self.folder_var, width=88).grid(
            row=3, column=1, sticky="w", pady=(8, 0))
        pick = ttk.Frame(self)
        pick.grid(row=3, column=2, sticky="w", padx=(6, 0), pady=(8, 0))
        ttk.Button(pick, text="Browse...", command=self.browse).pack(side="left")
        ttk.Button(pick, text="Find packages", command=self.find).pack(side="left", padx=(6, 0))

        list_frame = ttk.LabelFrame(self, text="Packages in this folder", padding=6)
        list_frame.grid(row=4, column=0, columnspan=3, sticky="nsew", pady=(12, 0))
        self.listbox = tk.Listbox(list_frame, height=9, activestyle="none",
                                  exportselection=False)
        self.listbox.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=self.listbox.yview)
        sb.pack(side="right", fill="y")
        self.listbox.configure(yscrollcommand=sb.set)
        self.listbox.bind("<<ListboxSelect>>", lambda e: self._show_summary())
        self.listbox.bind("<Double-1>", lambda e: self.analyze())

        self.summary = ttk.Label(self, text="", foreground="#33514c")
        self.summary.grid(row=5, column=0, columnspan=3, sticky="w", pady=(8, 0))

        bottom = ttk.Frame(self)
        bottom.grid(row=6, column=0, columnspan=3, sticky="ew", pady=(14, 0))
        ttk.Button(bottom, text="< Back to Home",
                   command=lambda: app.show_frame("HomePage")).pack(side="left")
        self.next_btn = ttk.Button(bottom, text="Next: check inputs  >",
                                   command=self.analyze, width=24)
        self.next_btn.pack(side="right", ipady=4)
        self.status = ttk.Label(bottom, text="", foreground="#6b7877")
        self.status.pack(side="right", padx=12)
        self.progress = ttk.Progressbar(bottom, mode="indeterminate", length=180)
        self.finding = False

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(4, weight=1)

    # -- recents -------------------------------------------------------------
    def on_show(self):
        recent = wf.load_settings().get("recent", [])
        self.recent_box.configure(values=recent)
        if recent and not self.folder_var.get().strip():
            self.folder_var.set(recent[0])

    def _on_recent(self, event=None):
        picked = self.recent_box.get()
        if picked:
            self.folder_var.set(picked)
            self.find()

    # -- picking -------------------------------------------------------------
    def browse(self):
        initial = self.folder_var.get().strip() or r"T:\Shared\Engineering\ENGG PHL\JOBS"
        picked = filedialog.askdirectory(title="Where are the structured files?",
                                         initialdir=initial)
        if picked:
            self.folder_var.set(os.path.normpath(picked))
            self.find()

    def _busy_bar(self, on):
        if on:
            self.progress.pack(side="right", padx=(0, 6))
            self.progress.start(12)
        else:
            self.progress.stop()
            self.progress.pack_forget()

    def find(self):
        if self.finding or self.busy:
            return
        folder = self.folder_var.get().strip().strip('"')
        if not folder:
            messagebox.showwarning("No folder", "Choose the package folder first.")
            return
        if not os.path.isdir(folder):
            messagebox.showerror("Not found", f"Folder not found:\n{folder}")
            return
        self.finding = True
        self.listbox.delete(0, "end")
        self.listbox.insert("end", "Searching for packages ...")
        self.summary.config(text="")
        self.status.config(text="Searching ...")
        self.next_btn.state(["disabled"])
        self._busy_bar(True)

        def work():
            try:
                cands = wf.candidate_packages(folder)
                rows = [wf.describe_package(c) for c in cands]
                self.queue.put(("found", cands, rows, None))
            except Exception as exc:
                self.queue.put(("found", [], [], exc))

        threading.Thread(target=work, daemon=True).start()
        if not self.poll_scheduled:
            self.poll_scheduled = True
            self.after(120, self._poll)

    def _found(self, cands, rows, exc):
        self.finding = False
        self._busy_bar(False)
        self.next_btn.state(["!disabled"])
        self.listbox.delete(0, "end")
        if exc is not None:
            self.app.log.error(f"lookup failed: {exc}", exc_info=True)
            self.status.config(text="")
            messagebox.showerror("Could not read folder", str(exc))
            return
        self.candidates = cands
        for row in rows:
            self.listbox.insert("end", row)
        if not cands:
            self.summary.config(text="No package folder found here. "
                                     "Pick the folder that contains '<name> - subfolders'.",
                                foreground="#a32020")
            self.status.config(text="Finished - 0 packages")
            return
        self.listbox.selection_set(0)
        self._show_summary()
        self.status.config(text=f"Finished - {len(cands)} package folder(s) found")

    def _selected(self):
        sel = self.listbox.curselection()
        if not sel or not self.candidates:
            return ""
        return self.candidates[sel[0]]

    def _show_summary(self):
        path = self._selected()
        if not path:
            return
        try:
            s = wf.quick_summary(path)
        except Exception:
            self.summary.config(text=path, foreground="#33514c")
            return
        bits = [s["job_code"] or "(no code)", f"CALC#{s['calc_no']}", f"logo {s['logo']}",
                f"{s['fillers']} filler(s)", f"{s['groups']} group(s)"]
        self.summary.config(text="   ·   ".join(bits), foreground="#33514c")

    # -- analysis ------------------------------------------------------------
    def analyze(self):
        if self.busy:
            return
        folder = self._selected() or self.folder_var.get().strip().strip('"')
        if not folder:
            messagebox.showwarning("No folder", "Choose the package folder first.")
            return
        if not os.path.isdir(folder):
            messagebox.showerror("Not found", f"Folder not found:\n{folder}")
            return
        self.busy = True
        self.next_btn.state(["disabled"])
        self.status.config(text="Reading the package (scanning calcs) ...")
        self._busy_bar(True)
        threading.Thread(target=self._worker, args=(folder,), daemon=True).start()
        if not self.poll_scheduled:
            self.poll_scheduled = True
            self.after(120, self._poll)

    def _worker(self, folder):
        try:
            report = wf.analyze(folder, ASSETS_DIR, TOOLS_DIR, TEMPLATE_TRANSMITTAL)
            self.queue.put(("ok", report))
        except Exception as exc:
            self.app.log.error(f"analysis failed: {exc}", exc_info=True)
            self.queue.put(("err", str(exc)))

    def _poll(self):
        finished = False
        try:
            while True:
                msg = self.queue.get_nowait()
                if msg[0] == "found":
                    self._found(msg[1], msg[2], msg[3])
                elif msg[0] == "ok":
                    finished = True
                    report = msg[1]
                    wf.remember_folder(report["root"])
                    self.folder_var.set(report["root"])
                    self.on_show()
                    self.app.frames["ReviewPage"].load(report)
                    self.app.show_frame("ReviewPage")
                elif msg[0] == "err":
                    finished = True
                    messagebox.showerror("Could not read the package", msg[1])
        except queue.Empty:
            pass
        if finished:
            self.busy = False
            self._busy_bar(False)
            self.next_btn.state(["!disabled"])
            self.status.config(text="")
            self.poll_scheduled = False
        elif self.busy or self.finding:
            self.after(120, self._poll)
        else:
            self.poll_scheduled = False


# ---------------------------------------------------------------------------
# BUILD FROM FOLDER - screen 2: what is missing, what to write, where
# ---------------------------------------------------------------------------
STATE_TEXT = {
    "ready": ("ready", "#1b6b4a"),
    "generate": ("will generate", "#8a5a00"),
    "blocked": ("blocked", "#a32020"),
}


class ReviewPage(ttk.Frame):
    """Missing inputs, output choice, save location, build."""

    NAME_FIELDS = [
        ("package", "Package PDF"),
        ("transmittal", "Transmittal .docx"),
        ("transmittal_pdf", "Transmittal .pdf"),
        ("toc", "Table of contents"),
    ]

    def __init__(self, parent, app):
        super().__init__(parent, padding=14)
        self.app = app
        self.report = None
        self.busy = False
        self.queue = queue.Queue()
        self.poll_scheduled = False
        self.recheck_pending = False
        self.name_overrides = {}
        self.write_rows = []

        self.choices = {k: tk.BooleanVar(value=False) for k, _l in wf.OUTPUTS}
        self.chips = {}
        self.cover_vars = {k: tk.StringVar() for k, _l in wf.COVER_FIELDS}
        self.logo_var = tk.StringVar(value="IDS")
        self.trans_vars = {k: tk.StringVar() for k, _l in wf.TRANS_FIELDS}
        self.field_status = {}
        self.save_var = tk.StringVar()
        self.trans_dir_var = tk.StringVar()
        self.name_vars = {k: tk.StringVar() for k, _l in self.NAME_FIELDS}

        ttk.Label(self, text="Review and build", font=("Segoe UI", 16, "bold")).grid(
            row=0, column=0, sticky="w")
        step_bar(self, 2).grid(row=0, column=0, sticky="e")
        self.path_label = ttk.Label(self, text="", foreground="#6b7877")
        self.path_label.grid(row=1, column=0, sticky="w", pady=(0, 8))
        self.rename_btn = ttk.Button(self, text="", command=self.rename_generic)
        self.rename_btn.grid(row=1, column=0, sticky="e", pady=(0, 8))
        self.rename_btn.grid_remove()
        self.rename_pairs = []

        self.notebook = ttk.Notebook(self)
        self.notebook.grid(row=2, column=0, sticky="nsew")
        self._build_inputs_tab()
        self._build_cover_tab()
        self._build_trans_tab()
        self._build_files_tab()

        out_frame = ttk.LabelFrame(self, text="Outputs", padding=8)
        out_frame.grid(row=3, column=0, sticky="ew", pady=(8, 0))
        for i, (key, label) in enumerate(wf.OUTPUTS):
            r, c = divmod(i, 3)
            cell = ttk.Frame(out_frame)
            cell.grid(row=r, column=c, sticky="w",
                      padx=(0 if c == 0 else 26, 0), pady=1)
            ttk.Checkbutton(cell, text=label, variable=self.choices[key],
                            command=self.refresh_files, width=20).pack(side="left")
            chip = ttk.Label(cell, text="", foreground="#6b7877")
            chip.pack(side="left", padx=(4, 0))
            self.chips[key] = chip
        marks = ttk.Frame(out_frame)
        marks.grid(row=2, column=0, columnspan=3, sticky="w", pady=(6, 0))
        ttk.Label(marks, text="Bookmarks:", foreground="#6b7877").pack(side="left")
        self.nested_var = tk.StringVar(
            value="nested" if wf.load_settings().get("nested") else "flat")
        ttk.Radiobutton(marks, text="Flat (one per file)", variable=self.nested_var,
                        value="flat").pack(side="left", padx=(6, 0))
        ttk.Radiobutton(marks, text="Nested by section", variable=self.nested_var,
                        value="nested").pack(side="left", padx=(10, 0))

        save_frame = ttk.LabelFrame(self, text="Save to", padding=8)
        save_frame.grid(row=4, column=0, sticky="ew", pady=(8, 0))
        save_frame.grid_columnconfigure(1, weight=1)
        ttk.Label(save_frame, text="Package folder").grid(
            row=0, column=0, sticky="e", padx=(0, 8))
        ttk.Entry(save_frame, textvariable=self.save_var).grid(
            row=0, column=1, sticky="ew")
        save_btns = ttk.Frame(save_frame)
        save_btns.grid(row=0, column=2, sticky="w", padx=(6, 0))
        ttk.Button(save_btns, text="Browse...", command=self.pick_save_dir).pack(side="left")
        ttk.Button(save_btns, text="Defaults", command=self.reset_save_dir).pack(
            side="left", padx=(6, 0))
        ttk.Label(save_frame, text="Transmittal folder").grid(
            row=1, column=0, sticky="e", padx=(0, 8), pady=(6, 0))
        ttk.Entry(save_frame, textvariable=self.trans_dir_var).grid(
            row=1, column=1, sticky="ew", pady=(6, 0))
        ttk.Button(save_frame, text="Browse...", command=self.pick_trans_dir).grid(
            row=1, column=2, sticky="w", padx=(6, 0), pady=(6, 0))
        for i, (key, label) in enumerate(self.NAME_FIELDS):
            r, c = 2 + i // 2, (i % 2) * 3
            ttk.Label(save_frame, text=label).grid(
                row=r, column=c, sticky="e", padx=(0 if c == 0 else 26, 8), pady=(6, 0))
            ttk.Entry(save_frame, textvariable=self.name_vars[key]).grid(
                row=r, column=c + 1, columnspan=2, sticky="ew", pady=(6, 0))

        self._files_after = None
        for var in [self.save_var, self.trans_dir_var, *self.name_vars.values()]:
            var.trace_add("write", lambda *a: self._schedule_refresh_files())

        action = ttk.Frame(self)
        action.grid(row=5, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(action, text="< Back",
                   command=lambda: app.show_frame("SourcePage")).pack(side="left")
        self.build_btn = ttk.Button(action, text="Build", command=self.build_now, width=18)
        self.build_btn.pack(side="left", padx=10, ipady=5)
        ttk.Button(action, text="Re-check", command=self.recheck).pack(side="left")
        self.progress = ttk.Progressbar(action, mode="indeterminate", length=200)
        self.progress.pack(side="left", padx=12)
        self.status = ttk.Label(action, text="", foreground="#6b7877")
        self.status.pack(side="left")

        self.results = tk.Text(self, height=5, wrap="word", relief="flat",
                               background="#f7f9f8")
        self.results.grid(row=6, column=0, sticky="ew", pady=(8, 0))
        self.results.tag_configure("written", foreground="#1b6b4a")
        self.results.tag_configure("failed", foreground="#a32020")
        self.results.tag_configure("dim", foreground="#6b7877")

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)
        self.grid_rowconfigure(6, weight=0)

    # -- tabs ----------------------------------------------------------------
    def _build_inputs_tab(self):
        tab = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(tab, text="Inputs")
        self.inputs_text = tk.Text(tab, wrap="word", relief="flat", height=10,
                                   background="#f7f9f8")
        self.inputs_text.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(tab, orient="vertical", command=self.inputs_text.yview)
        sb.pack(side="right", fill="y")
        self.inputs_text.configure(yscrollcommand=sb.set, state="disabled")
        for tag, colour in (("error", "#a32020"), ("warn", "#8a5a00"),
                            ("info", "#33514c"), ("ok", "#1b6b4a")):
            self.inputs_text.tag_configure(tag, foreground=colour)
        self.inputs_text.tag_configure("area", font=("Segoe UI", 9, "bold"))

    def _grid_fields(self, tab, fields, store, extra_logo=False, side="top"):
        """Lay the fields out in two columns so the tab never has to scroll."""
        frame = ttk.Frame(tab, padding=(8, 8))
        if side == "left":
            frame.pack(side="left", fill="both", expand=True, anchor="n")
        else:
            frame.pack(fill="both", expand=True)
        rows = list(fields)
        if extra_logo:
            rows.append(("__logo__", "Logo"))
        half = (len(rows) + 1) // 2
        for i, (key, label) in enumerate(rows):
            col = 0 if i < half else 2
            row = i if i < half else i - half
            ttk.Label(frame, text=label).grid(row=row, column=col, sticky="e",
                                              padx=(0 if col == 0 else 22, 8), pady=3)
            if key == "__logo__":
                holder = ttk.Frame(frame)
                holder.grid(row=row, column=col + 1, sticky="w", pady=3)
                ttk.Radiobutton(holder, text="IDS", variable=self.logo_var,
                                value="IDS").pack(side="left")
                ttk.Radiobutton(holder, text="IES", variable=self.logo_var,
                                value="IES").pack(side="left", padx=(10, 0))
            elif key == "description" and store is self.cover_vars:
                # two house descriptions to pick from, but any other text is accepted
                ttk.Combobox(frame, textvariable=store[key], width=38,
                             values=wf.DESCRIPTION_CHOICES).grid(
                    row=row, column=col + 1, sticky="w", pady=3)
            elif key == "date":
                holder = ttk.Frame(frame)
                holder.grid(row=row, column=col + 1, sticky="w", pady=3)
                ttk.Entry(holder, textvariable=store[key], width=28).pack(side="left")
                ttk.Button(holder, text="Today", width=7,
                           command=lambda st=store: self.set_today(st)).pack(
                    side="left", padx=(6, 0))
            else:
                ttk.Entry(frame, textvariable=store[key], width=40).grid(
                    row=row, column=col + 1, sticky="w", pady=3)
        bar = ttk.Frame(frame)
        bar.grid(row=half + 1, column=0, columnspan=4, sticky="w", pady=(10, 0))
        ttk.Button(bar, text="Fill from PortalPull",
                   command=lambda st=store: self.fill_from_portal(st)).pack(side="left")
        ttk.Button(bar, text="Reset to detected",
                   command=lambda st=store: self.reset_fields(st)).pack(
            side="left", padx=(6, 0))
        ttk.Button(bar, text="Clear",
                   command=lambda st=store: self.clear_fields(st)).pack(
            side="left", padx=(6, 0))
        status = ttk.Label(frame, foreground="#6b7877", wraplength=520, justify="left")
        status.grid(row=half + 2, column=0, columnspan=4, sticky="w", pady=(4, 0))
        self.field_status[id(store)] = status
        ttk.Label(frame, foreground="#6b7877",
                  text="Blank fields are what the build is still missing.").grid(
            row=half + 3, column=0, columnspan=4, sticky="w", pady=(6, 0))
        return frame

    # -- field helpers: date, PortalPull, reset ------------------------------
    def _store_name(self, store):
        return "cover" if store is self.cover_vars else "trans"

    def _say(self, store, text):
        lab = self.field_status.get(id(store))
        if lab:
            lab.config(text=text)

    def set_today(self, store):
        now = datetime.now()
        store["date"].set(f"{now:%B %Y}".upper() if store is self.cover_vars
                          else trans.date_text(now))
        self._say(store, "Date set to today.")

    def reset_fields(self, store):
        if not self.report:
            return
        src = self.report.get("cover" if store is self.cover_vars else "trans") or {}
        for key, var in store.items():
            var.set(wf.clean(src.get(key)))
        if store is self.cover_vars:
            self.logo_var.set((src.get("logo") or "IDS").upper())
        self.set_today(store)
        self._say(store, "Reset to what the folder and previous revision say; date set to today.")

    def clear_fields(self, store):
        if not messagebox.askyesno("Clear fields", "Empty every field on this tab?", parent=self):
            return
        for var in store.values():
            var.set("")
        self._say(store, "Cleared.")

    def fill_from_portal(self, store):
        if not self.report:
            return
        from . import portal_lookup
        cover = {k: v.get() for k, v in self.cover_vars.items()}
        job_no = cover.get("ids_job_no") or (self.report.get("cover") or {}).get("ids_job_no")
        code = cover.get("job_code") or (self.report.get("cover") or {}).get("job_code")
        self._say(store, "Looking in the PortalPull workbook...")
        self.config(cursor="watch")
        box = {}
        threading.Thread(target=lambda: box.setdefault(
            "r", portal_lookup.lookup(job_no, code)), daemon=True).start()

        def poll():
            if "r" not in box:
                self.after(150, poll)
                return
            self.config(cursor="")
            self._apply_portal(store, box["r"])
        poll()

    def _apply_portal(self, store, data):
        if not data:
            self._say(store, "No PortalPull data for this job (no recent PortalPull workbook "
                             "in the DEA App folder, or the job is not on its Budgets sheet).")
            return
        found = data[self._store_name(store)]
        blanks = {k: v for k, v in found.items() if v and k in store and not store[k].get().strip()}
        differ = {k: v for k, v in found.items()
                  if v and k in store and store[k].get().strip()
                  and store[k].get().strip() != v}
        apply = dict(blanks)
        if differ:
            names = ", ".join(sorted(differ))
            answer = messagebox.askyesnocancel(
                "Fill from PortalPull",
                f"{len(differ)} field(s) already hold different text ({names}).\n\n"
                "Yes = replace them with PortalPull's values\n"
                "No = fill only the blank fields", parent=self)
            if answer is None:
                self._say(store, "Cancelled.")
                return
            if answer:
                apply.update(differ)
        for k, v in apply.items():
            store[k].set(v)
        self._say(store, f"Filled {len(apply)} field(s) from {data['source']}"
                         + ("" if apply else " - nothing new to fill."))

    def _build_cover_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Cover sheet")
        self._grid_fields(tab, wf.COVER_FIELDS, self.cover_vars, extra_logo=True,
                          side="left")
        box = ttk.LabelFrame(tab, text="Cover preview", padding=6)
        box.pack(side="right", anchor="n", padx=(10, 8), pady=8)
        self.cover_preview = PagePreview(box, scale=0.55)
        self.cover_preview.pack()
        for var in list(self.cover_vars.values()) + [self.logo_var]:
            var.trace_add("write", lambda *a: self.refresh_cover_preview())

    def refresh_cover_preview(self):
        data = {k: v.get() for k, v in self.cover_vars.items()}
        data["logo"] = (self.logo_var.get() or "IDS").upper()
        draw_cover_preview(self.cover_preview, data)

    def _build_trans_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Transmittal")
        self._grid_fields(tab, wf.TRANS_FIELDS, self.trans_vars)

    def _build_files_tab(self):
        tab = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(tab, text="Files to write")
        ttk.Label(tab, foreground="#6b7877", text=(
            "Everything this build will write. Filler pages go into the package FILLER "
            "folder; the whole package goes in the package folder; the transmittal goes "
            "just inside the CALC#_REV folder. Anything replaced is first moved to "
            "FILLER\\_previous. Double-click a filler row to change its file name.")).pack(
            anchor="w", pady=(0, 6))
        holder = ttk.Frame(tab)
        holder.pack(fill="both", expand=True)
        self.writes_tree = ttk.Treeview(holder, columns=("what", "file", "folder", "action"),
                                        show="headings", height=6)
        for col, text, width, anchor in (("what", "What", 150, "w"),
                                         ("file", "File name", 330, "w"),
                                         ("folder", "Into folder", 260, "w"),
                                         ("action", "", 70, "center")):
            self.writes_tree.heading(col, text=text)
            self.writes_tree.column(col, width=width, anchor=anchor,
                                    stretch=(col in ("file", "folder")))
        self.writes_tree.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(holder, orient="vertical", command=self.writes_tree.yview)
        sb.pack(side="right", fill="y")
        self.writes_tree.configure(yscrollcommand=sb.set)
        self.writes_tree.tag_configure("replace", foreground="#8a5a00")
        self.writes_tree.bind("<Double-1>", lambda e: self.rename_write())

    # -- loading -------------------------------------------------------------
    def load(self, report):
        self.report = report
        self.name_overrides = {}
        scan = report["scan"]
        self.path_label.config(text=f"CALC#{scan['sheet_no']}   ·   {report['root']}")

        for key, var in self.cover_vars.items():
            var.set(wf.clean((report.get("cover") or {}).get(key)))
        self.logo_var.set(((report.get("cover") or {}).get("logo") or "IDS").upper())

        for key, var in self.trans_vars.items():
            var.set(wf.clean((report.get("trans") or {}).get(key)))

        defaults = report["defaults"]
        self.save_var.set(os.path.dirname(defaults["package"]) or report["root"])
        self.trans_dir_var.set(defaults["transmittal_dir"])
        self.name_vars["package"].set(os.path.basename(defaults["package"]))
        self.name_vars["transmittal"].set(os.path.basename(defaults["transmittal"]))
        self.name_vars["transmittal_pdf"].set(os.path.basename(defaults["transmittal_pdf"]))
        self.name_vars["toc"].set(wf.toc_write_item(scan, report.get("cover") or {})["name"])

        for key, value in wf.default_choices(report).items():
            self.choices[key].set(value)

        self.refresh_cover_preview()
        self._update_rename_button()
        self.refresh_inputs()
        self.refresh_outputs()
        self.refresh_files()
        self.results.delete("1.0", "end")
        self.status.config(text="")

    def on_show(self):
        if self.report is None:
            self.status.config(text="Choose a folder first.")

    def refresh_inputs(self):
        self.inputs_text.configure(state="normal")
        self.inputs_text.delete("1.0", "end")
        if not self.report:
            self.inputs_text.configure(state="disabled")
            return
        rows = self.report["inputs"]
        if not rows:
            self.inputs_text.insert("end", "Nothing to report.\n", "dim")
        for row in rows:
            self.inputs_text.insert("end", f"{row['area']:<12}  ", "area")
            self.inputs_text.insert("end", row["message"] + "\n", row["level"])
        summary = self.report["summary"]
        self.inputs_text.insert(
            "end", f"\n{summary['files']} file(s), {summary['pages']} page(s), "
                   f"groups: {', '.join(summary['groups']) or 'none'}.\n", "dim")
        if self.report.get("prev_path"):
            self.inputs_text.insert(
                "end", f"Reusing data from {os.path.basename(self.report['prev_path'])}.\n",
                "dim")
        self.inputs_text.configure(state="disabled")

    def refresh_outputs(self):
        for key, _label in wf.OUTPUTS:
            state, note = ("ready", "")
            if self.report:
                state, note = wf.output_state(self.report, key)
            text, colour = STATE_TEXT.get(state, (state, "#6b7877"))
            self.chips[key].config(text=f"{text} - {note}" if note else text,
                                   foreground=colour)

    def _apply_overrides(self):
        if not self.report:
            return
        filler_dir = self.report["scan"].get("filler_dir") or self.report["root"]
        for gen in self.report["generated"]:
            new = self.name_overrides.get((gen["kind"], gen.get("group")))
            if not new:
                continue
            if not new.lower().endswith(".pdf"):
                new += ".pdf"
            gen["name"] = new
            gen["path"] = os.path.join(filler_dir, new)

    def _active_choices(self):
        return {key: bool(var.get()) for key, var in self.choices.items()}

    def _save_dir(self):
        return (self.save_var.get().strip().strip('"')
                or os.path.dirname(self.report["defaults"]["package"]))

    def _trans_dir(self):
        return (self.trans_dir_var.get().strip().strip('"')
                or self.report["defaults"]["transmittal_dir"])

    def _names(self):
        return {key: var.get().strip() for key, var in self.name_vars.items()
                if var.get().strip()}

    def _schedule_refresh_files(self):
        """Typing/browsing in the Save to boxes re-plans the 'Files to write' list."""
        if self._files_after:
            self.after_cancel(self._files_after)
        self._files_after = self.after(250, self.refresh_files)

    def refresh_files(self):
        self._files_after = None
        self.writes_tree.delete(*self.writes_tree.get_children())
        self.write_rows = []
        if not self.report:
            return
        self._apply_overrides()
        writes = wf.plan_outputs(self.report, self._active_choices(),
                                 self._save_dir(), self._trans_dir(), self._names())
        for i, item in enumerate(writes):
            self.write_rows.append(item)
            self.writes_tree.insert(
                "", "end", iid=str(i), tags=("replace",) if item.get("replaces") else (),
                values=(item["label"], os.path.basename(item["path"]),
                        os.path.dirname(item["path"]),
                        "replace" if item.get("replaces") else "new"))
        if not writes:
            self.writes_tree.insert("", "end", iid="none", values=(
                "Nothing to generate", "the package already has every filler page", "", ""))

    def rename_write(self):
        sel = self.writes_tree.selection()
        if not sel or sel[0] == "none" or not self.report:
            return
        item = self.write_rows[int(sel[0])]
        if item["kind"] in ("package", "transmittal", "transmittal_pdf"):
            messagebox.showinfo("File name", "Change this name in the Save to section below.")
            return
        current = os.path.basename(item["path"])
        new = simpledialog.askstring("File name", "New file name:", initialvalue=current,
                                     parent=self)
        if not new or new.strip() == current:
            return
        new = wf.clean(new)
        if item["kind"] == "toc":
            self.name_vars["toc"].set(new)
        else:
            self.name_overrides[(item["kind"], item.get("group"))] = new
        self.refresh_files()
        self.refresh_outputs()

    # -- save location -------------------------------------------------------
    def pick_save_dir(self):
        initial = self.save_var.get().strip() or (
            self.report["root"] if self.report else os.path.expanduser("~"))
        picked = filedialog.askdirectory(title="Where should the outputs go?",
                                         initialdir=initial)
        if picked:
            self.save_var.set(os.path.normpath(picked))

    def pick_trans_dir(self):
        initial = self.trans_dir_var.get().strip() or (
            self.report["root"] if self.report else os.path.expanduser("~"))
        picked = filedialog.askdirectory(title="Where should the transmittal go?",
                                         initialdir=initial)
        if picked:
            self.trans_dir_var.set(os.path.normpath(picked))
            self.refresh_files()

    def reset_save_dir(self):
        if not self.report:
            return
        self.save_var.set(os.path.dirname(self.report["defaults"]["package"]))
        self.trans_dir_var.set(self.report["defaults"]["transmittal_dir"])
        for key, var in self.name_vars.items():
            var.set(os.path.basename(self.report["defaults"][key]))

    # -- generic JOB folder names --------------------------------------------
    def _update_rename_button(self):
        self.rename_pairs = []
        if self.report:
            try:
                code, pairs = wf.plan_job_rename(self.report)
            except Exception:
                code, pairs = "", []
            self.rename_pairs = pairs
            if pairs:
                self.rename_btn.config(text=f"Rename folders  JOB  ->  {code}")
                self.rename_btn.grid()
                return
        self.rename_btn.grid_remove()

    def rename_generic(self):
        if not self.rename_pairs or self.busy:
            return
        code = (self.report["cover"].get("job_code") or "").upper()
        listing = "\n".join(f"  {os.path.basename(a)}  ->  {os.path.basename(b)}"
                            for a, b in self.rename_pairs)
        if not messagebox.askyesno(
                "Rename folders",
                f"These still use the generic name JOB. Rename them to {code}?\n\n"
                + listing + "\n\nClose any open files from the package first."):
            return
        try:
            new_root = wf.apply_job_rename(self.rename_pairs, self.report["root"],
                                           log=self.app.log)
            report = wf.analyze(new_root, ASSETS_DIR, TOOLS_DIR, TEMPLATE_TRANSMITTAL)
        except Exception as exc:
            self.app.log.error(f"rename failed: {exc}", exc_info=True)
            messagebox.showerror("Rename failed", str(exc))
            return
        wf.remember_folder(report["root"])
        self.load(report)
        self.status.config(text=f"Renamed to {code}")

    # -- build ---------------------------------------------------------------
    def build_now(self):
        if self.busy:
            return
        if not self.report:
            messagebox.showwarning("Nothing to build", "Pick a package folder first.")
            return
        choices = self._active_choices()
        if not any(choices.values()):
            messagebox.showwarning("Nothing selected", "Tick at least one output.")
            return

        self._apply_overrides()
        save_dir, trans_dir = self._save_dir(), self._trans_dir()
        replaced = [w for w in wf.plan_outputs(self.report, choices, save_dir, trans_dir,
                                               self._names()) if w.get("replaces")]
        if replaced:
            listing = "\n".join(f"  {os.path.basename(w['path'])}" for w in replaced)
            if not messagebox.askyesno(
                    "Replace existing files?",
                    "These existing files will be moved to FILLER\\_previous first:\n\n"
                    + listing + "\n\nContinue?"):
                return

        try:
            os.makedirs(save_dir, exist_ok=True)
            os.makedirs(trans_dir, exist_ok=True)
        except Exception as exc:
            messagebox.showerror("Cannot use that folder", str(exc))
            return

        cover_data = {key: var.get().strip() for key, var in self.cover_vars.items()}
        cover_data["logo"] = (self.logo_var.get() or "IDS").strip().upper()
        trans_data = {key: var.get().strip() for key, var in self.trans_vars.items()}
        names = self._names()
        nested = self.nested_var.get() == "nested"
        try:
            wf.save_settings({"nested": nested})
        except Exception:
            pass

        self.busy = True
        self.build_btn.state(["disabled"])
        self.results.delete("1.0", "end")
        self.status.config(text="Working...")
        self.progress.start(12)
        args = (choices, save_dir, names, nested, cover_data, trans_data, trans_dir)
        threading.Thread(target=self._worker, args=args, daemon=True).start()
        if not self.poll_scheduled:
            self.poll_scheduled = True
            self.after(150, self._poll)

    def _worker(self, choices, save_dir, names, nested, cover_data, trans_data, trans_dir):
        def progress(label, status, detail):
            self.queue.put(("progress", label, status, detail))
        try:
            results = wf.build(self.report, choices, save_dir=save_dir, names=names,
                               nested=nested, progress=progress, log=self.app.log,
                               trans_data=trans_data, cover_data=cover_data,
                               trans_dir=trans_dir)
            self.queue.put(("done", results))
        except Exception as exc:
            self.app.log.error(f"build failed: {exc}", exc_info=True)
            self.queue.put(("error", str(exc)))

    def _poll(self):
        finished = False
        try:
            while True:
                msg = self.queue.get_nowait()
                if msg[0] == "progress":
                    _kind, label, status, detail = msg
                    self.status.config(text=f"{label}: {status}" + (f" ({detail})" if detail else ""))
                    if status in ("written", "failed"):
                        self._log_result(label, status, "", detail)
                elif msg[0] == "done":
                    finished = True
                    _kind, results = msg
                    self._show_results(results)
                    try:
                        wf.save_settings({"save_dir": self.save_var.get().strip(),
                                          "outputs": self._active_choices()})
                    except Exception:
                        pass
                    self.recheck(silent=True)
                elif msg[0] == "rechecked":
                    self._after_recheck(msg[1])
                elif msg[0] == "recheck_failed":
                    self.status.config(text="Re-check failed")
                elif msg[0] == "error":
                    finished = True
                    self.status.config(text="Failed")
                    messagebox.showerror("Build failed", msg[1])
        except queue.Empty:
            pass
        if finished:
            self.progress.stop()
            self.build_btn.state(["!disabled"])
            self.busy = False
        if self.busy or self.recheck_pending:
            self.after(150, self._poll)
        else:
            self.poll_scheduled = False

    def _log_result(self, label, status, path, detail):
        tag = "written" if status == "written" else "failed"
        self.results.insert("end", f"[{status}] {label}", tag)
        if path:
            self.results.insert("end", f" -> {path}")
        if detail:
            self.results.insert("end", f"   {detail}", "dim")
        self.results.insert("end", "\n")
        self.results.see("end")

    def _show_results(self, results):
        self.results.delete("1.0", "end")
        written = [r for r in results if r["status"] == "written"]
        failed = [r for r in results if r["status"] == "failed"]
        for row in results:
            self.results.insert("end", f"[{row['status']}] {row['label']}",
                                "written" if row["status"] == "written" else "failed")
            if row["path"]:
                self.results.insert("end", f" -> {row['path']}")
            if row["detail"]:
                self.results.insert("end", f"   {row['detail']}", "dim")
            self.results.insert("end", "\n")
        self.status.config(text=f"{len(written)} written, {len(failed)} failed")
        if failed:
            messagebox.showwarning(
                "Built with problems",
                f"{len(written)} output(s) written, {len(failed)} failed.\n\n"
                + "\n".join(f"- {r['label']}: {r['detail']}" for r in failed[:6]))
        else:
            only = written[0]["path"] if len(written) == 1 else ""
            messagebox.showinfo("Done", f"{len(written)} output(s) written."
                                + (f"\n\n{only}" if only else ""))

    # -- re-check ------------------------------------------------------------
    def recheck(self, silent=False):
        if not self.report:
            return
        if self.busy and not silent:
            return
        self.recheck_pending = True
        if not silent:
            self.status.config(text="Re-reading the package...")
            self.progress.start(12)
        threading.Thread(target=self._recheck_worker,
                         args=(self.report["root"],), daemon=True).start()
        if not self.poll_scheduled:
            self.poll_scheduled = True
            self.after(150, self._poll)

    def _recheck_worker(self, root):
        try:
            report = wf.analyze(root, ASSETS_DIR, TOOLS_DIR, TEMPLATE_TRANSMITTAL)
            self.queue.put(("rechecked", report))
        except Exception as exc:
            self.app.log.error(f"re-check failed: {exc}", exc_info=True)
            self.recheck_pending = False
            self.queue.put(("recheck_failed", str(exc)))

    def _after_recheck(self, report):
        keep_cover = {k: v.get() for k, v in self.cover_vars.items()}
        keep_trans = {k: v.get() for k, v in self.trans_vars.items()}
        keep_choices = self._active_choices()
        self.name_overrides = {}
        self.load(report)
        for key, value in keep_cover.items():
            if value:
                self.cover_vars[key].set(value)
        for key, value in keep_trans.items():
            if value:
                self.trans_vars[key].set(value)
        for key, value in keep_choices.items():
            self.choices[key].set(value)
        self.refresh_outputs()
        self.refresh_files()
        self.status.config(text="")
        self.recheck_pending = False


# ---------------------------------------------------------------------------
# TRANSMITTAL PAGE
# ---------------------------------------------------------------------------
class TransmittalPage(ttk.Frame):
    """Build a 1:1 Word transmittal for the scanned package."""

    TEXT_KEYS = [
        ("trans_no", "Transmittal #"),
        ("date", "Date"),
        ("project_no", "Project #"),
        ("project", "Project"),
        ("to_name", "To"),
        ("addr1", "Address line 1"),
        ("addr2", "Address line 2"),
        ("attn", "Attn"),
        ("sheet_no", "Sheet Number"),
        ("rev", "Rev"),
        ("description", "Description"),
        ("signer", "Signed by"),
        ("signer_title", "Title"),
    ]

    def __init__(self, parent, app):
        super().__init__(parent, padding=16)
        self.app = app
        self.scan = None
        self.job_root = None
        self.items = []
        self.vars = {}
        self.category_vars = {}
        self.status_vars = {}
        self.last_output = None

        ttk.Label(self, text="Transmittal Letter", font=("Segoe UI", 16, "bold")).grid(
            row=0, column=0, columnspan=4, sticky="w", pady=(0, 2))
        ttk.Label(self, foreground="#6b7877",
                  text="Fills the official IDS transmittal template. Values are pre-filled from the "
                       "job's newest transmittal (or a saved job info file) - edit anything before generating."
                  ).grid(row=1, column=0, columnspan=4, sticky="w", pady=(0, 10))

        self.folder_var = folder_row(self, 2, "Package folder", app, on_pick=self.prefill)
        ttk.Button(self, text="Prefill", command=self.prefill, width=12).grid(row=2, column=3, padx=(6, 0))

        body = ttk.Frame(self)
        body.grid(row=3, column=0, columnspan=4, sticky="nsew", pady=(8, 0))
        body.grid_columnconfigure(0, weight=1)
        body.grid_columnconfigure(1, weight=1)

        left = ttk.LabelFrame(body, text="Letter details", padding=10)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        row = 0
        for key, label in self.TEXT_KEYS:
            ttk.Label(left, text=label).grid(row=row, column=0, sticky="e", padx=(0, 8), pady=3)
            var = tk.StringVar()
            ttk.Entry(left, textvariable=var, width=46).grid(row=row, column=1, sticky="w", pady=3)
            self.vars[key] = var
            row += 1

        ttk.Label(left, text="Location").grid(row=row, column=0, sticky="ne", padx=(0, 8), pady=3)
        self.location_text = tk.Text(left, width=46, height=2, wrap="word")
        self.location_text.grid(row=row, column=1, sticky="w", pady=3)
        row += 1

        ttk.Label(left, text="Remarks").grid(row=row, column=0, sticky="ne", padx=(0, 8), pady=3)
        self.remarks_text = tk.Text(left, width=46, height=2, wrap="word")
        self.remarks_text.grid(row=row, column=1, sticky="w", pady=3)

        right = ttk.Frame(body)
        right.grid(row=0, column=1, sticky="nsew")

        ticks = ttk.LabelFrame(right, text="Enclosures / status", padding=10)
        ticks.pack(fill="x")
        self.cat_frame = ttk.LabelFrame(ticks, text="What is being sent", padding=6)
        self.cat_frame.pack(fill="x")
        self.stat_frame = ttk.LabelFrame(ticks, text="Status", padding=6)
        self.stat_frame.pack(fill="x", pady=(6, 0))
        self._build_ticks()

        items_frame = ttk.LabelFrame(right, text="Line items", padding=8)
        items_frame.pack(fill="both", expand=True, pady=(8, 0))
        self.item_tree = ttk.Treeview(items_frame, columns=("copies", "sheet", "rev", "desc"),
                                      show="headings", height=5)
        for col, text, width in (("copies", "Copies", 60), ("sheet", "Sheet Number", 170),
                                 ("rev", "Rev", 50), ("desc", "Description", 260)):
            self.item_tree.heading(col, text=text)
            self.item_tree.column(col, width=width, anchor="w")
        self.item_tree.pack(fill="both", expand=True)
        ib = ttk.Frame(items_frame)
        ib.pack(fill="x", pady=(6, 0))
        ttk.Button(ib, text="Add row", command=self.add_item).pack(side="left")
        ttk.Button(ib, text="Edit row", command=self.edit_item).pack(side="left", padx=6)
        ttk.Button(ib, text="Remove row", command=self.remove_item).pack(side="left")

        action = ttk.Frame(self)
        action.grid(row=4, column=0, columnspan=4, sticky="ew", pady=(10, 0))
        ttk.Button(action, text="Generate Transmittal", command=self.generate, width=24).pack(side="left", ipady=6)
        ttk.Button(action, text="Open in Word", command=self.open_in_word).pack(side="left", padx=8)
        ttk.Button(action, text="Save as PDF", command=self.save_as_pdf).pack(side="left")
        self.status = ttk.Label(action, text="", foreground="#6b7877")
        self.status.pack(side="left", padx=12)

        bar = ttk.Frame(self)
        bar.grid(row=5, column=0, columnspan=4, sticky="w", pady=(12, 0))
        ttk.Button(bar, text="< Back to Home",
                   command=lambda: app.show_frame("HomePage")).pack(side="left")

        self.grid_rowconfigure(3, weight=1)

    # -- tick grids from the template ---------------------------------------
    def _build_ticks(self):
        try:
            doc = docx_engine.Docx(TEMPLATE_TRANSMITTAL)
            cats = doc.grid_labels(docx_engine._category_table(doc))
            stats = doc.grid_labels(docx_engine._status_table(doc))
        except Exception:
            cats = ["Shop/E-Drawings", "Copy of Letter", "Drawings", "Samples", "Model",
                    "Change Order", "Calculations", "Brochure/Catalog Cuts", "Data File",
                    "P-Sheet", "Addendum #", "Others"]
            stats = ["For Approval", "Revised for Construction", "Specifications",
                     "For Re-Approval", "For Approval/Fabrication", "Addendum#",
                     "Revised and Re-Submit", "For Field Works", "For Quotation Due",
                     "For Fabrication", "For Review & Comment", "Reviewed by Engineering",
                     "Revised for Fabrication", "Record Copy", "Reviewed by QA/QR",
                     "For Construction", "As Requested"]
        for frame, labels, store in ((self.cat_frame, cats, self.category_vars),
                                     (self.stat_frame, stats, self.status_vars)):
            for i, label in enumerate(labels):
                var = tk.BooleanVar(value=False)
                store[label] = var
                ttk.Checkbutton(frame, text=label, variable=var).grid(
                    row=i // 4, column=i % 4, sticky="w", padx=(0, 10))

    def set_ticks(self, store, wanted):
        wanted_lower = {w.lower() for w in wanted}
        for label, var in store.items():
            var.set(label.lower() in wanted_lower)

    def get_ticks(self, store):
        return [label for label, var in store.items() if var.get()]

    # -- prefill -------------------------------------------------------------
    def prefill(self):
        folder = self.folder_var.get().strip().strip('"')
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("No folder", "Choose the package folder first.")
            return
        try:
            self.scan = package_engine.scan_package(folder)
            self.items, _ = package_engine.build_plan(self.scan)
        except Exception as e:
            self.app.log.error(f"transmittal scan failed: {e}", exc_info=True)
            messagebox.showerror("Scan failed", str(e))
            return

        self.folder_var.set(self.scan["root"])
        self.job_root = trans.job_root_from(self.scan["root"])
        prev_path, prev_no = trans.find_previous_transmittal(self.job_root)
        previous = {}
        if prev_path:
            try:
                previous = docx_engine.read_transmittal(prev_path)
            except Exception as e:
                self.app.log.error(f"could not read {prev_path}: {e}", exc_info=True)
        info = trans.load_job_info(self.job_root)
        data = trans.build_data(self.scan, self.items, self.job_root,
                               previous=previous, info=info)

        for key, _label in self.TEXT_KEYS:
            value = data.get(key, "")
            if key == "sheet_no":
                value = data.get("items", [{}])[0].get("sheet", value)
            elif key == "rev":
                value = data.get("items", [{}])[0].get("rev", value)
            elif key == "description":
                value = data.get("items", [{}])[0].get("description", value)
            self.vars[key].set(value)

        self.location_text.delete("1.0", "end")
        self.location_text.insert("1.0", data.get("location", ""))
        self.remarks_text.delete("1.0", "end")
        self.remarks_text.insert("1.0", data.get("remarks", ""))

        self.set_ticks(self.category_vars, data.get("categories", ["Calculations"]))
        self.set_ticks(self.status_vars, data.get("status", ["For Approval"]))

        self.item_tree.delete(*self.item_tree.get_children())
        for item in data.get("items", []):
            self._insert_item(item)

        src = os.path.basename(prev_path) if prev_path else "job info / shop defaults"
        self.status.config(text=f"Prefilled from {src}")

    # -- line items ----------------------------------------------------------
    def _insert_item(self, item):
        self.item_tree.insert("", "end", values=(
            item.get("copies", "1"), item.get("sheet", ""),
            item.get("rev", "0"), item.get("description", "")))

    def _items(self):
        out = []
        for iid in self.item_tree.get_children():
            vals = self.item_tree.item(iid, "values")
            out.append({"copies": vals[0], "sheet": vals[1], "rev": vals[2],
                        "description": vals[3]})
        return out

    def add_item(self):
        self._item_dialog()

    def edit_item(self):
        sel = self.item_tree.selection()
        if not sel:
            return
        vals = self.item_tree.item(sel[0], "values")
        self._item_dialog(dict(zip(("copies", "sheet", "rev", "description"), vals)), sel[0])

    def remove_item(self):
        for iid in self.item_tree.selection():
            self.item_tree.delete(iid)

    def _item_dialog(self, values=None, iid=None):
        values = values or {"copies": "1", "sheet": "", "rev": "0", "description": ""}
        top = tk.Toplevel(self)
        top.title("Line item")
        top.transient(self.winfo_toplevel())
        top.grab_set()
        vars_ = {}
        for r, (key, label) in enumerate((("copies", "No. Copies"), ("sheet", "Sheet Number"),
                                          ("rev", "Rev"), ("description", "Description"))):
            ttk.Label(top, text=label).grid(row=r, column=0, sticky="e", padx=8, pady=4)
            vars_[key] = tk.StringVar(value=values.get(key, ""))
            ttk.Entry(top, textvariable=vars_[key], width=52).grid(row=r, column=1, padx=8, pady=4)

        def ok():
            payload = {k: v.get() for k, v in vars_.items()}
            if iid:
                self.item_tree.item(iid, values=(payload["copies"], payload["sheet"],
                                                 payload["rev"], payload["description"]))
            else:
                self._insert_item(payload)
            top.destroy()

        ttk.Button(top, text="OK", command=ok).grid(row=5, column=0, columnspan=2, pady=(6, 10))

    # -- data / generate -----------------------------------------------------
    def collect_data(self):
        data = {k: v.get() for k, v in self.vars.items()}
        data["location"] = self.location_text.get("1.0", "end").strip()
        data["remarks"] = self.remarks_text.get("1.0", "end").strip()
        data["categories"] = self.get_ticks(self.category_vars)
        data["status"] = self.get_ticks(self.status_vars)
        data["items"] = self._items()
        if not data["items"]:
            data["items"] = [{"copies": "1", "sheet": data.get("sheet_no", ""),
                              "rev": data.get("rev", "0"),
                              "description": data.get("description", "")}]
        return data

    def generate(self):
        if not self.scan:
            self.prefill()
            if not self.scan:
                return
        data = self.collect_data()
        default_name = trans.suggest_filename(self.scan, self.job_root, data.get("trans_no", "1"))
        out = filedialog.asksaveasfilename(
            title="Save transmittal as",
            initialdir=self.scan["root"], initialfile=default_name,
            defaultextension=".docx", filetypes=[("Word document", "*.docx")])
        if not out:
            return
        try:
            path, warnings = trans.generate(self.scan, data, self.job_root, out_path=out,
                                            template_path=TEMPLATE_TRANSMITTAL)
        except Exception as e:
            self.app.log.error(f"transmittal failed: {e}", exc_info=True)
            messagebox.showerror("Error", f"Failed to generate the transmittal:\n{e}")
            return
        self.last_output = path
        self.status.config(text=f"Saved {os.path.basename(path)}")
        msg = f"Transmittal saved to:\n{path}"
        if warnings:
            msg += "\n\n" + "\n".join(f"- {w}" for w in warnings)
        messagebox.showinfo("Done", msg)

    def open_in_word(self):
        if not self.last_output or not os.path.exists(self.last_output):
            messagebox.showinfo("Nothing yet", "Generate the transmittal first.")
            return
        try:
            os.startfile(self.last_output)  # noqa: S606 - intentional shell open
        except Exception as e:
            messagebox.showerror("Error", f"Could not open Word:\n{e}")

    def save_as_pdf(self):
        if not self.last_output or not os.path.exists(self.last_output):
            messagebox.showinfo("Nothing yet", "Generate the transmittal first.")
            return
        default = os.path.splitext(self.last_output)[0] + ".pdf"
        out = filedialog.asksaveasfilename(
            title="Save transmittal PDF as", initialfile=os.path.basename(default),
            initialdir=os.path.dirname(default), defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")])
        if not out:
            return
        script = os.path.join(TOOLS_DIR, "Convert-DocxToPdf.vbs")
        if not os.path.exists(script):
            messagebox.showerror("Missing helper", "Convert-DocxToPdf.vbs was not found next to the app.")
            return
        import subprocess
        try:
            proc = subprocess.run(["cscript", "//nologo", script, self.last_output, out],
                                  capture_output=True, text=True, timeout=180)
        except Exception as e:
            messagebox.showerror("Error", f"Could not run Word:\n{e}")
            return
        if proc.returncode == 0 and os.path.exists(out):
            self.status.config(text=f"Saved {os.path.basename(out)}")
            messagebox.showinfo("Done", f"PDF saved to:\n{out}")
        else:
            self.app.log.error(f"docx->pdf failed: {proc.stdout} {proc.stderr}")
            messagebox.showerror("PDF export failed",
                                 (proc.stdout or proc.stderr or "Word could not export the file.").strip())


# ---------------------------------------------------------------------------
# HEADLESS (CLI) MODES
# ---------------------------------------------------------------------------


_window = None


def open_filler_window(parent):
    """Open (or raise) the single Filler Tool window."""
    global _window
    try:
        if _window is not None and _window.winfo_exists():
            _window.deiconify()
            _window.lift()
            _window.focus_force()
            return _window
    except Exception:
        pass
    _window = FillerWindow(parent)
    return _window
