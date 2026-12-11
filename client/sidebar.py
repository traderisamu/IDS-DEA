"""
Collapsible left sidebar (Discord-style): a slim icon rail that expands to show labels.
Icons are drawn with Pillow at 4x and downsampled so they stay crisp; if Pillow is missing
the buttons fall back to text only.
"""
import tkinter as tk

BG = "#2b2d31"
BG_HOVER = "#3a3d44"
FG = "#e3e5e8"
ACCENT = "#5ba3ff"
RAIL_W = 48
OPEN_W = 200
ICON = 26


def _icon(kind, color=FG, size=ICON):
    """PhotoImage for 'menu' | 'alerts' | 'mail', or None without Pillow."""
    try:
        from PIL import Image, ImageDraw, ImageTk
    except Exception:
        return None
    k = 4
    s = size * k
    im = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    w = max(2, int(s * 0.075))
    u = s / 26.0  # draw on a 26-unit grid

    def P(*pts):
        return [v * u for v in pts]

    if kind == "menu":
        for y in (7, 13, 19):
            d.rounded_rectangle(P(4, y - 1.3, 22, y + 1.3), radius=1.3 * u, fill=color)
    elif kind == "alerts":  # calendar with a bell-style alert dot
        d.rounded_rectangle(P(3, 5, 23, 23), radius=3 * u, outline=color, width=w)
        d.line(P(3, 10.5, 23, 10.5), fill=color, width=w)
        d.line(P(8.5, 2.5, 8.5, 7), fill=color, width=w)
        d.line(P(17.5, 2.5, 17.5, 7), fill=color, width=w)
        d.ellipse(P(14, 13.5, 20, 19.5), fill="#ff5c5c")
        for x in (7.5, 10.5):
            d.rounded_rectangle(P(x, 14.5, x + 2, 16.5), radius=0.5 * u, fill=color)
            d.rounded_rectangle(P(x, 18, x + 2, 20), radius=0.5 * u, fill=color)
    elif kind == "dashboard":  # bar chart
        d.line(P(3.5, 3, 3.5, 22.5, 23, 22.5), fill=color, width=w, joint="curve")
        for x0, top in ((7.5, 13), (12.5, 8), (17.5, 11)):
            d.rounded_rectangle(P(x0, top, x0 + 3.2, 20.5), radius=0.8 * u, fill=color)
        d.ellipse(P(17.5, 3, 22, 7.5), fill="#4aa3ff")
    elif kind == "filler":  # stacked pages with a tick (package builder)
        d.rounded_rectangle(P(7, 2.5, 22, 18), radius=2 * u, outline=color, width=w)
        d.rounded_rectangle(P(4, 7, 19, 23), radius=2 * u, outline=color, fill=(0, 0, 0, 0), width=w)
        d.line(P(7.5, 15.5, 10.5, 18.5, 15.5, 11.5), fill="#4ade80", width=w, joint="curve")
    elif kind == "search":  # magnifier over a page (reference search)
        d.rounded_rectangle(P(3, 2.5, 16, 19), radius=2 * u, outline=color, width=w)
        for y in (7, 10.5):
            d.line(P(6.5, y, 12.5, y), fill=color, width=w)
        d.ellipse(P(11, 11, 20, 20), outline="#4aa3ff", width=w)
        d.line(P(18.5, 18.5, 23, 23), fill="#4aa3ff", width=w)
    elif kind == "mail":  # envelope
        d.rounded_rectangle(P(2.5, 6, 23.5, 20), radius=2.5 * u, outline=color, width=w)
        d.line(P(3.5, 7.5, 13, 15, 22.5, 7.5), fill=color, width=w, joint="curve")
    im = im.resize((size, size), Image.LANCZOS)
    return ImageTk.PhotoImage(im)


class Sidebar(tk.Frame):
    """items: [(icon_kind, label, callback)]. Starts collapsed; the top button toggles it."""

    def __init__(self, master, items, expanded=False):
        super().__init__(master, bg=BG, width=RAIL_W)
        self.pack_propagate(False)
        self.expanded = expanded
        self._rows = []
        self._icons = {}  # keep references alive
        self._make_row("menu", "", self.toggle, name_text="Menu")
        tk.Frame(self, bg="#3f4147", height=1).pack(fill="x", padx=8, pady=(2, 6))
        for kind, label, cb in items:
            self._make_row(kind, label, cb)
        self._apply()

    def _make_row(self, kind, label, callback, name_text=None):
        row = tk.Frame(self, bg=BG, cursor="hand2")
        row.pack(fill="x", padx=4, pady=1)
        img = self._icons.setdefault(kind, _icon(kind))
        icon = tk.Label(row, bg=BG, fg=FG, image=img if img else None,
                        text="" if img else label[:1], width=ICON + 12 if img else 3)
        icon.pack(side="left", padx=(2, 0), pady=6)
        text = tk.Label(row, text=name_text or label, bg=BG, fg=FG, font=("Segoe UI", 10), anchor="w")
        widgets = (row, icon, text)

        def enter(_e):
            for w in widgets:
                w.config(bg=BG_HOVER)

        def leave(_e):
            for w in widgets:
                w.config(bg=BG)

        for w in widgets:
            w.bind("<Enter>", enter)
            w.bind("<Leave>", leave)
            w.bind("<Button-1>", lambda _e, cb=callback: cb())
        self._rows.append((row, icon, text, label))
        self._tip(icon, label or "Expand / collapse menu")

    @staticmethod
    def _tip(widget, text):
        tip = {"w": None}

        def show(_e):
            if tip["w"] or not text:
                return
            w = tk.Toplevel(widget)
            w.wm_overrideredirect(True)
            w.wm_geometry("+%d+%d" % (widget.winfo_rootx() + 50, widget.winfo_rooty() + 8))
            tk.Label(w, text=text, bg="#111214", fg="#fff", padx=8, pady=3, font=("Segoe UI", 9)).pack()
            tip["w"] = w

        def hide(_e):
            if tip["w"]:
                tip["w"].destroy()
                tip["w"] = None

        widget.bind("<Enter>", show, add="+")
        widget.bind("<Leave>", hide, add="+")
        widget.bind("<Button-1>", hide, add="+")

    def toggle(self):
        self.expanded = not self.expanded
        self._apply()

    def _apply(self):
        self.config(width=OPEN_W if self.expanded else RAIL_W)
        for _row, _icon_lbl, text, _label in self._rows:
            if self.expanded:
                text.pack(side="left", padx=(6, 8), fill="x", expand=True)
            else:
                text.pack_forget()
