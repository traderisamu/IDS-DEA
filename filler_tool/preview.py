"""
preview.py
Fast, dependency-free live preview for the filler forms. Draws a scaled-down
mockup on a tkinter Canvas using the SAME coordinate constants as
pdf_engine.py, so the preview tracks the real PDF layout without needing a
PDF rasterizer (no poppler/PyMuPDF dependency to bundle into the .exe).
"""
import tkinter as tk

from . import pdf_engine as engine

PAGE_W, PAGE_H = engine.PAGE_W, engine.PAGE_H


class PagePreview(tk.Canvas):
    """A Canvas sized to an A4 page at a fixed scale, with helpers for
    drawing text/lines/boxes using PDF point coordinates (auto-flips Y and
    scales)."""

    def __init__(self, parent, scale=0.42, **kwargs):
        self.scale = scale
        w, h = int(PAGE_W * scale), int(PAGE_H * scale)
        super().__init__(parent, width=w, height=h, bg="white",
                          highlightthickness=1, highlightbackground="#c8d0cf", **kwargs)

    def _y(self, pdf_y):
        return (PAGE_H - pdf_y) * self.scale

    def _x(self, pdf_x):
        return pdf_x * self.scale

    def clear(self):
        self.delete("all")

    def box(self, x0, y0, x1, y1, width=1, color="black"):
        self.create_rectangle(self._x(x0), self._y(y1), self._x(x1), self._y(y0),
                               outline=color, width=max(1, round(width * self.scale * 1.6)))

    def hline(self, x0, x1, y, width=1, color="black"):
        self.create_line(self._x(x0), self._y(y), self._x(x1), self._y(y),
                          fill=color, width=max(1, round(width * self.scale * 1.6)))

    def text(self, x, y, s, size=10, bold=False, anchor="w", color="black", font_family="Helvetica"):
        if not s:
            return
        px_size = max(6, round(size * self.scale * 1.3))
        weight = "bold" if bold else "normal"
        fam = "Courier New" if "Courier" in font_family else (
            "Times New Roman" if "Times" in font_family else "Segoe UI")
        self.create_text(self._x(x), self._y(y), text=s, anchor=anchor,
                          font=(fam, px_size, weight), fill=color)

    def placeholder_logo(self, x0, y0, x1, y1, label="LOGO"):
        self.create_rectangle(self._x(x0), self._y(y1), self._x(x1), self._y(y0),
                               outline="#9fb3b1", dash=(3, 2))
        self.create_text((self._x(x0) + self._x(x1)) / 2, (self._y(y0) + self._y(y1)) / 2,
                          text=label, fill="#9fb3b1", font=("Segoe UI", 7))


def draw_cover_preview(canvas: PagePreview, data: dict):
    canvas.clear()
    canvas.box(0, 0, PAGE_W, PAGE_H, width=0.5, color="#dddddd")

    canvas.hline(engine._COVER_MARGIN_X0, engine._COVER_MARGIN_X1, engine._COVER_TOP_RULE_Y, width=1.5)
    cx = (engine._COVER_MARGIN_X0 + engine._COVER_MARGIN_X1) / 2

    canvas.text(cx, 683.2, data.get("job_code", "") or "(Job Code)", size=32, bold=True, anchor="center")
    job_name = data.get("job_name", "")
    job_name_txt = f"({job_name})" if job_name else "(Job Name)"
    canvas.text(cx, 659.6, job_name_txt, size=14, anchor="center")
    canvas.text(cx, 614.8, data.get("description", "") or "(Description)", size=18, bold=True, anchor="center")
    seq = data.get("sequence", "")
    canvas.text(cx, 593.0, f"(SEQUENCE {seq})" if seq else "(SEQUENCE ...)", size=14, bold=True, anchor="center")
    calc_no = data.get("calc_no", "")
    canvas.text(cx, 533.5, f"(CALC#{calc_no})" if calc_no else "(CALC#...)", size=18, bold=True, anchor="center")
    calc_reason = data.get("calc_reason", "")
    if calc_reason:
        canvas.text(cx, 517.5, calc_reason, size=10, anchor="center")

    canvas.hline(engine._COVER_MARGIN_X0, engine._COVER_MARGIN_X1, engine._COVER_BOTTOM_RULE_Y, width=1.5)
    canvas.text(cx, engine._COVER_DATE_Y, data.get("date", "") or "(Date)", size=20, bold=True, anchor="center")

    lx0, ly0, lx1, ly1 = engine._COVER_LOGO_BOX
    canvas.placeholder_logo(lx0, ly0, lx1, ly1, data.get("logo", "IDS"))
    sx0, sy0, sx1, sy1 = engine._COVER_SEAL_BOX
    canvas.placeholder_logo(sx0, sy0, sx1, sy1, "AISC")

    fx = engine._COVER_FOOTER_X
    fab = f"{data.get('fabricator_name','')} Job #: {data.get('fabricator_job_no','')}".strip()
    canvas.text(fx, 195.0, fab or "(Fabricator info)", size=7)
    canvas.text(fx, 186.2, f"IDS Job No. {data.get('ids_job_no','')}" if data.get('ids_job_no') else "IDS Job No. ...", size=7)
    info = engine.COMPANY_INFO.get(data.get("logo", "IDS"), engine.COMPANY_INFO["IDS"])
    canvas.text(fx, 173.4, info["name"], size=10, bold=True)
    canvas.text(fx, 163.1, info["address_line1"], size=7, bold=True)
    canvas.text(fx, 153.5, info["address_line2"], size=7, bold=True)
    canvas.text(fx, 143.9, info["phone"], size=7, bold=True)
    canvas.text(fx, 134.3, info["fax"], size=7, bold=True)


def draw_separator_preview(canvas: PagePreview, data: dict):
    canvas.clear()
    canvas.box(0, 0, PAGE_W, PAGE_H, width=0.5, color="#dddddd")

    base_title = (data.get("title", "") or "").strip()
    category = (data.get("category", "") or "").strip().upper()
    if category and category != "NONE":
        full_title = f"{base_title} {category}".strip()
    else:
        full_title = base_title
    canvas.text(engine._SEP_TITLE_RIGHT_X, engine._SEP_TITLE_Y,
                full_title.upper() or "(TITLE)", size=16, bold=True,
                anchor="e", font_family="Times")

    canvas.hline(engine._SEP_RULE_X0, engine._SEP_RULE_X1, engine._SEP_RULE_Y, width=1.5)

    lx0, ly0, lx1, ly1 = engine._SEP_LOGO_BOX
    canvas.placeholder_logo(lx0, ly0, lx1, ly1, data.get("logo", "IDS"))

    info = engine.COMPANY_INFO.get(data.get("logo", "IDS"), engine.COMPANY_INFO["IDS"])
    canvas.text(engine._SEP_COMPANY_X, engine._SEP_COMPANY_Y, info["name"], size=10, bold=True)


def draw_toc_preview(canvas: PagePreview, sections: list, logo_key: str):
    canvas.clear()
    ox0, oy0, ox1, oy1 = engine._TOC_OUTER_BOX
    canvas.box(ox0, oy0, ox1, oy1, width=0.5)

    hx0, hy0, hx1, hy1 = 30.0, 733.0, 572.9, 806.0
    canvas.box(hx0, hy0, hx1, hy1, width=0.5)
    lx0, ly0, lx1, ly1 = 33.5, 733.7, 152.2, 801.4
    canvas.placeholder_logo(lx0, ly0, lx1, ly1, logo_key)
    info = engine.COMPANY_INFO.get(logo_key, engine.COMPANY_INFO["IDS"])
    cx = (157.75 + hx1) / 2
    canvas.text(cx, 774.27, info["name"], size=10, bold=True, anchor="center")
    canvas.text(cx, 760.90, info["address"], size=7, anchor="center")
    canvas.text(cx, 747.55, info["contact"], size=7, anchor="center")

    canvas.text(*engine._TOC_TITLE_XY, "TABLE OF CONTENTS", size=11, bold=True, font_family="Courier")
    rx0, rx1, ry = engine._TOC_RULE_XY
    canvas.hline(rx0, rx1, ry, width=1.5)

    y = engine._TOC_CONTENT_START_Y
    first = True
    for i, section in enumerate(sections):
        if not first:
            y -= engine._TOC_SECTION_GAP
        first = False
        if y < engine._TOC_BOTTOM_LIMIT:
            break
        roman = engine._ROMAN[i] if i < len(engine._ROMAN) else str(i + 1)
        canvas.text(engine._TOC_SECTION_NUM_X, y, f"{roman}.", size=10, bold=True, font_family="Courier")
        canvas.text(engine._TOC_SECTION_TEXT_X, y, section.get("title", ""), size=10, bold=True, font_family="Courier")
        y -= engine._TOC_LINE_HEIGHT

        entries = section.get("entries", [])
        if entries and entries[0].get("type") == "CALC":
            y -= engine._TOC_CALC_FIRST_ENTRY_EXTRA_GAP

        for j, e in enumerate(entries):
            if y < engine._TOC_BOTTOM_LIMIT:
                break
            letter = chr(ord("a") + j) if j < 26 else str(j + 1)
            canvas.text(engine._TOC_ENTRY_LETTER_X, y, f"{letter}.", size=10, font_family="Courier")
            text = e.get("text", "")
            # naive char-based wrap for preview purposes only
            max_chars = 62
            words = text.split()
            line = ""
            lines = []
            for w in words:
                trial = (line + " " + w).strip()
                if len(trial) <= max_chars:
                    line = trial
                else:
                    if line:
                        lines.append(line)
                    line = w
            if line:
                lines.append(line)
            for line in lines:
                if y < engine._TOC_BOTTOM_LIMIT:
                    break
                canvas.text(engine._TOC_ENTRY_TEXT_X, y, line, size=10, font_family="Courier")
                y -= engine._TOC_LINE_HEIGHT

    rvx0, rvy0, rvx1, rvy1 = engine._TOC_REV_BOX
    canvas.box(rvx0, rvy0, rvx1, rvy1, width=0.5)
    canvas.setattr = None
    for label, x in engine._TOC_REV_LABELS:
        canvas.text(x, engine._TOC_REV_LABEL_Y, label, size=7, bold=True)
