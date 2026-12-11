"""
pdf_engine.py
Core PDF generation + extraction logic for the IDS/IES Filler Tool.
No GUI code lives here -- this module is fully testable on its own.
"""
import os
import re
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader
from pypdf import PdfReader

PAGE_W, PAGE_H = A4  # points, 595.27 x 841.89

COMPANY_INFO = {
    "IDS": {
        "name": "INTERNATIONAL DESIGN SERVICES, INC.",
        "address_line1": "1801 Park 270 Drive Suite 220",
        "address_line2": "St. Louis, MO 63146",
        "phone": "(314) 872-1791",
        "fax": "FAX (314) 872-8531",
        "address": "1801 Park 270 Drive Suite 220, St. Louis, MO 63146",
        "contact": "(314) 872-1791 / FAX (314) 872-8531",
    },
    "IES": {
        "name": "INTERNATIONAL ENGINEERING SERVICES LLC",
        "address_line1": "1801 Park 270 Drive Suite 220",
        "address_line2": "St. Louis, MO 63146",
        "phone": "(314) 872-1791",
        "fax": "FAX (314) 872-8531",
        "address": "1801 Park 270 Drive Suite 220, St. Louis, MO 63146",
        "contact": "(314) 872-1791 / FAX (314) 872-8531",
    },
}


def _logo_path(assets_dir, logo_key):
    fname = "IDS_logo_TEAL.png" if logo_key == "IDS" else "IES_logo.png"
    return os.path.join(assets_dir, fname)


def _draw_header(c, assets_dir, logo_key):
    """
    Boxed company header used at the top of TOC pages. Coordinates measured
    directly off the real TOC template. Just a light outer box -- no inside
    divider between the logo and the company text (per user request).
    """
    info = COMPANY_INFO[logo_key]
    x0, y0, x1, y1 = 30.0, 733.0, 572.9, 806.0
    divider_x = 157.75  # still used to compute the text-center; not drawn

    c.setLineWidth(0.5)
    c.rect(x0, y0, x1 - x0, y1 - y0)

    logo_file = _logo_path(assets_dir, logo_key)
    if os.path.exists(logo_file):
        bx0, by0, bx1, by1 = 33.5, 733.7, 152.2, 801.4
        img = ImageReader(logo_file)
        iw, ih = img.getSize()
        box_w, box_h = bx1 - bx0, by1 - by0
        scale = min(box_w / iw, box_h / ih)
        dw, dh = iw * scale, ih * scale
        c.drawImage(img, bx0 + (box_w - dw) / 2, by0 + (box_h - dh) / 2,
                    width=dw, height=dh, preserveAspectRatio=True, mask="auto")

    cx = (divider_x + x1) / 2  # 365.2 -- measured text-center of right cell
    c.setFont("Helvetica-Bold", 12)
    c.drawCentredString(cx, 774.27, info["name"])
    c.setFont("Helvetica", 9)
    c.drawCentredString(cx, 760.90, info["address"])
    c.drawCentredString(cx, 747.55, info["contact"])

    return y0  # bottom edge of header box


# ---------------------------------------------------------------------------
# COVER SHEET
# ---------------------------------------------------------------------------
# All coordinates below were measured directly off the real IDS cover sheet
# template (misc_01_Cover_Page_IDS.pdf) and calibrated against actual font
# metrics -- not estimated. Page is A4 (595.27 x 841.89 pt).
_COVER_MARGIN_X0 = 72.1
_COVER_MARGIN_X1 = 543.0
_COVER_TOP_RULE_Y = 751.05
_COVER_BOTTOM_RULE_Y = 499.94   # shifted down 24pt from the original 523.94
                                 # to make consistent room for the optional
                                 # calc_reason line under CALC#
_COVER_DATE_Y = 426.2           # shifted down the same 24pt, keeping the
                                 # original gap to the rule above it

_COVER_LOGO_BOX = (82.4, 281.3, 246.7, 362.1)   # x0, y0, x1, y1 (bottom-left based)
_COVER_SEAL_BOX = (439.3, 275.7, 532.0, 362.0)

_COVER_FOOTER_X = 81.2


def _draw_double_rule(c, y, x0=_COVER_MARGIN_X0, x1=_COVER_MARGIN_X1):
    c.setLineWidth(1.5)
    c.line(x0, y, x1, y)
    c.setLineWidth(0.75)
    c.line(x0, y - 2.2, x1, y - 2.2)


def generate_cover_sheet(data, assets_dir, output_path, seal_path=None):
    """
    data keys: logo ('IDS'/'IES'), date, calc_no, description, sequence,
               job_code, job_name, fabricator_name, fabricator_job_no,
               ids_job_no
    seal_path: optional path to the AISC seal image (static, non-editable
               per spec). Falls back to assets/aisc_seal.png if not given.
    """
    logo_key = data.get("logo", "IDS")
    info = COMPANY_INFO[logo_key]
    c = canvas.Canvas(output_path, pagesize=A4)
    cx = (_COVER_MARGIN_X0 + _COVER_MARGIN_X1) / 2

    # top double rule
    _draw_double_rule(c, _COVER_TOP_RULE_Y)

    # Job Code -- big bold
    c.setFont("Helvetica-Bold", 38)
    c.drawCentredString(cx, 683.2, data.get("job_code", ""))

    # Job Name -- parenthetical, regular
    job_name = data.get("job_name", "")
    job_name_txt = f"({job_name})" if job_name and not job_name.startswith("(") else job_name
    c.setFont("Helvetica", 16)
    c.drawCentredString(cx, 659.6, job_name_txt)

    # Description -- bold
    c.setFont("Helvetica-Bold", 20)
    c.drawCentredString(cx, 614.8, data.get("description", ""))

    # Sequence
    seq = data.get("sequence", "")
    seq_txt = f"(SEQUENCE {seq})" if seq else ""
    c.setFont("Helvetica-Bold", 16)
    c.drawCentredString(cx, 593.0, seq_txt)

    # CALC#
    calc_no = data.get("calc_no", "")
    calc_txt = f"(CALC#{calc_no})" if calc_no else ""
    c.setFont("Helvetica-Bold", 20)
    c.drawCentredString(cx, 533.5, calc_txt)

    # optional reason/description line under CALC# (space always reserved
    # so layout is consistent whether it's used or not)
    calc_reason = data.get("calc_reason", "")
    if calc_reason:
        c.setFont("Helvetica", 11)
        c.drawCentredString(cx, 517.5, calc_reason)

    # bottom double rule
    _draw_double_rule(c, _COVER_BOTTOM_RULE_Y)

    # Date
    c.setFont("Helvetica-Bold", 24)
    c.drawCentredString(cx, _COVER_DATE_Y, data.get("date", ""))

    # Logos
    logo_file = _logo_path(assets_dir, logo_key)
    if os.path.exists(logo_file):
        x0, y0, x1, y1 = _COVER_LOGO_BOX
        img = ImageReader(logo_file)
        iw, ih = img.getSize()
        box_w, box_h = x1 - x0, y1 - y0
        scale = min(box_w / iw, box_h / ih)
        dw, dh = iw * scale, ih * scale
        c.drawImage(img, x0 + (box_w - dw) / 2, y0 + (box_h - dh) / 2,
                    width=dw, height=dh, preserveAspectRatio=True, mask="auto")

    seal_file = seal_path or os.path.join(assets_dir, "aisc_seal.png")
    if os.path.exists(seal_file):
        x0, y0, x1, y1 = _COVER_SEAL_BOX
        img = ImageReader(seal_file)
        iw, ih = img.getSize()
        box_w, box_h = x1 - x0, y1 - y0
        scale = min(box_w / iw, box_h / ih)
        dw, dh = iw * scale, ih * scale
        c.drawImage(img, x0 + (box_w - dw) / 2, y0 + (box_h - dh) / 2,
                    width=dw, height=dh, preserveAspectRatio=True, mask="auto")

    # Footer block (left aligned)
    fx = _COVER_FOOTER_X
    c.setFont("Helvetica", 8)
    fab_line = f"{data.get('fabricator_name', '')} Job #: {data.get('fabricator_job_no', '')}".strip()
    c.drawString(fx, 195.0, fab_line)
    c.drawString(fx, 186.2, f"IDS Job No. {data.get('ids_job_no', '')}")

    c.setFont("Helvetica-Bold", 12)
    c.drawString(fx, 173.4, info["name"])
    c.setFont("Helvetica-Bold", 8)
    c.drawString(fx, 163.1, info["address_line1"])
    c.drawString(fx, 153.5, info["address_line2"])
    c.drawString(fx, 143.9, info["phone"])
    c.drawString(fx, 134.3, info["fax"])

    c.showPage()
    c.save()
    return output_path


# ---------------------------------------------------------------------------
# SEPARATOR
# ---------------------------------------------------------------------------
# Coordinates measured off two real separator pages (struc_03_MC_Maps_IDS.pdf
# / misc_03_Stair.pdf -- both share an identical template, only the title
# text differs). Title is right-aligned above a double rule; logo + company
# name sit in a fixed block near the bottom of the page.
_SEP_RULE_X0 = 43.2
_SEP_RULE_X1 = 540.6
_SEP_RULE_Y = 155.0
_SEP_TITLE_RIGHT_X = 530.8
_SEP_TITLE_Y = _SEP_RULE_Y + 10.24

_SEP_LOGO_BOX = (39.3, 42.9, 221.6, 136.9)
_SEP_COMPANY_X = 34.1
_SEP_COMPANY_Y = 33.89


def generate_separator(data, assets_dir, output_path):
    """
    data keys: logo ('IDS'/'IES'), title (the section/file name to show),
               category ('MAPS' / 'CALCULATIONS' / 'NONE' / '') -- appended
               to the title, matching the real template convention where
               separators read e.g. "MOMENT CONNECTION MAPS" or
               "STAIR CALCULATIONS".
    """
    logo_key = data.get("logo", "IDS")
    info = COMPANY_INFO[logo_key]
    c = canvas.Canvas(output_path, pagesize=A4)

    base_title = (data.get("title", "") or "").strip()
    category = (data.get("category", "") or "").strip().upper()
    if category and category != "NONE":
        full_title = f"{base_title} {category}".strip()
    else:
        full_title = base_title
    title = full_title.upper()
    c.setFont("Times-Bold", 16)
    c.drawRightString(_SEP_TITLE_RIGHT_X, _SEP_TITLE_Y, title)

    c.setLineWidth(1.5)
    c.line(_SEP_RULE_X0, _SEP_RULE_Y, _SEP_RULE_X1, _SEP_RULE_Y)
    c.setLineWidth(0.75)
    c.line(_SEP_RULE_X0, _SEP_RULE_Y - 2.2, _SEP_RULE_X1, _SEP_RULE_Y - 2.2)

    logo_file = _logo_path(assets_dir, logo_key)
    if os.path.exists(logo_file):
        x0, y0, x1, y1 = _SEP_LOGO_BOX
        img = ImageReader(logo_file)
        iw, ih = img.getSize()
        box_w, box_h = x1 - x0, y1 - y0
        scale = min(box_w / iw, box_h / ih)
        dw, dh = iw * scale, ih * scale
        c.drawImage(img, x0, y0 + (box_h - dh), width=dw, height=dh,
                    preserveAspectRatio=True, mask="auto")

    c.setFont("Helvetica-Bold", 10)
    c.drawString(_SEP_COMPANY_X, _SEP_COMPANY_Y, info["name"])

    c.showPage()
    c.save()
    return output_path


# ---------------------------------------------------------------------------
# TABLE OF CONTENTS
# ---------------------------------------------------------------------------
_ROMAN = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X",
          "XI", "XII", "XIII", "XIV", "XV", "XVI", "XVII", "XVIII", "XIX", "XX"]

# Coordinates measured directly off two real, vector TOC PDFs (both IDS
# samples agree to within 0.1pt) -- exact fonts, sizes, and positions.
_TOC_OUTER_BOX = (29.4, 88.8, 571.1, 721.9)  # x0, y0, x1, y1 -- the big frame
_TOC_TITLE_XY = (242.7, 688.35)          # drawString (left-anchored, not centered)
_TOC_TITLE_DOT = (302.9, 702.0, 1.3, 1.3)  # small square above the title
_TOC_UNDERLINE_Y = 687.1
_TOC_RULE_XY = (62.7, 546.2, 665.8)      # x0, x1, y (double rule under title)
_TOC_CONTENT_START_Y = 614.36
_TOC_LINE_HEIGHT = 18.7
_TOC_SECTION_GAP = 18.7                  # extra blank line height before a new section
_TOC_CALC_FIRST_ENTRY_EXTRA_GAP = 12.48  # extra gap before a section's first entry
                                          # IF that entry is CALC-type (verified
                                          # against two real documents: Map-type
                                          # sections get no extra gap, Calc-type
                                          # sections consistently get +12.47/12.48pt)
_TOC_SECTION_NUM_X = 105.9
_TOC_SECTION_TEXT_X = 141.9
_TOC_ENTRY_LETTER_X = 143.1
_TOC_ENTRY_TEXT_X = 163.5
_TOC_RIGHT_MARGIN = 571.1
_TOC_BOTTOM_LIMIT = 100.0                # leave room for revision table

# Revision table (bottom of page)
_TOC_REV_BOX = (28.7, 33.2, 572.4, 83.5)
_TOC_REV_VLINES = [132.9, 240.9, 353.4]
_TOC_REV_HLINE_Y = 70.0
_TOC_REV_LABELS = [
    ("Revision No.", 56.4), ("Revision Date", 160.4),
    ("Revised by", 276.0), ("Description", 523.3),
]
_TOC_REV_LABEL_Y = 71.93


def _draw_revision_table(c):
    """Light outer box only -- no internal column/row grid lines (per user request)."""
    x0, y0, x1, y1 = _TOC_REV_BOX
    c.setLineWidth(0.5)
    c.rect(x0, y0, x1 - x0, y1 - y0)
    c.setFont("Helvetica-Bold", 8)
    for label, x in _TOC_REV_LABELS:
        c.drawString(x, _TOC_REV_LABEL_Y, label)


def generate_toc(sections, logo_key, assets_dir, output_path, include_revision_table=True):
    """
    sections: list of dicts: {"title": str, "entries": [{"type": "MAP"/"CALC", "text": str}, ...]}
              (plain strings are also accepted for entries, treated as MAP type)
    Produces one or more A4 pages as needed. Font is Courier/Courier-Bold
    (monospace) to match the real template -- entries that run long wrap
    onto a continuation line aligned to _TOC_ENTRY_TEXT_X.
    """
    c = canvas.Canvas(output_path, pagesize=A4)

    def start_page():
        ox0, oy0, ox1, oy1 = _TOC_OUTER_BOX
        c.setLineWidth(0.5)
        c.rect(ox0, oy0, ox1 - ox0, oy1 - oy0)
        _draw_header(c, assets_dir, logo_key)
        c.setFont("Courier-Bold", 12)
        c.drawString(*_TOC_TITLE_XY, "TABLE OF CONTENTS")
        dx, dy, dw, dh = _TOC_TITLE_DOT
        c.rect(dx, dy, dw, dh, fill=1, stroke=0)
        c.setLineWidth(0.75)
        c.line(_TOC_TITLE_XY[0], _TOC_UNDERLINE_Y,
               _TOC_TITLE_XY[0] + stringWidth_helper("TABLE OF CONTENTS", "Courier-Bold", 12),
               _TOC_UNDERLINE_Y)
        rx0, rx1, ry = _TOC_RULE_XY
        c.setLineWidth(1.5)
        c.line(rx0, ry, rx1, ry)
        c.setLineWidth(0.75)
        c.line(rx0, ry - 2.2, rx1, ry - 2.2)
        if include_revision_table:
            _draw_revision_table(c)
        return _TOC_CONTENT_START_Y

    def stringWidth_helper(text, font, size):
        from reportlab.pdfbase.pdfmetrics import stringWidth
        return stringWidth(text, font, size)

    def normalize_entry(e):
        if isinstance(e, dict):
            return e.get("type", "MAP"), e.get("text", "")
        return "MAP", e

    y = start_page()
    first_section = True

    for i, section in enumerate(sections):
        if not first_section:
            y -= _TOC_SECTION_GAP
        first_section = False

        if y < _TOC_BOTTOM_LIMIT:
            c.showPage()
            y = start_page()

        c.setFont("Courier-Bold", 11)
        roman = _ROMAN[i] if i < len(_ROMAN) else str(i + 1)
        c.drawString(_TOC_SECTION_NUM_X, y, f"{roman}.")
        c.drawString(_TOC_SECTION_TEXT_X, y, section["title"])
        y -= _TOC_LINE_HEIGHT

        entries = section.get("entries", [])
        if entries:
            first_type, _ = normalize_entry(entries[0])
            if first_type == "CALC":
                y -= _TOC_CALC_FIRST_ENTRY_EXTRA_GAP

        for j, raw_entry in enumerate(entries):
            _, entry = normalize_entry(raw_entry)
            if y < _TOC_BOTTOM_LIMIT:
                c.showPage()
                y = start_page()
            letter = chr(ord("a") + j) if j < 26 else str(j + 1)
            c.setFont("Courier", 11)
            c.drawString(_TOC_ENTRY_LETTER_X, y, f"{letter}.")
            max_w = _TOC_RIGHT_MARGIN - _TOC_ENTRY_TEXT_X
            lines = _wrap_text(entry, "Courier", 11, max_w)
            for k, line in enumerate(lines):
                if y < _TOC_BOTTOM_LIMIT:
                    c.showPage()
                    y = start_page()
                c.drawString(_TOC_ENTRY_TEXT_X, y, line)
                y -= _TOC_LINE_HEIGHT

    c.showPage()
    c.save()
    return output_path


# ---------------------------------------------------------------------------
# EXTRACTION HELPERS
# ---------------------------------------------------------------------------
def extract_map_entry(pdf_path):
    """For 'Map' type files: just use the filename (no extension)."""
    return os.path.splitext(os.path.basename(pdf_path))[0]


def extract_calc_entry(pdf_path, max_pages=7):
    """
    For 'Calc' type files: scan pages 1..max_pages for the line starting
    with DESIGN OF or DETAIL OF (case-insensitive), then keep collecting
    the following lines too since these titles routinely wrap onto 2-3
    lines (e.g. "DESIGN OF W-SHAPE BEAM 1 TO W-SHAPE BEAM 2 WEB PLATE
    (BOLTED-BOLTED) CONNECTION"). If that's not found, falls back to
    looking for a line containing "CONNECTION:" and captures the text after
    it (some calc titles are phrased that way instead). The final entry is
    "<filename> - <title>", matching the real template convention where
    entries read e.g. "SPS_BS01_(15th)_REV00 - DESIGN OF ...". Falls back
    to filename alone if no title pattern is found at all.
    """
    start_pattern = re.compile(r"(DESIGN OF|DETAIL OF)\b.*", re.IGNORECASE)
    connection_pattern = re.compile(r"CONNECTION\s*:\s*(.*)", re.IGNORECASE)
    # lines that signal "this is not a continuation of the title anymore"
    stop_pattern = re.compile(
        r"^(page \d|calc(ulation)?s?\b.*(no|#)|job\s*(no|#)|sheet\s*\d|by:|date:|checked)",
        re.IGNORECASE,
    )
    filename = os.path.splitext(os.path.basename(pdf_path))[0]

    def collect_from(raw_lines, idx, first_match_text):
        collected = [first_match_text.strip()]
        total_len = len(collected[0])
        for cont_raw in raw_lines[idx + 1:]:
            cont = " ".join(cont_raw.split())
            if not cont:
                break
            if stop_pattern.match(cont):
                break
            if total_len + len(cont) > 400:
                break
            collected.append(cont)
            total_len += len(cont)
            if len(collected) >= 5:
                break
        return " ".join(collected).strip().rstrip(".")

    try:
        reader = PdfReader(pdf_path)
        n = min(max_pages, len(reader.pages))
        fallback_connection_title = None
        for i in range(n):
            text = reader.pages[i].extract_text() or ""
            raw_lines = text.splitlines()
            for idx, raw_line in enumerate(raw_lines):
                line = " ".join(raw_line.split())
                m = start_pattern.search(line)
                if m:
                    title = collect_from(raw_lines, idx, m.group(0))
                    return f"{filename} \u2013 {title}"
                # remember the first CONNECTION: match as a fallback in case
                # no DESIGN OF / DETAIL OF line ever turns up
                if fallback_connection_title is None:
                    cm = connection_pattern.search(line)
                    if cm:
                        fallback_connection_title = collect_from(raw_lines, idx, cm.group(1))
        if fallback_connection_title:
            return f"{filename} \u2013 {fallback_connection_title}"
    except Exception:
        pass
    # fallback: filename only
    return os.path.splitext(os.path.basename(pdf_path))[0]


def _wrap_text(text, font_name, font_size, max_width):
    """Simple greedy word-wrap using reportlab's stringWidth."""
    from reportlab.pdfbase.pdfmetrics import stringWidth
    if not text:
        return [""]
    words = text.split()
    lines = []
    cur = ""
    for w in words:
        trial = (cur + " " + w).strip()
        if stringWidth(trial, font_name, font_size) <= max_width:
            cur = trial
        else:
            if cur:
                lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines or [""]
