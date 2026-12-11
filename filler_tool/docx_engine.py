"""
docx_engine.py
Fill the official IDS transmittal template 1:1, with no third-party
dependencies (stdlib zipfile + ElementTree only).

Why XML surgery instead of python-docx: the real template splits every line
into several runs and wraps some content in <w:permStart>/<w:permEnd> form
ranges, so a naive text replace corrupts it. Everything here edits runs in
place, keeping the original Tahoma sizes, indents, frames and table geometry,
which is what makes the output a true 1:1 of the Word template.

Public API
    Docx(path)                     load a template
    .set_cell(table, row, col, s)  set a table cell's text
    .save(out)                     write a new .docx (other parts untouched)
    fill_transmittal(template, data, out)
    read_transmittal(path) -> dict
"""
import os
import re
import copy
import zipfile
import xml.etree.ElementTree as ET

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def q(tag):
    return f"{{{W}}}{tag}"


def clean(text):
    return re.sub(r"\s+", " ", (text or "")).strip()


# ---------------------------------------------------------------------------
# namespace preservation
# ---------------------------------------------------------------------------
def _collect_ns(xml_text):
    """All xmlns:prefix declarations on the root element, in document order."""
    head = xml_text[:6000]
    return re.findall(r'xmlns:([A-Za-z0-9_]+)="([^"]+)"', head)


def _register_ns(decls):
    for prefix, uri in decls:
        try:
            ET.register_namespace(prefix, uri)
        except ValueError:
            pass


def _restore_ns(text, decls):
    """Put back any declaration ET dropped, so mc:Ignorable stays resolvable."""
    if not text.startswith("<"):
        return text
    end = text.index(">")
    start_tag, rest = text[:end], text[end:]
    missing = ''.join(
        f' xmlns:{p}="{u}"' for p, u in decls if f"xmlns:{p}=" not in start_tag
    )
    if not missing:
        return text
    return start_tag + missing + rest


# ---------------------------------------------------------------------------
# document wrapper
# ---------------------------------------------------------------------------
class Docx:
    def __init__(self, path):
        self.path = path
        with zipfile.ZipFile(path) as z:
            self._entries = [(info, z.read(info.filename)) for info in z.infolist()]
        raw = next((d for i, d in self._entries if i.filename == "word/document.xml"), None)
        if raw is None:
            raise ValueError("not a Word document (word/document.xml missing)")
        xml_text = raw.decode("utf-8")
        self._ns = _collect_ns(xml_text)
        _register_ns(self._ns)
        self.root = ET.fromstring(raw)
        self.body = self.root.find(q("body"))
        if self.body is None:
            raise ValueError("malformed document (no w:body)")

    # -- paragraph helpers --------------------------------------------------
    @staticmethod
    def para_text(p):
        return "".join(t.text or "" for t in p.iter(q("t")))

    @staticmethod
    def cell_text(tc):
        return " / ".join(
            "".join(t.text or "" for t in p.iter(q("t"))) for p in tc.findall(q("p"))
        )

    @classmethod
    def cell_lines(cls, tc):
        return ["".join(t.text or "" for t in p.iter(q("t"))) for p in tc.findall(q("p"))]

    @classmethod
    def cell_value(cls, tc):
        """Cell contents with real line breaks (multi-paragraph cells kept)."""
        return "\n".join(ln.strip() for ln in cls.cell_lines(tc) if ln.strip())

    @staticmethod
    def set_para_text(p, text):
        """Replace a paragraph's visible text, keeping the first run's format."""
        runs = p.findall(q("r"))
        if not runs:
            run = ET.SubElement(p, q("r"))
            ppr = p.find(q("pPr"))
            if ppr is not None:
                rpr = ppr.find(q("rPr"))
                if rpr is not None:
                    run.append(copy.deepcopy(rpr))
            runs = [run]
        first = runs[0]
        slots = first.findall(q("t"))
        if slots:
            target = slots[0]
            for extra in slots[1:]:
                first.remove(extra)
        else:
            target = ET.SubElement(first, q("t"))
        target.text = text
        target.set(XML_SPACE, "preserve")
        for run in runs[1:]:
            for t in run.findall(q("t")):
                run.remove(t)

    def body_paragraphs(self):
        return [c for c in self.body if c.tag == q("p")]

    def find_paragraph(self, prefix, start=0, paragraphs=None):
        paragraphs = paragraphs if paragraphs is not None else self.body_paragraphs()
        needle = prefix.lower()
        for i in range(start, len(paragraphs)):
            if clean(self.para_text(paragraphs[i])).lower().startswith(needle):
                return i, paragraphs[i]
        return -1, None

    # -- table helpers ------------------------------------------------------
    def tables(self):
        return self.body.findall(q("tbl"))

    def find_table(self, marker):
        needle = marker.lower()
        for tbl in self.tables():
            for tc in tbl.iter(q("tc")):
                if needle in clean(self.cell_text(tc)).lower():
                    return tbl
        return None

    def rows(self, table):
        return table.findall(q("tr"))

    def cells(self, tr):
        return tr.findall(q("tc"))

    def set_cell(self, table, row, col, text):
        """Set a cell's text. Newlines map onto the cell's existing paragraphs,
        which is what keeps two-line cells (e.g. Location) 1:1."""
        tr = self.rows(table)[row]
        tcs = self.cells(tr)
        tc = tcs[col]
        paras = tc.findall(q("p"))
        if not paras:
            ET.SubElement(tc, q("p"))
            paras = tc.findall(q("p"))
        lines = str(text).split("\n") if text is not None else [""]
        while len(paras) < len(lines):
            clone = copy.deepcopy(paras[-1])
            tc.append(clone)
            paras = tc.findall(q("p"))
        for i, para in enumerate(paras):
            self.set_para_text(para, lines[i] if i < len(lines) else "")

    def grid_map(self, table):
        """label(lower) -> (row, tick_column) for the X tick grids."""
        out = {}
        for ri, tr in enumerate(self.rows(table)):
            for ci, tc in enumerate(self.cells(tr)):
                txt = clean(self.cell_text(tc))
                if not txt or txt.upper() == "X" or ci == 0:
                    continue
                out[txt.lower()] = (ri, ci - 1)
        return out

    def grid_labels(self, table):
        """Original-case labels of a tick grid, in template order."""
        labels = []
        for ri, tr in enumerate(self.rows(table)):
            for ci, tc in enumerate(self.cells(tr)):
                txt = clean(self.cell_text(tc))
                if txt and txt.upper() != "X" and ci > 0:
                    labels.append(txt)
        return labels

    def set_ticks(self, table, labels):
        wanted = {clean(lbl).lower() for lbl in labels if clean(lbl)}
        mapping = self.grid_map(table)
        unknown = [lbl for lbl in wanted if lbl not in mapping]
        for lbl, (ri, ci) in mapping.items():
            self.set_cell(table, ri, ci, "X" if lbl in wanted else "")
        return unknown

    def ticked(self, table):
        mapping = self.grid_map(table)
        out = []
        for lbl, (ri, ci) in mapping.items():
            tr = self.rows(table)[ri]
            tc = self.cells(tr)[ci]
            if clean(self.cell_text(tc)).upper() == "X":
                out.append(self.cell_value(tr.findall(q("tc"))[ci + 1]).strip() or lbl)
        return out

    # -- save ---------------------------------------------------------------
    def save(self, out_path):
        xml_body = ET.tostring(self.root, encoding="unicode")
        xml_body = _restore_ns(
            xml_body, self._ns + [("xml", "http://www.w3.org/XML/1998/namespace")]
        )
        payload = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + xml_body
        ).encode("utf-8")

        tmp = out_path + ".tmp"
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for info, data in self._entries:
                z.writestr(info, payload if info.filename == "word/document.xml" else data)
        os.replace(tmp, out_path)
        return out_path


# ---------------------------------------------------------------------------
# transmittal field maps
# ---------------------------------------------------------------------------
HEADER_ROWS = ["transmittal #", "date", "project #", "project", "location"]
ITEM_HEADER = "No. Copies"
CATEGORY_MARKER = "Shop/E-Drawings"
STATUS_MARKER = "For Approval"
# the blank template already has its placeholder line on this body row, and
# that is where real transmittals put their first line item -- starting at
# row 0 would shift the whole block up the page
ADDRESS_INDENT = "        "


def _header_table(doc):
    return doc.find_table("Transmittal #")


def _items_table(doc):
    return doc.find_table(ITEM_HEADER)


def _category_table(doc):
    return doc.find_table(CATEGORY_MARKER)


def _status_table(doc):
    return doc.find_table(STATUS_MARKER)


# ---------------------------------------------------------------------------
# fill
# ---------------------------------------------------------------------------
def fill_transmittal(template_path, data, out_path):
    """Write a filled 1:1 transmittal. `data` keys:

        trans_no, date, project_no, project, location,
        to_name, addr1, addr2, attn,
        categories [labels], status [labels],
        items [{copies, sheet, rev, description}],
        remarks, signer, signer_title

    Returns (out_path, warnings).
    """
    doc = Docx(template_path)
    warnings = []

    htbl = _header_table(doc)
    if htbl is None:
        raise ValueError("template has no header table (Transmittal #)")
    header_values = {
        "transmittal #": data.get("trans_no", ""),
        "date": data.get("date", ""),
        "project #": data.get("project_no", ""),
        "project": data.get("project", ""),
        "location": data.get("location", ""),
    }
    for ri, tr in enumerate(doc.rows(htbl)):
        tcs = doc.cells(tr)
        if len(tcs) < 2:
            continue
        label = clean(doc.cell_text(tcs[0])).lower()
        if label in header_values:
            doc.set_cell(htbl, ri, 1, header_values[label])

    # To / address / Attn block
    paras = doc.body_paragraphs()
    idx, _ = doc.find_paragraph("To:", paragraphs=paras)
    if idx >= 0:
        doc.set_para_text(paras[idx], f"To:   {data.get('to_name', '')}")
        for offset, key in ((1, "addr1"), (2, "addr2")):
            if idx + offset < len(paras):
                value = (data.get(key, "") or "").strip()
                # keep the address block indented like the template/#013 sample
                doc.set_para_text(paras[idx + offset],
                                  f"{ADDRESS_INDENT}{value}" if value else "")
    else:
        warnings.append("Could not find the 'To:' line in the template.")

    ai, _ = doc.find_paragraph("Attn:", paragraphs=paras)
    if ai >= 0:
        doc.set_para_text(paras[ai], f"Attn: {data.get('attn', '')}")

    # tick grids
    ctbl = _category_table(doc)
    if ctbl is not None:
        unknown = doc.set_ticks(ctbl, data.get("categories", []))
        for lbl in unknown:
            warnings.append(f"Unknown category '{lbl}' (not on the template).")
    stbl = _status_table(doc)
    if stbl is not None:
        unknown = doc.set_ticks(stbl, data.get("status", ["For Approval"]))
        for lbl in unknown:
            warnings.append(f"Unknown status '{lbl}' (not on the template).")

    # line items
    itbl = _items_table(doc)
    if itbl is not None:
        trs = doc.rows(itbl)
        body_rows = trs[1:]
        # start on the row that already carries the template placeholder
        start = 0
        for i, tr in enumerate(body_rows):
            if any(clean(doc.cell_value(tc)) for tc in doc.cells(tr)):
                start = i
                break
        items = data.get("items") or []
        needed = start + len(items)
        while len(body_rows) < needed and body_rows:
            clone = copy.deepcopy(body_rows[-1])
            trs[-1].addnext(clone)
            trs = doc.rows(itbl)
            body_rows = trs[1:]
        for n, item in enumerate(items):
            row = start + n + 1
            if row - 1 >= len(body_rows):
                warnings.append("More line items than the template can hold.")
                break
            doc.set_cell(itbl, row, 0, str(item.get("copies", "1")))
            doc.set_cell(itbl, row, 1, str(item.get("sheet", "")))
            doc.set_cell(itbl, row, 2, str(item.get("rev", "0")))
            doc.set_cell(itbl, row, 3, str(item.get("description", "")))
        for i in range(start + len(items), len(body_rows)):
            for c in range(4):
                doc.set_cell(itbl, i + 1, c, "")
        for i in range(0, start):
            for c in range(4):
                doc.set_cell(itbl, i + 1, c, "")

    # remarks
    ri, _ = doc.find_paragraph("Remarks:", paragraphs=paras)
    if ri >= 0:
        doc.set_para_text(paras[ri], f"Remarks:   {data.get('remarks', '')}")

    # signature block: first whitespace-only paragraph with >= 2 spaces
    si, _ = doc.find_paragraph("Sincerely Yours", paragraphs=paras)
    if si >= 0:
        signer = data.get("signer", "")
        for p in paras[si + 1:]:
            txt = doc.para_text(p)
            if txt.strip():
                break
            if len(txt) >= 2:
                doc.set_para_text(p, f" {signer}")
                break
        title = data.get("signer_title", "")
        if title:
            ti, tpara = doc.find_paragraph("Project Manager", start=si, paragraphs=paras)
            if ti >= 0:
                doc.set_para_text(tpara, title)

    doc.save(out_path)
    return out_path, warnings


# ---------------------------------------------------------------------------
# read back
# ---------------------------------------------------------------------------
def read_transmittal(path):
    """Read a previously generated transmittal into the same field dict."""
    doc = Docx(path)
    out = {}

    htbl = _header_table(doc)
    if htbl is not None:
        for tr in doc.rows(htbl):
            tcs = doc.cells(tr)
            if len(tcs) < 2:
                continue
            label = clean(doc.cell_text(tcs[0])).lower()
            value = doc.cell_value(tcs[1])
            if label == "transmittal #":
                out["trans_no"] = value
            elif label == "date":
                out["date"] = value
            elif label == "project #":
                out["project_no"] = value
            elif label == "project":
                out["project"] = value
            elif label == "location":
                out["location"] = value

    paras = doc.body_paragraphs()
    idx, tpara = doc.find_paragraph("To:", paragraphs=paras)
    if idx >= 0:
        out["to_name"] = clean(doc.para_text(tpara)[3:])
        if idx + 1 < len(paras):
            out["addr1"] = doc.para_text(paras[idx + 1]).strip()
        if idx + 2 < len(paras):
            out["addr2"] = doc.para_text(paras[idx + 2]).strip()
    ai, apara = doc.find_paragraph("Attn:", paragraphs=paras)
    if ai >= 0:
        out["attn"] = clean(doc.para_text(apara)[5:])
    ri, rpara = doc.find_paragraph("Remarks:", paragraphs=paras)
    if ri >= 0:
        out["remarks"] = clean(doc.para_text(rpara)[8:])

    si, _ = doc.find_paragraph("Sincerely Yours", paragraphs=paras)
    if si >= 0:
        got_signer = False
        for p in paras[si + 1:]:
            txt = doc.para_text(p).strip()
            if not txt:
                continue
            if not got_signer:
                out["signer"] = txt
                got_signer = True
            else:
                out["signer_title"] = txt
                break

    ctbl = _category_table(doc)
    if ctbl is not None:
        out["categories"] = [c.strip() for c in doc.ticked(ctbl)]
    stbl = _status_table(doc)
    if stbl is not None:
        out["status"] = [c.strip() for c in doc.ticked(stbl)]

    itbl = _items_table(doc)
    items = []
    if itbl is not None:
        for tr in doc.rows(itbl)[1:]:
            tcs = doc.cells(tr)
            if len(tcs) < 4:
                continue
            vals = [clean(doc.cell_value(tc)) for tc in tcs[:4]]
            if any(vals):
                items.append({"copies": vals[0], "sheet": vals[1],
                              "rev": vals[2], "description": vals[3]})
    out["items"] = items
    return out
