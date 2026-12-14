"""CSV and Word exporters.

The Word report re-uses the user's sample .docx as a template, so page size,
fonts, table borders, column widths and the Hyperlink style are identical.
"""
import copy
import csv
import os

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from PIL import Image

CSV_FIELDS = [
    "s_no", "hashtag", "display_name", "username", "profile_url", "post_url",
    "platform", "posted_at_utc", "post_text", "screenshot_file", "collected_at",
]


# --------------------------------------------------------------------- CSV
class CsvWriter:
    """Appends rows as they are collected, so nothing is lost on a crash/stop."""

    def __init__(self, path):
        self.path = path
        self._fh = open(path, "w", newline="", encoding="utf-8-sig")  # BOM: Excel-friendly
        self._w = csv.DictWriter(self._fh, fieldnames=CSV_FIELDS, extrasaction="ignore")
        self._w.writeheader()
        self._fh.flush()

    def write(self, row):
        self._w.writerow(row)
        self._fh.flush()

    def close(self):
        try:
            self._fh.close()
        except Exception:
            pass


# -------------------------------------------------------------------- Word
def _cell_borders(tc_pr):
    borders = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        borders.append(el)
    tc_pr.append(borders)


def _make_cell_xml(tc, width_dxa):
    """Reset a cell's properties to match the sample (borders + centred vertically)."""
    tc_pr = tc.get_or_add_tcPr()
    for child in list(tc_pr):
        tc_pr.remove(child)
    w = OxmlElement("w:tcW")
    w.set(qn("w:w"), str(width_dxa))
    w.set(qn("w:type"), "dxa")
    tc_pr.append(w)
    _cell_borders(tc_pr)
    v = OxmlElement("w:vAlign")
    v.set(qn("w:val"), "center")
    tc_pr.append(v)


def _arial_bold(run, size=10, bold=True):
    run.font.name = "Arial"
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for a in ("w:ascii", "w:hAnsi", "w:cs"):
        rfonts.set(qn(a), "Arial")
    run.font.size = Pt(size)
    run.font.bold = bold


def _add_hyperlink(paragraph, url, text):
    """Real clickable hyperlink using the template's 'Hyperlink' character style."""
    r_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    h = OxmlElement("w:hyperlink")
    h.set(qn("r:id"), r_id)
    h.set(qn("w:history"), "1")
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rs = OxmlElement("w:rStyle")
    rs.set(qn("w:val"), "Hyperlink")
    rpr.append(rs)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.text = text
    t.set(qn("xml:space"), "preserve")
    r.append(t)
    h.append(r)
    paragraph._p.append(h)


def _fmt_paragraph(p, after=0):
    pf = p.paragraph_format
    pf.space_after = Pt(after)
    pf.line_spacing = 1.0


def build_word_report(rows, out_path, template_path, image_width_in=1.9,
                      include_text=False, title=None):
    doc = Document(template_path)
    if not doc.tables:
        raise ValueError("Template has no table - please use the sample report as template.")
    table = doc.tables[0]

    # Column widths exactly as in the sample's cells (dxa)
    widths = [846, 3402, 1984, 1423, 2406]
    # If the user wants bigger screenshots, give the Post column the extra room
    need = int(image_width_in * 1440) + 200
    if need > widths[4]:
        widths[4] = need

    # Drop every data row from the template, keep the header row
    for tr in list(table._tbl.tr_lst)[1:]:
        table._tbl.remove(tr)

    # Keep grid and cell widths consistent (Word + LibreOffice + Google Docs)
    grid = table._tbl.tblGrid
    for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
        gc.set(qn("w:w"), str(w))
    tbl_w = table._tbl.tblPr.find(qn("w:tblW"))
    if tbl_w is not None:
        tbl_w.set(qn("w:w"), str(sum(widths)))
        tbl_w.set(qn("w:type"), "dxa")
    for tc, w in zip(table.rows[0]._tr.tc_lst, widths):
        tcw = tc.tcPr.find(qn("w:tcW"))
        if tcw is not None:
            tcw.set(qn("w:w"), str(w))

    # Make the header row repeat on every page
    trpr = table.rows[0]._tr.get_or_add_trPr()
    if trpr.find(qn("w:tblHeader")) is None:
        trpr.append(OxmlElement("w:tblHeader"))

    for r in rows:
        row = table.add_row()
        tr = row._tr
        trpr = tr.get_or_add_trPr()
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), "center")
        trpr.append(jc)
        cant = OxmlElement("w:cantSplit")          # keep a post on one page
        trpr.insert(0, cant)
        cells = row.cells
        for tc, w in zip(tr.tc_lst, widths):
            _make_cell_xml(tc, w)

        # 1. S.No
        p = cells[0].paragraphs[0]
        _fmt_paragraph(p)
        _arial_bold(p.add_run(str(r["s_no"])))

        # 2. Account/URL  (post URL, as in the sample)
        p = cells[1].paragraphs[0]
        _fmt_paragraph(p)
        _arial_bold(p.add_run(r["post_url"]))

        # 3. Account title: display name (link) + @username (link)
        p = cells[2].paragraphs[0]
        _fmt_paragraph(p, after=10)
        _add_hyperlink(p, r["profile_url"], r["display_name"] or r["username"])
        p2 = cells[2].add_paragraph()
        _fmt_paragraph(p2)
        _add_hyperlink(p2, r["profile_url"], "@" + r["username"])

        # 4. Platform
        p = cells[3].paragraphs[0]
        _fmt_paragraph(p)
        _arial_bold(p.add_run("X"))

        # 5. Post: screenshot (+ optional text)
        p = cells[4].paragraphs[0]
        _fmt_paragraph(p)
        img = r.get("screenshot_path")
        if img and os.path.exists(img):
            with Image.open(img) as im:
                w_px, h_px = im.size
            width = Inches(image_width_in)
            height = int(width * h_px / w_px)
            p.add_run().add_picture(img, width=width, height=height)
        else:
            _arial_bold(p.add_run("(screenshot not captured)"), size=9, bold=False)
        if include_text and r.get("post_text"):
            tp = cells[4].add_paragraph()
            _fmt_paragraph(tp)
            _arial_bold(tp.add_run(r["post_text"]), size=8, bold=False)

    # A cell must not end without a paragraph - python-docx guarantees this; sanity check
    for row in table.rows:
        for c in row.cells:
            assert c.paragraphs

    doc.core_properties.title = title or "X hashtag report"
    doc.save(out_path)
    return out_path
