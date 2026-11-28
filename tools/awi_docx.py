"""AWIVEST document house style for python-docx.

Every Word document produced from this repo should be built with these helpers so it
matches the Annual Report 2026 look. See docs/DOCUMENT-STANDARD.md for the rules.

Usage:
    from awi_docx import AwiDoc
    doc = AwiDoc(header="YEAR-END DATA REQUEST 2026")
    doc.cover(kicker="DATA REQUEST", title="Year-end information ...")
    doc.h1("1  Purpose"); doc.para("Body text ...")
    doc.save("reports/2026-11-28 AWIVEST <Title>.docx")
"""
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ---- Brand palette (hex, no #) ----
PURPLE = "702070"   # primary: sub-headings, header text, rules, table header fill, label text
MAGENTA = "E00080"  # accent: section headings (H1), figure titles, item numbers, kicker
GOLD = "B7791F"     # status only: "Awaiting data", "Draft for preparation"
LILAC = "E3D6E5"    # label-cell fill, header rule, light dividers
TINT = "F8F4F9"     # body-cell fill for tables and callouts
TEXT = "2B2B2B"     # body text
GREY = "6B6B6B"     # captions, sources, footers, notes
WHITE = "FFFFFF"

REPO = Path(__file__).resolve().parents[1]
LOGO_LIGHT = REPO / "assets" / "logo-black.png"   # on white / light backgrounds
LOGO_DARK = REPO / "assets" / "logo-white.png"    # on purple / dark backgrounds

def rgb(h): return RGBColor.from_string(h)

def _el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn(k), v)
    return e

def shade(cell, fill):
    cell._tc.get_or_add_tcPr().append(_el("w:shd", **{"w:val": "clear", "w:color": "auto", "w:fill": fill}))

def table_borders(tbl, color=WHITE, sz="12"):
    b = OxmlElement("w:tblBorders")
    for side in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        b.append(_el(f"w:{side}", **{"w:val": "single", "w:sz": sz, "w:color": color}))
    tbl._tbl.tblPr.append(b)

def keep_row_together(row):
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))

def repeat_header(row):
    row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))

def bottom_rule(paragraph, color=PURPLE, sz="12"):
    b = OxmlElement("w:pBdr")
    b.append(_el("w:bottom", **{"w:val": "single", "w:sz": sz, "w:color": color}))
    paragraph._p.get_or_add_pPr().append(b)


class AwiDoc:
    def __init__(self, header, footer_title="AWIVEST Enterprises Limited", confidential=True, status=None):
        self.d = d = Document()
        s = d.sections[0]
        s.page_width, s.page_height = Cm(21.0), Cm(29.7)          # A4
        s.top_margin, s.bottom_margin = Cm(2.2), Cm(1.8)
        s.left_margin = s.right_margin = Cm(2.0)
        st = d.styles["Normal"]
        st.font.name = "Calibri"; st.font.size = Pt(10); st.font.color.rgb = rgb(TEXT)
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
        st.paragraph_format.space_after = Pt(6); st.paragraph_format.line_spacing = 1.15
        # header: purple caps title, optional gold status, lilac rule
        hp = s.header.paragraphs[0]
        r = hp.add_run(f"AFRICAN WOMEN INVESTORS (AWIVEST)   |   {header.upper()}")
        r.font.size = Pt(8); r.bold = True; r.font.color.rgb = rgb(PURPLE)
        if status:
            r = hp.add_run(f"      {status.upper()}"); r.font.size = Pt(8); r.bold = True; r.font.color.rgb = rgb(GOLD)
        bottom_rule(hp, LILAC, "6")
        # footer: grey, centred, page number
        fp = s.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        txt = footer_title + ("   |   Confidential" if confidential else "") + "   |   Page "
        r = fp.add_run(txt); r.font.size = Pt(8); r.font.color.rgb = rgb(GREY)
        r2 = fp.add_run(); r2.font.size = Pt(8); r2.font.color.rgb = rgb(GREY)
        r2._r.append(_el("w:fldChar", **{"w:fldCharType": "begin"}))
        it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = "PAGE"; r2._r.append(it)
        r2._r.append(_el("w:fldChar", **{"w:fldCharType": "end"}))

    # ---- text ----
    def para(self, text="", size=10, bold=False, color=TEXT, after=6, before=0, italic=False, align=None):
        p = self.d.add_paragraph()
        p.paragraph_format.space_after = Pt(after); p.paragraph_format.space_before = Pt(before)
        if align: p.alignment = align
        if text:
            r = p.add_run(text); r.font.size = Pt(size); r.bold = bold; r.italic = italic; r.font.color.rgb = rgb(color)
        return p

    def cover(self, kicker, title, logo=LOGO_LIGHT):
        p = self.d.add_paragraph(); p.add_run().add_picture(str(logo), width=Cm(5.2)); p.paragraph_format.space_after = Pt(10)
        self.para(kicker.upper(), 10, True, MAGENTA, 0)
        self.para(title, 20, True, PURPLE, 4)
        bottom_rule(self.para(after=6), PURPLE, "18")

    def h1(self, t):      return self.para(t.upper(), 16, True, MAGENTA, 4, 14)   # "1  SECTION"
    def h2(self, t):      return self.para(t, 12, True, PURPLE, 4, 10)            # "1.1  Sub-section"
    def figure_title(self, t): return self.para(t.upper(), 8.5, True, MAGENTA, 2, 6)
    def caption(self, t): return self.para(t, 8, False, GREY, 6)                  # sources and notes
    def note(self, t):    return self.para(t, 9.5, False, GREY)

    def bullet(self, text, lead=None):
        p = self.d.add_paragraph(style="List Bullet"); p.paragraph_format.space_after = Pt(3)
        if lead:
            r = p.add_run(lead + " "); r.bold = True; r.font.color.rgb = rgb(PURPLE)
        r = p.add_run(text); r.font.color.rgb = rgb(TEXT)
        return p

    def status_callout(self, label, text):
        """Gold-ruled tint box, e.g. status_callout('AWAITING DATA', 'Full-year results ...')."""
        t = self.d.add_table(rows=1, cols=1); table_borders(t)
        c = t.rows[0].cells[0]; shade(c, TINT)
        tcPr = c._tc.get_or_add_tcPr(); b = OxmlElement("w:tcBorders")
        b.append(_el("w:left", **{"w:val": "single", "w:sz": "30", "w:color": GOLD})); tcPr.append(b)
        p = c.paragraphs[0]; r = p.add_run(label.upper() + "  "); r.bold = True; r.font.size = Pt(9); r.font.color.rgb = rgb(GOLD)
        r = p.add_run(text); r.font.size = Pt(9.5)
        self.para(after=2)
        return t

    # ---- tables ----
    def key_value(self, rows, widths=(4.2, 12.8)):
        """Lilac label column, tint value column (memo blocks, document details)."""
        t = self.d.add_table(rows=0, cols=2); table_borders(t)
        for k, v in rows:
            c = t.add_row().cells
            c[0].width, c[1].width = Cm(widths[0]), Cm(widths[1])
            shade(c[0], LILAC); shade(c[1], TINT)
            r = c[0].paragraphs[0].add_run(k); r.bold = True; r.font.color.rgb = rgb(PURPLE)
            c[1].paragraphs[0].add_run(v)
            for cc in c:
                cc.paragraphs[0].paragraph_format.space_after = Pt(2); cc.paragraphs[0].paragraph_format.space_before = Pt(2)
        self.para(after=2)
        return t

    def data_table(self, headers, rows, widths, size=9.5, number_cols=(), first_col_accent=False):
        """Purple header row (white bold), tint body rows, white gridlines.
        Header repeats on each page; rows never split across pages.
        A cell value may be a (bold_lead, rest) tuple."""
        t = self.d.add_table(rows=1, cols=len(headers)); table_borders(t)
        for i, h in enumerate(headers):
            c = t.rows[0].cells[i]; shade(c, PURPLE); c.width = Cm(widths[i])
            p = c.paragraphs[0]
            if i in number_cols: p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(h); r.bold = True; r.font.size = Pt(size - 0.5); r.font.color.rgb = rgb(WHITE)
        repeat_header(t.rows[0]); keep_row_together(t.rows[0])
        for vals in rows:
            row = t.add_row(); keep_row_together(row)
            for i, v in enumerate(vals):
                c = row.cells[i]; c.width = Cm(widths[i]); shade(c, TINT)
                p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(2); p.paragraph_format.space_before = Pt(2)
                if i in number_cols: p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                if isinstance(v, tuple):
                    r = p.add_run(v[0]); r.bold = True; r.font.size = Pt(size); r.font.color.rgb = rgb(PURPLE)
                    r = p.add_run(v[1]); r.font.size = Pt(size)
                else:
                    r = p.add_run(str(v)); r.font.size = Pt(size)
                    if i == 0 and first_col_accent: r.bold = True; r.font.color.rgb = rgb(MAGENTA)
        self.para(after=2)
        return t

    def save(self, path):
        self.d.save(str(path))


def _kpi_tiles(self, items, cols=3):
    """items: list of (big_figure, label). Tint tiles with a thick purple top bar."""
    from docx.shared import Pt
    t = self.d.add_table(rows=0, cols=cols); table_borders(t, WHITE, "36")
    for i in range(0, len(items), cols):
        cells = t.add_row().cells
        for c, it in zip(cells, items[i:i + cols]):
            shade(c, TINT)
            tcPr = c._tc.get_or_add_tcPr(); b = OxmlElement("w:tcBorders")
            b.append(_el("w:top", **{"w:val": "single", "w:sz": "30", "w:color": PURPLE})); tcPr.append(b)
            p = c.paragraphs[0]; p.paragraph_format.space_before = Pt(4); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(it[0]); r.bold = True; r.font.size = Pt(16); r.font.color.rgb = rgb(PURPLE)
            p2 = c.add_paragraph(); p2.paragraph_format.space_after = Pt(4)
            r = p2.add_run(it[1]); r.font.size = Pt(8.5); r.font.color.rgb = rgb(GREY)
    self.para(after=2)
    return t

def _picture(self, path, width_cm=17.0):
    self.d.add_picture(str(path), width=Cm(width_cm))
    self.d.paragraphs[-1].paragraph_format.space_after = Pt(2)

def _page_break(self):
    from docx.enum.text import WD_BREAK
    self.d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

def _bold_last_row(self, table, top_rule=True):
    row = table.rows[-1]
    for c in row.cells:
        for p in c.paragraphs:
            for r in p.runs:
                r.bold = True; r.font.color.rgb = rgb(PURPLE)
        if top_rule:
            tcPr = c._tc.get_or_add_tcPr(); b = OxmlElement("w:tcBorders")
            b.append(_el("w:top", **{"w:val": "single", "w:sz": "12", "w:color": PURPLE})); tcPr.append(b)

AwiDoc.kpi_tiles = _kpi_tiles
AwiDoc.picture = _picture
AwiDoc.page_break = _page_break
AwiDoc.bold_last_row = _bold_last_row
