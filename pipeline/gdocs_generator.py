"""
DOCX generator — Google Docs-optimized variant.

Critical Google Docs compatibility differences vs generator.py:
  1. Cell borders use w:left/w:right (Google Docs ignores w:start/w:end)
  2. Section bars use paragraph-level shading (w:pPr/w:shd) — Google Docs
     does not reliably render w:shd on table cells
  3. Table widths use dxa (absolute twips) — Google Docs ignores pct type
  4. Page size explicitly stamped so Google Drive doesn't misread margins
  5. WD_LINE_SPACING.EXACTLY used throughout to prevent line-height drift
"""

import os
import re
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from models.resume_schema import ResumeData


BLACK     = RGBColor(0, 0, 0)
DARK_GRAY = RGBColor(51, 51, 51)
MID_GRAY  = RGBColor(88, 88, 88)

# 7.5" content width in twips  (8.5" – 0.75" left – 0.75" right = 7.5" × 1440 twips/in)
CONTENT_TWIPS = "10800"


# ─────────────────────────────────────────────
# Low-level helpers
# ─────────────────────────────────────────────

def _clean_text(text: str) -> str:
    if not text:
        return ""
    return re.sub(r" {2,}", " ", text.strip())


def _set_cell_border(cell, **kwargs):
    """
    Set cell borders using w:left/w:right (not w:start/w:end).
    Google Docs was built against an older OOXML spec and only recognises
    the legacy left/right/top/bottom tag names.
    """
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    # Map new names → old names that Google Docs reads
    name_map = {"start": "left", "end": "right"}
    for edge, attrs in kwargs.items():
        tag_name = name_map.get(edge, edge)   # fall back to same name for top/bottom
        el = OxmlElement(f"w:{tag_name}")
        for attr, val in attrs.items():
            el.set(qn(f"w:{attr}"), str(val))
        tcBorders.append(el)
    tcPr.append(tcBorders)


def _remove_all_borders(cell):
    no = {"sz": "0", "val": "none", "color": "FFFFFF", "space": "0"}
    _set_cell_border(cell, top=no, bottom=no, start=no, end=no)


def _set_paragraph_spacing(para, before=0, after=0, line=None):
    pf = para.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after  = Pt(after)
    if line is not None:
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(line)


def _add_run(para, text, bold=False, italic=False,
             size=10.5, color=BLACK, font_name="Arial"):
    """Every font property hardcoded — no style inheritance for Google Docs."""
    run = para.add_run(text)
    run.bold       = bold
    run.italic     = italic
    run.font.size  = Pt(size)
    run.font.color.rgb = color
    run.font.name  = font_name
    return run


def _make_full_width_table(doc, rows, cols):
    """
    Full-width table.  Uses dxa (absolute twips) — Google Docs ignores pct.
    """
    table = doc.add_table(rows=rows, cols=cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl = table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"),    CONTENT_TWIPS)
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    return table


def _add_black_bar(doc):
    """
    Solid black bar spanning the full content width.

    Uses paragraph-level shading (w:pPr/w:shd) rather than table cell shading
    because Google Docs renders paragraph background fills reliably while
    table-cell w:shd fills are often ignored.
    """
    para = doc.add_paragraph()
    _set_paragraph_spacing(para, before=0, after=0, line=5)

    # Paragraph shading — fills the full paragraph background black
    pPr = para._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  "000000")
    pPr.append(shd)

    # A hair-thin invisible run so Google Docs doesn't collapse the paragraph
    run = para.add_run("\u00A0")   # non-breaking space
    run.font.size      = Pt(2)
    run.font.color.rgb = BLACK
    run.font.name      = "Arial"
    return para


def _add_section_header(doc, title: str):
    para = doc.add_paragraph()
    _set_paragraph_spacing(para, before=8, after=2)
    _add_run(para, title, bold=True, size=12, color=BLACK)
    _add_black_bar(doc)
    return para


def _clear_cell_margins(cell):
    """Zero out table cell padding so text aligns with the document left margin."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side in ("top", "left", "bottom", "right"):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), "0")
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _add_bullet(doc, text: str):
    cleaned = _clean_text(text)
    if not cleaned:
        return None
    bp = doc.add_paragraph()
    bp.style = doc.styles["List Bullet"]
    bp.clear()
    _set_paragraph_spacing(bp, before=1, after=1)
    _add_run(bp, cleaned, size=10.5, color=BLACK)
    return bp


def _is_empty(value) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == "" or value.strip().upper() == "N/A"
    if isinstance(value, list):
        return len(value) == 0
    return False


# ─────────────────────────────────────────────
# Main generator
# ─────────────────────────────────────────────

def generate_resume_gdocs(data: ResumeData, output_path: str,
                          logo_path: str = None) -> None:
    doc = Document()

    # ── Margins ──────────────────────────────
    for section in doc.sections:
        section.top_margin    = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin   = Inches(0.75)
        section.right_margin  = Inches(0.75)

    # Stamp explicit page size so Google Drive doesn't misread the margins
    for section in doc.sections:
        sectPr = section._sectPr
        pgSz = sectPr.find(qn("w:pgSz"))
        if pgSz is None:
            pgSz = OxmlElement("w:pgSz")
            sectPr.append(pgSz)
        pgSz.set(qn("w:w"), "12240")   # 8.5 × 1440 twips
        pgSz.set(qn("w:h"), "15840")   # 11  × 1440 twips

    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10.5)
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after  = Pt(0)

    # ══════════════════════════════════════════
    # COMPANY HEADER  (repeats on every page)
    # ══════════════════════════════════════════
    for section in doc.sections:
        section.header_distance = Inches(0.3)
        hdr = section.header
        hdr.is_linked_to_previous = False

        page_width = section.page_width - section.left_margin - section.right_margin
        ht = hdr.add_table(rows=1, cols=4, width=page_width)
        ht.alignment = WD_TABLE_ALIGNMENT.CENTER
        ht.autofit   = True

        # ── Col 0: company name ──
        c0p = ht.cell(0, 0).paragraphs[0]
        _add_run(c0p, "Elliot Systems LLC.", bold=True, size=10, color=BLACK)

        # ── Col 1: address ──
        c1 = ht.cell(0, 1)
        c1p = c1.paragraphs[0]
        _add_run(c1p, "Registered Office", bold=True, size=10, color=BLACK)
        c1p.add_run("\n")
        _add_run(c1p, "15500 Voss Road, Suite 401,", size=10, color=DARK_GRAY)
        c1p.add_run("\n")
        _add_run(c1p, "Sugar Land, TX, USA 77498",   size=10, color=DARK_GRAY)

        # ── Col 2: phone / website ──
        c2 = ht.cell(0, 2)
        c2p = c2.paragraphs[0]
        _add_run(c2p, "T: +1 832-748-1850",    bold=True, size=10, color=BLACK)
        c2p.add_run("\n")
        _add_run(c2p, "www.elliotsystems.com",  size=10,
                 color=RGBColor(5, 99, 193))

        # ── Col 3: logo ──
        c3 = ht.cell(0, 3)
        c3p = c3.paragraphs[0]
        c3p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        if logo_path and os.path.exists(logo_path):
            c3p.add_run().add_picture(logo_path, width=Inches(1.0))
        else:
            _add_run(c3p, "ELLIOT", bold=True, size=16, color=BLACK)

        # ── Vertical dividers between columns ──
        # Use w:left/w:right (Google Docs ignores w:start/w:end)
        for col_idx in range(4):
            cell = ht.cell(0, col_idx)
            tc   = cell._tc
            tcPr = tc.get_or_add_tcPr()
            tcBorders = OxmlElement("w:tcBorders")

            def _border(val, sz="4", color="000000"):
                b = OxmlElement("w:dummy")   # placeholder; tag set below
                b.set(qn("w:val"),   val)
                b.set(qn("w:sz"),    sz)
                b.set(qn("w:color"), color)
                b.set(qn("w:space"), "0")
                return b

            # Hide top and bottom for all cells
            for tag in ("w:top", "w:bottom"):
                el = OxmlElement(tag)
                el.set(qn("w:val"), "none")
                el.set(qn("w:sz"),  "0")
                el.set(qn("w:color"), "FFFFFF")
                el.set(qn("w:space"), "0")
                tcBorders.append(el)

            # Left border: divider before col 1, 2, 3 — not before col 0
            left = OxmlElement("w:left")
            if col_idx > 0:
                left.set(qn("w:val"),   "single")
                left.set(qn("w:sz"),    "4")
                left.set(qn("w:color"), "000000")
            else:
                left.set(qn("w:val"),   "none")
                left.set(qn("w:sz"),    "0")
                left.set(qn("w:color"), "FFFFFF")
            left.set(qn("w:space"), "0")
            tcBorders.append(left)

            # Right border: none on all cells (the next cell's left border handles it)
            right = OxmlElement("w:right")
            right.set(qn("w:val"),   "none")
            right.set(qn("w:sz"),    "0")
            right.set(qn("w:color"), "FFFFFF")
            right.set(qn("w:space"), "0")
            tcBorders.append(right)

            tcPr.append(tcBorders)

    # ══════════════════════════════════════════
    # CANDIDATE NAME / TITLE / LOCATION
    # ══════════════════════════════════════════
    name_para = doc.add_paragraph()
    name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_paragraph_spacing(name_para, before=8, after=2)
    _add_run(name_para,
             data.candidate_name.upper() if data.candidate_name else "CANDIDATE NAME",
             bold=True, size=16, color=BLACK)

    if not _is_empty(data.title_role):
        tp = doc.add_paragraph()
        tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_paragraph_spacing(tp, before=0, after=1)
        _add_run(tp, data.title_role, size=10.5, color=BLACK)

    if not _is_empty(data.city_country):
        lp = doc.add_paragraph()
        lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_paragraph_spacing(lp, before=0, after=4)
        _add_run(lp, data.city_country, size=10.5, color=BLACK)

    # ══════════════════════════════════════════
    # SUMMARY
    # ══════════════════════════════════════════
    if not _is_empty(data.summary):
        _add_section_header(doc, "Summary")
        sp = doc.add_paragraph()
        _set_paragraph_spacing(sp, before=4, after=4)
        _add_run(sp, _clean_text(data.summary), size=10.5, color=BLACK)

    # ══════════════════════════════════════════
    # PROFESSIONAL EXPERIENCE
    # ══════════════════════════════════════════
    if not _is_empty(data.experience):
        _add_section_header(doc, "Professional Experience")

        for i, exp in enumerate(data.experience):
            emp_para = doc.add_paragraph()
            _set_paragraph_spacing(emp_para, before=8 if i > 0 else 4, after=2)
            employer_text = exp.employer or "Employer"
            client_text   = exp.client   or "N/A"
            _add_run(emp_para,
                     f"{employer_text} | Client: {client_text}",
                     bold=True, size=10.5, color=BLACK)

            # Title + dates — two-column table
            dt = _make_full_width_table(doc, 1, 2)
            lc = dt.cell(0, 0); _remove_all_borders(lc); _clear_cell_margins(lc)
            lp = lc.paragraphs[0]
            _set_paragraph_spacing(lp, before=0, after=0)
            _add_run(lp, exp.title or "Job Title",
                     bold=True, size=10.5, color=BLACK)

            rc = dt.cell(0, 1); _remove_all_borders(rc); _clear_cell_margins(rc)
            rp = rc.paragraphs[0]
            rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            _set_paragraph_spacing(rp, before=0, after=0)
            date_str = ""
            if exp.start_date and exp.end_date:
                date_str = f"{exp.start_date} - {exp.end_date}"
            elif exp.end_date:
                date_str = exp.end_date
            _add_run(rp, date_str, size=10.5, color=BLACK)

            for bullet in exp.bullets:
                _add_bullet(doc, bullet)

            # Technologies — full-width single-cell table
            tt = _make_full_width_table(doc, rows=1, cols=1)
            tc2 = tt.cell(0, 0); _remove_all_borders(tc2); _clear_cell_margins(tc2)
            tp2 = tc2.paragraphs[0]
            _set_paragraph_spacing(tp2, before=3, after=2)
            tech = _clean_text(exp.technologies) if exp.technologies else "N/A"
            _add_run(tp2, "TECHNOLOGIES: ", bold=True, size=10.5, color=BLACK)
            _add_run(tp2, tech,             bold=True, size=10.5, color=BLACK)

    # ══════════════════════════════════════════
    # EDUCATION
    # ══════════════════════════════════════════
    if not _is_empty(data.education):
        _add_section_header(doc, "Education")

        for i, edu in enumerate(data.education):
            et = _make_full_width_table(doc, 1, 2)

            lc = et.cell(0, 0); _remove_all_borders(lc); _clear_cell_margins(lc)
            lp = lc.paragraphs[0]
            _set_paragraph_spacing(lp, before=4 if i > 0 else 2, after=0)
            _add_run(lp, edu.institution or "N/A", size=10.5, color=BLACK)

            rc = et.cell(0, 1); _remove_all_borders(rc); _clear_cell_margins(rc)
            rp = rc.paragraphs[0]
            rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            _set_paragraph_spacing(rp, before=4 if i > 0 else 2, after=0)
            date_str = ""
            if edu.start_date and edu.end_date:
                date_str = f"{edu.start_date} - {edu.end_date}"
            elif edu.end_date:
                date_str = edu.end_date
            _add_run(rp, date_str, size=10.5, color=BLACK)

            major_para = doc.add_paragraph()
            _set_paragraph_spacing(major_para, before=1, after=3)
            _add_run(major_para,
                     _clean_text(f"Major: {edu.major or 'N/A'}"),
                     size=10.5, color=BLACK)

    # ══════════════════════════════════════════
    # SKILLS AND CERTIFICATIONS
    # ══════════════════════════════════════════
    if not _is_empty(data.skills_and_certifications):
        _add_section_header(doc, "Skills and Certifications")
        for skill in data.skills_and_certifications:
            _add_bullet(doc, skill)

    # ══════════════════════════════════════════
    # FOOTER
    # ══════════════════════════════════════════
    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_run(fp, "Internal & Confidential", size=8, color=MID_GRAY)

    doc.save(output_path)
    print(f"    [gdocs] Resume saved: {output_path}")
