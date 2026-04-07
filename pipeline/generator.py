"""
DOCX generator — Elliot Systems LLC template.
v4: 10.5pt body, strict black, technologies overflow fix, education bar, header 10pt, sanitization.
"""

import os
import re
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from models.resume_schema import ResumeData


BLACK = RGBColor(0x00, 0x00, 0x00)
DARK_GRAY = RGBColor(0x33, 0x33, 0x33)
MID_GRAY = RGBColor(0x58, 0x58, 0x58)


def _clean_text(text: str) -> str:
    """Strip leading/trailing whitespace and collapse multiple internal spaces."""
    if not text:
        return ""
    return re.sub(r" {2,}", " ", text.strip())


def _set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("start", "top", "end", "bottom", "insideH", "insideV"):
        if edge in kwargs:
            element = OxmlElement(f"w:{edge}")
            for attr in ("sz", "val", "color", "space"):
                if attr in kwargs[edge]:
                    element.set(qn(f"w:{attr}"), str(kwargs[edge][attr]))
            tcBorders.append(element)
    tcPr.append(tcBorders)


def _remove_all_borders(cell):
    no = {"sz": "0", "val": "none", "color": "FFFFFF", "space": "0"}
    _set_cell_border(cell, top=no, bottom=no, start=no, end=no)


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


def _set_cell_shading(cell, color_hex: str):
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), color_hex)
    shading.set(qn("w:val"), "clear")
    cell._tc.get_or_add_tcPr().append(shading)


def _set_paragraph_spacing(para, before=0, after=0, line=None):
    pf = para.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line:
        pf.line_spacing = Pt(line)


def _add_run(para, text, bold=False, italic=False, size=10.5, color=BLACK, font_name="Arial"):
    run = para.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.name = font_name
    return run


def _add_section_header(doc, title: str):
    para = doc.add_paragraph()
    _set_paragraph_spacing(para, before=8, after=0)
    _add_run(para, title, bold=True, size=12, color=BLACK)

    bar_table = doc.add_table(rows=1, cols=1)
    bar_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = bar_table.cell(0, 0)
    _set_cell_shading(cell, "000000")
    cell_para = cell.paragraphs[0]
    cell_para.text = ""
    _set_paragraph_spacing(cell_para, before=0, after=0, line=3)
    tbl = bar_table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), "5000")
    tblW.set(qn("w:type"), "pct")
    tblPr.append(tblW)
    return para


def _add_section_bar(doc) -> None:
    """Standalone closing black bar — same width as section header bars."""
    bar = doc.add_table(rows=1, cols=1)
    bar.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = bar.cell(0, 0)
    _set_cell_shading(cell, "000000")
    p = cell.paragraphs[0]
    p.text = ""
    _set_paragraph_spacing(p, before=4, after=0, line=3)
    bar_tbl = bar._tbl
    tblPr = bar_tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        bar_tbl.insert(0, tblPr)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), "5000")
    tblW.set(qn("w:type"), "pct")
    tblPr.append(tblW)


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
    """Check if a field value should be considered empty/missing."""
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == "" or value.strip().upper() == "N/A"
    if isinstance(value, list):
        return len(value) == 0
    return False


def _make_full_width_table(doc, rows, cols):
    """Create a table that spans the full page width."""
    table = doc.add_table(rows=rows, cols=cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_el = table._tbl
    tblPr = tbl_el.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl_el.insert(0, tblPr)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), "5000")
    tblW.set(qn("w:type"), "pct")
    tblPr.append(tblW)
    return table


def generate_resume(data: ResumeData, output_path: str, logo_path: str = None):
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10.5)
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)

    # ══════════════════════════════════════════
    # COMPANY HEADER (repeats on every page)
    # ══════════════════════════════════════════
    for section in doc.sections:
        section.header_distance = Inches(0.45)
        hdr = section.header
        hdr.is_linked_to_previous = False

        page_width = section.page_width - section.left_margin - section.right_margin
        header_table = hdr.add_table(rows=1, cols=4, width=page_width)
        header_table.alignment = WD_TABLE_ALIGNMENT.CENTER
        header_table.autofit = True

        c0 = header_table.cell(0, 0)
        _add_run(c0.paragraphs[0], "Elliot Systems LLC.", bold=True, size=10)

        c1 = header_table.cell(0, 1)
        c1p = c1.paragraphs[0]
        _add_run(c1p, "Registered Office", bold=True, size=10)
        c1p.add_run("\n")
        _add_run(c1p, "15500 Voss Road, Suite 401,", size=10, color=DARK_GRAY)
        c1p.add_run("\n")
        _add_run(c1p, "Sugar Land, TX, USA 77498", size=10, color=DARK_GRAY)

        c2 = header_table.cell(0, 2)
        c2p = c2.paragraphs[0]
        _add_run(c2p, "T: +1 832-748-1850", bold=True, size=10)
        c2p.add_run("\n")
        _add_run(c2p, "www.elliotsystems.com", size=10, color=RGBColor(0x05, 0x63, 0xC1))

        c3 = header_table.cell(0, 3)
        c3p = c3.paragraphs[0]
        c3p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        if logo_path and os.path.exists(logo_path):
            c3p.add_run().add_picture(logo_path, width=Inches(1.0))
        else:
            _add_run(c3p, "ELLIOT", bold=True, size=16)

        for col_idx in range(4):
            cell = header_table.cell(0, col_idx)
            borders = {}
            if col_idx < 3:
                borders["start"] = {"sz": "4", "val": "single", "color": "000000", "space": "0"}
                borders["end"] = {"sz": "4", "val": "single", "color": "000000", "space": "0"}
            else:
                borders["start"] = {"sz": "4", "val": "single", "color": "000000", "space": "0"}
                borders["end"] = {"sz": "0", "val": "none", "color": "FFFFFF", "space": "0"}
            borders["top"] = {"sz": "0", "val": "none", "color": "FFFFFF", "space": "0"}
            borders["bottom"] = {"sz": "0", "val": "none", "color": "FFFFFF", "space": "0"}
            _set_cell_border(cell, **borders)

    name_para = doc.add_paragraph()
    name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_paragraph_spacing(name_para, before=8, after=2)
    _add_run(name_para, data.candidate_name.upper() if data.candidate_name else "CANDIDATE NAME",
             bold=True, size=16)

    if not _is_empty(data.title_role):
        title_para = doc.add_paragraph()
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_paragraph_spacing(title_para, before=0, after=1)
        _add_run(title_para, data.title_role, size=10.5, color=BLACK)

    if not _is_empty(data.city_country):
        loc_para = doc.add_paragraph()
        loc_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_paragraph_spacing(loc_para, before=0, after=4)
        _add_run(loc_para, data.city_country, size=10.5, color=BLACK)

    # ══════════════════════════════════════════
    # SUMMARY (skip if empty)
    # ══════════════════════════════════════════
    if not _is_empty(data.summary):
        _add_section_header(doc, "Summary")
        sp = doc.add_paragraph()
        _set_paragraph_spacing(sp, before=4, after=4)
        _add_run(sp, _clean_text(data.summary), size=10.5, color=BLACK)

    # ══════════════════════════════════════════
    # PROFESSIONAL EXPERIENCE (skip if empty)
    # ══════════════════════════════════════════
    if not _is_empty(data.experience):
        _add_section_header(doc, "Professional Experience")

        for i, exp in enumerate(data.experience):
            # Employer | Client:
            emp_para = doc.add_paragraph()
            _set_paragraph_spacing(emp_para, before=8 if i > 0 else 4, after=2)
            employer_text = exp.employer if exp.employer else "Employer"
            client_text = exp.client if exp.client else "N/A"
            _add_run(emp_para, f"{employer_text} | Client: {client_text}", bold=True, size=10.5)

            # Title + Dates
            date_table = _make_full_width_table(doc, 1, 2)
            left_cell = date_table.cell(0, 0)
            _remove_all_borders(left_cell)
            _clear_cell_margins(left_cell)
            left_para = left_cell.paragraphs[0]
            _set_paragraph_spacing(left_para, before=0, after=0)
            _add_run(left_para, exp.title if exp.title else "Job Title", bold=True, size=10.5, color=BLACK)

            right_cell = date_table.cell(0, 1)
            _remove_all_borders(right_cell)
            _clear_cell_margins(right_cell)
            right_para = right_cell.paragraphs[0]
            right_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            _set_paragraph_spacing(right_para, before=0, after=0)
            date_str = ""
            if exp.start_date and exp.end_date:
                date_str = f"{exp.start_date} - {exp.end_date}"
            elif exp.end_date:
                date_str = exp.end_date
            _add_run(right_para, date_str, size=10.5, color=BLACK)

            # Bullets
            for bullet in exp.bullets:
                _add_bullet(doc, bullet)

            # TECHNOLOGIES — wrapped in full-width single-cell table to prevent overflow
            tech_table = _make_full_width_table(doc, rows=1, cols=1)
            tech_cell = tech_table.cell(0, 0)
            _remove_all_borders(tech_cell)
            _clear_cell_margins(tech_cell)
            tech_para = tech_cell.paragraphs[0]
            _set_paragraph_spacing(tech_para, before=3, after=2)
            tech_text = _clean_text(exp.technologies) if exp.technologies else "N/A"
            _add_run(tech_para, "TECHNOLOGIES: ", bold=True, size=10.5, color=BLACK)
            _add_run(tech_para, tech_text, bold=True, size=10.5, color=BLACK)

    # ══════════════════════════════════════════
    # EDUCATION (skip if empty)
    # ══════════════════════════════════════════
    if not _is_empty(data.education):
        _add_section_header(doc, "Education")

        for i, edu in enumerate(data.education):
            edu_table = _make_full_width_table(doc, 1, 2)

            left_cell = edu_table.cell(0, 0)
            _remove_all_borders(left_cell)
            _clear_cell_margins(left_cell)
            left_para = left_cell.paragraphs[0]
            _set_paragraph_spacing(left_para, before=4 if i > 0 else 2, after=0)
            _add_run(left_para, edu.institution if edu.institution else "N/A", size=10.5)

            right_cell = edu_table.cell(0, 1)
            _remove_all_borders(right_cell)
            _clear_cell_margins(right_cell)
            right_para = right_cell.paragraphs[0]
            right_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            _set_paragraph_spacing(right_para, before=4 if i > 0 else 2, after=0)
            date_str = ""
            if edu.start_date and edu.end_date:
                date_str = f"{edu.start_date} - {edu.end_date}"
            elif edu.end_date:
                date_str = edu.end_date
            _add_run(right_para, date_str, size=10.5, color=BLACK)

            major_para = doc.add_paragraph()
            _set_paragraph_spacing(major_para, before=1, after=3)
            _add_run(major_para, _clean_text(f"Major: {edu.major if edu.major else 'N/A'}"),
                     size=10.5, color=BLACK)

    # ══════════════════════════════════════════
    # SKILLS AND CERTIFICATIONS (skip if empty)
    # ══════════════════════════════════════════
    if not _is_empty(data.skills_and_certifications):
        _add_section_header(doc, "Skills and Certifications")
        for skill in data.skills_and_certifications:
            _add_bullet(doc, skill)

    # ══════════════════════════════════════════
    # EXTRA SECTIONS — captured by AI but NOT added to output.
    # They are still reported in Slack notifications.
    # ══════════════════════════════════════════

    # ══════════════════════════════════════════
    # FOOTER
    # ══════════════════════════════════════════
    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        footer_para = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_run(footer_para, "Internal & Confidential", size=8, color=MID_GRAY)

    doc.save(output_path)
    print(f"    ✓ Resume generated: {output_path}")
