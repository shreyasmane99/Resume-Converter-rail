"""
PDF generator — Elliot Systems LLC template.
Mirrors the DOCX generator layout using fpdf2.
"""

import os
from fpdf import FPDF
from models.resume_schema import ResumeData


def _sanitize(text: str) -> str:
    """Replace Unicode characters unsupported by latin-1 with ASCII equivalents."""
    if not text:
        return text
    replacements = {
        "\u2018": "'",   # left single quote
        "\u2019": "'",   # right single quote
        "\u201C": '"',   # left double quote
        "\u201D": '"',   # right double quote
        "\u2013": "-",   # en-dash
        "\u2014": "-",   # em-dash
        "\u2026": "...", # ellipsis
        "\u2022": "-",   # bullet
        "\u00A0": " ",   # non-breaking space
        "\u200B": "",    # zero-width space
        "\u2010": "-",   # hyphen
        "\u2011": "-",   # non-breaking hyphen
        "\u2012": "-",   # figure dash
        "\u00B7": "-",   # middle dot
    }
    for old, new in replacements.items():
        text = text.replace(old, new)
    # Fallback: replace any remaining non-latin-1 characters
    return text.encode("latin-1", errors="replace").decode("latin-1")


class _ResumePDF(FPDF):
    """Custom FPDF subclass with auto header/footer on every page."""

    def __init__(self, logo_path=None):
        super().__init__()
        self._logo_path = logo_path
        self.set_auto_page_break(auto=True, margin=25)

    def header(self):
        if self.page_no() < 1:
            return
        y_start = self.get_y()

        # Save position for columns
        left_margin = self.l_margin
        page_w = self.w - self.l_margin - self.r_margin
        col_w = page_w / 4

        # Column 0: Company name
        self.set_xy(left_margin, y_start)
        self.set_font("Arial", "B", 9)
        self.set_text_color(0, 0, 0)
        self.cell(col_w, 4, "Elliot Systems LLC.", ln=0)

        # Column 1: Address
        x1 = left_margin + col_w
        self.set_xy(x1, y_start)
        self.set_font("Arial", "B", 8)
        self.set_text_color(0, 0, 0)
        self.cell(col_w, 3.5, "Registered Office", ln=2)
        self.set_x(x1)
        self.set_font("Arial", "", 8)
        self.set_text_color(0x33, 0x33, 0x33)
        self.cell(col_w, 3.5, "15500 Voss Road, Suite 401,", ln=2)
        self.set_x(x1)
        self.cell(col_w, 3.5, "Sugar Land, TX, USA 77498", ln=2)

        # Column 2: Phone / website
        x2 = left_margin + col_w * 2
        self.set_xy(x2, y_start)
        self.set_font("Arial", "B", 8)
        self.set_text_color(0, 0, 0)
        self.cell(col_w, 3.5, "T: +1 832-748-1850", ln=2)
        self.set_x(x2)
        self.set_font("Arial", "", 8)
        self.set_text_color(0x05, 0x63, 0xC1)
        self.cell(col_w, 3.5, "www.elliotsystems.com", ln=2)

        # Column 3: Logo
        x3 = left_margin + col_w * 3
        if self._logo_path and os.path.exists(self._logo_path):
            logo_w = 22  # ~1 inch
            self.image(self._logo_path, x=x3 + col_w - logo_w, y=y_start, w=logo_w)
        else:
            self.set_xy(x3, y_start)
            self.set_font("Arial", "B", 16)
            self.set_text_color(0, 0, 0)
            self.cell(col_w, 10, "ELLIOT", align="R")

        # Vertical dividers between columns (matching template)
        self.set_draw_color(0, 0, 0)
        line_top = y_start
        line_bottom = y_start + 12
        self.line(left_margin, line_top, left_margin, line_bottom)          # left edge
        self.line(x1, line_top, x1, line_bottom)                            # after col 0
        self.line(x2, line_top, x2, line_bottom)                            # after col 1
        self.line(x3, line_top, x3, line_bottom)                            # after col 2
        self.set_y(y_start + 14)
        self.ln(4)

    def footer(self):
        self.set_y(-15)
        self.set_font("Arial", "", 8)
        self.set_text_color(0x58, 0x58, 0x58)
        self.cell(0, 10, "Internal & Confidential", align="C")


def _is_empty(value) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == "" or value.strip().upper() == "N/A"
    if isinstance(value, list):
        return len(value) == 0
    return False


def _section_header(pdf, title):
    pdf.set_font("Arial", "B", 12)
    pdf.set_text_color(0, 0, 0)
    pdf.ln(3)
    pdf.cell(0, 7, title, ln=1)
    # Black bar
    y = pdf.get_y()
    pdf.set_fill_color(0, 0, 0)
    pdf.rect(pdf.l_margin, y, pdf.w - pdf.l_margin - pdf.r_margin, 0.8, "F")
    pdf.ln(2)


def _bullet(pdf, text):
    pdf.set_font("Arial", "", 10)
    pdf.set_text_color(0x33, 0x33, 0x33)
    x = pdf.l_margin
    indent = 6
    pdf.set_x(x)
    pdf.cell(indent, 5, "-")
    pdf.set_x(x + indent)
    pdf.multi_cell(pdf.w - pdf.l_margin - pdf.r_margin - indent, 5, _sanitize(text.strip()))


def generate_resume_pdf(data: ResumeData, output_path: str, logo_path: str = None):
    pdf = _ResumePDF(logo_path=logo_path)
    pdf.set_margins(19, 10, 19)  # ~0.75in left/right
    pdf.add_page()

    # ── Candidate Name ──
    pdf.ln(2)
    pdf.set_font("Arial", "B", 16)
    pdf.set_text_color(0, 0, 0)
    name = _sanitize(data.candidate_name.upper() if data.candidate_name else "CANDIDATE NAME")
    pdf.cell(0, 10, name, ln=1, align="C")

    if not _is_empty(data.title_role):
        pdf.set_font("Arial", "", 10)
        pdf.set_text_color(0x58, 0x58, 0x58)
        pdf.cell(0, 5, _sanitize(data.title_role), ln=1, align="C")

    if not _is_empty(data.city_country):
        pdf.set_font("Arial", "", 10)
        pdf.set_text_color(0x58, 0x58, 0x58)
        pdf.cell(0, 5, _sanitize(data.city_country), ln=1, align="C")

    pdf.ln(2)

    # ── Summary ──
    if not _is_empty(data.summary):
        _section_header(pdf, "Summary")
        pdf.set_font("Arial", "", 10)
        pdf.set_text_color(0x33, 0x33, 0x33)
        pdf.multi_cell(0, 5, _sanitize(data.summary.strip()))
        pdf.ln(2)

    # ── Professional Experience ──
    if not _is_empty(data.experience):
        _section_header(pdf, "Professional Experience")

        for i, exp in enumerate(data.experience):
            if i > 0:
                pdf.ln(3)

            # Employer | Client
            pdf.set_font("Arial", "B", 10)
            pdf.set_text_color(0, 0, 0)
            employer = exp.employer if exp.employer else "Employer"
            client = exp.client if exp.client else "N/A"
            pdf.cell(0, 6, _sanitize(f"{employer} | Client: {client}"), ln=1)

            # Title + Dates on same line
            pdf.set_font("Arial", "B", 10)
            pdf.set_text_color(0x58, 0x58, 0x58)
            title_text = exp.title if exp.title else "Job Title"
            date_str = ""
            if exp.start_date and exp.end_date:
                date_str = f"{exp.start_date} - {exp.end_date}"
            elif exp.end_date:
                date_str = exp.end_date

            page_w = pdf.w - pdf.l_margin - pdf.r_margin
            pdf.cell(page_w / 2, 5, _sanitize(title_text), ln=0)
            pdf.cell(page_w / 2, 5, _sanitize(date_str), ln=1, align="R")

            # Bullets
            for bullet in exp.bullets:
                if bullet.strip():
                    _bullet(pdf, bullet.strip())

            # Technologies
            pdf.set_font("Arial", "B", 9)
            pdf.set_text_color(0, 0, 0)
            tech = exp.technologies if exp.technologies else "N/A"
            pdf.ln(1)
            pdf.cell(0, 5, _sanitize(f"TECHNOLOGIES: {tech}"), ln=1)

    # ── Education ──
    if not _is_empty(data.education):
        _section_header(pdf, "Education")

        for i, edu in enumerate(data.education):
            if i > 0:
                pdf.ln(2)

            pdf.set_font("Arial", "", 10)
            pdf.set_text_color(0, 0, 0)
            institution = edu.institution if edu.institution else "N/A"
            date_str = ""
            if edu.start_date and edu.end_date:
                date_str = f"{edu.start_date} - {edu.end_date}"
            elif edu.end_date:
                date_str = edu.end_date

            page_w = pdf.w - pdf.l_margin - pdf.r_margin
            pdf.cell(page_w / 2, 5, _sanitize(institution), ln=0)
            pdf.set_text_color(0x58, 0x58, 0x58)
            pdf.cell(page_w / 2, 5, _sanitize(date_str), ln=1, align="R")

            pdf.set_font("Arial", "", 10)
            pdf.set_text_color(0x33, 0x33, 0x33)
            major = edu.major if edu.major else "N/A"
            pdf.cell(0, 5, _sanitize(f"Major: {major}"), ln=1)

    # ── Skills and Certifications ──
    if not _is_empty(data.skills_and_certifications):
        _section_header(pdf, "Skills and Certifications")
        for skill in data.skills_and_certifications:
            if skill.strip():
                _bullet(pdf, skill.strip())

    pdf.output(output_path)
    print(f"    \u2713 PDF generated: {output_path}")
