"""
Text AND image extraction from PDF and DOCX files.
If text extraction yields too little, falls back to image extraction for vision.
"""

import os
import base64
from dataclasses import dataclass, field
from typing import List


@dataclass
class ParseResult:
    text: str = ""
    images_base64: List[str] = field(default_factory=list)
    source_type: str = "text"

    @property
    def has_enough_text(self) -> bool:
        return len(self.text.strip()) >= 100

    @property
    def has_images(self) -> bool:
        return len(self.images_base64) > 0


MIN_TEXT_LENGTH = 100


def parse_file(file_path: str) -> ParseResult:
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".pdf":
        return _parse_pdf(file_path)
    elif ext == ".docx":
        return _parse_docx(file_path)
    else:
        raise ValueError(f"Unsupported file type: {ext}")


def _parse_pdf(file_path: str) -> ParseResult:
    import fitz

    result = ParseResult()
    doc = fitz.open(file_path)

    pages_text = []
    for page in doc:
        text = page.get_text("text")
        if text.strip():
            pages_text.append(text.strip())

    result.text = "\n\n".join(pages_text)

    if not result.has_enough_text:
        print("    ℹ Text extraction insufficient, switching to VISION mode")
        result.source_type = "vision"
        result.images_base64 = []

        for page_num in range(len(doc)):
            page = doc[page_num]
            mat = fitz.Matrix(2.0, 2.0)
            pix = page.get_pixmap(matrix=mat)
            png_bytes = pix.tobytes("png")
            b64_str = base64.b64encode(png_bytes).decode("utf-8")
            result.images_base64.append(b64_str)

        print(f"    ✓ Converted {len(result.images_base64)} page(s) to images")
    else:
        result.source_type = "text"
        print(f"    ✓ Text extraction successful ({len(result.text)} chars)")

    doc.close()
    return result


def _parse_docx(file_path: str) -> ParseResult:
    from docx import Document

    doc = Document(file_path)
    parts = []

    for para in doc.paragraphs:
        if para.text.strip():
            parts.append(para.text.strip())

    for table in doc.tables:
        for row in table.rows:
            row_text = []
            for cell in row.cells:
                cell_text = cell.text.strip()
                if cell_text:
                    row_text.append(cell_text)
            if row_text:
                parts.append(" | ".join(row_text))

    result = ParseResult()
    result.text = "\n".join(parts)
    result.source_type = "text"

    if not result.has_enough_text:
        print("    ⚠ Very little text extracted from DOCX")

    return result
