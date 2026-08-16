#!/usr/bin/env python3
"""Assemble the thesis from original source PDF pages with no content edits.

Page order follows the University of Sialkot template, using the attached
files unchanged (no rewritten text, tables, figures, or captions).
"""
from __future__ import annotations

from io import BytesIO
from pathlib import Path

import fitz
from PIL import Image
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

ROOT = Path("/workspace")
SRC = ROOT / "sources"
OUT_PDF = ROOT / "Repurposing_Expired_Captopril_MS_Thesis_University_of_Sialkot.pdf"
OUT_DOCX = ROOT / "Repurposing_Expired_Captopril_MS_Thesis_University_of_Sialkot.docx"

# (path, from_page inclusive, to_page inclusive) using 0-based indices
# Blank number-only sheets (contents "i", contents "1", references "1") are
# omitted so the compiled file contains the provided content pages only.
SEQUENCE = [
    (SRC / "01_preliminary_pages.pdf", 0, 7),          # cover through acknowledgement
    (SRC / "03_abstract_to_conclusion.pdf", 0, 0),      # abstract
    (SRC / "02_contents_abbreviations.pdf", 1, 6),      # contents, lists, abbreviations
    (SRC / "03_abstract_to_conclusion.pdf", 1, 69),     # chapters 1–5
    (SRC / "04_references.pdf", 1, 12),                 # references
]


def assemble_pdf() -> fitz.Document:
    compiled = fitz.open()
    for path, start, end in SEQUENCE:
        src = fitz.open(path)
        compiled.insert_pdf(src, from_page=start, to_page=end)
        src.close()
    return compiled


def page_jpeg(page: fitz.Page, scale: float = 2.0, quality: int = 92) -> BytesIO:
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    buf = BytesIO()
    img.save(buf, format="JPEG", quality=quality, optimize=True)
    buf.seek(0)
    return buf


def set_a4_fullbleed(section) -> None:
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.left_margin = Mm(0)
    section.right_margin = Mm(0)
    section.top_margin = Mm(0)
    section.bottom_margin = Mm(0)
    section.header_distance = Mm(0)
    section.footer_distance = Mm(0)


def assemble_docx(pdf: fitz.Document) -> None:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    set_a4_fullbleed(doc.sections[0])
    doc.sections[0].footer.paragraphs[0].clear()

    for i, page in enumerate(pdf):
        if i:
            doc.add_page_break()
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        run = p.add_run()
        run.add_picture(page_jpeg(page), width=Mm(210), height=Mm(297))

    doc.save(OUT_DOCX)


def main() -> None:
    pdf = assemble_pdf()
    pdf.save(OUT_PDF)
    print(f"PDF  {pdf.page_count} pages -> {OUT_PDF} ({OUT_PDF.stat().st_size / 1024:.1f} KB)")
    assemble_docx(pdf)
    print(f"DOCX {pdf.page_count} pages -> {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")
    pdf.close()


if __name__ == "__main__":
    main()
