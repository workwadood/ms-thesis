#!/usr/bin/env python3
"""Build the University of Sialkot MS thesis as a single Word document."""
from __future__ import annotations

import json
import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import (
    WD_ALIGN_PARAGRAPH,
    WD_LINE_SPACING,
    WD_TAB_ALIGNMENT,
    WD_TAB_LEADER,
)
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor, Twips

ROOT = Path("/workspace")
ASSETS = ROOT / "assets"
FIGURES = ASSETS / "figures"
CONTENT = json.loads((ROOT / "thesis_content" / "body_blocks.json").read_text())
OUT = ROOT / "Repurposing_Expired_Captopril_MS_Thesis_University_of_Sialkot.docx"

TITLE_FULL = (
    "REPURPOSING EXPIRED CAPTOPRIL FOR SUSTAINABLE CORROSION "
    "INHIBITION IN CARBONATED ACIDIC MEDIUM"
)
TITLE_TITLECASE = (
    "Repurposing Expired Captopril for Sustainable Corrosion "
    "Inhibition in Carbonated Acidic Medium"
)
TITLE_SENTENCE = (
    "Repurposing expired captopril for sustainable corrosion "
    "inhibition in carbonated acidic medium"
)
AUTHOR = "Amna Khalid"
REG = "USKT/24020425-003"
REG_ALT = "1240200266"
DEGREE = "MS- Chemistry"
MONTH = "August, 2026"

FIG_FILES = {
    "1.1": None,  # drawn as a schematic table
    "3.1": FIGURES / "fig_3_1.png",
    "3.2": FIGURES / "fig_3_2.png",
    "3.3": (FIGURES / "fig_3_3a.png", FIGURES / "fig_3_3b.png"),
    "4.1": FIGURES / "fig_4_1.png",
    "4.2": FIGURES / "fig_4_2.png",
    "4.3": FIGURES / "fig_4_3.png",
    "4.4": FIGURES / "fig_4_4.png",
    "4.5": FIGURES / "fig_4_5.png",
    "4.6": FIGURES / "fig_4_6.png",
    "4.7": FIGURES / "fig_4_7.png",
    "4.8": FIGURES / "fig_4_8.png",
    "4.9": FIGURES / "fig_4_9.png",
    "4.10": FIGURES / "fig_4_10.png",
    "4.11": FIGURES / "fig_4_11.png",
    "4.12": FIGURES / "fig_4_12.png",
    "4.13": FIGURES / "fig_4_13.png",
    "4.14": FIGURES / "fig_4_14.png",
    "4.15": FIGURES / "fig_4_15.png",
    "4.16": FIGURES / "fig_4_16.png",
    "4.17": FIGURES / "fig_4_17.png",
    "4.18": FIGURES / "fig_4_18.png",
    "4.19": FIGURES / "fig_4_19.png",
    "4.20": FIGURES / "fig_4_20.png",
    "4.21": FIGURES / "fig_4_21.png",
    "4.22": FIGURES / "fig_4_22.png",
    "4.23": FIGURES / "fig_4_23.png",
    "4.24": FIGURES / "fig_4_24.png",
    "4.25": FIGURES / "fig_4_25.png",
}

CAPTION_FIX = {
    "1.1": "Figure 1.1: Schematic representation of the lifecycle of iron extraction, alloying and rusting (Vaszilcsin et al., 2023).",
    "3.1": "Figure 3.1: CO₂ gas bubbled into HCl solution.",
    "3.2": "Figure 3.2: Drug solution.",
    "3.3": "Figure 3.3: (a) Mild steel coupon with inhibitor; (b) mild steel coupon without inhibitor.",
    "4.1": "Figure 4.1: Inhibition efficiency with increasing inhibitor concentration.",
    "4.2": "Figure 4.2: Langmuir adsorption isotherm for adsorption of inhibitor on the metal surface.",
    "4.3": "Figure 4.3: Arrhenius plot presenting the temperature dependence of corrosion rate in 1.84 mM inhibitor solution for mild steel.",
    "4.4": "Figure 4.4: OCP analysis of mild steel without inhibitor.",
    "4.5": "Figure 4.5: OCP analysis of mild steel at 1.38 mM drug concentration.",
    "4.6": "Figure 4.6: OCP analysis of mild steel at 3.22 mM drug concentration.",
    "4.7": "Figure 4.7: Tafel plot of mild steel without inhibitor.",
    "4.8": "Figure 4.8: Tafel plot of mild steel at 1.38 mM inhibitor concentration.",
    "4.9": "Figure 4.9: Tafel plot of mild steel at 3.22 mM inhibitor concentration.",
    "4.10": "Figure 4.10: Nyquist plot of mild steel without inhibitor.",
    "4.11": "Figure 4.11: Nyquist plot of mild steel at 1.38 mM inhibitor concentration.",
    "4.12": "Figure 4.12: Nyquist plot of mild steel at 3.22 mM inhibitor concentration.",
    "4.13": "Figure 4.13: Bode plot of mild steel without inhibitor.",
    "4.14": "Figure 4.14: Bode plot of mild steel at 1.38 mM inhibitor concentration.",
    "4.15": "Figure 4.15: Bode plot of mild steel at 3.22 mM inhibitor concentration.",
    "4.16": "Figure 4.16: Effect of drug concentration on inhibitor efficiency and corrosion parameters.",
    "4.17": "Figure 4.17: SEM image of mild steel without inhibitor.",
    "4.18": "Figure 4.18: SEM image of mild steel at 1.38 mM inhibitor concentration.",
    "4.19": "Figure 4.19: SEM image of mild steel at 3.22 mM inhibitor concentration.",
    "4.20": "Figure 4.20: EDX spectrum of mild steel without inhibitor.",
    "4.21": "Figure 4.21: EDX spectrum of mild steel at 1.38 mM inhibitor concentration.",
    "4.22": "Figure 4.22: EDX spectrum of mild steel at 3.22 mM inhibitor concentration.",
    "4.23": "Figure 4.23: DFT-optimized molecular geometry of expired captopril, indicating binding-site heteroatoms (O, N and S).",
    "4.24": "Figure 4.24: Frontier molecular orbitals of expired captopril. HOMO displays electron-donating regions; LUMO reveals electron-accepting regions.",
    "4.25": "Figure 4.25: ESP map of expired captopril; red zones are electron-rich sites and blue zones are electron-poor sites.",
}

EQUATIONS = {
    "3.1": "ΔN = [χ(Fe) − χ(inh)] / [2(η(Fe) + η(inh))] = [φ − χ(inh)] / [2η(inh)]",
    "4.1": "k = ΔW / (s × t)",
    "4.2": "η% = [(W° − Wi) / W°] × 100",
    "4.3": "θ = (W° − Wi) / W°",
    "4.4": "C/θ = 1/Kads + C",
    "4.5": "ΔGads = −RT ln(55.5 Kads)",
    "4.6": "ΔGads = −9.90 kJ mol⁻¹",
    "4.7": "k = A e^(−Ea/RT)",
    "4.8": "Ea = −(slope) × R = 81.2 kJ mol⁻¹",
    "4.9": "2H⁺ + 2e⁻ → H₂",
    "4.10": "Fe → Fe²⁺ + 2e⁻",
    "4.11": "%IE = [(icorrᵇ − icorrⁱ) / icorrᵇ] × 100",
    "4.12": "%IE = [(Rctⁱ − Rctᵇ) / Rctⁱ] × 100",
    "4.13": "ETOTAL = −1030.6 a.u. (−27826.2 eV)",
    "4.14": "μ = 4.7315 D",
    "4.15": "EHOMO = −6.61257 eV",
    "4.16": "ELUMO = −0.59589 eV",
    "4.17": "A = −ELUMO = 0.59589 eV",
    "4.18": "I = −EHOMO = 6.61257 eV",
    "4.19": "ΔE = ELUMO − EHOMO = 6.01668 eV",
}

SKIP_HEADING = re.compile(
    r"^(217\.29|115\.8|1\.38 57|17\.36|3\.22 54|17\.73|Drug Used|Solubility )"
)
SKIP_BODY = re.compile(
    r"^(i$|MSC\d|MS-\d|1 Cathodic|Drug Used Captopril|Solubility Soluble)"
)
DUP_INDUSTRIAL = (
    "Industrialization has accelerated at an unprecedented pace across all sectors "
    "in recent decades. Metal plays a vital role in infrastructure, from bridges to aircraft"
)


def set_run_font(run, name="Times New Roman", size=12, bold=False, italic=False):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)


def set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=8, line=1.5, first_line=0):
    pf = p.paragraph_format
    pf.alignment = align
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = line
    if first_line:
        pf.first_line_indent = Cm(first_line)
    else:
        pf.first_line_indent = Cm(0)


def add_text(p, text, size=12, bold=False, italic=False, name="Times New Roman"):
    run = p.add_run(text)
    set_run_font(run, name=name, size=size, bold=bold, italic=italic)
    return run


def spacer(doc, pts=12):
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=0, line=1.0)
    run = p.add_run("")
    set_run_font(run, size=pts)
    p.paragraph_format.space_after = Pt(pts)
    return p


def set_margins(section, left=1.5, right=1.0, top=1.0, bottom=1.0):
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Inches(left)
    section.right_margin = Inches(right)
    section.top_margin = Inches(top)
    section.bottom_margin = Inches(bottom)
    section.header_distance = Cm(1.0)
    section.footer_distance = Cm(1.0)


def disable_header_footer_link(section):
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    section.even_page_header.is_linked_to_previous = False
    section.even_page_footer.is_linked_to_previous = False
    section.first_page_header.is_linked_to_previous = False
    section.first_page_footer.is_linked_to_previous = False


def add_page_number(paragraph, roman=False):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    set_run_font(run, size=12)
    fld1 = OxmlElement("w:fldChar")
    fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld2 = OxmlElement("w:fldChar")
    fld2.set(qn("w:fldCharType"), "end")
    run._r.append(fld1)
    run._r.append(instr)
    run._r.append(fld2)


def set_page_number_format(section, start, roman=False):
    sectPr = section._sectPr
    pgSz = sectPr.find(qn("w:pgNumType"))
    if pgSz is None:
        pgSz = OxmlElement("w:pgNumType")
        sectPr.append(pgSz)
    pgSz.set(qn("w:start"), str(start))
    pgSz.set(qn("w:fmt"), "lowerRoman" if roman else "decimal")


def new_section(doc, roman=False, start=1, different_first=False):
    doc.add_section()
    section = doc.sections[-1]
    set_margins(section)
    disable_header_footer_link(section)
    section.different_first_page_header_footer = different_first
    set_page_number_format(section, start, roman=roman)
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.clear()
    add_page_number(p, roman=roman)
    return section


def page_break(doc):
    p = doc.add_paragraph()
    run = p.add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    run._r.append(br)
    set_paragraph_format(p, space_before=0, space_after=0, line=1.0)


def heading_center(doc, text, size=16, space_before=0, space_after=12, bold=True):
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=space_before, space_after=space_after, line=1.5)
    add_text(p, text, size=size, bold=bold)
    return p


def heading_left(doc, text, size=14, space_before=12, space_after=8):
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=space_before, space_after=space_after, line=1.5)
    add_text(p, text, size=size, bold=True)
    return p


def body_para(doc, text, first_line=1.0):
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=8, line=1.5, first_line=first_line)
    add_text(p, text, size=12)
    return p


def caption_para(doc, text):
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=6, space_after=12, line=1.15)
    add_text(p, text, size=11, italic=True, bold=True)
    return p


def equation_para(doc, text, number):
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=8, line=1.5)
    add_text(p, text, size=12, italic=True)
    add_text(p, f"          ({number})", size=12)
    return p


def add_picture_centered(doc, path, width_in=5.4):
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=2, line=1.0)
    run = p.add_run()
    run.add_picture(str(path), width=Inches(width_in))
    return p


def shade_header_row(row):
    for cell in row.cells:
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:fill"), "D9E2F3")
        shd.set(qn("w:val"), "clear")
        tcPr.append(shd)


def set_cell_border(cell):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "8")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        tcBorders.append(el)
    tcPr.append(tcBorders)


def fill_table(table, rows, header=True):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row_data in enumerate(rows):
        row = table.rows[i]
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            cell.text = ""
            p = cell.paragraphs[0]
            set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2, space_after=2, line=1.0)
            add_text(p, str(val), size=9, bold=(header and i == 0))
            set_cell_border(cell)
        if header and i == 0:
            shade_header_row(row)


def add_simple_table(doc, data):
    table = doc.add_table(rows=len(data), cols=len(data[0]))
    fill_table(table, data)
    return table


def toc_line(doc, title, page, indent=0, bold=False):
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=2, line=1.5)
    p.paragraph_format.left_indent = Cm(indent)
    tab_stops = p.paragraph_format.tab_stops
    tab_stops.add_tab_stop(Cm(14.5), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    add_text(p, title, size=12, bold=bold)
    add_text(p, "\t" + page, size=12, bold=bold)
    return p


def add_logo(doc, width=1.6):
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=6, space_after=6, line=1.0)
    run = p.add_run()
    run.add_picture(str(ASSETS / "uskt_logo.png"), width=Inches(width))
    return p


def signature_line(doc, label):
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=18, space_after=2, line=1.15)
    add_text(p, f"{label} ", size=12, bold=True)
    add_text(p, "_______________________________________________", size=12)


def person_block(doc, lines, align=WD_ALIGN_PARAGRAPH.CENTER):
    for i, line in enumerate(lines):
        p = doc.add_paragraph()
        set_paragraph_format(p, align=align, space_before=0, space_after=0, line=1.15)
        add_text(p, line, size=12, bold=(i == 0))


def cover_page(doc):
    heading_center(doc, TITLE_FULL, size=16, space_before=24, space_after=18)
    add_logo(doc, 1.7)
    spacer(doc, 18)
    for line, size in [(AUTHOR, 14), (REG, 14), (DEGREE, 16)]:
        p = doc.add_paragraph()
        set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=4, line=1.15)
        add_text(p, line, size=size, bold=True)
    spacer(doc, 36)
    for line in [
        "DEPARTMENT OF CHEMISTRY",
        "FACULTY OF SCIENCES",
        "UNIVERSITY OF SIALKOT",
    ]:
        p = doc.add_paragraph()
        set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=4, line=1.15)
        add_text(p, line, size=16, bold=True)
    spacer(doc, 48)
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=0, line=1.15)
    add_text(p, MONTH, size=16, bold=True)


def title_page(doc):
    page_break(doc)
    heading_center(doc, TITLE_TITLECASE, size=16, space_before=24, space_after=18)
    add_logo(doc, 1.7)
    spacer(doc, 12)
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=8, line=1.15)
    add_text(p, "By", size=14)
    for line in [AUTHOR, REG, DEGREE]:
        p = doc.add_paragraph()
        set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=2, line=1.15)
        add_text(p, line, size=14, bold=True)
    spacer(doc, 24)
    for line in [
        "Department of Chemistry",
        "Faculty of Sciences",
        "UNIVERSITY OF SIALKOT",
    ]:
        p = doc.add_paragraph()
        set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=4, line=1.15)
        add_text(p, line, size=16, bold=True)
    spacer(doc, 48)
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=0, line=1.15)
    add_text(p, MONTH, size=16, bold=True)


def submission_page(doc):
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=24, space_after=24, line=1.5)
    add_text(
        p,
        "A thesis submitted in conformity with the requirements for the Degree of MS in "
        "Chemistry, Department of Chemistry, Faculty of Sciences, University of Sialkot, "
        "Punjab, Pakistan.",
        size=12,
    )
    heading_left(doc, "Research Scholar", size=14, space_before=18)
    p = doc.add_paragraph()
    set_paragraph_format(p, space_before=0, space_after=8, line=1.15, align=WD_ALIGN_PARAGRAPH.LEFT)
    add_text(p, "______________________________", size=12)
    for line in [AUTHOR, REG, "Department of Chemistry", "University of Sialkot, Sialkot"]:
        p = doc.add_paragraph()
        set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=0, line=1.15)
        add_text(p, line, size=12)
    heading_left(doc, "Supervisor", size=14, space_before=36)
    p = doc.add_paragraph()
    set_paragraph_format(p, space_before=0, space_after=8, line=1.15, align=WD_ALIGN_PARAGRAPH.LEFT)
    add_text(p, "______________________________", size=12)
    for line in [
        "Dr. Aftab Ahmad",
        "Assistant Professor",
        "Department of Chemistry",
        "University of Sialkot, Sialkot",
    ]:
        p = doc.add_paragraph()
        set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=0, line=1.15)
        add_text(p, line, size=12)


def certificate_page(doc):
    page_break(doc)
    heading_center(doc, "Certificate", size=16, space_before=12, space_after=24)
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=24, line=1.5)
    add_text(
        p,
        f"It is certified that {AUTHOR}, Registration No. {REG_ALT}, has carried out all the "
        "work related to this thesis under my supervision at the Department of Chemistry, "
        "Faculty of Sciences, University of Sialkot and the topic/area of research is "
        "satisfactory in terms of its originality and contribution.",
        size=12,
    )
    table = doc.add_table(rows=1, cols=2)
    table.autofit = True
    left, right = table.rows[0].cells
    left.text = ""
    right.text = ""
    p = left.paragraphs[0]
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=36, space_after=0, line=1.15)
    add_text(p, "Date: ________________", size=12)
    p = right.paragraphs[0]
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=36, space_after=0, line=1.15)
    add_text(p, "Supervisor:", size=12, bold=True)
    for line in [
        "Dr. Aftab Ahmad",
        "Assistant Professor",
        "Department of Chemistry",
        "University of Sialkot",
    ]:
        p = right.add_paragraph()
        set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=0, space_after=0, line=1.15)
        add_text(p, line, size=12)


def plagiarism_page(doc):
    page_break(doc)
    heading_center(doc, "Plagiarism Undertaking", size=16, space_before=12, space_after=24)
    paras = [
        f"I solemnly declare that research work presented in the thesis titled “{TITLE_SENTENCE}” is solely my own research work.",
        "I understand the zero-tolerance policy of HEC and University of Sialkot towards plagiarism. Therefore, I as an author of the above titled thesis declare that no portion of my thesis has been plagiarized and any material used as reference is properly referred / cited / acknowledged.",
        "I undertake if I am found guilty of any formal plagiarism in the above titled thesis even after award of MS Degree, the University reserves the right to withdraw/revoke my MS degree and that HEC and the university has the right to publish my name on the HEC/University website on which names of students are placed who submitted plagiarized thesis.",
    ]
    for t in paras:
        p = doc.add_paragraph()
        set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=12, line=1.5)
        add_text(p, t, size=12)
    spacer(doc, 24)
    for line in [AUTHOR, REG, "Date: ________________"]:
        p = doc.add_paragraph()
        set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=2, line=1.15)
        add_text(p, line, size=12, bold=(line == AUTHOR))


def approval_page(doc):
    page_break(doc)
    heading_center(doc, "Final Approval", size=16, space_before=6, space_after=12)
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=6, line=1.5)
    add_text(p, "This thesis titled", size=12)
    heading_center(doc, TITLE_TITLECASE, size=16, space_before=0, space_after=8)
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=0, line=1.15)
    add_text(p, "By", size=12)
    for line in [AUTHOR, REG]:
        p = doc.add_paragraph()
        set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=0, line=1.15)
        add_text(p, line, size=12, bold=True)
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=12, space_after=18, line=1.15)
    add_text(p, "Has been approved\nFor the University of Sialkot", size=12)

    blocks = [
        ("External Examiner:", ["Professor Dr. Zohaib Saeed", "Government College University, Lahore"]),
        ("Supervisor:", ["Dr. Aftab Ahmad", "Assistant Professor", "Department of Chemistry, University of Sialkot, Sialkot"]),
        ("HoD:", ["Dr. Rizwan Shafqat", "Assistant Professor", "Department of Chemistry, University of Sialkot, Sialkot"]),
    ]
    for label, details in blocks:
        signature_line(doc, label)
        for d in details:
            p = doc.add_paragraph()
            set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=0, line=1.15)
            add_text(p, d, size=12)


def dedication_page(doc):
    page_break(doc)
    heading_center(doc, "Dedication", size=16, space_before=12, space_after=24)
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=18, line=1.5)
    parts = [
        ("I wholeheartedly dedicate this research work to ", False),
        ("Allah Almighty", True),
        (", my supervisor, ", False),
        ("Dr. Aftab Ahmad", True),
        (" and my respected guide, ", False),
        ("Dr. Saira Fatima", True),
        (", for their invaluable guidance, encouragement, and support. I lovingly dedicate this work to my beloved parents, ", False),
        ("Mr. and Mrs. Khalid Masood Chaudhary", True),
        (", and my siblings, ", False),
        ("Sohaib Khalid", True),
        (", ", False),
        ("Zainab Khalid", True),
        (", and ", False),
        ("Aqsa Khalid", True),
        (", whose endless love, prayers, and encouragement made this achievement possible. I also express my heartfelt gratitude to my dear friends, ", False),
        ("Minahil Shabir", True),
        (" and ", False),
        ("Iqra Zafar", True),
        (", for their motivation, support, and unwavering belief in me throughout this journey.", False),
    ]
    for text, bold in parts:
        add_text(p, text, size=12, bold=bold)
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=12, space_after=0, line=1.5)
    add_text(p, "Thank You All!", size=12, bold=True)


def acknowledgement_page(doc):
    page_break(doc)
    heading_center(doc, "Acknowledgement", size=16, space_before=12, space_after=18)
    paras = [
        (
            "In the name of ALLAH, the most beneficent, merciful and compassionate, whose "
            "blessings and glory flourish my thoughts and thrives my ambitions. I have the pearl of "
            "my eyes to admire countless blessings of Allah Almighty because the words are bound, "
            "knowledge is limited and time of life is too short to express His dignity. It is one of "
            "His infinite benedictions that He bestowed upon me with the potential and ability to "
            "complete the present research program. Trembling lips praise Holy Prophet (PBUH) "
            "for enlightening our conscience with the essence of faith in Allah whose teachings are a "
            "torch of guidance for humanity as a whole."
        ),
        (
            "The work manuscript was accomplished under the sympathetic attitude, kind behavior, "
            "animate directions, observant pursuit, scholarly criticism, cheering perspective and "
            "enlightened supervision of Dr. Aftab Ahmad, Department of Chemistry, University of "
            "Sialkot, Sialkot. His thorough analysis and rigorous critique improved not only the "
            "quality of this dissertation, but also my overall understanding of this research. I am "
            "grateful to his ever-inspiring guidance, keen interest, scholarly comments and "
            "constructive suggestions throughout the course of my studies."
        ),
        (
            "No acknowledgements could ever adequately express my obligations to my affectionate and "
            "adoring Father, Mother, Brother, Sister and Friends whose hands always rose in "
            "prayers for me and without whose moral and financial support, the present distinction "
            "would have merely been a dream. They always acted as a lighthouse for me in the dark "
            "oceans of life path. Thank you all!"
        ),
    ]
    for t in paras:
        p = doc.add_paragraph()
        set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=12, line=1.5)
        add_text(p, t, size=12)
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=18, space_after=0, line=1.15)
    add_text(p, AUTHOR, size=12, bold=True)
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=0, space_after=0, line=1.15)
    add_text(p, "_______________", size=12)


def abstract_page(doc):
    page_break(doc)
    heading_center(doc, "Abstract", size=16, space_before=12, space_after=18)
    text = (
        "This study investigated expired captopril's effectiveness as a corrosion inhibitor for "
        "mild steel in carbonated 1 M HCl. An electrochemical analysis (EIS, PDP, and OCP) "
        "revealed captopril to be a mixed-type inhibitor, with an inhibition efficiency of 85.01% "
        "at 1.38 mM. The adsorption behavior followed the Langmuir isotherm, while SEM-EDS "
        "analysis supported the formation of a protective film on the metal surface. "
        "Additionally, DFT calculations indicated favorable interactions with metal surfaces. "
        "The inhibitor's effectiveness decreased with increasing temperature but generally "
        "increased with increasing concentration. It was found that expired captopril provided "
        "effective corrosion protection and was an economically and environmentally "
        "sustainable reuse approach for pharmaceutical waste."
    )
    body_para(doc, text, first_line=0)
    p = doc.add_paragraph()
    set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=12, space_after=0, line=1.5)
    add_text(p, "Keywords: ", size=12, bold=True, italic=True)
    add_text(p, "carbonated HCl; expired captopril; mild steel; corrosion inhibition; DFT.", size=12, italic=True)


def lists_pages(doc):
    page_break(doc)
    heading_center(doc, "TABLE OF CONTENTS", size=16, space_before=6, space_after=12)
    toc = [
        ("Certificate", "ii", 0, False),
        ("Plagiarism Undertaking", "iii", 0, False),
        ("Final Approval", "iv", 0, False),
        ("Dedication", "v", 0, False),
        ("Acknowledgement", "vi", 0, False),
        ("Abstract", "vii", 0, False),
        ("Table of Contents", "viii", 0, False),
        ("List of Tables", "x", 0, False),
        ("List of Figures", "xi", 0, False),
        ("List of Abbreviations", "xiii", 0, False),
        ("Chapter 1  Introduction", "1", 0, True),
        ("1.1  Problem Statement", "1", 0.75, False),
        ("1.2  Introduction of the Study", "1", 0.75, False),
        ("1.3  Significance of the Study", "18", 0.75, False),
        ("1.4  Hypothesis", "18", 0.75, False),
        ("1.5  Research Objectives", "18", 0.75, False),
        ("Chapter 2  Literature Review", "19", 0, True),
        ("Chapter 3  Materials and Methods", "39", 0, True),
        ("3.1  Chemicals and Materials Used", "39", 0.75, False),
        ("3.2  Apparatus Used", "39", 0.75, False),
        ("3.3  Solutions", "40", 0.75, False),
        ("3.4  Selected Inhibitor", "40", 0.75, False),
        ("3.5  Gravimetric Method", "41", 0.75, False),
        ("3.6  Surface Morphology (SEM and EDX)", "42", 0.75, False),
        ("3.7  Electrochemical Studies", "43", 0.75, False),
        ("3.8  Computational Studies", "43", 0.75, False),
        ("Chapter 4  Results and Discussion", "45", 0, True),
        ("4.1  Weight Loss Measurements", "45", 0.75, False),
        ("4.2  Adsorption Behaviour", "46", 0.75, False),
        ("4.3  Electrochemical Analysis", "51", 0.75, False),
        ("4.3.1  Open Circuit Potential Technique", "51", 1.25, False),
        ("4.3.2  Potentiodynamic Polarization Technique", "53", 1.25, False),
        ("4.3.3  Electrochemical Impedance Spectroscopy", "55", 1.25, False),
        ("4.3.4  Bode Plot Study", "57", 1.25, False),
        ("4.3.5  Mechanism of Inhibition", "59", 1.25, False),
        ("4.3.6  Overall Electrochemical Analysis", "59", 1.25, False),
        ("4.4  Scanning Electron Microscopy", "60", 0.75, False),
        ("4.5  Energy Dispersive X-ray Spectroscopy", "62", 0.75, False),
        ("4.6  Computational Studies", "64", 0.75, False),
        ("4.6.1  Frontier Molecular Orbital Studies", "65", 1.25, False),
        ("4.6.2  Total Reactivity Parameters", "66", 1.25, False),
        ("4.6.3  Electrostatic Potential", "67", 1.25, False),
        ("4.6.4  Adsorption Process", "68", 1.25, False),
        ("4.6.5  Association with Experimental Findings", "68", 1.25, False),
        ("Chapter 5  Conclusion", "69", 0, True),
        ("References", "70", 0, True),
    ]
    for title, page, indent, bold in toc:
        toc_line(doc, title, page, indent=indent, bold=bold)

    page_break(doc)
    heading_center(doc, "LIST OF TABLES", size=16, space_before=6, space_after=12)
    tables = [
        ("Table 1.1  Classification of corrosion inhibitors", "9"),
        ("Table 1.2  Profile of captopril drug", "17"),
        ("Table 4.1  Weight loss and inhibition efficiency of mild steel in carbonated HCl with varying concentrations of expired captopril at 298 K", "46"),
        ("Table 4.2  Weight loss and inhibition efficiency of mild steel in carbonated HCl at different temperatures", "49"),
        ("Table 4.3  OCP parameters for mild steel in carbonated acidic medium without and with different concentrations of inhibitor", "52"),
        ("Table 4.4  Potentiodynamic polarization parameters for mild steel in carbonated acidic medium without and with different concentrations of inhibitor", "55"),
        ("Table 4.5  EIS parameters for mild steel in carbonated acidic medium without and with different concentrations of inhibitor", "56"),
        ("Table 4.6  Overview of expired-inhibitor quantum chemical parameters", "68"),
    ]
    for t, p in tables:
        toc_line(doc, t, p)

    page_break(doc)
    heading_center(doc, "LIST OF FIGURES", size=16, space_before=6, space_after=12)
    figs = [
        ("Figure 1.1  Schematic representation of the lifecycle of iron extraction, alloying and rusting", "3"),
        ("Figure 3.1  CO₂ gas bubbled into HCl solution", "40"),
        ("Figure 3.2  Drug solution", "41"),
        ("Figure 3.3  Mild steel coupons with and without inhibitor", "42"),
        ("Figure 4.1  Inhibition efficiency with increasing inhibitor concentration", "48"),
        ("Figure 4.2  Langmuir adsorption isotherm for adsorption of inhibitor on metal surface", "48"),
        ("Figure 4.3  Arrhenius plot of temperature dependence of corrosion rate", "50"),
        ("Figure 4.4  OCP analysis of mild steel without inhibitor", "51"),
        ("Figure 4.5  OCP analysis of mild steel at 1.38 mM drug concentration", "51"),
        ("Figure 4.6  OCP analysis of mild steel at 3.22 mM drug concentration", "52"),
        ("Figure 4.7  Tafel plot of mild steel without inhibitor", "54"),
        ("Figure 4.8  Tafel plot of mild steel at 1.38 mM drug concentration", "54"),
        ("Figure 4.9  Tafel plot of mild steel at 3.22 mM drug concentration", "54"),
        ("Figure 4.10  Nyquist plot of mild steel without inhibitor", "56"),
        ("Figure 4.11  Nyquist plot of mild steel at 1.38 mM drug concentration", "57"),
        ("Figure 4.12  Nyquist plot of mild steel at 3.22 mM drug concentration", "57"),
        ("Figure 4.13  Bode plot of mild steel without inhibitor", "58"),
        ("Figure 4.14  Bode plot of mild steel at 1.38 mM drug concentration", "58"),
        ("Figure 4.15  Bode plot of mild steel at 3.22 mM drug concentration", "58"),
        ("Figure 4.16  Effect of drug concentration on inhibitor efficiency and corrosion parameters", "60"),
        ("Figure 4.17  SEM image of mild steel without inhibitor", "60"),
        ("Figure 4.18  SEM image of mild steel at 1.38 mM drug concentration", "61"),
        ("Figure 4.19  SEM image of mild steel at 3.22 mM drug concentration", "62"),
        ("Figure 4.20  EDX spectrum of mild steel without inhibitor", "63"),
        ("Figure 4.21  EDX spectrum of mild steel at 1.38 mM inhibitor concentration", "63"),
        ("Figure 4.22  EDX spectrum of mild steel at 3.22 mM inhibitor concentration", "64"),
        ("Figure 4.23  DFT-optimized molecular geometry of expired captopril", "65"),
        ("Figure 4.24  Frontier molecular orbitals of expired captopril", "66"),
        ("Figure 4.25  Electrostatic potential map of expired captopril", "67"),
    ]
    for t, p in figs:
        toc_line(doc, t, p)

    page_break(doc)
    heading_center(doc, "LIST OF ABBREVIATIONS", size=16, space_before=6, space_after=12)
    abbr = [
        ("ACE", "Angiotensin converting enzyme"),
        ("CAP", "Captopril"),
        ("DFT", "Density functional theory"),
        ("EDX", "Energy dispersive X-ray spectroscopy"),
        ("EIS", "Electrochemical impedance spectroscopy"),
        ("FDA", "Food and Drug Administration"),
        ("FTIR", "Fourier transform infrared spectroscopy"),
        ("GDP", "Gross domestic product"),
        ("HEA", "High-entropy alloy"),
        ("HOMO", "Highest occupied molecular orbital"),
        ("IE", "Inhibition efficiency"),
        ("IGC", "Intergranular corrosion"),
        ("LUMO", "Lowest unoccupied molecular orbital"),
        ("MD", "Molecular dynamics"),
        ("MS", "Mild steel"),
        ("MSC", "Mild steel coupon"),
        ("NAC", "N-acetylcysteine"),
        ("NACE", "National Association of Corrosion Engineers"),
        ("OCP", "Open circuit potential"),
        ("PDP", "Potentiodynamic polarization"),
        ("RAAS", "Renin–angiotensin–aldosterone system"),
        ("SCC", "Stress corrosion cracking"),
        ("SEM", "Scanning electron microscopy"),
        ("XRD", "X-ray diffraction / energy-dispersive surface analysis as reported"),
    ]
    table = doc.add_table(rows=len(abbr), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, (a, b) in enumerate(abbr):
        row = table.rows[i]
        for j, val in enumerate((a, b)):
            cell = row.cells[j]
            cell.text = ""
            p = cell.paragraphs[0]
            set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=1, space_after=1, line=1.15)
            add_text(p, val, size=12, bold=(j == 0))


def figure_1_1(doc):
    data = [
        ["Iron ore\n[Fe₂O₃]\n(Ground state)", "Metal extraction, smelting\n(Energy given)"],
        ["Rusting\n[Fe²⁺]\n(Energy liberated)", "Alloy formation, steel\n(Excited state)"],
    ]
    table = doc.add_table(rows=2, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row_data in enumerate(data):
        for j, val in enumerate(row_data):
            cell = table.rows[i].cells[j]
            cell.text = ""
            p = cell.paragraphs[0]
            set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=8, line=1.15)
            add_text(p, val, size=11, bold=True)
            set_cell_border(cell)
    caption_para(doc, CAPTION_FIX["1.1"])


def insert_figure(doc, key):
    path = FIG_FILES.get(key)
    if key == "1.1":
        figure_1_1(doc)
        return
    if key == "3.3":
        table = doc.add_table(rows=1, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, img in enumerate(path):
            cell = table.rows[0].cells[i]
            cell.text = ""
            p = cell.paragraphs[0]
            set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=2, line=1.0)
            run = p.add_run()
            run.add_picture(str(img), width=Inches(2.6))
        caption_para(doc, CAPTION_FIX[key])
        return
    if path and Path(path).exists():
        width = 5.4
        if key in {"4.16"}:
            width = 5.6
        if key in {"3.2", "4.17", "4.18", "4.19", "4.23"}:
            width = 3.6
        add_picture_centered(doc, path, width_in=width)
        caption_para(doc, CAPTION_FIX.get(key, f"Figure {key}."))


def insert_table(doc, key):
    captions = {
        "1.1": "Table 1.1: Classification of corrosion inhibitors.",
        "4.1": "Table 4.1: Weight loss and inhibition efficiency of mild steel in carbonated HCl with varying concentrations of expired captopril at 298 K.",
        "4.2": "Table 4.2: Weight loss and inhibition efficiency of mild steel in carbonated HCl at different temperatures (immersion time 3 h).",
        "4.3": "Table 4.3: OCP parameters for mild steel in carbonated acidic medium without and with different concentrations of inhibitor.",
        "4.4": "Table 4.4: Potentiodynamic polarization parameters for mild steel in carbonated acidic medium without and with different concentrations of inhibitor.",
        "4.5": "Table 4.5: EIS parameters for mild steel in carbonated acidic medium without and with different concentrations of inhibitor.",
        "4.6": "Table 4.6: Overview of expired-inhibitor quantum chemical parameters.",
    }
    if key in captions:
        caption_para(doc, captions[key])
    if key == "1.1":
        add_simple_table(
            doc,
            [
                ["Sr No", "Inhibitor category", "Mode of action", "Benefits", "Drawbacks"],
                ["1", "Cathodic", "Restrain cathodic reaction", "Effective", "Tendency towards precipitation"],
                ["2", "Anodic", "Passivate / restrain anodic reaction", "Highly effective even at low dosage", "Toxic with regulatory restrictions"],
                ["3", "Mixed-type inhibitor", "Impact both anode and cathode reactions", "Highly efficient", "Higher dosage required"],
                ["4", "Green inhibitor", "Adsorb on metal surface through heteroatoms", "Eco-friendly and sustainable", "Compositional variability"],
            ],
        )
    elif key == "1.2":
        add_picture_centered(doc, FIGURES / "table_1_2.png", width_in=5.6)
    elif key == "4.1":
        add_simple_table(
            doc,
            [
                ["Metal No", "Conc. (mM)", "Weight loss (mg)", "Corrosion rate (mg cm⁻² h⁻¹)", "Immersion time (h)", "Surface coverage (θ)", "C/θ", "IE (η%)"],
                ["MSC1", "0.46", "0.07", "0.00317", "6", "0.38", "1.21", "38"],
                ["MSC2", "0.92", "0.01", "0.00167", "6", "0.44", "2.09", "44"],
                ["MSC3", "1.38", "0.04", "0.00113", "6", "0.61", "2.26", "61"],
                ["MSC4", "1.84", "0.02", "0.000462", "6", "0.73", "2.52", "73"],
                ["MSC5", "2.30", "0.05", "0.000348", "6", "0.77", "2.98", "77"],
                ["MSC6", "2.76", "0.03", "0.000242", "6", "0.83", "3.32", "83"],
                ["MSC7", "3.22", "0.06", "0.000195", "6", "0.86", "3.74", "86"],
            ],
        )
    elif key == "4.2":
        add_simple_table(
            doc,
            [
                ["Metal No", "Temp. (K)", "Conc. (mM)", "Weight loss (mg)", "Area (cm²)", "CR (mg cm⁻² h⁻¹)", "ln(CR)", "1/T (K⁻¹)", "IE (%)"],
                ["MS-1", "298", "0", "0.07", "2.63", "0.0036", "−5.624", "0.003355", "—"],
                ["MS-2", "298", "1.84", "0.01", "2.63", "0.0012", "−6.725", "0.003355", "73"],
                ["MS-3", "308", "0", "0.04", "2.63", "0.0050", "−5.298", "0.003246", "—"],
                ["MS-4", "308", "1.84", "0.02", "2.63", "0.0025", "−5.991", "0.003246", "50"],
                ["MS-5", "318", "0", "0.05", "2.63", "0.0063", "−5.067", "0.003144", "—"],
                ["MS-6", "318", "1.84", "0.03", "2.63", "0.0038", "−5.573", "0.003144", "39"],
                ["MS-7", "328", "0", "0.06", "2.63", "0.0076", "−4.878", "0.003048", "—"],
                ["MS-8", "328", "1.84", "0.04", "2.63", "0.0050", "−5.298", "0.003048", "30"],
            ],
        )
    elif key == "4.3":
        add_simple_table(
            doc,
            [
                ["Sr No", "Sample", "Drug conc. (mM)", "OCP (mV)"],
                ["1", "Cap (A)", "0", "−510"],
                ["2", "Cap (B)", "1.38", "−492"],
                ["3", "Cap (C)", "3.22", "−483"],
            ],
        )
    elif key == "4.4":
        add_simple_table(
            doc,
            [
                ["Sr No", "Sample", "Conc. (mM)", "βa (mV/dec)", "βc (mV/dec)", "Icorr (µA)", "Ecorr (mV)", "CR (mpy)", "IE (%)"],
                ["1", "Cap (A)", "0", "70.2", "110", "345.0", "−488", "115.8", "0"],
                ["2", "Cap (B)", "1.38", "57", "114", "51.7", "−485", "17.36", "85.01"],
                ["3", "Cap (C)", "3.22", "54", "98", "52.8", "−468", "17.73", "84.70"],
            ],
        )
    elif key == "4.5":
        add_simple_table(
            doc,
            [
                ["Sr No", "Sample", "Drug conc. (mM)", "Rct (ohm)", "IE (%)"],
                ["1", "Cap (A)", "0", "59.69", "0"],
                ["2", "Cap (B)", "1.38", "284", "78.98"],
                ["3", "Cap (C)", "3.22", "314", "81.00"],
            ],
        )
    elif key == "4.6":
        add_simple_table(
            doc,
            [
                ["Inhibitor", "EHOMO (eV)", "ELUMO (eV)", "ΔE (eV)", "I (eV)", "A (eV)", "χ (eV)", "η (eV)", "σ (eV⁻¹)", "μ (D)", "ΔN"],
                ["Expired captopril", "−6.61257", "−0.59589", "6.01668", "6.61257", "0.59589", "3.60423", "3.00834", "0.3324", "4.7315", "−0.69808"],
            ],
        )


def parse_caption_key(text: str) -> tuple[str, str] | None:
    m = re.search(r"(Figure|Fig\.?|TABLE|Table)\s*(\d+\.\d+)", text, re.I)
    if not m:
        return None
    kind = "table" if m.group(1).lower().startswith("table") else "figure"
    return kind, m.group(2)


def clean_body(text: str) -> str | None:
    t = re.sub(r"\s+", " ", text).strip()
    if not t or SKIP_BODY.match(t):
        return None
    if t.startswith("1 Cathodic"):
        t = t.split("Among multiple", 1)[-1]
        t = "Among multiple" + t if not t.startswith("Among") else t
    if DUP_INDUSTRIAL in t:
        # drop the duplicated industrialization paragraph if it is not the only content
        parts = t.split(DUP_INDUSTRIAL)
        if len(parts) >= 3:
            t = parts[0] + DUP_INDUSTRIAL + parts[1] + parts[-1]
            t = re.sub(r"\s+", " ", t).strip()
        elif t.startswith(DUP_INDUSTRIAL) and "The consequences of corrosion" in t:
            # keep consequences + later text, drop second industrialization copy
            t = t.replace(
                " (Koch et al., 2017). " + DUP_INDUSTRIAL,
                " (Koch et al., 2017). PLACEHOLDER_REMOVE ",
                1,
            )
            # remove from PLACEHOLDER through the second Ben-Yosef citation
            t = re.sub(
                r"PLACEHOLDER_REMOVE .*?\(Ben-Yosef et al., 2018\)\.\s*",
                "",
                t,
                count=1,
            )
    t = t.replace("298, 208, 318 and 328 K", "298, 308, 318 and 328 K")
    t = t.replace("R² + 1", "R² ≈ 1")
    t = t.replace("the working solutions prepared", "the working solutions were prepared fresh every day.")
    if t.endswith("the activation energy"):
        t = t + " was calculated"
    if t.endswith("summarized in Table"):
        t = t + " 4.4"
    t = t.replace("(Koch Corrosion of metals", "(Koch et al., 2016). Corrosion of metals")
    t = t.replace("(Raja et Recent focus", "(Raja et al., 2016). Recent focus")
    t = t.replace("(Mishra et al., Corrosion inhibitor", "(Mishra et al., 2017). Corrosion inhibitor")
    t = t.replace("(Selwyn et al., The weakening", "(Selwyn et al., 2006). The weakening")
    t = t.replace("forms The interaction", "forms. The interaction")
    t = t.replace("on the SEM examination", "on the steel surface. SEM examination")
    if t.startswith("i. To assess"):
        return None  # replaced by explicit objectives
    if "4.6.5" in t:
        return t  # handled specially
    return t.strip()


def write_objectives(doc):
    items = [
        "To assess the inhibitory potential of expired captopril for plain carbon steel in carbonated 1 M HCl acid.",
        "To elucidate the electronic and adsorption parameters via computational modeling.",
        "To investigate the protective film created onto the steel surface using gravimetric, electrochemical and surface analysis techniques.",
    ]
    for i, item in enumerate(items, start=1):
        p = doc.add_paragraph()
        set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=6, line=1.5, first_line=0)
        add_text(p, f"{['i', 'ii', 'iii'][i-1]}. {item}", size=12)


_first_chapter = True


def write_chapter_heading(doc, chapter, title):
    global _first_chapter
    if not _first_chapter:
        page_break(doc)
    _first_chapter = False
    heading_center(doc, chapter, size=16, space_before=36, space_after=6)
    heading_center(doc, title, size=16, space_before=0, space_after=24)


def process_body(doc):
    started = False
    seen_figures = set()
    seen_tables = set()
    for block in CONTENT["blocks"]:
        kind = block["kind"]
        text = block["text"].strip()
        if not started:
            if kind == "chapter" and "CHAPTER 1" in text:
                started = True
            else:
                continue
        if kind == "chapter":
            continue
        if kind == "chapter_title":
            titles = {
                "INTRODUCTION": ("CHAPTER 1", "INTRODUCTION"),
                "LITERATURE REVIEW": ("CHAPTER 2", "LITERATURE REVIEW"),
                "MATERIALS AND METHODS": ("CHAPTER 3", "MATERIALS AND METHODS"),
                "RESULTS AND DISCUSSIONS": ("CHAPTER 4", "RESULTS AND DISCUSSION"),
                "CONCLUSION": ("CHAPTER 5", "CONCLUSION"),
            }
            ch, title = titles[text]
            write_chapter_heading(doc, ch, title)
            continue
        if kind == "heading":
            if SKIP_HEADING.match(text) or re.match(r"^[\d.\s−-]+$", text):
                continue
            heading_left(doc, text.rstrip(":"), size=14 if re.match(r"^\d+\.\d+\s", text) and not re.match(r"^\d+\.\d+\.\d+", text) else 12)
            if text.startswith("1.5"):
                write_objectives(doc)
            continue
        if kind == "subhead":
            heading_left(doc, text.rstrip(":"), size=12, space_before=10, space_after=6)
            continue
        if kind == "bullet":
            p = doc.add_paragraph()
            set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=2, line=1.15, first_line=0)
            p.paragraph_format.left_indent = Cm(1.25)
            add_text(p, text, size=12)
            continue
        if kind == "caption":
            if text.startswith("Figure 4.17 illustrates"):
                body_para(
                    doc,
                    "Figure 4.17 illustrates the SEM image of the MSC surface after immersion in carbonated "
                    "1 M HCl solution for 6 h. The surface is severely roughened, showing deep voids, "
                    "surface fractures, and uneven corrosion layers, demonstrating intense metal attack "
                    "due to the low pH environment. This confirms the destructive corrosive consequence "
                    "of carbonated HCl on unprotected steel.",
                    first_line=1.0,
                )
                continue
            parsed = parse_caption_key(text)
            if not parsed:
                continue
            kind2, key = parsed
            if kind2 == "figure":
                if key in seen_figures:
                    continue
                seen_figures.add(key)
                insert_figure(doc, key)
            else:
                if key in seen_tables:
                    continue
                seen_tables.add(key)
                insert_table(doc, key)
            continue
        if kind == "equation":
            m = re.search(r"\((\d+\.\d+)\)", text)
            if m and m.group(1) in EQUATIONS:
                num = m.group(1)
                equation_para(doc, EQUATIONS[num], num)
            continue
        if kind == "body":
            cleaned = clean_body(text)
            if not cleaned:
                continue
            if "4.6.5" in cleaned:
                before, after = cleaned.split("4.6.5", 1)
                if before.strip():
                    body_para(doc, before.strip())
                heading_left(doc, "4.6.5 Association with Experimental Findings", size=12)
                after = after.replace(". Association with Experimental Findings", "").strip()
                if after:
                    body_para(doc, after)
                continue
            if cleaned.startswith("The Stress corrosion cracking"):
                heading_left(doc, "The Stress Corrosion Cracking (SCC)", size=12, space_before=10, space_after=6)
                cleaned = cleaned.replace("The Stress corrosion cracking (SCC) ", "", 1)
            if "At various concentrations of inhibitor" in cleaned:
                a, b = cleaned.split("At various concentrations of inhibitor", 1)
                if a.strip():
                    body_para(doc, a.strip())
                heading_left(doc, "At various concentrations of inhibitor", size=12, space_before=10, space_after=6)
                if b.strip():
                    body_para(doc, b.strip())
                continue
            if cleaned.startswith("Preparation of CO"):
                heading_left(doc, "Preparation of CO₂ and bubbling into HCl solution", size=12, space_before=8, space_after=6)
                cleaned = cleaned.split("Carbon-dioxide", 1)[-1]
                cleaned = "Carbon dioxide" + cleaned
            body_para(doc, cleaned)


def write_references(doc):
    page_break(doc)
    heading_center(doc, "REFERENCES", size=16, space_before=12, space_after=18)
    for ref in CONTENT["references"]:
        t = re.sub(r"\s+", " ", ref).strip()
        if not t:
            continue
        p = doc.add_paragraph()
        set_paragraph_format(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=8, line=1.5, first_line=0)
        p.paragraph_format.left_indent = Cm(1.0)
        p.paragraph_format.first_line_indent = Cm(-1.0)
        add_text(p, t, size=12)


def main():
    doc = Document()
    styles = doc.styles["Normal"]
    styles.font.name = "Times New Roman"
    styles.font.size = Pt(12)
    styles._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    pf = styles.paragraph_format
    pf.line_spacing = 1.5

    cover = doc.sections[0]
    set_margins(cover)
    cover.different_first_page_header_footer = True
    set_page_number_format(cover, 1, roman=False)
    # no page number on cover/title
    cover.footer.paragraphs[0].clear()

    cover_page(doc)
    title_page(doc)

    # prelim with roman numerals starting at i on submission page
    new_section(doc, roman=True, start=1)
    submission_page(doc)
    certificate_page(doc)
    plagiarism_page(doc)
    approval_page(doc)
    dedication_page(doc)
    acknowledgement_page(doc)
    abstract_page(doc)
    lists_pages(doc)

    new_section(doc, roman=False, start=1)
    process_body(doc)
    write_references(doc)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)
    print(f"Wrote {OUT} ({OUT.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    main()
