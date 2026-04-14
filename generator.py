"""
generator.py
------------
Core document builder for the ATS-friendly Germany CV.

Functions:
  format_header()    → name, location, contact, work_auth block
  add_section()      → section heading with a horizontal rule
  add_summary()      → summary paragraph
  add_experience()   → reverse-chronological experience entries
  add_projects()     → project entries
  add_skills()       → grouped skills table
  add_education()    → education entries
  add_certifications()→ certification list
  build_document()   → orchestrates all sections and returns doc
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from typing import Optional, List
import copy
import docx

from templates import (
    PAGE_MARGINS, FONT_FAMILY,
    NAME_FONT_SIZE, NAME_FONT_BOLD, NAME_COLOR,
    LOCATION_FONT_SIZE, LOCATION_COLOR,
    CONTACT_FONT_SIZE, CONTACT_COLOR,
    SECTION_FONT_SIZE, SECTION_FONT_BOLD, SECTION_COLOR,
    COMPANY_FONT_SIZE, COMPANY_FONT_BOLD, COMPANY_COLOR,
    ROLE_FONT_SIZE, ROLE_FONT_ITALIC, ROLE_COLOR,
    META_FONT_SIZE, META_COLOR,
    BULLET_FONT_SIZE, BULLET_COLOR,
    BODY_FONT_SIZE, BODY_COLOR,
    SKILL_LABEL_BOLD, SKILL_LABEL_SIZE, SKILL_VALUE_SIZE,
    CERT_FONT_SIZE,
    SPACING, LINE_SPACING,
    SECTION_ORDER, SECTION_LABELS,
)
from formatter import (
    clean_text, format_bullets, format_date_range,
    format_contact_line, inject_keywords_into_summary,
    normalize_skills,
)


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _set_font(run, size, bold=False, italic=False, color: RGBColor = None):
    run.font.name = FONT_FAMILY
    run.font.size = size
    run.font.bold = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = color


def _set_para_spacing(para, space_before: Pt = None, space_after: Pt = None,
                      line_spacing: float = LINE_SPACING):
    fmt = para.paragraph_format
    if space_before is not None:
        fmt.space_before = space_before
    if space_after is not None:
        fmt.space_after = space_after
    fmt.line_spacing = line_spacing


def _set_page_margins(doc: Document):
    section = doc.sections[0]
    section.top_margin    = PAGE_MARGINS["top"]
    section.bottom_margin = PAGE_MARGINS["bottom"]
    section.left_margin   = PAGE_MARGINS["left"]
    section.right_margin  = PAGE_MARGINS["right"]


def _add_horizontal_rule(paragraph):
    """Draw a bottom border on a paragraph to simulate a section divider."""
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "1B4F72")
    pBdr.append(bottom)
    pPr.append(pBdr)


def _paragraph_with_tab(doc: Document, left_text: str, right_text: str,
                         left_bold=False, left_italic=False, left_color=None,
                         right_color=None, font_size=None):
    """
    Add a paragraph with text on left and right-aligned text via tab stop.
    Used for 'Company   Date | Location' rows.
    """
    para = doc.add_paragraph()
    para.paragraph_format.tab_stops.add_tab_stop(
        Inches(6.3), WD_ALIGN_PARAGRAPH.RIGHT
    )
    # Left run
    r_left = para.add_run(left_text)
    _set_font(r_left, font_size or COMPANY_FONT_SIZE,
              bold=left_bold, italic=left_italic,
              color=left_color)
    # Tab
    para.add_run("\t")
    # Right run
    r_right = para.add_run(right_text)
    _set_font(r_right, META_FONT_SIZE, color=right_color or META_COLOR)
    return para


def _add_hyperlink(paragraph, text, url, color: RGBColor = None, font_size=None):
    """
    Add a hyperlink to a paragraph.
    """
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id,)

    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')

    if font_size:
        sz = OxmlElement('w:sz')
        sz.set(qn('w:val'), str(int(font_size.pt * 2)))
        rPr.append(sz)
        
        szCs = OxmlElement('w:szCs')
        szCs.set(qn('w:val'), str(int(font_size.pt * 2)))
        rPr.append(szCs)

    if color:
        c = OxmlElement('w:color')
        c.set(qn('w:val'), str(color))
        rPr.append(c)

    # Underline
    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(u)

    new_run.append(rPr)
    
    t = OxmlElement('w:t')
    t.text = text
    new_run.append(t)
    
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


# ---------------------------------------------------------------------------
# Public section builders
# ---------------------------------------------------------------------------

def format_header(doc: Document, data: dict):
    """Render name, location, contact row, and work authorization."""

    # ── Name ──────────────────────────────────────────────────────────────
    p_name = doc.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_name = p_name.add_run(data["name"])
    _set_font(r_name, NAME_FONT_SIZE, bold=NAME_FONT_BOLD, color=NAME_COLOR)
    _set_para_spacing(p_name, space_before=Pt(0), space_after=SPACING["after_name"])

    # ── Location ──────────────────────────────────────────────────────────
    p_loc = doc.add_paragraph()
    p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_loc = p_loc.add_run(data.get("location", ""))
    _set_font(r_loc, LOCATION_FONT_SIZE, color=LOCATION_COLOR)
    _set_para_spacing(p_loc, space_before=Pt(0), space_after=SPACING["after_location"])

    # ── Contact inline row ─────────────────────────────────────────────────
    contact_parts = []
    if data.get("phone"):
        contact_parts.append(("text", data["phone"]))
    if data.get("email"):
        contact_parts.append(("text", data["email"]))
    if data.get("linkedin"):
        contact_parts.append(("link", data["linkedin"], f"https://{data['linkedin']}"))
    if data.get("github"):
        contact_parts.append(("link", data["github"], f"https://{data['github']}"))

    p_contact = doc.add_paragraph()
    p_contact.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for i, part in enumerate(contact_parts):
        part_type = part[0]
        if part_type == "text":
            r = p_contact.add_run(part[1])
            _set_font(r, CONTACT_FONT_SIZE, color=CONTACT_COLOR)
        elif part_type == "link":
            # part[1] is display text, part[2] is URL
            _add_hyperlink(p_contact, part[1], part[2], color=RGBColor(0x05, 0x63, 0xC1), font_size=CONTACT_FONT_SIZE)
            
        if i < len(contact_parts) - 1:
            sep = p_contact.add_run("   |   ")
            _set_font(sep, CONTACT_FONT_SIZE, color=RGBColor(0xAA, 0xAA, 0xAA))

    _set_para_spacing(p_contact, space_before=Pt(0), space_after=SPACING["after_contact"])

    # ── Work Authorization ─────────────────────────────────────────────────
    if data.get("work_authorization"):
        p_auth = doc.add_paragraph()
        p_auth.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_auth = p_auth.add_run(data["work_authorization"])
        _set_font(r_auth, Pt(9), color=RGBColor(0x44, 0x44, 0x44))
        _set_para_spacing(p_auth, space_before=Pt(0), space_after=SPACING["after_workauth"])


def add_section(doc: Document, label: str):
    """Add a bold, colored section heading with a bottom border rule."""
    p = doc.add_paragraph()
    r = p.add_run(label)
    _set_font(r, SECTION_FONT_SIZE, bold=SECTION_FONT_BOLD, color=SECTION_COLOR)
    _set_para_spacing(p,
                      space_before=SPACING["before_section"],
                      space_after=SPACING["after_section"])
    _add_horizontal_rule(p)
    return p


def add_summary(doc: Document, summary: str):
    """Add the professional summary paragraph."""
    p = doc.add_paragraph()
    r = p.add_run(clean_text(summary))
    _set_font(r, BODY_FONT_SIZE, color=BODY_COLOR)
    _set_para_spacing(p, space_before=Pt(0), space_after=SPACING["after_summary"])


def add_experience(doc: Document, experiences: List[dict]):
    """
    Render experience entries in reverse chronological order.
    Each entry: Company (left) | Date, Location (right), then Role italic, then bullets.
    """
    for idx, exp in enumerate(experiences):
        date_loc = f"{format_date_range(exp.get('start',''), exp.get('end',''))}  |  {exp.get('location','')}"

        # ── Company + date/location header ────────────────────────────────
        p_header = _paragraph_with_tab(
            doc,
            left_text=exp.get("company", ""),
            right_text=date_loc,
            left_bold=True,
            left_color=COMPANY_COLOR,
            font_size=COMPANY_FONT_SIZE,
        )
        _set_para_spacing(p_header, space_before=Pt(2), space_after=Pt(0))

        # ── Role / title ──────────────────────────────────────────────────
        p_role = doc.add_paragraph()
        r_role = p_role.add_run(exp.get("role", ""))
        _set_font(r_role, ROLE_FONT_SIZE, italic=ROLE_FONT_ITALIC, color=ROLE_COLOR)
        _set_para_spacing(p_role, space_before=Pt(0),
                          space_after=SPACING["after_entry_header"])

        # ── Bullets ───────────────────────────────────────────────────────
        bullets = format_bullets(exp.get("bullets", []))
        for b_idx, bullet in enumerate(bullets):
            p_b = doc.add_paragraph(style="List Bullet")
            # Override default list-bullet style with our font
            p_b.paragraph_format.left_indent = Cm(0.4)
            p_b.paragraph_format.first_line_indent = Cm(-0.4)
            r_b = p_b.add_run(bullet)
            _set_font(r_b, BULLET_FONT_SIZE, color=BULLET_COLOR)
            is_last = b_idx == len(bullets) - 1 and idx == len(experiences) - 1
            after = SPACING["after_last_bullet"] if is_last else SPACING["after_bullet"]
            _set_para_spacing(p_b, space_before=Pt(0), space_after=after)


def add_projects(doc: Document, projects: List[dict]):
    """Render project entries with tech stack and impact bullets."""
    for idx, proj in enumerate(projects):
        date_loc_parts = []
        if proj.get("start") or proj.get("end"):
            date_loc_parts.append(format_date_range(proj.get("start", ""), proj.get("end", "")))
        if proj.get("location"):
            date_loc_parts.append(proj["location"])
        right_text = "  |  ".join(date_loc_parts)

        # ── Project name + date ───────────────────────────────────────────
        p_name = _paragraph_with_tab(
            doc,
            left_text=proj.get("name", ""),
            right_text=right_text,
            left_bold=True,
            left_color=COMPANY_COLOR,
            font_size=COMPANY_FONT_SIZE,
        )
        _set_para_spacing(p_name, space_before=Pt(2), space_after=Pt(0))

        # ── Tech stack sub-line ───────────────────────────────────────────
        if proj.get("technologies"):
            p_tech = doc.add_paragraph()
            r_tech = p_tech.add_run(proj["technologies"])
            _set_font(r_tech, META_FONT_SIZE, italic=True, color=META_COLOR)
            _set_para_spacing(p_tech, space_before=Pt(0),
                              space_after=SPACING["after_entry_header"])

        # ── Bullets ───────────────────────────────────────────────────────
        bullets = format_bullets(proj.get("bullets", []))
        for b_idx, bullet in enumerate(bullets):
            p_b = doc.add_paragraph(style="List Bullet")
            p_b.paragraph_format.left_indent = Cm(0.4)
            p_b.paragraph_format.first_line_indent = Cm(-0.4)
            r_b = p_b.add_run(bullet)
            _set_font(r_b, BULLET_FONT_SIZE, color=BULLET_COLOR)
            is_last = b_idx == len(bullets) - 1 and idx == len(projects) - 1
            after = SPACING["after_last_bullet"] if is_last else SPACING["after_bullet"]
            _set_para_spacing(p_b, space_before=Pt(0), space_after=after)


def add_skills(doc: Document, skills: dict):
    """
    Render grouped skills as a clean two-column table (Category | Values).
    No table borders — purely visual grouping.
    """
    normalized = normalize_skills(skills)
    table = doc.add_table(rows=0, cols=2)
    table.style = "Table Grid"

    # Remove all borders from the table
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else OxmlElement("w:tblPr")
    tblBorders = OxmlElement("w:tblBorders")
    for border_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = OxmlElement(f"w:{border_name}")
        border.set(qn("w:val"), "none")
        border.set(qn("w:sz"), "0")
        border.set(qn("w:space"), "0")
        border.set(qn("w:color"), "auto")
        tblBorders.append(border)
    tblPr.append(tblBorders)

    # Column widths: label ~2.8cm, values fill rest
    col_widths = [Cm(2.6), Cm(13.8)]

    for category, items in normalized.items():
        row = table.add_row()

        # Set column width
        for c_idx, cell in enumerate(row.cells):
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(int(col_widths[c_idx].pt * 20)))
            tcW.set(qn("w:type"), "dxa")
            tcPr.append(tcW)

        # Label cell
        cell_label = row.cells[0]
        p_label = cell_label.paragraphs[0]
        r_label = p_label.add_run(category)
        _set_font(r_label, SKILL_LABEL_SIZE, bold=SKILL_LABEL_BOLD, color=BODY_COLOR)
        _set_para_spacing(p_label, space_before=Pt(0),
                          space_after=SPACING["after_skill_row"])

        # Values cell
        cell_val = row.cells[1]
        p_val = cell_val.paragraphs[0]
        r_val = p_val.add_run(", ".join(items))
        _set_font(r_val, SKILL_VALUE_SIZE, color=BODY_COLOR)
        _set_para_spacing(p_val, space_before=Pt(0),
                          space_after=SPACING["after_skill_row"])


def add_education(doc: Document, education: List[dict]):
    """Render education entries with institution, degree, location, date."""
    for edu in education:
        date_str = format_date_range(edu.get("start", ""), edu.get("end", ""))
        right_text = f"{date_str}  |  {edu.get('location', '')}"

        p_inst = _paragraph_with_tab(
            doc,
            left_text=edu.get("institution", ""),
            right_text=right_text,
            left_bold=True,
            left_color=COMPANY_COLOR,
            font_size=COMPANY_FONT_SIZE,
        )
        _set_para_spacing(p_inst, space_before=Pt(2), space_after=Pt(0))

        p_degree = doc.add_paragraph()
        r_degree = p_degree.add_run(edu.get("degree", ""))
        _set_font(r_degree, ROLE_FONT_SIZE, italic=True, color=ROLE_COLOR)
        _set_para_spacing(p_degree, space_before=Pt(0), space_after=Pt(1))

        if edu.get("details"):
            p_det = doc.add_paragraph()
            r_det = p_det.add_run(edu["details"])
            _set_font(r_det, META_FONT_SIZE, color=META_COLOR)
            _set_para_spacing(p_det, space_before=Pt(0), space_after=Pt(3))


def add_certifications(doc: Document, certifications: List[str]):
    """Render certifications as a compact bulleted list."""
    for cert in certifications:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.left_indent = Cm(0.4)
        p.paragraph_format.first_line_indent = Cm(-0.4)
        r = p.add_run(clean_text(cert))
        _set_font(r, CERT_FONT_SIZE, color=BODY_COLOR)
        _set_para_spacing(p, space_before=Pt(0), space_after=SPACING["after_cert"])


# ---------------------------------------------------------------------------
# Orchestrator
# ---------------------------------------------------------------------------

def build_document(data: dict, role: Optional[str] = None) -> Document:
    """
    Build and return the complete CV Document object.

    Args:
        data: Parsed resume dict (see sample_input.json)
        role: Optional target role string for keyword injection
              e.g. "AI Engineer", "Backend Engineer"
    """
    doc = Document()
    _set_page_margins(doc)

    # Remove default paragraph style spacing
    doc.styles["Normal"].paragraph_format.space_before = Pt(0)
    doc.styles["Normal"].paragraph_format.space_after  = Pt(0)

    # Inject ATS keywords into summary if --role is supplied
    summary_text = data.get("summary", "")
    if role:
        from formatter import get_role_keywords
        kws = get_role_keywords(role)
        summary_text = inject_keywords_into_summary(summary_text, kws)

    # ── Header ─────────────────────────────────────────────────────────────
    format_header(doc, data)

    # ── Sections in defined order ──────────────────────────────────────────
    for section_key in SECTION_ORDER:
        label = SECTION_LABELS[section_key]

        if section_key == "summary" and summary_text:
            add_section(doc, label)
            add_summary(doc, summary_text)

        elif section_key == "experience" and data.get("experience"):
            add_section(doc, label)
            add_experience(doc, data["experience"])

        elif section_key == "projects" and data.get("projects"):
            add_section(doc, label)
            add_projects(doc, data["projects"])

        elif section_key == "skills" and data.get("skills"):
            add_section(doc, label)
            add_skills(doc, data["skills"])

        elif section_key == "education" and data.get("education"):
            add_section(doc, label)
            add_education(doc, data["education"])

        elif section_key == "certifications" and data.get("certifications"):
            add_section(doc, label)
            add_certifications(doc, data["certifications"])

    return doc
