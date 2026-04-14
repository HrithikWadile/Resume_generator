"""
templates.py
------------
Centralised style definitions for the ATS-friendly Germany CV.

All measurements use python-docx units:
  Pt  → font size / spacing
  Cm, Inches → page margins / indents
"""

from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH


# ---------------------------------------------------------------------------
# Page layout
# ---------------------------------------------------------------------------

PAGE_MARGINS = {
    "top":    Cm(1.4),
    "bottom": Cm(1.4),
    "left":   Cm(1.8),
    "right":  Cm(1.8),
}

# ---------------------------------------------------------------------------
# Typography
# ---------------------------------------------------------------------------

FONT_FAMILY = "Calibri"          # Clean, widely-supported, ATS-safe

NAME_FONT_SIZE      = Pt(22)
NAME_FONT_BOLD      = True
NAME_COLOR          = RGBColor(0x1A, 0x1A, 0x2E)   # Near-black deep navy

LOCATION_FONT_SIZE  = Pt(10)
LOCATION_COLOR      = RGBColor(0x55, 0x55, 0x55)   # Mid-grey

CONTACT_FONT_SIZE   = Pt(9)
CONTACT_COLOR       = RGBColor(0x33, 0x33, 0x33)

SECTION_FONT_SIZE   = Pt(10.5)
SECTION_FONT_BOLD   = True
SECTION_COLOR       = RGBColor(0x1B, 0x4F, 0x72)   # Professional dark blue
SECTION_BORDER_COLOR = RGBColor(0x1B, 0x4F, 0x72)

COMPANY_FONT_SIZE   = Pt(10)
COMPANY_FONT_BOLD   = True
COMPANY_COLOR       = RGBColor(0x1B, 0x4F, 0x72)   # Match section color

ROLE_FONT_SIZE      = Pt(9.5)
ROLE_FONT_ITALIC    = True
ROLE_COLOR          = RGBColor(0x44, 0x44, 0x44)

META_FONT_SIZE      = Pt(8.5)     # dates, locations
META_COLOR          = RGBColor(0x66, 0x66, 0x66)

BULLET_FONT_SIZE    = Pt(9.5)
BULLET_COLOR        = RGBColor(0x1A, 0x1A, 0x1A)

BODY_FONT_SIZE      = Pt(9.5)
BODY_COLOR          = RGBColor(0x1A, 0x1A, 0x1A)

SKILL_LABEL_BOLD    = True
SKILL_LABEL_SIZE    = Pt(9.5)
SKILL_VALUE_SIZE    = Pt(9.5)

CERT_FONT_SIZE      = Pt(9.5)

# ---------------------------------------------------------------------------
# Spacing (paragraph space before/after in Pt)
# ---------------------------------------------------------------------------

SPACING = {
    "after_name":        Pt(1),
    "after_location":    Pt(3),
    "after_contact":     Pt(6),
    "after_workauth":    Pt(2),
    "before_section":    Pt(7),
    "after_section":     Pt(2),
    "after_entry_header":Pt(1),
    "after_bullet":      Pt(1),
    "after_last_bullet": Pt(3),
    "after_summary":     Pt(4),
    "after_skill_row":   Pt(1.5),
    "after_cert":        Pt(1),
}

LINE_SPACING = 1.08    # Multiple line spacing factor

# ---------------------------------------------------------------------------
# Section order (controls render sequence)
# ---------------------------------------------------------------------------

SECTION_ORDER = [
    "summary",
    "experience",
    "projects",
    "skills",
    "education",
    "certifications",
]

SECTION_LABELS = {
    "summary":        "SUMMARY",
    "experience":     "EXPERIENCE",
    "projects":       "PROJECTS",
    "skills":         "SKILLS",
    "education":      "EDUCATION",
    "certifications": "CERTIFICATIONS",
}
