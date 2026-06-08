
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy
import os

doc = Document()

# ─────────────────────────────────────────────
# PAGE SETUP – A4, standard margins
# ─────────────────────────────────────────────
section = doc.sections[0]
section.page_height = Cm(29.7)
section.page_width  = Cm(21.0)
section.left_margin   = Cm(3.0)
section.right_margin  = Cm(2.5)
section.top_margin    = Cm(2.5)
section.bottom_margin = Cm(2.5)


# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────
def set_font(run, name="Times New Roman", size=12, bold=False, italic=False, color=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold      = bold
    run.italic    = italic
    if color:
        run.font.color.rgb = RGBColor(*color)

def para(doc, text="", align=WD_ALIGN_PARAGRAPH.LEFT, size=12,
         bold=False, italic=False, space_before=0, space_after=6,
         font="Times New Roman", color=None, line_spacing=None):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after  = Pt(space_after)
    if line_spacing:
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(line_spacing)
    if text:
        run = p.add_run(text)
        set_font(run, font, size, bold, italic, color)
    return p

def heading(doc, text, level=1, size=14, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT,
            space_before=12, space_after=6):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after  = Pt(space_after)
    run = p.add_run(text)
    set_font(run, "Times New Roman", size, bold)
    return p

def page_break(doc):
    p = doc.add_paragraph()
    run = p.add_run()
    run.add_break(docx_break_type())

def docx_break_type():
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    br = OxmlElement('w:br')
    br.set(qn('w:type'), 'page')
    return br

def add_page_break(doc):
    p = doc.add_paragraph()
    run = p.add_run()
    br = OxmlElement('w:br')
    br.set(qn('w:type'), 'page')
    run._r.append(br)

def body_para(doc, text, space_after=8, justified=True):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if justified else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(space_after)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    run = p.add_run(text)
    set_font(run, "Times New Roman", 12)
    return p

def chapter_title(doc, chap_num, chap_name):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(4)
    r = p.add_run(f"CHAPTER {chap_num}")
    set_font(r, "Times New Roman", 14, bold=True)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after  = Pt(14)
    r2 = p2.add_run(chap_name.upper())
    set_font(r2, "Times New Roman", 14, bold=True)

def section_heading(doc, text, space_before=10):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(4)
    r = p.add_run(text)
    set_font(r, "Times New Roman", 13, bold=True)
    return p

def sub_heading(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after  = Pt(3)
    r = p.add_run(text)
    set_font(r, "Times New Roman", 12, bold=True)
    return p

def bullet_para(doc, text):
    p = doc.add_paragraph(style='List Bullet')
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(3)
    run = p.add_run(text)
    set_font(run, "Times New Roman", 12)
    return p

def figure_caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(10)
    r = p.add_run(text)
    set_font(r, "Times New Roman", 11, italic=True)

def add_horizontal_rule(doc):
    """Insert a thin horizontal line across the text area."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '000000')
    pBdr.append(bottom)
    pPr.append(pBdr)

def add_image_placeholder(doc, caption, width=5.5):
    """Reserve blank vertical space for a figure/screenshot, then add caption."""
    para(doc, "", space_after=80)   # blank space – insert your screenshot here
    figure_caption(doc, caption)

def set_table_border(table):
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else OxmlElement('w:tblPr')
    tblBorders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement(f'w:{edge}')
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), '4')
        el.set(qn('w:color'), '999999')
        tblBorders.append(el)
    tblPr.append(tblBorders)


# ══════════════════════════════════════════════════════════════════════════════
# 1. COVER PAGE
# ══════════════════════════════════════════════════════════════════════════════
def add_cover(doc):
    para(doc, "", space_after=10)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Smart Lost and Found Management System")
    set_font(r, "Times New Roman", 18, bold=True)
    p.paragraph_format.space_after = Pt(4)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = p2.add_run("A Database Management System Mini Project")
    set_font(r2, "Times New Roman", 14, bold=True)
    p2.paragraph_format.space_after = Pt(24)

    para(doc, "Project Report Submitted", align=WD_ALIGN_PARAGRAPH.CENTER, size=12, space_after=2)
    para(doc, "by", align=WD_ALIGN_PARAGRAPH.CENTER, size=12, space_after=12)

    # Student table
    tbl = doc.add_table(rows=4, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = ["Name", "USN"]
    students = [
        ("Mohammed Ajmal",  "NNM24IS127"),
        ("Mohammed Shiyad", "NNM24IS128"),
        ("Pradyumna",       "NNM24IS154"),
    ]
    for i, h in enumerate(hdr):
        cell = tbl.cell(0, i)
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = cell.paragraphs[0].add_run(h)
        set_font(r, "Times New Roman", 12, bold=True)
    for row_idx, (name, usn) in enumerate(students, start=1):
        for col_idx, val in enumerate([name, usn]):
            cell = tbl.cell(row_idx, col_idx)
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = cell.paragraphs[0].add_run(val)
            set_font(r, "Times New Roman", 12)
    set_table_border(tbl)

    para(doc, "", space_after=14)
    para(doc, "Under the guidance of", align=WD_ALIGN_PARAGRAPH.CENTER, size=12, space_after=2)
    para(doc, "Mr. PRASHANTH KUMAR", align=WD_ALIGN_PARAGRAPH.CENTER, size=13, bold=True, space_after=2)
    para(doc, "Asst. Professor Gd.II", align=WD_ALIGN_PARAGRAPH.CENTER, size=12, space_after=20)

    para(doc, "Department of Information Science and Engineering",
         align=WD_ALIGN_PARAGRAPH.CENTER, size=12, bold=True, space_after=2)
    para(doc, "NMAM Institute of Technology, Nitte",
         align=WD_ALIGN_PARAGRAPH.CENTER, size=12, bold=True, space_after=14)
    para(doc, "2025 – 2026", align=WD_ALIGN_PARAGRAPH.CENTER, size=12, space_after=10)
    para(doc, "In partial fulfillment of the requirements for the award of the Degree of",
         align=WD_ALIGN_PARAGRAPH.CENTER, size=11, space_after=2)
    para(doc, "Bachelor of Engineering in Information Science and Engineering",
         align=WD_ALIGN_PARAGRAPH.CENTER, size=11, bold=True, space_after=2)
    para(doc, "Department of Information Science & Engineering",
         align=WD_ALIGN_PARAGRAPH.CENTER, size=11, space_after=2)
    para(doc, "NMAM Institute of Technology, Nitte – 574110",
         align=WD_ALIGN_PARAGRAPH.CENTER, size=11, space_after=2)
    para(doc, "(Affiliated to NITTE (Deemed to be University) Mangalore)",
         align=WD_ALIGN_PARAGRAPH.CENTER, size=11, space_after=0)

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# 2. CERTIFICATES
# ══════════════════════════════════════════════════════════════════════════════
def add_certificate(doc, student_name, usn, project_title):
    para(doc, "", space_after=6)

    # ── Department header only (matching reference) ─────────────────────────
    para(doc, "DEPARTMENT OF INFORMATION SCIENCE AND ENGINEERING",
         align=WD_ALIGN_PARAGRAPH.CENTER, size=13, bold=True, space_after=16)

    # ── Certificate Title ───────────────────────────────────────────────────
    heading(doc, "CERTIFICATE", level=1, size=16, align=WD_ALIGN_PARAGRAPH.CENTER,
            space_before=0, space_after=14)

    # ── "Certified that the project work entitled" (italic, centered) ───────
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run("Certified that the project work entitled")
    set_font(r, "Times New Roman", 12, italic=True)

    # ── Project title (bold, centered) ─────────────────────────────────────
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(f'\u201c{project_title}\u201d')
    set_font(r, "Times New Roman", 13, bold=True)

    # ── "is a Bonafide work carried out by" (italic, centered) ─────────────
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run("is a Bonafide work carried out by")
    set_font(r, "Times New Roman", 12, italic=True)

    # ── Student name + USN (bold, large) ───────────────────────────────────
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(10)
    r = p.add_run(f"{student_name} ({usn})")
    set_font(r, "Times New Roman", 14, bold=True)

    # ── "in partial fulfilment..." (italic, centered) ──────────────────────
    def cert_italic(text, space_after=4):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after  = Pt(space_after)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        r = p.add_run(text)
        set_font(r, "Times New Roman", 12, italic=True)

    cert_italic("in partial fulfilment of the requirements for the award of")

    # ── "Bachelor of Engineering..." (bold italic, centered) ───────────────
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(2)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    r = p.add_run("Bachelor of Engineering Degree in Information Science and Engineering")
    set_font(r, "Times New Roman", 12, bold=True, italic=True)

    # ── "prescribed by NITTE..." (bold italic, centered) ───────────────────
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(10)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    r = p.add_run(
        "prescribed by NITTE (Deemed to be University), Mangalore "
        "during the year 2025-2026."
    )
    set_font(r, "Times New Roman", 12, bold=True, italic=True)

    # ── Correction + Approval paragraphs (italic, centered) ────────────────
    cert_italic(
        "It is certified that all corrections/suggestions indicated for Internal "
        "Assessment have been incorporated in the report deposited in the "
        "departmental library."
    )
    cert_italic(
        "The project report has been approved as it satisfies the academic "
        "requirements in respect of the project work prescribed for the "
        "Bachelor of Engineering Degree.",
        space_after=30
    )

    # ── Signature (Faculty Guide only) ─────────────────────────────────────
    para(doc, "", space_after=6)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("_" * 28)
    set_font(r, "Times New Roman", 11)
    p.paragraph_format.space_after = Pt(2)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("(Signature of the Faculty Guide)")
    set_font(r, "Times New Roman", 11, bold=True)
    p.paragraph_format.space_after = Pt(2)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("Name: Mr. Prashanth Kumar")
    set_font(r, "Times New Roman", 11)
    p.paragraph_format.space_after = Pt(2)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("Designation: Asst. Professor Gd.II, Dept. of ISE")
    set_font(r, "Times New Roman", 11)
    p.paragraph_format.space_after = Pt(2)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("NMAM Institute of Technology, Nitte \u2013 574110")
    set_font(r, "Times New Roman", 11)
    p.paragraph_format.space_after = Pt(0)

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# 3. ACKNOWLEDGEMENT
# ══════════════════════════════════════════════════════════════════════════════
def add_acknowledgement(doc):
    heading(doc, "ACKNOWLEDGEMENT", level=1, size=16, align=WD_ALIGN_PARAGRAPH.CENTER,
            space_before=0, space_after=14)

    body_para(doc,
        "Any achievement, be it scholastic or otherwise, does not depend solely on individual "
        "effort but also on the guidance, encouragement, and cooperation of mentors, elders, "
        "and friends. A number of personalities, in their own capacities, have helped us in "
        "carrying out this mini-project work. We would like to take this opportunity to thank them all."
    )
    body_para(doc,
        "First and foremost, we would like to thank Dr. Niranjan N. Chiplunkar, Principal, "
        "NMAMIT, Nitte, for his moral support towards completing our mini-project work."
    )
    body_para(doc,
        "We would like to thank Dr. Ashwini B, Head of the Department of Information Science "
        "& Engineering, NMAMIT, Nitte, for her valuable suggestions and expert advice."
    )
    body_para(doc,
        "We deeply express our sincere gratitude to our guide Mr. Prashanth Kumar "
        "(Asst. Professor Gd.II) for his able guidance, constant encouragement, and assistance "
        "throughout this project."
    )
    body_para(doc,
        "We thank our parents and all the faculty members of the Department of Information "
        "Science & Engineering for their constant support and encouragement."
    )
    body_para(doc,
        "Last, but not the least, we would like to thank our peers and friends who provided "
        "us with valuable suggestions to improve our mini project."
    )

    para(doc, "", space_after=20)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run(
        "Mohammed Ajmal (NNM24IS127)\n"
        "Mohammed Shiyad (NNM24IS128)\n"
        "Pradyumna (NNM24IS154)"
    )
    set_font(r, "Times New Roman", 12, bold=True)

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# 4. ABSTRACT
# ══════════════════════════════════════════════════════════════════════════════
def add_abstract(doc):
    heading(doc, "ABSTRACT", level=1, size=16, align=WD_ALIGN_PARAGRAPH.CENTER,
            space_before=0, space_after=14)

    body_para(doc,
        "The Smart Lost and Found Management System is a web-based application designed to "
        "streamline the process of reporting, tracking, and recovering lost and found items "
        "within a college campus environment. The system provides an efficient digital platform "
        "that replaces traditional manual methods of handling lost property, ensuring faster "
        "reunification of lost items with their rightful owners."
    )
    body_para(doc,
        "The application allows students and staff to report lost or found items, browse "
        "listings, and submit claim requests through an intuitive user interface. An "
        "administrative panel provides authorized personnel with the ability to oversee all "
        "reports, manage claim approvals or rejections, and maintain oversight of the entire "
        "lost-and-found workflow. The system incorporates smart matching suggestions that "
        "help correlate lost item reports with found item reports based on category, location, "
        "and description."
    )
    body_para(doc,
        "Built using React.js on the frontend and backed by a MySQL relational database, the "
        "system ensures data integrity through well-defined entity relationships, primary and "
        "foreign key constraints, and status-driven workflows. The database schema encompasses "
        "five core entities: User, Category, Lost Item, Found Item, and Claim Request, each "
        "maintaining structured and normalized data. The system demonstrates practical "
        "application of Database Management System (DBMS) concepts including normalization, "
        "relational mapping, indexing, and transaction management."
    )
    body_para(doc,
        "Overall, the Smart Lost and Found Management System offers a reliable, scalable, "
        "and user-friendly solution that effectively bridges the gap between item finders and "
        "owners, reducing the time and effort involved in recovering lost belongings on campus."
    )

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# 5. TABLE OF CONTENTS
# ══════════════════════════════════════════════════════════════════════════════
def add_toc(doc):
    heading(doc, "TABLE OF CONTENTS", level=1, size=16, align=WD_ALIGN_PARAGRAPH.CENTER,
            space_before=0, space_after=14)

    toc_entries = [
        ("Chapter No.", "Contents",                         "Page No."),
        ("",           "Abstract",                          "i"),
        ("",           "Acknowledgement",                   "ii"),
        ("",           "List of Figures",                   "iii"),
        ("1",          "Introduction",                      "1"),
        ("2",          "System Architecture & Technology Stack", "4"),
        ("2.1",        "System Architecture Diagram",       "4"),
        ("2.2",        "Technology Stack",                  "6"),
        ("3",          "Implementation",                    "8"),
        ("3.1",        "Tables Used",                       "8"),
        ("3.2",        "ER Diagram",                        "11"),
        ("3.3",        "Functionality",                     "13"),
        ("3.4",        "User Side Interface Screens",       "16"),
        ("3.5",        "Admin Side Interface Screens",      "22"),
        ("4",          "Conclusion",                        "25"),
        ("5",          "References",                        "27"),
    ]

    tbl = doc.add_table(rows=len(toc_entries), cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_border(tbl)

    for row_idx, (chap, content, page) in enumerate(toc_entries):
        is_header = (row_idx == 0)
        for col_idx, val in enumerate([chap, content, page]):
            cell = tbl.cell(row_idx, col_idx)
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = cell.paragraphs[0].add_run(val)
            set_font(r, "Times New Roman", 12, bold=is_header)

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# LIST OF FIGURES
# ══════════════════════════════════════════════════════════════════════════════
def add_list_of_figures(doc):
    heading(doc, "LIST OF FIGURES", level=1, size=16, align=WD_ALIGN_PARAGRAPH.CENTER,
            space_before=0, space_after=14)

    figures = [
        ("Figure 2.1", "System Architecture Diagram",          "5"),
        ("Figure 3.1", "Tables Used in smart_lost_found DB",   "9"),
        ("Figure 3.2", "ER Diagram",                           "12"),
        ("Figure 3.3", "User Dashboard",                       "17"),
        ("Figure 3.4", "Report Lost Item Screen",              "18"),
        ("Figure 3.5", "Report Found Item Screen",             "19"),
        ("Figure 3.6", "Search Items Screen",                  "20"),
        ("Figure 3.7", "Claim History Screen",                 "21"),
        ("Figure 3.8", "Admin Dashboard",                      "22"),
        ("Figure 3.9", "Manage Claims – Admin Screen",         "23"),
    ]

    tbl = doc.add_table(rows=len(figures)+1, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_border(tbl)

    for col_idx, h in enumerate(["Figure No.", "Figure Title", "Page No."]):
        cell = tbl.cell(0, col_idx)
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = cell.paragraphs[0].add_run(h)
        set_font(r, "Times New Roman", 12, bold=True)

    for row_idx, (fig, title, pg) in enumerate(figures, start=1):
        for col_idx, val in enumerate([fig, title, pg]):
            cell = tbl.cell(row_idx, col_idx)
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = cell.paragraphs[0].add_run(val)
            set_font(r, "Times New Roman", 12)

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER 1 – INTRODUCTION
# ══════════════════════════════════════════════════════════════════════════════
def add_chapter1(doc):
    chapter_title(doc, 1, "Introduction")

    section_heading(doc, "1.1 Overview")
    body_para(doc,
        "In any educational institution, the loss of personal belongings such as mobile "
        "phones, laptops, identity cards, bags, and books is a frequent and challenging "
        "problem. Traditional methods of handling lost and found items — such as physical "
        "registers, notice boards, or word-of-mouth — are slow, unreliable, and often lead "
        "to permanent loss of property. With the increasing dependence on digital platforms "
        "for daily activities, there exists a need for a systematic, technology-driven "
        "approach to managing lost and found items on campus."
    )
    body_para(doc,
        "The Smart Lost and Found Management System is a web-based application developed to "
        "digitize and automate the process of reporting, tracking, and recovering lost and "
        "found items within a college campus. It provides a centralized platform where "
        "students and staff can report lost or found items, search through existing reports, "
        "and submit formal claim requests. Administrators are given a dedicated panel to "
        "monitor all activity and approve or reject claims efficiently."
    )

    section_heading(doc, "1.2 Problem Statement")
    body_para(doc,
        "The existing manual process of handling lost and found items in college campuses "
        "suffers from several drawbacks: lack of a centralized record-keeping system, "
        "absence of notification mechanisms, inability to match lost item reports with found "
        "item reports, and limited accessibility. Items that are turned in to an office often "
        "remain unclaimed because owners are unaware of their recovery, while finders struggle "
        "to locate the right authority to hand over items."
    )
    body_para(doc,
        "This project aims to solve these problems by providing a structured digital solution "
        "where all lost and found information is stored in a relational database, enabling "
        "transparent tracking, efficient matching, and proper claim management under "
        "administrative supervision."
    )

    section_heading(doc, "1.3 Objectives")
    objectives = [
        "To develop a web-based platform for reporting and tracking lost and found items on campus.",
        "To implement a user-friendly interface that allows students and staff to submit and browse reports.",
        "To design a relational database schema that ensures data integrity and efficient query handling.",
        "To provide an admin panel for managing, reviewing, and resolving claim requests.",
        "To incorporate a smart suggestion/matching feature that correlates lost and found reports by category and location.",
        "To implement role-based access for users (student/staff) and administrators.",
        "To maintain an activity timeline and claim history for auditing and transparency.",
    ]
    for obj in objectives:
        bullet_para(doc, obj)

    section_heading(doc, "1.4 Scope of the Project")
    body_para(doc,
        "The scope of the Smart Lost and Found Management System covers the following areas:"
    )
    scope_items = [
        "Reporting of lost items with details such as item name, category, colour, description, date, and location lost.",
        "Reporting of found items with similar descriptive attributes and the option to add photographic evidence.",
        "A category-based classification system (Electronics, Documents, Bags, Books, Keys, Accessories, Clothing, Other).",
        "A structured claim request workflow where users can claim found items by linking to their lost item report and providing proof of ownership.",
        "Admin control over claim approvals, rejections, and status changes.",
        "Persistent storage of all data using a MySQL relational database with proper constraints, indexes, and referential integrity.",
        "A responsive web interface built using React.js and Tailwind CSS accessible on both desktop and mobile browsers.",
    ]
    for item in scope_items:
        bullet_para(doc, item)

    section_heading(doc, "1.5 Existing System vs. Proposed System")

    comparison = [
        ("Feature", "Existing System", "Proposed System"),
        ("Reporting Method",     "Manual / Physical Register",    "Online Digital Form"),
        ("Accessibility",        "Limited to office hours",       "24/7 via Web Browser"),
        ("Search & Browse",      "Not Available",                 "Full Search & Filter"),
        ("Item Matching",        "Manual / Ad-hoc",               "Smart Suggestion Engine"),
        ("Claim Process",        "Informal / Verbal",             "Structured Claim Request"),
        ("Admin Oversight",      "No central dashboard",          "Dedicated Admin Panel"),
        ("Data Integrity",       "Prone to human error",          "Database Constraints"),
        ("Notification",         "Not Available",                 "Status Tracking & History"),
    ]
    tbl = doc.add_table(rows=len(comparison), cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_border(tbl)

    for row_idx, row_data in enumerate(comparison):
        is_header = (row_idx == 0)
        for col_idx, val in enumerate(row_data):
            cell = tbl.cell(row_idx, col_idx)
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = cell.paragraphs[0].add_run(val)
            set_font(r, "Times New Roman", 11, bold=is_header)

    doc.add_paragraph()

    section_heading(doc, "1.6 Methodology")
    body_para(doc,
        "The development of this system followed a structured approach. First, the "
        "requirements were gathered through analysis of common problems faced in college "
        "campus environments. Based on the requirements, the database schema was designed "
        "with normalized tables and appropriate foreign key relationships. The frontend "
        "interface was then developed using React.js with Tailwind CSS to ensure a clean, "
        "responsive design. The application integrates with the MySQL database through a "
        "defined schema, and features such as item reporting, claim requests, and admin "
        "management were implemented and tested iteratively."
    )
    body_para(doc,
        "The system follows a client-server architectural pattern with a clear separation "
        "between the presentation layer (React frontend), data layer (MySQL database), and "
        "business logic layer (API and application services). This modular approach ensures "
        "the system is maintainable, scalable, and suitable for future enhancements."
    )

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER 2 – SYSTEM ARCHITECTURE & TECHNOLOGY STACK
# ══════════════════════════════════════════════════════════════════════════════
def add_chapter2(doc):
    chapter_title(doc, 2, "System Architecture and Technology Stack")

    section_heading(doc, "2.1 System Architecture Diagram")
    body_para(doc,
        "The Smart Lost and Found Management System follows a multi-layered architecture "
        "that clearly separates the client, application, and data layers to ensure "
        "scalability, modularity, and maintainability. The architecture comprises three "
        "primary layers:"
    )

    sub_heading(doc, "Client Layer (Presentation Layer)")
    body_para(doc,
        "The client layer consists of the web-based frontend application built using "
        "React.js. Users interact with the system through this layer via a responsive "
        "browser interface. It includes the User Dashboard, Admin Dashboard, item reporting "
        "forms, search interface, and claim management screens. The interface is styled "
        "using Tailwind CSS and uses React Router for client-side navigation."
    )

    sub_heading(doc, "Application Layer (Business Logic Layer)")
    body_para(doc,
        "The application layer manages all business logic including user authentication, "
        "item report management, claim request processing, admin review workflows, and "
        "smart suggestion/matching of lost and found items. This layer enforces role-based "
        "access control, distinguishing between regular users (students/staff) and "
        "administrators. Data persistence is managed via the database layer."
    )

    sub_heading(doc, "Data Layer (Database Layer)")
    body_para(doc,
        "The data layer uses a MySQL relational database to store all persistent information. "
        "It maintains structured records of users, categories, lost items, found items, and "
        "claim requests with proper primary key and foreign key constraints. The database "
        "ensures data integrity, referential consistency, and supports efficient data "
        "retrieval through indexed columns."
    )

    add_image_placeholder(doc, "Figure 2.1 System Architecture Diagram")

    body_para(doc,
        "The system architecture ensures that each layer communicates through well-defined "
        "interfaces. The presentation layer sends user actions to the application layer, "
        "which validates and processes requests before reading from or writing to the "
        "database layer. This separation of concerns allows independent development, "
        "testing, and scaling of each layer."
    )

    section_heading(doc, "2.2 Technology Stack")
    body_para(doc,
        "The project utilizes a modern, open-source technology stack chosen for its "
        "performance, community support, and suitability for web-based database-driven "
        "applications."
    )

    sub_heading(doc, "Frontend:")
    body_para(doc,
        "The frontend is developed using React.js (v19), a declarative JavaScript library "
        "for building interactive user interfaces. React's component-based architecture "
        "enables reusable UI components for dashboards, forms, tables, and modals. Vite "
        "is used as the build tool for fast development server startup and optimized "
        "production bundles. Tailwind CSS (v3) provides utility-first styling for a "
        "consistent, responsive layout. React Router DOM (v7) handles client-side routing "
        "between pages without full page reloads. The Lucide React icon library provides "
        "clean, accessible icons throughout the interface."
    )

    sub_heading(doc, "Database:")
    body_para(doc,
        "MySQL is used as the relational database management system. It stores all "
        "structured data including user accounts, item categories, lost item reports, "
        "found item reports, and claim requests. The database schema uses InnoDB storage "
        "engine for full ACID compliance and foreign key support. Indexes are defined on "
        "frequently queried columns (status, date, category) to optimize search performance."
    )

    sub_heading(doc, "Development Tools:")
    tools = [
        "Visual Studio Code – Primary code editor.",
        "Git – Version control system.",
        "MySQL Workbench – Database design and management.",
        "Vite Dev Server – Local development with hot-module replacement.",
        "Node.js & npm – JavaScript runtime and package management.",
    ]
    for t in tools:
        bullet_para(doc, t)

    # Tech Stack summary table
    doc.add_paragraph()
    tech_tbl_data = [
        ("Layer",        "Technology",          "Version"),
        ("Frontend UI",  "React.js",            "v19.x"),
        ("Routing",      "React Router DOM",    "v7.x"),
        ("Styling",      "Tailwind CSS",        "v3.x"),
        ("Build Tool",   "Vite",                "v8.x"),
        ("Icons",        "Lucide React",        "v1.x"),
        ("Database",     "MySQL",               "v8.x"),
        ("Editor",       "VS Code",             "Latest"),
    ]
    tbl = doc.add_table(rows=len(tech_tbl_data), cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_border(tbl)
    for row_idx, row_data in enumerate(tech_tbl_data):
        is_header = (row_idx == 0)
        for col_idx, val in enumerate(row_data):
            cell = tbl.cell(row_idx, col_idx)
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = cell.paragraphs[0].add_run(val)
            set_font(r, "Times New Roman", 11, bold=is_header)
    doc.add_paragraph()

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER 3 – IMPLEMENTATION
# ══════════════════════════════════════════════════════════════════════════════
def add_chapter3(doc):
    chapter_title(doc, 3, "Implementation")

    # ── 3.1 Tables Used ──────────────────────────────────────────────────────
    section_heading(doc, "3.1 Tables Used")

    add_image_placeholder(doc, "Figure 3.1 Tables used in smart_lost_found_management database")

    body_para(doc,
        "The Smart Lost and Found Management System database, named "
        "'smart_lost_found_management', consists of five core relational tables. "
        "Each table is designed following normalization principles to eliminate redundancy "
        "and maintain data integrity. The tables and their descriptions are as follows:"
    )

    tables_info = [
        ("user",
         "Stores all registered user information including user_id (PK), full_name, email "
         "(unique), phone (unique), password_hash, role (student/staff/admin), "
         "account_status (active/inactive/blocked), created_at, and updated_at. "
         "Role-based access control is enforced through the role column."),

        ("category",
         "Stores item categories used to classify both lost and found items. Fields include "
         "category_id (PK), category_name (unique), category_status (active/inactive), and "
         "created_at. Default categories include Electronics, Documents, Bags, Books, Keys, "
         "Accessories, Clothing, and Other."),

        ("lost_item",
         "Records details of items reported as lost. Fields include lost_item_id (PK), "
         "reported_by_user_id (FK → user), category_id (FK → category), item_name, "
         "description, location_lost, date_lost, image_url, status "
         "(open/matched/claimed/closed), created_at, and updated_at. Indexed on status, "
         "date_lost, and category_id for efficient filtering."),

        ("found_item",
         "Records details of items reported as found. Fields include found_item_id (PK), "
         "reported_by_user_id (FK → user), category_id (FK → category), item_name, "
         "description, location_found, date_found, image_url, status "
         "(available/matched/returned/closed), created_at, and updated_at. Indexed on "
         "status, date_found, and category_id."),

        ("claim_request",
         "Manages claim requests submitted by users for found items. Fields include "
         "claim_request_id (PK), found_item_id (FK → found_item), lost_item_id "
         "(FK → lost_item, nullable), claimant_user_id (FK → user), proof_details, "
         "status (pending/approved/rejected/cancelled), requested_at, reviewed_at, and "
         "reviewed_by_user_id (FK → user, nullable). A unique constraint prevents duplicate "
         "claims on the same found item by the same user."),
    ]

    for tname, tdesc in tables_info:
        sub_heading(doc, f"Table: {tname}")
        body_para(doc, tdesc)

    # ── 3.2 ER Diagram ───────────────────────────────────────────────────────
    section_heading(doc, "3.2 ER Diagram")

    add_image_placeholder(doc, "Figure 3.2 ER Diagram of smart_lost_found_management")

    body_para(doc,
        "The Entity-Relationship (ER) diagram of the Smart Lost and Found Management System "
        "represents five core entities and their relationships. The User entity is central "
        "to the system — a single user can report multiple lost items (1 to N relationship) "
        "and multiple found items (1 to N relationship). Users can also submit multiple "
        "claim requests (1 to N relationship)."
    )
    body_para(doc,
        "The Lost Item entity and Found Item entity are independently classified under a "
        "Category (1 to N from Category to both Lost Item and Found Item). The Claim Request "
        "entity connects a Found Item to a claimant User, optionally referencing a Lost Item "
        "report to substantiate the claim. A unique constraint on (found_item_id, claimant_user_id) "
        "in the claim_request table prevents the same user from submitting duplicate claims "
        "for the same found item."
    )
    body_para(doc,
        "The ER diagram illustrates these relationships through standard crow's foot notation, "
        "with primary keys, foreign keys, and attribute details clearly marked. The design "
        "ensures proper data organization, referential integrity, and efficient management "
        "of all lost-and-found operations."
    )

    # ── 3.3 Functionality ────────────────────────────────────────────────────
    section_heading(doc, "3.3 Functionality")

    functionalities = [
        ("User Registration and Login",
         "Allows students and staff to create accounts with email, phone, and password. "
         "Role-based access (student/staff/admin) is enforced upon login. Admins can "
         "access the full admin panel while regular users are directed to the user dashboard."),

        ("Report Lost Item",
         "Registered users can submit a lost item report by providing the item name, "
         "category, colour, description, date of loss, and approximate location where the "
         "item was last seen. An optional image can be uploaded. The report is saved with "
         "an initial status of 'open'."),

        ("Report Found Item",
         "Users who find an item can report it by providing the item name, category, colour, "
         "description, date found, and location found. An optional image can be attached. "
         "The found item is listed as 'available' for others to claim."),

        ("Search and Browse Items",
         "All users can search through reported lost and found items using filters such as "
         "category, item name, date range, and location. Search results are displayed in a "
         "tabular format with relevant details to help users identify their items."),

        ("Smart Matching / Suggestions",
         "The system analyses lost item reports and found item reports to suggest potential "
         "matches based on shared attributes such as item category and location. These "
         "suggestions are surfaced prominently on the user dashboard to speed up the "
         "recovery process."),

        ("Claim Request Submission",
         "A user who believes a found item belongs to them can submit a formal claim request. "
         "The claimant can optionally link their own lost item report and must provide proof "
         "of ownership details. The claim is queued for admin review with status 'pending'."),

        ("Claim History",
         "Users can view a chronological log of all claim requests they have submitted, "
         "including the current status (pending, approved, rejected, cancelled). This "
         "provides transparency and allows users to track the progress of their claims."),

        ("Admin Claim Management",
         "Administrators can review all pending claim requests from the Manage Claims screen. "
         "They can view the found item details, claimant information, and submitted proof "
         "before approving or rejecting each claim. Upon approval, the found item status is "
         "updated to 'returned' and the associated lost item (if linked) is marked 'claimed'."),

        ("Admin Dashboard Overview",
         "The admin dashboard provides a real-time summary of Open Lost Reports, Active "
         "Found Reports, Pending Claims, and Rejected Claims. Detailed tables list all "
         "open lost reports and recent found reports with full metadata for quick review."),

        ("Dark Mode",
         "The application supports a dark mode toggle available in the navigation bar, "
         "allowing users to switch between light and dark themes for improved readability "
         "in different lighting conditions."),
    ]

    for title, desc in functionalities:
        sub_heading(doc, title)
        body_para(doc, desc)

    # ── 3.4 User Side Interface Screens ─────────────────────────────────────
    section_heading(doc, "3.4 User Side Interface Screens")

    # Dashboard
    sub_heading(doc, "User Dashboard")
    body_para(doc,
        "The User Dashboard is the primary landing page for logged-in users. It displays "
        "four summary cards showing the counts of: My Lost Items, My Found Items, My Claims, "
        "and Pending Claims. Below the summary cards, a detailed table of the user's lost "
        "item records is displayed, showing the item name, category, location, date, and "
        "current status. A 'Suggested Matches for You' panel and 'Activity Timeline' section "
        "are also present to provide AI-assisted matching hints and a chronological activity log."
    )
    add_image_placeholder(doc, "Figure 3.3 User Dashboard")

    # Report Lost
    sub_heading(doc, "Report Lost Item Screen")
    body_para(doc,
        "The Report Lost Item screen presents a structured form where users can enter all "
        "relevant details about the item they have lost. Required fields include the item "
        "name, category (dropdown), colour, date lost, and location lost. An optional "
        "description field and image upload option are provided to help other users identify "
        "the item. Upon submission, the report is stored in the lost_item table with "
        "status = 'open'."
    )
    add_image_placeholder(doc, "Figure 3.4 Report Lost Item Screen")

    # Report Found
    sub_heading(doc, "Report Found Item Screen")
    body_para(doc,
        "The Report Found Item screen allows users to log details of an item they have "
        "discovered. It captures the item name, category, colour, description, location "
        "found, date found, and an optional image. Submitted records are stored in the "
        "found_item table with status = 'available', making the item visible to all users "
        "for potential claims."
    )
    add_image_placeholder(doc, "Figure 3.5 Report Found Item Screen")

    # Search
    sub_heading(doc, "Search Items Screen")
    body_para(doc,
        "The Search Items screen provides a unified search interface where users can query "
        "both lost and found item reports. Filters include item category, name keyword, "
        "colour, date range, and location. Search results are displayed in a paginated table "
        "with clear status indicators, enabling users to quickly identify potential matches "
        "for their lost belongings."
    )
    add_image_placeholder(doc, "Figure 3.6 Search Items Screen")

    # Claim History
    sub_heading(doc, "Claim History Screen")
    body_para(doc,
        "The Claim History screen presents a complete log of all claim requests submitted "
        "by the currently logged-in user. Each entry shows the claimed item's name and "
        "details, the date of submission, and the current claim status "
        "(pending/approved/rejected/cancelled) displayed with colour-coded badges for "
        "quick status identification."
    )
    add_image_placeholder(doc, "Figure 3.7 Claim History Screen")

    # ── 3.5 Admin Side Interface Screens ─────────────────────────────────────
    section_heading(doc, "3.5 Admin Side Interface Screens")

    sub_heading(doc, "Admin Dashboard")
    body_para(doc,
        "The Admin Dashboard provides a comprehensive operational overview of the system. "
        "Four metric cards at the top display: Open Lost Reports, Active Found Reports, "
        "Pending Claims, and Rejected Claims. Below these cards, a detailed 'Open Lost "
        "Reports Details' table lists all unresolved lost item reports with full metadata "
        "including item name, image, reporter name, category, colour, location, date, "
        "description, contact information, and current status. A 'Recent Lost Reports' "
        "summary table is also displayed for quick reference."
    )
    add_image_placeholder(doc, "Figure 3.8 Admin Dashboard")

    sub_heading(doc, "Manage Claims – Admin Screen")
    body_para(doc,
        "The Manage Claims screen is exclusively accessible to administrators. It lists all "
        "incoming claim requests with details of the found item being claimed, the claimant's "
        "identity, the proof of ownership provided, and the current status. Admins can take "
        "action on each claim by clicking 'Approve' or 'Reject'. Approving a claim updates "
        "the found_item status to 'returned', the associated lost_item status to 'claimed' "
        "(if linked), and the claim_request status to 'approved'."
    )
    add_image_placeholder(doc, "Figure 3.9 Manage Claims – Admin Screen")

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER 4 – CONCLUSION
# ══════════════════════════════════════════════════════════════════════════════
def add_chapter4(doc):
    chapter_title(doc, 4, "Conclusion")

    body_para(doc,
        "The Smart Lost and Found Management System developed in this project successfully "
        "demonstrates the practical application of Database Management System (DBMS) concepts "
        "in solving a real-world problem prevalent in educational institutions. The system "
        "efficiently digitizes and automates the entire lost-and-found workflow, encompassing "
        "item reporting, categorization, smart matching, claim submission, and administrative "
        "review — all within a structured, database-driven environment."
    )
    body_para(doc,
        "By designing a normalized relational schema with five core tables (user, category, "
        "lost_item, found_item, and claim_request) and enforcing appropriate primary key and "
        "foreign key constraints, the system guarantees data integrity, referential "
        "consistency, and minimal redundancy. The use of indexed columns on frequently "
        "queried fields such as status, date, and category significantly improves query "
        "performance and overall system responsiveness."
    )
    body_para(doc,
        "The application replaces error-prone, offline manual processes with a reliable "
        "digital platform accessible through any modern web browser. The role-based access "
        "control mechanism ensures that regular users and administrators interact with "
        "appropriate system features, maintaining security and organizational order. The "
        "claim request workflow provides a transparent, auditable process for returning "
        "found items to their rightful owners, reducing the likelihood of disputes or "
        "fraudulent claims."
    )
    body_para(doc,
        "The smart matching/suggestion feature demonstrates a practical integration of "
        "data-driven logic, analysing shared attributes between lost and found reports to "
        "proactively suggest potential matches. This significantly reduces the time users "
        "spend searching for their belongings and improves the overall item recovery rate "
        "within the campus."
    )
    body_para(doc,
        "The frontend, built with React.js, Vite, and Tailwind CSS, delivers a modern, "
        "responsive, and intuitive user experience. Features such as dark mode support, "
        "activity timelines, status-coded claim badges, and real-time dashboard summaries "
        "enhance usability and encourage adoption among campus users."
    )
    body_para(doc,
        "Overall, the Smart Lost and Found Management System is a reliable, efficient, and "
        "scalable solution that highlights the importance of database-driven web applications "
        "in addressing day-to-day institutional challenges. This project has strengthened the "
        "team's understanding of DBMS concepts including normalization, entity-relationship "
        "modelling, SQL DDL/DML operations, indexing strategies, and referential integrity "
        "constraints. It also provides a solid foundation for future enhancements such as "
        "email/SMS notifications, machine learning-based image matching, and mobile application "
        "development."
    )

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER 5 – REFERENCES
# ══════════════════════════════════════════════════════════════════════════════
def add_chapter5(doc):
    chapter_title(doc, 5, "References")

    references = [
        ('Oracle Corporation, "MySQL 8.0 Reference Manual," '
         'Oracle Corp., 2024. [Online]. Available: https://dev.mysql.com/doc/refman/8.0/en/'),

        ('Meta (Facebook) Open Source, "React – A JavaScript Library for Building User Interfaces," '
         '2024. [Online]. Available: https://react.dev/'),

        ('Evan You et al., "Vite – Next Generation Frontend Tooling," '
         '2024. [Online]. Available: https://vitejs.dev/'),

        ('Adam Wathan et al., "Tailwind CSS Documentation," '
         'Tailwind Labs, 2024. [Online]. Available: https://tailwindcss.com/docs'),

        ('Remix Team, "React Router v7 Documentation," '
         '2024. [Online]. Available: https://reactrouter.com/'),

        ('Lucide Contributors, "Lucide React – Icon Library," '
         '2024. [Online]. Available: https://lucide.dev/'),

        ('R. Ramakrishnan and J. Gehrke, "Database Management Systems," '
         '3rd ed., McGraw-Hill Education, 2002.'),

        ('A. Silberschatz, H. F. Korth, and S. Sudarshan, "Database System Concepts," '
         '7th ed., McGraw-Hill Education, 2019.'),

        ('Mozilla Foundation, "MDN Web Docs – HTML, CSS, JavaScript Reference," '
         '2024. [Online]. Available: https://developer.mozilla.org/'),

        ('Microsoft, "Visual Studio Code Documentation," '
         '2024. [Online]. Available: https://code.visualstudio.com/docs'),
    ]

    for idx, ref in enumerate(references, start=1):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after  = Pt(6)
        p.paragraph_format.left_indent  = Pt(24)
        p.paragraph_format.first_line_indent = Pt(-24)
        r = p.add_run(f"[{idx}] {ref}")
        set_font(r, "Times New Roman", 12)


# ══════════════════════════════════════════════════════════════════════════════
# WATERMARK
# ══════════════════════════════════════════════════════════════════════════════
def add_watermark_to_section(section, image_path):
    """Embed image as a centred behind-text watermark in a section header."""
    from docx.shared import Inches
    header = section.header
    header.is_linked_to_previous = False

    hp  = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    run = hp.add_run()
    run.add_picture(image_path, width=Inches(7.0))

    drawing = run._r.find(qn('w:drawing'))
    inline  = drawing.find(qn('wp:inline')) if drawing is not None else None
    if inline is None:
        return

    extent  = inline.find(qn('wp:extent'))
    graphic = inline.find(qn('a:graphic'))
    cx, cy  = extent.get('cx'), extent.get('cy')
    drawing.remove(inline)

    # Build anchor element (behind-text, centred on page)
    anchor = OxmlElement('wp:anchor')
    for attr, val in [
        ('distT','0'), ('distB','0'), ('distL','0'), ('distR','0'),
        ('simplePos','0'), ('relativeHeight','251658240'),
        ('behindDoc','1'), ('locked','0'),
        ('layoutInCell','1'), ('allowOverlap','1'),
    ]:
        anchor.set(attr, val)

    sp = OxmlElement('wp:simplePos'); sp.set('x','0'); sp.set('y','0')
    anchor.append(sp)

    ph = OxmlElement('wp:positionH'); ph.set('relativeFrom','page')
    ah = OxmlElement('wp:align');     ah.text = 'center'; ph.append(ah)
    anchor.append(ph)

    pv = OxmlElement('wp:positionV'); pv.set('relativeFrom','page')
    av = OxmlElement('wp:align');     av.text = 'center'; pv.append(av)
    anchor.append(pv)

    ext = OxmlElement('wp:extent'); ext.set('cx', cx); ext.set('cy', cy)
    anchor.append(ext)

    ee = OxmlElement('wp:effectExtent')
    for a in ('l','t','r','b'): ee.set(a,'0')
    anchor.append(ee)

    anchor.append(OxmlElement('wp:wrapNone'))

    dp = OxmlElement('wp:docPr')
    dp.set('id','999'); dp.set('name','NitteWatermark')
    anchor.append(dp)
    anchor.append(OxmlElement('wp:cNvGraphicFramePr'))
    anchor.append(graphic)
    drawing.append(anchor)


# ══════════════════════════════════════════════════════════════════════════════
# FOOTER
# ══════════════════════════════════════════════════════════════════════════════
def add_footer(doc):
    """Add a centred page-number footer with a top-border line to every section."""
    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        fp = footer.paragraphs[0]   # use the default paragraph
        fp.clear()                   # remove any existing runs
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.paragraph_format.space_before = Pt(4)
        fp.paragraph_format.space_after  = Pt(0)

        # thin top-border line above footer text
        pPr = fp._p.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        top_bdr = OxmlElement('w:top')
        top_bdr.set(qn('w:val'), 'single')
        top_bdr.set(qn('w:sz'), '6')
        top_bdr.set(qn('w:space'), '1')
        top_bdr.set(qn('w:color'), '444444')
        pBdr.append(top_bdr)
        pPr.append(pBdr)

        # static text
        r1 = fp.add_run("Dept. of ISE, NMAMIT Nitte  \u2013  Page ")
        set_font(r1, "Times New Roman", 9)

        # PAGE number field
        fldChar_begin = OxmlElement('w:fldChar')
        fldChar_begin.set(qn('w:fldCharType'), 'begin')
        instrText = OxmlElement('w:instrText')
        instrText.set(qn('xml:space'), 'preserve')
        instrText.text = ' PAGE '
        fldChar_end = OxmlElement('w:fldChar')
        fldChar_end.set(qn('w:fldCharType'), 'end')

        run_pg = fp.add_run()
        run_pg._r.append(fldChar_begin)
        run_pg._r.append(instrText)
        run_pg._r.append(fldChar_end)
        set_font(run_pg, "Times New Roman", 9)


# ══════════════════════════════════════════════════════════════════════════════
# BUILD THE DOCUMENT
# ══════════════════════════════════════════════════════════════════════════════

WATERMARK_PATH = r"c:\Users\Alfaz\OneDrive\Desktop\azmal_DMS\nitte_watermark.png"

# ── 1. Cover page (section 0 – no watermark) ────────────────────────────
add_cover(doc)

# ── 2. Certificate section (section 1 – NITTE watermark on every cert page) ──
_cert_sec = doc.add_section()           # new next-page section
_cert_sec.page_height    = Cm(29.7)
_cert_sec.page_width     = Cm(21.0)
_cert_sec.left_margin    = Cm(3.0)
_cert_sec.right_margin   = Cm(2.5)
_cert_sec.top_margin     = Cm(2.5)
_cert_sec.bottom_margin  = Cm(2.5)
add_watermark_to_section(_cert_sec, WATERMARK_PATH)

students = [
    ("Mohammed Ajmal",  "NNM24IS127"),
    ("Mohammed Shiyad", "NNM24IS128"),
    ("Pradyumna",       "NNM24IS154"),
]
for name, usn in students:
    add_certificate(doc, name, usn, "Smart Lost and Found Management System")

# ── 3. Rest of document (section 2 onwards – no watermark) ─────────────────
_body_sec = doc.add_section()
_body_sec.page_height    = Cm(29.7)
_body_sec.page_width     = Cm(21.0)
_body_sec.left_margin    = Cm(3.0)
_body_sec.right_margin   = Cm(2.5)
_body_sec.top_margin     = Cm(2.5)
_body_sec.bottom_margin  = Cm(2.5)
_body_sec.header.is_linked_to_previous = False   # don't inherit watermark header

add_acknowledgement(doc)
add_abstract(doc)
add_toc(doc)
add_list_of_figures(doc)
add_chapter1(doc)
add_chapter2(doc)
add_chapter3(doc)
add_chapter4(doc)
add_chapter5(doc)

add_footer(doc)   # apply footer to all sections

out_path = r"c:\Users\Alfaz\OneDrive\Desktop\azmal_DMS\Smart_Lost_Found_Report_v6.docx"
doc.save(out_path)
print(f"Report saved to: {out_path}")
