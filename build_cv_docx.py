"""
Builds Engr_Muhammad_Waqas_CV.docx (then save/convert it to PDF).

Run from this folder:  python build_cv_docx.py
Brand: navy + champagne gold, matching the web portfolio. Photo: assets/waqas-cv.jpg.
"""
import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

NAVY = RGBColor(20, 24, 43)
GOLD = RGBColor(138, 106, 10)
BODY = RGBColor(51, 58, 74)
MUTED = RGBColor(100, 108, 124)
GOLD_HEX = "8A6A0A"

PORTFOLIO = "https://engrwaqas034-ai.github.io/Personal_Portfolio/"
LINKEDIN = "https://www.linkedin.com/in/muhammad-waqas-27b232214/"
GITHUB = "https://github.com/engrwaqas034-AI"
ARCHINOTCH = "https://www.archinotch.com"


# ---------------------------------------------------------------- helpers
def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>'))


def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('w:top', top), ('w:left', left), ('w:bottom', bottom), ('w:right', right)]:
        node = OxmlElement(m)
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/>'
        '<w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders>'))


def set_col_widths(table, widths):
    """Fix column widths so Word and LibreOffice lay the table out the same way."""
    table.autofit = False
    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW')
        tblPr.append(tblW)
    tblW.set(qn('w:w'), str(int(sum(w for w in widths) / 635)))
    tblW.set(qn('w:type'), 'dxa')
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    tblPr.append(layout)
    for col, w in zip(table.columns, widths):
        col.width = w
    for row in table.rows:
        for cell, w in zip(row.cells, widths):
            cell.width = w


def add_link(paragraph, url, text, size=None, bold=False, color=GOLD_HEX):
    """A real, clickable hyperlink (works in Word and in the PDF)."""
    r_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    link = OxmlElement('w:hyperlink')
    link.set(qn('r:id'), r_id)
    run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    if bold:
        rPr.append(OxmlElement('w:b'))
    c = OxmlElement('w:color')
    c.set(qn('w:val'), color)
    rPr.append(c)
    if size:
        sz = OxmlElement('w:sz')
        sz.set(qn('w:val'), str(int(size * 2)))
        rPr.append(sz)
    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'none')
    rPr.append(u)
    run.append(rPr)
    t = OxmlElement('w:t')
    t.text = text
    t.set(qn('xml:space'), 'preserve')
    run.append(t)
    link.append(run)
    paragraph._p.append(link)


def run(p, text, size=None, bold=False, italic=False, color=None):
    r = p.add_run(text)
    if size:
        r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    if color is not None:
        r.font.color.rgb = color
    return r


def heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = run(p, text, 11.5, bold=True, color=NAVY)
    r.font.all_caps = True
    pPr = p._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{GOLD_HEX}"/></w:pBdr>'))
    return p


def bullet(doc, text, size=9, indent=0.18):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.left_indent = Inches(indent)
    p.paragraph_format.first_line_indent = Inches(-0.13)
    run(p, "•  ", size, color=GOLD)
    run(p, text, size, color=BODY)
    return p


def add_page_number_footer(section, label):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(p, f"{label}  ·  page ", 8, color=MUTED)
    r = p.add_run()
    r.font.size = Pt(8)
    r.font.color.rgb = MUTED
    for kind, text in (('begin', None), (None, 'PAGE'), ('end', None)):
        if kind:
            f = OxmlElement('w:fldChar')
            f.set(qn('w:fldCharType'), kind)
            r._r.append(f)
        else:
            it = OxmlElement('w:instrText')
            it.set(qn('xml:space'), 'preserve')
            it.text = text
            r._r.append(it)


# ---------------------------------------------------------------- the CV
def create_cv_docx(output_path, img_path):
    doc = docx.Document()
    for section in doc.sections:
        section.page_width = Inches(8.27)   # A4
        section.page_height = Inches(11.69)
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.55)
        section.left_margin = Inches(0.6)
        section.right_margin = Inches(0.6)
        section.footer_distance = Inches(0.3)
        add_page_number_footer(section, "Muhammad Waqas  ·  Curriculum Vitae")

    normal = doc.styles['Normal']
    normal.font.name = 'Calibri'
    normal.font.size = Pt(10)
    normal.font.color.rgb = BODY

    # ---------------- header: text + photo
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    remove_table_borders(tbl)
    c_txt, c_img = tbl.rows[0].cells
    set_col_widths(tbl, [Inches(5.6), Inches(1.45)])
    set_cell_margins(c_txt, 0, 0, 0, 80)
    set_cell_margins(c_img, 0, 0, 60, 0)
    c_txt.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    c_img.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    p = c_txt.paragraphs[0]
    p.paragraph_format.space_after = Pt(1)
    run(p, "MUHAMMAD WAQAS", 23, bold=True, color=NAVY)

    p = c_txt.add_paragraph()
    p.paragraph_format.space_after = Pt(5)
    run(p, "CIVIL ENGINEER  ·  BIM & VDC (ISO 19650)  ·  APPLIED AI & LLM ENGINEER", 9.5, bold=True, color=GOLD)

    p = c_txt.add_paragraph()
    p.paragraph_format.space_after = Pt(5)
    run(p, "Founder, ArchiNotch  —  ", 10, bold=True, color=NAVY)
    add_link(p, ARCHINOTCH, "www.archinotch.com", size=10, bold=True)
    run(p, "  (live in 13 countries)", 9, color=MUTED)

    p = c_txt.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    run(p, "Associate Estate (Technical), REDAMCO — Ministry of Railways", 9.5, bold=True, color=BODY)

    p = c_txt.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    run(p, "Islamabad, Pakistan   |   +92 345 5862998   |   ", 9, color=MUTED)
    add_link(p, "mailto:engrwaqas034@gmail.com", "engrwaqas034@gmail.com", size=9, color="333A4A")

    p = c_txt.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    run(p, "Portfolio: ", 8.5, bold=True, color=NAVY)
    add_link(p, PORTFOLIO, "engrwaqas034-ai.github.io/Personal_Portfolio", size=8.5)
    run(p, "   |   GitHub: ", 8.5, bold=True, color=NAVY)
    add_link(p, GITHUB, "github.com/engrwaqas034-AI", size=8.5)
    p = c_txt.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    run(p, "LinkedIn: ", 8.5, bold=True, color=NAVY)
    add_link(p, LINKEDIN, "linkedin.com/in/muhammad-waqas-27b232214", size=8.5)

    if os.path.exists(img_path):
        pi = c_img.paragraphs[0]
        pi.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        pi.paragraph_format.space_before = Pt(0)
        pi.paragraph_format.space_after = Pt(0)
        pi.paragraph_format.line_spacing = 1.0
        pi.add_run().add_picture(img_path, width=Inches(1.35))

    # ---------------- profile
    heading(doc, "Executive Profile")
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.12
    run(p,
        "Civil, BIM & AI Engineer with 15+ years of field execution, project management and technical appraisal across Pakistan Railways, "
        "the Ministry of Railways (REDAMCO), GCC megaprojects in Oman and multi-storey housing. Founder of ArchiNotch (www.archinotch.com) — "
        "a live home design and build planning platform serving 13 countries, built and launched solo. Currently Associate Estate (Technical) at "
        "REDAMCO, leading technical appraisals, feasibility reviews and land-monetisation analysis on railway assets. Plannerly-certified ISO 19650 "
        "Information Manager (Levels 1–3) proficient in Revit, Navisworks 4D/5D, Civil 3D, Primavera P6 and ACC; graduate of the CITADEL–Edversity "
        "Tech Fellowship in Applied AI & LLM Engineering, building production software for the construction sector.",
        9.5)

    # ---------------- competencies
    heading(doc, "Core Competencies & Technical Matrix")
    matrix = [
        ("Infrastructure, Estate & Commercial", [
            "Technical project appraisal & feasibility analysis",
            "Railway estate development & land monetisation",
            "Railway track, stations & bridge works",
            "GIS land survey, ROW & encroachment removal",
            "Quantity surveying, BOQ, BBS, IPCs & FIDIC claims",
        ]),
        ("BIM, VDC & ISO 19650", [
            "Autodesk Revit (Architecture & Structure), Scan to BIM",
            "Navisworks Manage — clash detection, 4D & 5D",
            "Civil 3D — corridors, surfaces, cut/fill earthworks",
            "Primavera P6 — CPM scheduling, baselines, EVM",
            "ISO 19650 information management (EIR, BEP, CDE, COBie)",
        ]),
        ("Product & Software Engineering", [
            "Founder of ArchiNotch — product, design & launch",
            "React, TypeScript, Three.js (3D), Node.js",
            "PostgreSQL, REST APIs, payments & cloud hosting",
            "Python for AEC automation & data",
            "Git / GitHub, automated testing, web performance",
        ]),
        ("Applied AI & Automation", [
            "LLM applications & Retrieval-Augmented Generation (RAG)",
            "Vector databases (ChromaDB) & embeddings",
            "Construction Claim & EOT Analyzer (LLM + RAG)",
            "AI BOQ & quantity take-off automation",
            "n8n agentic workflow automation",
        ]),
    ]
    t = doc.add_table(rows=2, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    remove_table_borders(t)
    set_col_widths(t, [Inches(3.53), Inches(3.53)])
    i = 0
    for row in t.rows:
        for cell in row.cells:
            set_cell_background(cell, "F6F3EA")
            set_cell_margins(cell, 70, 70, 110, 90)
            title, items = matrix[i]
            pc = cell.paragraphs[0]
            pc.paragraph_format.space_after = Pt(3)
            run(pc, title, 9.5, bold=True, color=NAVY)
            for it in items:
                pi = cell.add_paragraph()
                pi.paragraph_format.space_after = Pt(1)
                pi.paragraph_format.left_indent = Inches(0.12)
                run(pi, "▪  ", 7.5, color=GOLD)
                run(pi, it, 8.5, color=BODY)
            i += 1

    # ---------------- featured product & projects
    heading(doc, "Featured Product & AI Projects")
    projects = [
        ("ArchiNotch — Home Design & Build Planning Platform  (Founder · Live)", ARCHINOTCH, "www.archinotch.com",
         [
             "Turns a plot, a family brief and a budget into plot-fitted house designs, 3D (day and night), interior design with a walkthrough video, "
             "foundations, a BOQ and cost estimate, a week-by-week construction programme and drawings with PDF and Excel downloads.",
             "Live in 13 countries — Pakistan, India, Bangladesh, UAE, Saudi Arabia, Qatar, UK, USA, Canada, Australia, South Africa, Nigeria and Kenya — "
             "with 130 original designs, local units, currencies and building rules, and full English/Arabic for the Gulf.",
             "Paid plans (15-day free trial, project pass, monthly, yearly) accepting card payments worldwide. Stack: React, TypeScript, Three.js, Node.js, "
             "PostgreSQL, Render, Cloudflare.",
         ]),
        ("Construction Claim & EOT Analyzer — LLM + RAG Claims Intelligence", "https://github.com/engrwaqas034-AI/Construction_Claim_Analyzer",
         "github.com/engrwaqas034-AI/Construction_Claim_Analyzer",
         [
             "Reads FIDIC contracts, Primavera P6 baselines, site logs and correspondence; identifies delay events, Extension-of-Time entitlement and supporting evidence.",
             "ChromaDB vector store with clause-level retrieval, local or OpenAI embeddings, Streamlit/FastAPI front end and automated claim reports.",
         ]),
        ("Government Primary School, KPK — Complete 3D/4D/5D BIM Delivery (BIMPACC)", None, None,
         [
             "Revit architectural & structural model, Navisworks clash detection and 4D sequencing, Primavera P6 5D cost tracking and Twinmotion visuals; site rework reduced by about 15%.",
         ]),
    ]
    for title, url, url_text, items in projects:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.keep_with_next = True
        run(p, title, 10, bold=True, color=NAVY)
        if url:
            ps = doc.add_paragraph()
            ps.paragraph_format.space_after = Pt(2)
            ps.paragraph_format.keep_with_next = True
            add_link(ps, url, url_text, size=8.5)
        for b in items:
            bullet(doc, b)

    # ---------------- experience
    heading(doc, "Professional Experience (15+ Years)")
    experience = [
        ("FOUNDER", "ARCHINOTCH", "Islamabad, Pakistan", "2026 – Present", "Home design & build planning SaaS — www.archinotch.com", [
            "Founded ArchiNotch and built the full product solo: product design, design and cost engines, 3D and interiors, the guided ten-step user journey, accounts, payments and hosting.",
            "Launched globally in Nov 2026 with paid plans; secured an international payment provider as a Pakistan-based solo founder and set up worldwide payouts.",
            "Leads product, customer feedback and go-to-market — simplified the experience into a step-by-step journey after launch feedback from first users.",
        ]),
        ("ASSOCIATE ESTATE (TECHNICAL)", "REDAMCO — MINISTRY OF RAILWAYS", "Islamabad, Pakistan", "Dec 2025 – Present", "Railway estate development & asset management", [
            "Technical feasibilities, execution strategies and structural/infrastructure appraisals for major Ministry of Railways estate projects.",
            "Supports senior management and business development on land monetisation, commercial proposals, joint ventures and revenue optimisation.",
            "Technical risk assessments, lease compliance audits and engineering evaluations on railway land assets across Pakistan.",
            "Introduces digital project monitoring, GIS asset mapping and BIM workflows to improve asset performance and commercial delivery.",
        ]),
        ("BIM ENGINEER (PART-TIME, REMOTE)", "BIMPACC (BIMPAK)", "Pakistan", "Aug 2024 – Oct 2025", "Government Primary School, KPK — full BIM delivery", [
            "Delivered the Revit architectural & structural model, Navisworks clash detection, construction documents, quantity take-offs, Twinmotion visuals and a Primavera P6 plan.",
        ]),
        ("INSPECTOR OF WORKS / INFRASTRUCTURE ENGINEER", "PAKISTAN RAILWAYS", "Rawalpindi, Pakistan", "May 2018 – Dec 2025 (7 yrs 7 mos)", "Public-sector client / infrastructure", [
            "Planned, executed and monitored track renewals, station rehabilitation and bridge maintenance.",
            "GIS land and topographic surveys, right-of-way encroachment removal and railway land records.",
            "Cost estimates, engineering budgets, technical drawings and structural plans; liaison with departments for statutory approvals.",
            "Coordinated civil and traffic operations to keep trains running without disruption during works.",
        ]),
        ("SITE ENGINEER (CIVIL)", "SHAH ZAMAN CONSTRUCTIONS (PVT) LTD", "Rawalpindi, Pakistan", "Mar 2017 – Jan 2018", "DHA / Emaar housing infrastructure", [
            "IPCs, variation orders and EOT claims; Primavera P6 schedules; BBS, material demands, BOQ compliance and subcontractor billing verification.",
        ]),
        ("SITE ENGINEER (CIVIL)", "CONSTRUCTION INVADAR (PVT) LTD", "Rawalpindi, Pakistan", "Oct 2013 – Jul 2016", "Housing Directorate GHQ — Askari 5, 11 & 14", [
            "2×G+4 residential flats, luxury villas, internal roads and infrastructure; IPCs, RARs, deviation orders, BBS and concrete quality testing.",
        ]),
        ("SITE ENGINEER (CIVIL)", "AL RAAK INTERNATIONAL LLC", "Muscat & Sohar, Oman", "May 2011 – Sep 2013", "Sohar Steel Mill structure & residential villas (GCC)", [
            "Heavy structural steel framing for Sohar Steel Mill and luxury villas; RCC slope protection, ramps, pavements, precast erection and batching plant coordination.",
        ]),
        ("SUB ENGINEER (CIVIL)", "AL SUBHAN CORPORATION", "Rawalpindi, Pakistan", "May 2010 – Jan 2011", "G+3 residential flats near CMH Rawalpindi", [
            "Structural concrete & steel works, layout surveys, labour allocation, material inventory and subcontractor invoices.",
        ]),
        ("SITE SUPERVISOR (CIVIL)", "IKSA CONSTRUCTIONS", "Rawalpindi, Pakistan", "Jan 2010 – May 2010", "Multi-storey Ghakkar Plaza commercial project", [
            "Layout marking, concrete pours, reinforcement verification and daily workforce output.",
        ]),
    ]
    for role, company, loc, dates, scope, items in experience:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(5)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        run(p, role, 10, bold=True, color=NAVY)
        run(p, f"  |  {company}", 10, bold=True, color=GOLD)
        ps = doc.add_paragraph()
        ps.paragraph_format.space_after = Pt(2)
        ps.paragraph_format.keep_with_next = True
        run(ps, f"{loc}   |   {dates}   |   {scope}", 8.5, italic=True, color=MUTED)
        for b in items:
            bullet(doc, b)

    # ---------------- education
    heading(doc, "Education & Academic Qualifications")
    education = [
        ("Applied AI & LLM Engineering (Tech Fellowship)", "CITADEL–Edversity, Islamabad", "2025 – 2026", "AI agentic workflows, LLM & RAG architecture, AI automation for construction."),
        ("Post Graduate Diploma (PGD) in BIM & Construction Management", "BRAINS Institute Peshawar", "2025", "Revit, Navisworks 4D/5D, ISO 19650, Primavera P6, Civil 3D & VDC."),
        ("BS (Hons) Civil Technology", "Preston University Kohat, Islamabad Campus", "2019", "CGPA 3.6 — RCC design, steel structures, highway & tunnel engineering, theory of structures."),
        ("Bachelor of Arts (Journalism & Education)", "University of Sargodha", "2015", "Mass communication, media and education."),
        ("Diploma of Associate Engineer (DAE Civil)", "Government College of Technology, Rasul", "2009", "70% — quantity surveying, soil mechanics, construction execution & RCC design."),
        ("Secondary School Certificate (Science)", "APS & College Dhamial Camp, Rawalpindi", "2006", "72% — physics, chemistry, mathematics & computer science."),
    ]
    for deg, inst, yr, desc in education:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        run(p, deg, 9.5, bold=True, color=NAVY)
        run(p, f"  —  {inst} ({yr})", 9, color=GOLD)
        pd = doc.add_paragraph()
        pd.paragraph_format.space_after = Pt(2)
        pd.paragraph_format.left_indent = Inches(0.18)
        run(pd, desc, 8.5, color=MUTED)

    # ---------------- certifications
    heading(doc, "Certifications & Professional Credentials")
    certs = [
        "ISO 19650 Certified Information Manager — Levels 1, 2 & 3 (Expert) — Plannerly (2025)",
        "Python for Data Science — IBM (2026)",
        "Applied AI & LLM Engineering — CITADEL–Edversity Tech Fellowship (Graduate, 2026)",
        "Mastering BIM with ISO 19650 — BIMPACC (2025)",
        "CanBIM Foundations Software Skills — Proficient (S4) — Skill Development Council Canada (2025)",
        "Autodesk Civil 3D — Skill Development Council Canada (2025)",
        "Full-Stack Web Development — Talha Tariq LMS (2025)",
        "AI Agentic Workflows & Automation (n8n) — n8n Skool Community (2025)",
        "Revit Architecture — PNY Trainings (2024)   ·   AutoCAD 2D & 3D — E-Hunar (2024)",
        "Construction Management with Primavera P6 — Primavera Institute (2022)",
        "Graduate Engineering Technologist — National Technology Council (NTC), Islamabad (2019)",
    ]
    for c in certs:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_after = Pt(1.5)
        pc.paragraph_format.left_indent = Inches(0.18)
        run(pc, "✓  ", 9, color=GOLD)
        run(pc, c, 9, color=BODY)

    # ---------------- speaking
    heading(doc, "Speaking & Recognition")
    bullet(doc, "Panellist — The Impact Generation 2026, Pathfinder CITADEL, Islamabad (22 Sep 2026): how Gen Z can use technology and AI to build products that matter.")
    bullet(doc, "Graduate — CITADEL–Edversity Tech Fellowship 2026 (Applied AI & LLM Engineering); built an AI construction claims and EOT assessment system.")
    bullet(doc, "Founder — launched ArchiNotch worldwide in November 2026 (www.archinotch.com).")

    doc.save(output_path)
    print(f"CV DOCX generated: {output_path}")


if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    create_cv_docx(os.path.join(here, "Engr_Muhammad_Waqas_CV.docx"), os.path.join(here, "assets", "waqas-cv.jpg"))
