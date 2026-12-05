"""
Builds Engr_Muhammad_Waqas_Portfolio.docx (then save/convert it to PDF).

Run from this folder:  python build_portfolio_docx.py
Brand: navy + champagne gold, matching the web portfolio and the CV.
Images: assets/waqas-portrait.jpg and assets/print/*.jpg (ArchiNotch screens).
"""
import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

NAVY = RGBColor(20, 24, 43)
GOLD = RGBColor(138, 106, 10)
BODY = RGBColor(51, 58, 74)
MUTED = RGBColor(100, 108, 124)
GOLD_HEX = "8A6A0A"
TINT = "F6F3EA"

PORTFOLIO = "https://engrwaqas034-ai.github.io/Personal_Portfolio/"
LINKEDIN = "https://www.linkedin.com/in/muhammad-waqas-27b232214/"
GITHUB = "https://github.com/engrwaqas034-AI"
ARCHINOTCH = "https://www.archinotch.com"
CONTENT_W = 6.77  # A4 width (8.27") minus 0.75" margins


# ---------------------------------------------------------------- helpers
def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>'))


def set_cell_margins(cell, top=140, bottom=140, left=180, right=180):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('w:top', top), ('w:left', left), ('w:bottom', bottom), ('w:right', right)]:
        node = OxmlElement(m)
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def table(doc, rows, cols, widths, borders=False):
    t = doc.add_table(rows=rows, cols=cols)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    tblPr = t._tbl.tblPr
    if not borders:
        tblPr.append(parse_xml(
            f'<w:tblBorders {nsdecls("w")}><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/>'
            '<w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders>'))
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW')
        tblPr.append(tblW)
    tblW.set(qn('w:w'), str(int(sum(widths) * 1440)))
    tblW.set(qn('w:type'), 'dxa')
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    tblPr.append(layout)
    for col, w in zip(t.columns, widths):
        col.width = Inches(w)
    for row in t.rows:
        for cell, w in zip(row.cells, widths):
            cell.width = Inches(w)
    return t


def add_link(paragraph, url, text, size=None, bold=False, color=GOLD_HEX):
    r_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    link = OxmlElement('w:hyperlink')
    link.set(qn('r:id'), r_id)
    r = OxmlElement('w:r')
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
    r.append(rPr)
    t = OxmlElement('w:t')
    t.text = text
    t.set(qn('xml:space'), 'preserve')
    r.append(t)
    link.append(r)
    paragraph._p.append(link)


def run(p, text, size=None, bold=False, italic=False, color=None, font=None):
    r = p.add_run(text)
    if size:
        r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    if color is not None:
        r.font.color.rgb = color
    if font:
        r.font.name = font
    return r


def para(doc_or_cell, after=4, before=0, align=None, keep=False, spacing=None):
    p = doc_or_cell.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.space_before = Pt(before)
    if align:
        p.alignment = align
    if keep:
        p.paragraph_format.keep_with_next = True
    if spacing:
        p.paragraph_format.line_spacing = spacing
    return p


def section_header(doc, kicker, title, new_page=True):
    if new_page:
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    p = para(doc, after=2, keep=True)
    run(p, kicker.upper(), 8.5, bold=True, color=GOLD).font.spacing = Pt(2)
    p = para(doc, after=12, keep=True)
    run(p, title, 20, bold=True, color=NAVY, font='Georgia')
    pPr = p._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="6" w:color="{GOLD_HEX}"/></w:pBdr>'))


def sub_heading(doc, text, size=13, color=NAVY, before=8):
    p = para(doc, after=3, before=before, keep=True)
    run(p, text, size, bold=True, color=color, font='Georgia')
    return p


def label(doc, text):
    p = para(doc, after=2, before=4, keep=True)
    run(p, text, 9.5, bold=True, color=GOLD)


def dash(doc, text, size=9.5):
    p = para(doc, after=2.5)
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.16)
    run(p, "–  ", size, color=GOLD)
    run(p, text, size, color=BODY)


def body(doc, text, size=10, after=8):
    p = para(doc, after=after, spacing=1.18)
    run(p, text, size, color=BODY)
    return p


def picture(doc, path, width, after=6, caption=None):
    if not os.path.exists(path):
        return
    p = para(doc, after=2 if caption else after, align=WD_ALIGN_PARAGRAPH.CENTER)
    p.add_run().add_picture(path, width=Inches(width))
    if caption:
        pc = para(doc, after=after, align=WD_ALIGN_PARAGRAPH.CENTER)
        run(pc, caption, 8.5, italic=True, color=MUTED)


def footer(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(p, "Muhammad Waqas  ·  Professional Portfolio  ·  ", 8, color=MUTED)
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


def tiles(doc, data, cols=3, num_size=19):
    rows = (len(data) + cols - 1) // cols
    w = CONTENT_W / cols
    t = table(doc, rows, cols, [w] * cols)
    for i, (num, lbl) in enumerate(data):
        cell = t.rows[i // cols].cells[i % cols]
        set_cell_background(cell, TINT)
        set_cell_margins(cell, 130, 130, 150, 120)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(2)
        run(p, num, num_size, bold=True, color=GOLD, font='Georgia')
        p2 = cell.add_paragraph()
        p2.paragraph_format.space_after = Pt(0)
        run(p2, lbl, 9, color=BODY)
    return t


# ---------------------------------------------------------------- the portfolio
def create_standard_portfolio_docx(output_path, img_path):
    here = os.path.dirname(os.path.abspath(output_path))
    shot = lambda n: os.path.join(here, "assets", "print", n)

    doc = docx.Document()
    for section in doc.sections:
        section.page_width = Inches(8.27)   # A4
        section.page_height = Inches(11.69)
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.footer_distance = Inches(0.35)
        section.different_first_page_header_footer = True
        footer(section)

    normal = doc.styles['Normal']
    normal.font.name = 'Calibri'
    normal.font.size = Pt(10)
    normal.font.color.rgb = BODY

    # =================================================== 1. COVER
    para(doc, after=0, before=18)
    if os.path.exists(img_path):
        p = para(doc, after=18, align=WD_ALIGN_PARAGRAPH.CENTER)
        p.add_run().add_picture(img_path, width=Inches(2.35))

    p = para(doc, after=2, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "MUHAMMAD WAQAS", 30, bold=True, color=NAVY, font='Georgia')
    p = para(doc, after=16, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "P R O F E S S I O N A L    P O R T F O L I O", 10.5, bold=True, color=GOLD)

    p = para(doc, after=12)
    p._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="1" w:color="{GOLD_HEX}"/></w:pBdr>'))
    p = para(doc, after=10, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "Civil Engineering   ·   BIM & VDC (ISO 19650)   ·   Applied AI & LLM Engineering", 11, bold=True, color=NAVY)
    p = para(doc, after=16)
    p._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="1" w:color="C9BFA5"/></w:pBdr>'))

    p = para(doc, after=20, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "15+ years of railway, infrastructure and building delivery across Pakistan and the GCC — and the software that plans it.", 11, italic=True, color=MUTED, font='Georgia')

    # Founder band
    t = table(doc, 1, 1, [CONTENT_W])
    c = t.rows[0].cells[0]
    set_cell_background(c, "14182B")
    set_cell_margins(c, 200, 200, 260, 260)
    pc = c.paragraphs[0]
    pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pc.paragraph_format.space_after = Pt(3)
    run(pc, "FOUNDER  ·  LIVE", 8.5, bold=True, color=RGBColor(217, 182, 93))
    pc2 = c.add_paragraph()
    pc2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pc2.paragraph_format.space_after = Pt(3)
    run(pc2, "ArchiNotch — design your home, from plot to keys", 15, bold=True, color=RGBColor(246, 242, 233), font='Georgia')
    pc3 = c.add_paragraph()
    pc3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pc3.paragraph_format.space_after = Pt(0)
    add_link(pc3, ARCHINOTCH, "www.archinotch.com", size=11, bold=True, color="F1DCA0")
    run(pc3, "   ·   13 countries   ·   130 original designs   ·   English & Arabic", 9.5, color=RGBColor(191, 197, 214))

    p = para(doc, after=5, before=22, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "Associate Estate (Technical)  —  REDAMCO, Ministry of Railways", 11, bold=True, color=NAVY)
    p = para(doc, after=4, align=WD_ALIGN_PARAGRAPH.CENTER)
    run(p, "Islamabad, Pakistan   ·   +92 345 5862998   ·   ", 9.5, color=MUTED)
    add_link(p, "mailto:engrwaqas034@gmail.com", "engrwaqas034@gmail.com", size=9.5, color="4A5163")
    p = para(doc, after=0, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_link(p, PORTFOLIO, "engrwaqas034-ai.github.io/Personal_Portfolio", size=9.5)
    run(p, "   ·   ", 9.5, color=MUTED)
    add_link(p, LINKEDIN, "LinkedIn", size=9.5)
    run(p, "   ·   ", 9.5, color=MUTED)
    add_link(p, GITHUB, "GitHub", size=9.5)

    # =================================================== 2. EXECUTIVE SUMMARY
    section_header(doc, "Executive summary", "Profile & Professional Vision")
    body(doc,
         "Civil engineer with 15+ years delivering railway, infrastructure and multi-storey building projects across Pakistan and the GCC, now pairing "
         "that field record with ISO 19650 information management and applied AI. Currently Associate Estate (Technical) at REDAMCO (Ministry of Railways), "
         "leading technical appraisals, feasibility reviews and land-monetisation analysis on high-value public railway assets. Plannerly-certified ISO 19650 "
         "Information Manager (Levels 1–3) with production experience in Revit, Navisworks 4D/5D, Civil 3D and Primavera P6.")
    body(doc,
         "Founder of ArchiNotch (www.archinotch.com) — a home design and build planning platform, built and launched solo, now live in 13 countries. "
         "It turns a plot, a family brief and a budget into plot-fitted designs, 3D, interiors, a bill of quantities, a construction programme and drawings — "
         "the same chain of decisions I managed on site for fifteen years, now available to every home builder.")
    body(doc,
         "This portfolio documents four connected strands of practice: heavy civil and railway delivery, commercial estate and asset appraisal for the Ministry "
         "of Railways, ISO 19650 information management, and software for the construction sector. The intent throughout is the same — to shorten the distance "
         "between engineering judgement on site and the data that governs cost, programme and risk.", after=14)
    sub_heading(doc, "At a Glance", 14, GOLD, before=4)
    tiles(doc, [
        ("15+", "Years of civil & infrastructure delivery"),
        ("13", "Countries live on ArchiNotch"),
        ("130", "Original house designs in ArchiNotch"),
        ("7 yrs 7 mos", "Pakistan Railways — track, stations, bridges"),
        ("Levels 1–3", "Plannerly ISO 19650 Information Manager"),
        ("2 yrs 5 mos", "GCC / Oman — heavy structural steel & villas"),
    ])

    # =================================================== 3–4. ARCHINOTCH
    section_header(doc, "Founder  ·  2026 – present  ·  live", "ArchiNotch — Design Your Home, From Plot to Keys")
    p = para(doc, after=8, spacing=1.18)
    run(p, "Most families build a house once in their life — and decide the biggest purchase of it on sketches, guesses and rough quotes. "
           "I founded ArchiNotch to change that. Answer a few simple questions about your plot, family and budget, and ArchiNotch plans the whole home. ", 10, color=BODY)
    add_link(p, ARCHINOTCH, "www.archinotch.com", size=10, bold=True)
    picture(doc, shot("archinotch-home.jpg"), 5.9, after=8, caption="The ArchiNotch home page — www.archinotch.com")
    tiles(doc, [
        ("13", "Countries — Pakistan, India, Bangladesh, UAE, KSA, Qatar, UK, USA, Canada, Australia, South Africa, Nigeria, Kenya"),
        ("130", "Original house designs, plus designs drawn to fit your own plot"),
        ("EN · AR", "English everywhere; full Arabic for the Gulf"),
    ], num_size=17)
    sub_heading(doc, "One design. Ten steps.", 13, NAVY, before=12)
    steps = [
        ("01  Your inputs", "Plot, family, budget — one simple question at a time"),
        ("02  Floor plans", "Move, resize and add rooms"),
        ("03  Customise", "Furniture, colours and materials, room by room"),
        ("04  3D view", "Turn the house around, by day and by night"),
        ("05  Interior design", "A style and every room designed"),
        ("06  Walkthrough video", "A video tour of the future home"),
        ("07  Foundations", "Foundation plans, sizes and the concrete frame in 3D"),
        ("08  BOQ & estimate", "What the house will cost, item by item"),
        ("09  Construction programme", "Week by week, from approval to the keys"),
        ("10  Drawings & downloads", "Drawings, approval checks, PDF and Excel"),
    ]
    t = table(doc, 5, 2, [CONTENT_W / 2, CONTENT_W / 2])
    for i, (h, d) in enumerate(steps):
        cell = t.rows[i % 5].cells[i // 5]
        set_cell_margins(cell, 50, 50, 60, 60)
        pp = cell.paragraphs[0]
        pp.paragraph_format.space_after = Pt(0)
        run(pp, h, 9.5, bold=True, color=NAVY)
        run(pp, f"  —  {d}", 9, color=BODY)

    # page 4: how it was built
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    t = table(doc, 1, 2, [CONTENT_W / 2, CONTENT_W / 2])
    for cell, (img, cap) in zip(t.rows[0].cells, [("archinotch-journey.jpg", "The simple ten-step journey"), ("archinotch-designs.jpg", "Designs drawn for a 10-marla plot, with cost and time")]):
        set_cell_margins(cell, 0, 0, 40, 40)
        pp = cell.paragraphs[0]
        pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if os.path.exists(shot(img)):
            pp.add_run().add_picture(shot(img), width=Inches(CONTENT_W / 2 - 0.15))
        pc = cell.add_paragraph()
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run(pc, cap, 8.5, italic=True, color=MUTED)
    t = table(doc, 1, 2, [CONTENT_W / 2, CONTENT_W / 2])
    for cell, (img, cap) in zip(t.rows[0].cells, [("archinotch-interior.jpg", "Interior Studio — every room designed"), ("archinotch-3d.jpg", "3D view, sun and seasons")]):
        set_cell_margins(cell, 60, 0, 40, 40)
        pp = cell.paragraphs[0]
        pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if os.path.exists(shot(img)):
            pp.add_run().add_picture(shot(img), width=Inches(CONTENT_W / 2 - 0.15))
        pc = cell.add_paragraph()
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run(pc, cap, 8.5, italic=True, color=MUTED)

    sub_heading(doc, "What I built", 13, GOLD, before=12)
    for b in [
        "The whole product, solo — product design, the design and cost engines, the 3D, the interiors, the guided ten-step journey, accounts, payments and hosting.",
        "Local units, money and building rules for every country: marla, kanal, lakh and crore in Pakistan; metres and millions with Arabic in the Gulf; feet and dollars in the USA.",
        "Paid plans — a 15-day free trial, a project pass, monthly and yearly — with card payments accepted worldwide and payouts to Pakistan.",
        "After launch, first users asked for something simpler, so I redesigned the experience into a step-by-step journey while keeping every feature.",
    ]:
        dash(doc, b)
    label(doc, "Stack")
    body(doc, "React 19  ·  TypeScript  ·  Three.js  ·  Node.js  ·  PostgreSQL  ·  Render  ·  Cloudflare  ·  Polar payments  ·  English/Arabic i18n", 9.5, after=6)
    t = table(doc, 1, 1, [CONTENT_W])
    c = t.rows[0].cells[0]
    set_cell_background(c, TINT)
    set_cell_margins(c, 160, 160, 220, 220)
    pq = c.paragraphs[0]
    pq.paragraph_format.space_after = Pt(4)
    run(pq, "“As a solo founder in Pakistan, getting global payments approved took persistence: two payment providers said no before the right one said yes. "
            "Every ‘no’ taught me something, and today ArchiNotch accepts payments from customers worldwide.”", 10.5, italic=True, color=NAVY, font='Georgia')
    pq2 = c.add_paragraph()
    pq2.paragraph_format.space_after = Pt(0)
    run(pq2, "— Muhammad Waqas, launch post, November 2026   ·   Try it free for 15 days: ", 8.5, color=MUTED)
    add_link(pq2, ARCHINOTCH, "www.archinotch.com", size=8.5, bold=True)

    # =================================================== 5. TECHNICAL MATRIX
    section_header(doc, "Technical matrix", "Core Capabilities & Tool Ecosystem")
    for title, desc in [
        ("BIM & VDC", "Autodesk Revit (Architecture & Structure), Navisworks Manage (clash detection, 4D/5D), Civil 3D (corridors, earthwork cut/fill), Autodesk Construction Cloud / BIM 360, ReCap Pro (Scan to BIM), Twinmotion, Enscape, ETABS, AutoCAD 2D & 3D"),
        ("Standards & Delivery", "ISO 19650 (EIR, BEP, CDE, AIM, COBie), Plannerly, Primavera P6, Critical Path Method, Earned Value Management, FIDIC forms of contract, MS Project"),
        ("Product & Software Engineering", "React, TypeScript, Three.js (WebGL 3D), Node.js, PostgreSQL, REST APIs, payments and webhooks, cloud hosting (Render, Cloudflare), automated testing, Git & GitHub, HTML / CSS / JavaScript"),
        ("Applied AI", "Python, LLM application development, Retrieval-Augmented Generation (RAG), vector databases (ChromaDB), embeddings (Sentence Transformers / OpenAI), prompt engineering, Streamlit, FastAPI, n8n agentic automation"),
        ("Survey, GIS & QS", "GIS land surveying, topographic survey, point-cloud capture, setting out, encroachment and right-of-way management, quantity take-off, BBS, rate analysis, cost estimation"),
    ]:
        sub_heading(doc, title, 12, GOLD, before=6)
        body(doc, desc, 9.5, after=6)
    sub_heading(doc, "Competency Index", 13, NAVY, before=10)
    comps = [
        "Technical Feasibility & Project Appraisal", "Railway Infrastructure & Track Renewals", "Estate Asset Monetisation & Valuation",
        "ISO 19650 Information Management", "4D Sequencing & 5D Cost Modelling", "Contract Administration & FIDIC Claims",
        "Quantity Surveying, BOQ, BBS & IPCs", "GIS Land Survey & ROW Management", "Product Design & SaaS Launch",
        "Full-Stack Web & 3D Development", "AI/LLM Application Engineering (RAG)", "Agentic Workflow Automation (n8n)",
    ]
    t = table(doc, 6, 2, [CONTENT_W / 2, CONTENT_W / 2])
    for i, cpt in enumerate(comps):
        cell = t.rows[i % 6].cells[i // 6]
        set_cell_margins(cell, 30, 30, 40, 40)
        pp = cell.paragraphs[0]
        pp.paragraph_format.space_after = Pt(0)
        run(pp, "–  ", 9.5, color=GOLD)
        run(pp, cpt, 9.5, color=BODY)

    # =================================================== 6. APPLIED AI SYSTEMS
    section_header(doc, "Applied AI for AEC", "Engineered AI & Software Systems")
    body(doc, "Each system below removes a specific, repeated bottleneck in construction practice. Both are written in Python and developed against real project documentation rather than synthetic data.", 10, after=6)

    sub_heading(doc, "Construction Claim & EOT Analyzer", 14, GOLD, before=6)
    p = para(doc, after=6)
    run(p, "LLM + Retrieval-Augmented Generation platform for FIDIC Extension-of-Time claims   ·   ", 9.5, italic=True, color=MUTED)
    add_link(p, "https://github.com/engrwaqas034-AI/Construction_Claim_Analyzer", "GitHub repository", size=9.5)
    label(doc, "The problem")
    body(doc, "Extension-of-Time claims under FIDIC demand that an engineer read across contract clauses, correspondence, programme records and delay narratives at once. The evidence is scattered, the clause tests are precise, and assessment is slow and inconsistent between reviewers.", 9.5, after=4)
    label(doc, "How it was built")
    for b in [
        "Document ingestion and chunking layer that normalises contracts, claim submissions and knowledge-base material into retrievable passages.",
        "Dual embedding path — local Sentence Transformers or OpenAI — selectable by configuration, so the system runs with or without external API access.",
        "Persistent ChromaDB vector store with clause-level retrieval; RAG orchestration that routes retrieved context to the LLM for reasoned assessment.",
        "Streamlit / FastAPI analyst front end, OCR for scanned documents, automated claim reports, a pytest suite and Docker packaging.",
    ]:
        dash(doc, b, 9.5)
    label(doc, "Outcome")
    body(doc, "Turns a multi-day manual document review into an interrogable, evidence-linked assessment covering entitlement, delay events, critical-path disruption and dispute-resolution scoring. Built during the CITADEL–Edversity Tech Fellowship 2026.", 9.5, after=12)

    sub_heading(doc, "AI BOQ & Quantity Generator", 14, GOLD, before=6)
    p = para(doc, after=6)
    run(p, "Automated take-off and bar bending schedule pipeline", 9.5, italic=True, color=MUTED)
    label(doc, "The problem")
    body(doc, "Quantity take-off from drawings and models is repetitive, error-prone and consumes estimator time that should go to rate build-up and commercial judgement.", 9.5, after=4)
    label(doc, "How it was built")
    for b in [
        "Extraction of structural parameters directly from architectural inputs and BIM models.",
        "Automated computation of concrete volumes and bar bending schedules (BBS).",
        "Material take-off generation and export into estimation-ready spreadsheets.",
    ]:
        dash(doc, b, 9.5)
    label(doc, "Outcome")
    body(doc, "Shifts estimator effort from measurement to commercial analysis and reduces transcription error in the take-off chain. The same quantity logic grew into ArchiNotch's bill of quantities.", 9.5)

    # =================================================== 7. PROJECTS
    section_header(doc, "Project portfolio", "Civil, BIM & Infrastructure Projects")
    for title, tags, desc in [
        ("Government Primary School, Khyber Pakhtunkhwa — 3D/4D/5D BIM Delivery (BIMPACC)", "Revit  |  Navisworks 4D  |  Primavera P6  |  Twinmotion",
         "Full BIM lifecycle delivery: architectural and structural modelling in Revit, clash detection and 4D construction sequencing in Navisworks, and 5D cost tracking against Primavera P6. Coordinated clash resolution reduced site rework by approximately 15%."),
        ("REDAMCO Railway Estate & Track Infrastructure", "Estate Appraisal  |  Track Engineering  |  GIS Land Survey  |  Feasibility",
         "Technical project appraisals and land-monetisation feasibility studies on Ministry of Railways commercial assets; earlier, track renewals, station rehabilitation, bridge maintenance and GIS land mapping for Pakistan Railways."),
        ("Sohar Steel Mill Structure & Residential Villas, Oman", "Structural Steel  |  Precast Erection  |  RCC Slope Protection  |  GCC Delivery",
         "More than two years in Muscat and Sohar overseeing heavy structural steel mill framing, precast element erection, RCC slope protection, access ramps and batching plant coordination."),
        ("Housing Directorate GHQ — Askari 5, 11 & 14", "2×G+4 Multi-Storey  |  Villas & Roads  |  BBS & IPCs  |  Primavera P6",
         "Almost three years supervising multi-storey residential blocks, luxury villas, internal road networks and utilities, with full commercial control of IPCs, RARs, deviation orders and BBS."),
        ("Civil 3D Road Infrastructure & Earthwork Optimisation", "Civil 3D  |  Corridor Design  |  Cut / Fill  |  Grading",
         "3D surfaces from survey point clouds, road corridor modelling, assemblies for lanes, shoulders and ditches, and earthwork cut/fill volume optimisation."),
        ("Modern Residential Villa — BIM Design & Visualisation", "Revit 3D  |  Twinmotion  |  Space Planning  |  2D Documentation",
         "Architectural layout and structural modelling in Revit with real-time Twinmotion walkthrough rendering and coordinated 2D construction drawings."),
    ]:
        sub_heading(doc, title, 12, NAVY, before=8)
        p = para(doc, after=3, keep=True)
        run(p, tags, 8.5, bold=True, color=GOLD)
        body(doc, desc, 9.5, after=6)

    # =================================================== 8. ISO 19650 + RECOGNITION
    section_header(doc, "Information management", "ISO 19650 Delivery Framework")
    body(doc, "Certified Plannerly Information Manager at Levels 1, 2 and 3 (2025). The framework below is the delivery sequence applied on BIM/VDC appointments — from defining what the appointing party needs, through to verified asset handover.", 10, after=10)
    t = table(doc, 4, 2, [0.9, CONTENT_W - 0.9])
    for i, (num, title, desc) in enumerate([
        ("01", "Appointing Party EIR", "Exchange Information Requirements, asset information goals and procurement documentation."),
        ("02", "Pre / Post-Award BEP", "BIM Execution Plan, CDE architecture set-up, responsibility matrix and software delivery standards."),
        ("03", "Collaborative Production", "Work-in-progress, shared, published and archived CDE states; clash detection; compliant container naming."),
        ("04", "Asset Information Handover", "Asset Information Model verification, COBie data extraction and digital-twin handover."),
    ]):
        cn, ct = t.rows[i].cells
        for cc in (cn, ct):
            set_cell_background(cc, TINT)
        set_cell_margins(cn, 130, 130, 140, 60)
        set_cell_margins(ct, 130, 130, 80, 160)
        cn.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        pn = cn.paragraphs[0]
        pn.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run(pn, num, 22, bold=True, color=GOLD, font='Georgia')
        pt = ct.paragraphs[0]
        pt.paragraph_format.space_after = Pt(2)
        run(pt, title, 11, bold=True, color=NAVY, font='Georgia')
        pd = ct.add_paragraph()
        pd.paragraph_format.space_after = Pt(0)
        run(pd, desc, 9.5, color=BODY)

    sub_heading(doc, "Speaking & Recognition", 15, NAVY, before=22)
    for when, what, desc in [
        ("Panellist  ·  22 Sep 2026", "The Impact Generation 2026 — Pathfinder CITADEL, Islamabad",
         "“From Scroll to Impact”: how Gen Z can use technology — and AI in particular — to build products that create real social and economic value."),
        ("Graduate  ·  2026", "CITADEL–Edversity Tech Fellowship — Applied AI & LLM Engineering",
         "Built an AI construction claims and Extension-of-Time assessment system during the fellowship."),
        ("Founder  ·  Nov 2026", "ArchiNotch launched worldwide",
         "Solo-founded from Pakistan and launched with paid plans and a 15-day free trial — www.archinotch.com."),
    ]:
        p = para(doc, after=0, before=6, keep=True)
        run(p, when.upper(), 8.5, bold=True, color=GOLD)
        p = para(doc, after=1, keep=True)
        run(p, what, 11, bold=True, color=NAVY, font='Georgia')
        body(doc, desc, 9.5, after=4)

    # =================================================== 9. EXPERIENCE
    section_header(doc, "Career journey", "Professional Experience")
    for title, comp, meta, bullets in [
        ("Founder", "ArchiNotch — www.archinotch.com", "Islamabad, Pakistan  ·  2026 – Present", [
            "Founded ArchiNotch and built the full product solo — product design, design and cost engines, 3D and interiors, the guided user journey, accounts, payments and hosting.",
            "Launched worldwide in November 2026: 13 countries, 130 original designs, English and Arabic, paid plans with card payments accepted globally.",
        ]),
        ("Associate Estate (Technical)", "REDAMCO — Railway Estate Development & Marketing Company, Ministry of Railways", "Islamabad, Pakistan  ·  Dec 2025 – Present", [
            "Technical appraisals, execution feasibility reviews and structural/infrastructure evaluations for high-value Ministry of Railways estate projects.",
            "Supports senior management and business development on land-monetisation strategy, commercial joint ventures, proposals and revenue optimisation.",
            "Engineering risk assessments, lease compliance audits and contract reviews; introduces GIS asset mapping and BIM-based monitoring.",
        ]),
        ("BIM Engineer (part-time, remote)", "BIMPACC (BIMPak)", "Pakistan  ·  Aug 2024 – Oct 2025", [
            "Delivered a complete BIM project for a Government Primary School in KPK: Revit architecture & structure, Navisworks clash detection, construction documents, quantity take-offs, Twinmotion visuals and a Primavera P6 plan.",
        ]),
        ("Inspector of Works / Infrastructure Engineer", "Pakistan Railways (Public Sector Client)", "Pakistan  ·  May 2018 – Dec 2025 (7 yrs 7 mos)", [
            "Planned, executed and monitored track renewals, station rehabilitation and bridge maintenance.",
            "Directed GIS land and topographic surveys, cleared right-of-way encroachments and maintained railway land boundary records.",
            "Prepared estimates, budgets and drawings; secured project sanctions; supervised contractors, measurements, quality and interim payments.",
        ]),
        ("Site Engineer (Civil)", "Shah Zaman Constructions (Pvt) Ltd — DHA / Emaar Housing Project", "Islamabad, Pakistan  ·  Mar 2017 – Jan 2018", [
            "IPCs, variation orders and claims within Primavera P6 schedules; BBS, material demands, BOQ compliance and subcontractor payment verification.",
        ]),
        ("Site Engineer (Civil)", "Construction Invadar (Pvt) Ltd — Housing Directorate GHQ (Askari 5, 11 & 14)", "Rawalpindi, Pakistan  ·  Oct 2013 – Jul 2016", [
            "2×G+4 residential blocks, luxury villas, internal roads and infrastructure; IPCs, RARs, deviation orders, concrete testing and subcontractor billing.",
        ]),
        ("Site Engineer (Civil)", "Al Raak International LLC", "Muscat & Sohar, Sultanate of Oman  ·  May 2011 – Sep 2013", [
            "Heavy structural steel framing for the Sohar Steel Mill and luxury villas; precast erection, RCC slope protection, ramps, grading and batching plant coordination.",
        ]),
        ("Sub Engineer & Site Supervisor (Civil)", "Al Subhan Corporation  ·  IKSA Constructions", "Rawalpindi, Pakistan  ·  Jan 2010 – Jan 2011", [
            "Structural concrete and steel works, layout surveys, labour allocation, material inventory and daily progress reporting.",
        ]),
    ]:
        p = para(doc, after=0, before=6, keep=True)
        run(p, title, 11.5, bold=True, color=NAVY, font='Georgia')
        p = para(doc, after=1, keep=True)
        run(p, comp, 9.5, bold=True, color=GOLD)
        p = para(doc, after=3, keep=True)
        run(p, meta, 8.5, italic=True, color=MUTED)
        for b in bullets:
            dash(doc, b, 9.5)

    # =================================================== 10. QUALIFICATIONS & CONTACT
    section_header(doc, "Qualifications", "Education & Certifications")
    sub_heading(doc, "Academic Qualifications", 13, NAVY, before=0)
    for deg, meta, desc in [
        ("Applied AI & LLM Engineering — Tech Fellowship", "CITADEL–Edversity, Islamabad  ·  2025 – 2026", "AI agentic workflows, LLM and RAG architecture, AI automation for the AEC sector."),
        ("Post Graduate Diploma — BIM & Construction Management", "BRAINS Institute, Peshawar  ·  2025", "Revit, Navisworks 4D/5D, ISO 19650, Primavera P6 and Civil 3D."),
        ("BS (Hons) Civil Technology", "Preston University Kohat — Islamabad Campus  ·  2019", "CGPA 3.6 / 4.0. RCC design, steel structures, highway and tunnel engineering, structural theory."),
        ("Bachelor of Arts — Journalism & Education", "University of Sargodha  ·  2015", "Mass communication, media and education."),
        ("Diploma of Associate Engineer (DAE) — Civil", "Government College of Technology, Rasul, Mandi Bahauddin  ·  2009", "70%. Quantity surveying, surveying, soil mechanics and construction execution."),
    ]:
        p = para(doc, after=0, keep=True)
        run(p, deg, 10, bold=True, color=NAVY)
        p = para(doc, after=1, keep=True)
        run(p, meta, 8.5, italic=True, color=GOLD)
        body(doc, desc, 9, after=5)

    sub_heading(doc, "Certifications & Accreditation", 13, NAVY, before=8)
    for c in [
        "ISO 19650 Certified Information Manager — Levels 1, 2 & 3 (Expert) — Plannerly (2025)",
        "Python for Data Science — IBM (2026)",
        "Mastering BIM with ISO 19650 — BIMPACC (2025)",
        "CanBIM Foundations Proficient (S4) — Skill Development Council Canada (2025)",
        "Autodesk Civil 3D — Skill Development Council Canada (2025)",
        "Full-Stack Web Development — Talha Tariq LMS (2025)",
        "AI Agentic Workflows & Automation (n8n) — Skool Community (2025)",
        "Revit Architecture — PNY Trainings (2024)   ·   AutoCAD 2D & 3D — E-Hunar (2024)",
        "Primavera P6 Construction Management — Primavera Institute (2022)",
        "Graduate Engineering Technologist — National Technology Council (NTC) Pakistan (2019)",
    ]:
        dash(doc, c, 9.5)

    sub_heading(doc, "Get in Touch", 15, NAVY, before=16)
    body(doc, "Open to BIM / VDC information management appointments, infrastructure and estate technical advisory, AI engineering for construction — and partners and investors for ArchiNotch.", 10, after=8)
    for lbl, val, url in [
        ("Email", "engrwaqas034@gmail.com", "mailto:engrwaqas034@gmail.com"),
        ("Phone", "+92 345 5862998", None),
        ("Location", "Islamabad, Pakistan", None),
        ("ArchiNotch", "www.archinotch.com  ·  hello@archinotch.com", ARCHINOTCH),
        ("Web portfolio", "engrwaqas034-ai.github.io/Personal_Portfolio", PORTFOLIO),
        ("LinkedIn", "linkedin.com/in/muhammad-waqas-27b232214", LINKEDIN),
        ("GitHub", "github.com/engrwaqas034-AI", GITHUB),
    ]:
        p = para(doc, after=3)
        run(p, f"{lbl}  —  ", 10, bold=True, color=NAVY)
        if url:
            add_link(p, url, val, size=10)
        else:
            run(p, val, 10, color=BODY)

    doc.save(output_path)
    print(f"Portfolio DOCX generated: {output_path}")


if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    create_standard_portfolio_docx(os.path.join(here, "Engr_Muhammad_Waqas_Portfolio.docx"), os.path.join(here, "assets", "waqas-portrait.jpg"))
