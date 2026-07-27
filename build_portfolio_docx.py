import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=140, bottom=140, left=180, right=180):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('w:top', top), ('w:bottom', bottom), ('w:left', left), ('w:right', right)]:
        node = OxmlElement(m)
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def add_category_header(doc, cat_text, title_text):
    p_cat = doc.add_paragraph()
    p_cat.paragraph_format.space_before = Pt(12)
    p_cat.paragraph_format.space_after = Pt(2)
    p_cat.paragraph_format.keep_with_next = True
    
    r_cat = p_cat.add_run(cat_text.upper())
    r_cat.font.name = 'Calibri'
    r_cat.font.size = Pt(8.5)
    r_cat.font.bold = True
    r_cat.font.color.rgb = RGBColor(161, 61, 45) # Rust / Terracotta accent
    
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(12)
    p_title.paragraph_format.keep_with_next = True
    
    r_title = p_title.add_run(title_text)
    r_title.font.name = 'Georgia'
    r_title.font.size = Pt(18)
    r_title.font.bold = True
    r_title.font.color.rgb = RGBColor(15, 23, 42) # Slate 900
    
    # Bottom border accent line
    pPr = p_title._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="6" w:color="334155"/></w:pBdr>')
    pPr.append(pBdr)
    return p_title

def add_page_footer(doc, page_num):
    p_ft = doc.add_paragraph()
    p_ft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ft.paragraph_format.space_before = Pt(18)
    p_ft.paragraph_format.space_after = Pt(0)
    r_ft = p_ft.add_run(f"Muhammad Waqas  ·  Professional Portfolio  ·  {page_num}")
    r_ft.font.name = 'Calibri'
    r_ft.font.size = Pt(8.5)
    r_ft.font.color.rgb = RGBColor(148, 163, 184)

def create_standard_portfolio_docx(output_path, img_path):
    doc = docx.Document()

    # Page Margins (0.75 inch)
    for section in doc.sections:
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    # Normal Style
    normal_style = doc.styles['Normal']
    normal_style.font.name = 'Calibri'
    normal_style.font.size = Pt(10)
    normal_style.font.color.rgb = RGBColor(51, 65, 85)

    # ==========================================
    # PAGE 1: COVER PAGE
    # ==========================================
    p_spacer = doc.add_paragraph()
    p_spacer.paragraph_format.space_before = Pt(30)

    # Profile Image Centered
    if os.path.exists(img_path):
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_after = Pt(20)
        p_img.add_run().add_picture(img_path, width=Inches(2.0))

    # Name
    p_name = doc.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_name.paragraph_format.space_after = Pt(4)
    r_name = p_name.add_run("MUHAMMAD WAQAS")
    r_name.font.name = 'Georgia'
    r_name.font.size = Pt(28)
    r_name.font.bold = True
    r_name.font.color.rgb = RGBColor(15, 23, 42)

    # Subtitle Tracking
    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(16)
    r_sub = p_sub.add_run("P R O F E S S I O N A L   P O R T F O L I O")
    r_sub.font.name = 'Calibri'
    r_sub.font.size = Pt(11)
    r_sub.font.bold = True
    r_sub.font.color.rgb = RGBColor(161, 61, 45)

    # Horizontal Line
    p_line1 = doc.add_paragraph()
    p_line1.paragraph_format.space_after = Pt(14)
    pPr = p_line1._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="1" w:color="A13D2D"/></w:pBdr>')
    pPr.append(pBdr)

    # Core Specialties
    p_spec = doc.add_paragraph()
    p_spec.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_spec.paragraph_format.space_after = Pt(10)
    r_sp = p_spec.add_run("Civil Engineering   ·   BIM & VDC (ISO 19650)   ·   Applied AI & LLM Engineering")
    r_sp.font.name = 'Calibri'
    r_sp.font.size = Pt(11)
    r_sp.font.bold = True
    r_sp.font.color.rgb = RGBColor(30, 41, 59)

    # Horizontal Line 2
    p_line2 = doc.add_paragraph()
    p_line2.paragraph_format.space_after = Pt(16)
    pPr2 = p_line2._p.get_or_add_pPr()
    pBdr2 = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="1" w:color="334155"/></w:pBdr>')
    pPr2.append(pBdr2)

    # Tagline Italic
    p_tag = doc.add_paragraph()
    p_tag.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tag.paragraph_format.space_after = Pt(30)
    r_tag = p_tag.add_run("15+ Years Infrastructure, Railway & Building Delivery across Pakistan and the GCC")
    r_tag.font.name = 'Georgia'
    r_tag.font.size = Pt(10.5)
    r_tag.font.italic = True
    r_tag.font.color.rgb = RGBColor(71, 85, 105)

    # Role & Contact Details Centered
    p_role = doc.add_paragraph()
    p_role.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_role.paragraph_format.space_after = Pt(6)
    r_r = p_role.add_run("Associate Estate (Technical)  —  REDAMCO, Ministry of Railways")
    r_r.font.name = 'Calibri'
    r_r.font.size = Pt(11)
    r_r.font.bold = True
    r_r.font.color.rgb = RGBColor(15, 23, 42)

    p_c1 = doc.add_paragraph()
    p_c1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_c1.paragraph_format.space_after = Pt(4)
    r_c1 = p_c1.add_run("Islamabad, Pakistan   ·   +92 345 5862998   ·   engrwaqas034@gmail.com")
    r_c1.font.name = 'Calibri'
    r_c1.font.size = Pt(9.5)
    r_c1.font.color.rgb = RGBColor(71, 85, 105)

    p_c2 = doc.add_paragraph()
    p_c2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_c2.paragraph_format.space_after = Pt(40)
    r_c2 = p_c2.add_run("engrwaqas034-ai.github.io/Personal_Portfolio   ·   github.com/engrwaqas034-AI")
    r_c2.font.name = 'Calibri'
    r_c2.font.size = Pt(9.5)
    r_c2.font.color.rgb = RGBColor(161, 61, 45)

    add_page_footer(doc, 1)

    # ==========================================
    # PAGE 2: EXECUTIVE SUMMARY
    # ==========================================
    doc.add_page_break()

    add_category_header(doc, "E X E C U T I V E   S U M M A R Y", "Profile & Professional Vision")

    p_body1 = doc.add_paragraph()
    p_body1.paragraph_format.space_after = Pt(10)
    p_body1.paragraph_format.line_spacing = 1.2
    p_body1.add_run(
        "Civil engineer with 15+ years delivering railway, infrastructure and multi-storey building projects across Pakistan and the GCC, "
        "now pairing that field record with ISO 19650 information management and applied AI/LLM engineering. Currently Associate Estate (Technical) "
        "at REDAMCO (Ministry of Railways), leading technical appraisals, feasibility reviews and land monetisation analysis on high-value public railway assets. "
        "Certified Plannerly ISO 19650 Information Manager (Levels 1-3) with production experience in Revit, Navisworks 4D/5D, Civil 3D and Primavera P6. "
        "Designs and ships Python/LLM systems for the AEC sector, including a FIDIC-based retrieval-augmented platform for Extension-of-Time claim analysis "
        "and a generative floor-plan engine that exports directly to BIM/CAD."
    )

    p_body2 = doc.add_paragraph()
    p_body2.paragraph_format.space_after = Pt(20)
    p_body2.paragraph_format.line_spacing = 1.2
    p_body2.add_run(
        "This portfolio documents four connected strands of practice: heavy civil and railway infrastructure delivery, commercial estate and asset appraisal "
        "for the Ministry of Railways, ISO 19650 information management across the BIM/VDC lifecycle, and a growing body of applied AI systems purpose-built "
        "for the construction sector. The intent throughout is the same — to shorten the distance between engineering judgement on site and the data that "
        "governs cost, programme and risk."
    )

    # At a Glance Section
    p_glance_h = doc.add_paragraph()
    p_glance_h.paragraph_format.space_after = Pt(10)
    r_gh = p_glance_h.add_run("At a Glance")
    r_gh.font.name = 'Georgia'
    r_gh.font.size = Pt(14)
    r_gh.font.bold = True
    r_gh.font.color.rgb = RGBColor(161, 61, 45)

    # Table for Glance Grid (2 rows x 3 cols inside light background)
    tbl_glance = doc.add_table(rows=2, cols=3)
    tbl_glance.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_glance.autofit = False

    glance_data = [
        [("15+", "Years civil & infrastructure delivery"),
         ("7 yrs 7 mos", "Pakistan Railways — track, stations, bridges"),
         ("2 yrs 5 mos", "GCC / Oman heavy structural steel & villas")],
        [("Levels 1-3", "Plannerly ISO 19650 Information Manager"),
         ("3", "Production AI systems built for AEC"),
         ("4D / 5D", "Navisworks sequencing & cost modelling")]
    ]

    for r_idx, row in enumerate(tbl_glance.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.width = Inches(2.25)
            set_cell_background(cell, "F1F5F9") # Slate 100 tint
            set_cell_margins(cell, top=120, bottom=120, left=140, right=140)
            
            num, label = glance_data[r_idx][c_idx]
            p_n = cell.paragraphs[0]
            p_n.paragraph_format.space_after = Pt(2)
            r_num = p_n.add_run(num)
            r_num.font.name = 'Georgia'
            r_num.font.size = Pt(18)
            r_num.font.bold = True
            r_num.font.color.rgb = RGBColor(161, 61, 45)

            p_l = cell.add_paragraph()
            p_l.paragraph_format.space_after = Pt(0)
            r_lbl = p_l.add_run(label)
            r_lbl.font.name = 'Calibri'
            r_lbl.font.size = Pt(9)
            r_lbl.font.color.rgb = RGBColor(71, 85, 105)

    add_page_footer(doc, 2)

    # ==========================================
    # PAGE 3: TECHNICAL MATRIX
    # ==========================================
    doc.add_page_break()

    add_category_header(doc, "T E C H N I C A L   M A T R I X", "Core Capabilities & Tool Ecosystem")

    tech_sections = [
        ("BIM & VDC", "Autodesk Revit (Architecture & Structure), Navisworks Manage (clash detection, 4D/5D), Civil 3D (corridors, earthwork cut/fill), Autodesk Construction Cloud / BIM 360, ReCap Pro, Twinmotion, ETABS, AutoCAD 2D & 3D"),
        ("Standards & Delivery", "ISO 19650 (EIR, BEP, CDE, AIM, COBie), Plannerly, Primavera P6, Critical Path Method, Earned Value Management, FIDIC forms of contract, MS Project"),
        ("AI & Software Engineering", "Python, LLM application development, Retrieval-Augmented Generation (RAG), vector databases (ChromaDB), embeddings (Sentence Transformers / OpenAI), prompt engineering, Streamlit, REST APIs, pytest, n8n agentic automation, HTML / CSS / JavaScript, Git & GitHub"),
        ("Survey, GIS & QS", "GIS land surveying, topographic survey, point-cloud capture, setting out, encroachment and right-of-way management, quantity take-off, rate analysis, cost estimation")
    ]

    for title, desc in tech_sections:
        p_th = doc.add_paragraph()
        p_th.paragraph_format.space_before = Pt(8)
        p_th.paragraph_format.space_after = Pt(2)
        p_th.paragraph_format.keep_with_next = True
        r_th = p_th.add_run(title)
        r_th.font.name = 'Georgia'
        r_th.font.size = Pt(12)
        r_th.font.bold = True
        r_th.font.color.rgb = RGBColor(161, 61, 45)

        p_td = doc.add_paragraph()
        p_td.paragraph_format.space_after = Pt(10)
        p_td.paragraph_format.line_spacing = 1.15
        r_td = p_td.add_run(desc)
        r_td.font.size = Pt(9.5)
        r_td.font.color.rgb = RGBColor(51, 65, 85)

    # Competency Index
    p_ci_h = doc.add_paragraph()
    p_ci_h.paragraph_format.space_before = Pt(10)
    p_ci_h.paragraph_format.space_after = Pt(6)
    r_cih = p_ci_h.add_run("Competency Index")
    r_cih.font.name = 'Georgia'
    r_cih.font.size = Pt(13)
    r_cih.font.bold = True
    r_cih.font.color.rgb = RGBColor(15, 23, 42)

    competencies = [
        "Technical Feasibility & Project Appraisal",
        "Railway Infrastructure & Track Renewals",
        "Estate Asset Monetisation & Valuation",
        "ISO 19650 Information Management",
        "4D Sequencing & 5D Cost Modelling",
        "Contract Administration & FIDIC Claims",
        "Quantity Surveying, BOQ, BBS & IPCs",
        "GIS Land Survey & ROW Management",
        "AI/LLM Application Engineering (RAG)",
        "Agentic Workflow Automation (n8n)",
        "Planning, CPM & Earned Value Management",
        "Multi-Storey & Structural Steel Execution"
    ]

    for comp in competencies:
        p_c = doc.add_paragraph()
        p_c.paragraph_format.space_after = Pt(3)
        p_c.paragraph_format.left_indent = Inches(0.15)
        r_b = p_c.add_run("–  ")
        r_b.font.color.rgb = RGBColor(161, 61, 45)
        r_txt = p_c.add_run(comp)
        r_txt.font.size = Pt(9.5)

    add_page_footer(doc, 3)

    # ==========================================
    # PAGE 4 & 5: APPLIED AI FOR AEC
    # ==========================================
    doc.add_page_break()

    add_category_header(doc, "A P P L I E D   A I   F O R   A E C", "Engineered AI & Software Systems")

    p_ai_intro = doc.add_paragraph()
    p_ai_intro.paragraph_format.space_after = Pt(14)
    p_ai_intro.paragraph_format.line_spacing = 1.15
    p_ai_intro.add_run(
        "Each system below was built to remove a specific, repeated bottleneck in construction practice — contractual claim assessment, "
        "early-stage layout generation, and quantity take-off. All are written in Python and developed against real project documentation rather than synthetic data."
    )

    # System 1: Construction Claim Analyzer
    p_sys1_h = doc.add_paragraph()
    p_sys1_h.paragraph_format.space_before = Pt(8)
    p_sys1_h.paragraph_format.space_after = Pt(2)
    p_sys1_h.paragraph_format.keep_with_next = True
    r_s1 = p_sys1_h.add_run("Construction Claim Analyzer")
    r_s1.font.name = 'Georgia'
    r_s1.font.size = Pt(13)
    r_s1.font.bold = True
    r_s1.font.color.rgb = RGBColor(161, 61, 45)

    p_sys1_sub = doc.add_paragraph()
    p_sys1_sub.paragraph_format.space_after = Pt(6)
    r_s1s = p_sys1_sub.add_run("LLM + Retrieval-Augmented Generation platform for FIDIC Extension-of-Time claims\n")
    r_s1s.font.italic = True
    r_s1s.font.size = Pt(9.5)
    r_s1s.font.color.rgb = RGBColor(100, 116, 139)
    r_s1l = p_sys1_sub.add_run("github.com/engrwaqas034-AI/Construction_Claim_Analyzer")
    r_s1l.font.size = Pt(9)
    r_s1l.font.color.rgb = RGBColor(161, 61, 45)

    p_prob1_t = doc.add_paragraph()
    p_prob1_t.paragraph_format.space_after = Pt(2)
    r_pr1t = p_prob1_t.add_run("The problem")
    r_pr1t.font.bold = True
    r_pr1t.font.size = Pt(9.5)
    r_pr1t.font.color.rgb = RGBColor(161, 61, 45)

    p_prob1 = doc.add_paragraph()
    p_prob1.paragraph_format.space_after = Pt(6)
    p_prob1.paragraph_format.line_spacing = 1.15
    p_prob1.add_run(
        "Extension-of-Time claims under FIDIC demand that an engineer read across contract clauses, correspondence, programme records and delay narratives simultaneously. "
        "The evidence is scattered, the clause tests are precise, and the assessment is slow and inconsistent between reviewers."
    )

    p_built1_t = doc.add_paragraph()
    p_built1_t.paragraph_format.space_after = Pt(2)
    r_bl1t = p_built1_t.add_run("How it was built")
    r_bl1t.font.bold = True
    r_bl1t.font.size = Pt(9.5)
    r_bl1t.font.color.rgb = RGBColor(161, 61, 45)

    b1_bullets = [
        "Document ingestion and chunking layer that normalises contracts, claim submissions and knowledge-base material into retrievable passages.",
        "Embedding generation with a dual path — local Sentence Transformers or OpenAI models — selectable by configuration so the system runs with or without external API access.",
        "Persistent ChromaDB vector store providing clause-level retrieval against the indexed corpus.",
        "RAG orchestration pipeline that assembles retrieved context and routes it to the LLM interface for reasoned assessment.",
        "Streamlit analyst front end for uploading a claim, interrogating the contract, and producing structured output.",
        "Config-driven settings module with environment-isolated credentials, plus a pytest suite and a setup verification script."
    ]
    for b in b1_bullets:
        pb = doc.add_paragraph()
        pb.paragraph_format.space_after = Pt(3)
        pb.paragraph_format.left_indent = Inches(0.15)
        rb = pb.add_run("–  ")
        rb.font.color.rgb = RGBColor(161, 61, 45)
        rt = pb.add_run(b)
        rt.font.size = Pt(9)

    p_st1 = doc.add_paragraph()
    p_st1.paragraph_format.space_before = Pt(4)
    p_st1.paragraph_format.space_after = Pt(4)
    r_st1t = p_st1.add_run("Stack\n")
    r_st1t.font.bold = True
    r_st1t.font.size = Pt(9.5)
    r_st1t.font.color.rgb = RGBColor(161, 61, 45)
    r_st1v = p_st1.add_run("Python  ·  OpenAI / local LLM fallback  ·  Sentence Transformers  ·  ChromaDB  ·  Streamlit  ·  pytest  ·  FIDIC  ·  Primavera P6")
    r_st1v.font.size = Pt(9)

    p_out1 = doc.add_paragraph()
    p_out1.paragraph_format.space_after = Pt(14)
    r_o1t = p_out1.add_run("Outcome\n")
    r_o1t.font.bold = True
    r_o1t.font.size = Pt(9.5)
    r_o1t.font.color.rgb = RGBColor(161, 61, 45)
    r_o1v = p_out1.add_run("Turns a multi-day manual document review into an interrogable, evidence-linked assessment covering entitlement, delay events, critical-path disruption and dispute-resolution scoring.")
    r_o1v.font.size = Pt(9)

    # System 2: AI-Architect
    p_sys2_h = doc.add_paragraph()
    p_sys2_h.paragraph_format.space_before = Pt(8)
    p_sys2_h.paragraph_format.space_after = Pt(2)
    p_sys2_h.paragraph_format.keep_with_next = True
    r_s2 = p_sys2_h.add_run("AI-Architect")
    r_s2.font.name = 'Georgia'
    r_s2.font.size = Pt(13)
    r_s2.font.bold = True
    r_s2.font.color.rgb = RGBColor(161, 61, 45)

    p_sys2_sub = doc.add_paragraph()
    p_sys2_sub.paragraph_format.space_after = Pt(4)
    r_s2s = p_sys2_sub.add_run("Generative layout engine with regulatory constraint solving and BIM/CAD export")
    r_s2s.font.italic = True
    r_s2s.font.size = Pt(9.5)
    r_s2s.font.color.rgb = RGBColor(100, 116, 139)

    p_prob2_t = doc.add_paragraph()
    p_prob2_t.paragraph_format.space_after = Pt(2)
    r_pr2t = p_prob2_t.add_run("The problem")
    r_pr2t.font.bold = True
    r_pr2t.font.size = Pt(9.5)
    r_pr2t.font.color.rgb = RGBColor(161, 61, 45)

    p_prob2 = doc.add_paragraph()
    p_prob2.paragraph_format.space_after = Pt(6)
    p_prob2.paragraph_format.line_spacing = 1.15
    p_prob2.add_run("Early-stage layout options are produced by hand, one at a time, and each one must be re-checked against setbacks, plot coverage and minimum room dimensions before it can be trusted.")

    p_built2_t = doc.add_paragraph()
    p_built2_t.paragraph_format.space_after = Pt(2)
    r_bl2t = p_built2_t.add_run("How it was built")
    r_bl2t.font.bold = True
    r_bl2t.font.size = Pt(9.5)
    r_bl2t.font.color.rgb = RGBColor(161, 61, 45)

    b2_bullets = [
        "Constraint-satisfaction solver that treats setbacks, room adjacency and minimum dimensions as hard constraints rather than post-hoc checks.",
        "Generative engine producing optimised 2D and 3D floor plan options from a brief.",
        "SVG rendering layer for immediate visual review in the browser.",
        "Coordinate-geometry exporter that hands clean geometry to BIM and CAD software instead of requiring a manual redraw."
    ]
    for b in b2_bullets:
        pb = doc.add_paragraph()
        pb.paragraph_format.space_after = Pt(3)
        pb.paragraph_format.left_indent = Inches(0.15)
        rb = pb.add_run("–  ")
        rb.font.color.rgb = RGBColor(161, 61, 45)
        rt = pb.add_run(b)
        rt.font.size = Pt(9)

    p_st2 = doc.add_paragraph()
    p_st2.paragraph_format.space_before = Pt(4)
    p_st2.paragraph_format.space_after = Pt(4)
    r_st2t = p_st2.add_run("Stack\n")
    r_st2t.font.bold = True
    r_st2t.font.size = Pt(9.5)
    r_st2t.font.color.rgb = RGBColor(161, 61, 45)
    r_st2v = p_st2.add_run("Python  ·  CSP solvers  ·  SVG engine  ·  BIM / CAD exporter  ·  Web front end")
    r_st2v.font.size = Pt(9)

    p_out2 = doc.add_paragraph()
    p_out2.paragraph_format.space_after = Pt(14)
    r_o2t = p_out2.add_run("Outcome\n")
    r_o2t.font.bold = True
    r_o2t.font.size = Pt(9.5)
    r_o2t.font.color.rgb = RGBColor(161, 61, 45)
    r_o2v = p_out2.add_run("Compresses the option-generation stage of concept design and guarantees that every option produced is already compliant with the regulatory envelope.")
    r_o2v.font.size = Pt(9)

    add_page_footer(doc, 4)

    # Page 5: Continuation of AI systems (AI BOQ & Quantity Generator)
    doc.add_page_break()

    p_sys3_h = doc.add_paragraph()
    p_sys3_h.paragraph_format.space_before = Pt(12)
    p_sys3_h.paragraph_format.space_after = Pt(2)
    p_sys3_h.paragraph_format.keep_with_next = True
    r_s3 = p_sys3_h.add_run("AI BOQ & Quantity Generator")
    r_s3.font.name = 'Georgia'
    r_s3.font.size = Pt(13)
    r_s3.font.bold = True
    r_s3.font.color.rgb = RGBColor(161, 61, 45)

    p_sys3_sub = doc.add_paragraph()
    p_sys3_sub.paragraph_format.space_after = Pt(6)
    r_s3s = p_sys3_sub.add_run("Automated take-off and bar bending schedule pipeline")
    r_s3s.font.italic = True
    r_s3s.font.size = Pt(9.5)
    r_s3s.font.color.rgb = RGBColor(100, 116, 139)

    p_prob3_t = doc.add_paragraph()
    p_prob3_t.paragraph_format.space_after = Pt(2)
    r_pr3t = p_prob3_t.add_run("The problem")
    r_pr3t.font.bold = True
    r_pr3t.font.size = Pt(9.5)
    r_pr3t.font.color.rgb = RGBColor(161, 61, 45)

    p_prob3 = doc.add_paragraph()
    p_prob3.paragraph_format.space_after = Pt(6)
    p_prob3.paragraph_format.line_spacing = 1.15
    p_prob3.add_run("Quantity take-off from drawings and models is repetitive, error-prone and consumes estimator time that should be spent on rate build-up and commercial judgement.")

    p_built3_t = doc.add_paragraph()
    p_built3_t.paragraph_format.space_after = Pt(2)
    r_bl3t = p_built3_t.add_run("How it was built")
    r_bl3t.font.bold = True
    r_bl3t.font.size = Pt(9.5)
    r_bl3t.font.color.rgb = RGBColor(161, 61, 45)

    b3_bullets = [
        "Extraction of structural parameters directly from architectural inputs and BIM models.",
        "Automated computation of concrete volumes and bar bending schedules (BBS).",
        "Material take-off generation and export into estimation-ready spreadsheet formats."
    ]
    for b in b3_bullets:
        pb = doc.add_paragraph()
        pb.paragraph_format.space_after = Pt(3)
        pb.paragraph_format.left_indent = Inches(0.15)
        rb = pb.add_run("–  ")
        rb.font.color.rgb = RGBColor(161, 61, 45)
        rt = pb.add_run(b)
        rt.font.size = Pt(9)

    p_st3 = doc.add_paragraph()
    p_st3.paragraph_format.space_before = Pt(4)
    p_st3.paragraph_format.space_after = Pt(4)
    r_st3t = p_st3.add_run("Stack\n")
    r_st3t.font.bold = True
    r_st3t.font.size = Pt(9.5)
    r_st3t.font.color.rgb = RGBColor(161, 61, 45)
    r_st3v = p_st3.add_run("Python  ·  Revit API  ·  Excel automation  ·  Quantity surveying logic")
    r_st3v.font.size = Pt(9)

    p_out3 = doc.add_paragraph()
    p_out3.paragraph_format.space_after = Pt(14)
    r_o3t = p_out3.add_run("Outcome\n")
    r_o3t.font.bold = True
    r_o3t.font.size = Pt(9.5)
    r_o3t.font.color.rgb = RGBColor(161, 61, 45)
    r_o3v = p_out3.add_run("Shifts estimator effort from measurement to commercial analysis and reduces transcription error in the take-off chain.")
    r_o3v.font.size = Pt(9)

    add_page_footer(doc, 5)

    # ==========================================
    # PAGE 6: PROJECT PORTFOLIO - CIVIL, BIM & INFRASTRUCTURE
    # ==========================================
    doc.add_page_break()

    add_category_header(doc, "P R O J E C T   P O R T F O L I O", "Civil, BIM & Infrastructure Projects")

    civil_projects = [
        ("Government Primary School, Khyber Pakhtunkhwa - 3D/4D/5D BIM Delivery",
         "Revit  |  Navisworks 4D  |  Primavera P6  |  Twinmotion",
         "Full BIM lifecycle delivery: architectural and structural modelling in Revit, 4D construction sequencing in Navisworks and 5D cost tracking against Primavera P6. Coordinated clash resolution reduced site rework by approximately 15%."),
        ("REDAMCO Railway Estate & Track Infrastructure",
         "Estate Appraisal  |  Track Engineering  |  GIS Land Survey  |  Feasibility",
         "Technical project appraisals, land monetisation feasibility studies, track renewals, station rehabilitation and GIS land mapping across Ministry of Railways commercial assets."),
        ("Sohar Steel Mill Structure & Residential Villas, Oman",
         "Structural Steel  |  Precast Erection  |  RCC Slope Protection  |  GCC Delivery",
         "28 months in Muscat and Sohar overseeing heavy structural steel mill framing, precast element erection, RCC slope protection, access ramps and batching plant coordination."),
        ("Housing Directorate GHQ - Askari 5, 11 & 14",
         "2 x G+4 Multi-Storey  |  Villas & Roads  |  BBS & IPCs  |  Primavera P6",
         "33 months supervising multi-storey residential blocks, luxury villas, internal road networks and utilities, with full commercial control of IPCs, RARs, deviation orders and BBS."),
        ("Civil 3D Road Infrastructure & Earthwork Optimisation",
         "Civil 3D  |  Corridor Design  |  Cut / Fill  |  Grading",
         "3D surface generation from survey point clouds, road corridor modelling, assembly configuration for lanes, shoulders and ditches, and earthwork cut/fill volume optimisation."),
        ("Modern Residential Villa - BIM Design & Visualisation",
         "Revit 3D  |  Twinmotion  |  Space Planning  |  2D Documentation",
         "Architectural layout and structural modelling in Revit with real-time Twinmotion walkthrough rendering and extraction of coordinated 2D construction drawings.")
    ]

    for p_t, p_m, p_d in civil_projects:
        p_h = doc.add_paragraph()
        p_h.paragraph_format.space_before = Pt(8)
        p_h.paragraph_format.space_after = Pt(2)
        p_h.paragraph_format.keep_with_next = True
        r_ht = p_h.add_run(p_t)
        r_ht.font.name = 'Georgia'
        r_ht.font.size = Pt(11.5)
        r_ht.font.bold = True
        r_ht.font.color.rgb = RGBColor(15, 23, 42)

        p_mt = doc.add_paragraph()
        p_mt.paragraph_format.space_after = Pt(3)
        p_mt.paragraph_format.keep_with_next = True
        r_mt = p_mt.add_run(p_m)
        r_mt.font.size = Pt(8.5)
        r_mt.font.bold = True
        r_mt.font.color.rgb = RGBColor(161, 61, 45)

        p_desc = doc.add_paragraph()
        p_desc.paragraph_format.space_after = Pt(10)
        p_desc.paragraph_format.line_spacing = 1.15
        r_ds = p_desc.add_run(p_d)
        r_ds.font.size = Pt(9)
        r_ds.font.color.rgb = RGBColor(51, 65, 85)

    add_page_footer(doc, 6)

    # ==========================================
    # PAGE 7: INFORMATION MANAGEMENT - ISO 19650
    # ==========================================
    doc.add_page_break()

    add_category_header(doc, "I N F O R M A T I O N   M A N A G E M E N T", "ISO 19650 Delivery Framework")

    p_iso_intro = doc.add_paragraph()
    p_iso_intro.paragraph_format.space_after = Pt(16)
    p_iso_intro.paragraph_format.line_spacing = 1.15
    p_iso_intro.add_run(
        "Certified Plannerly Information Manager at Levels 1, 2 and 3. The framework below is the delivery sequence applied on BIM/VDC appointments — "
        "from defining what the appointing party actually needs, through to verified asset handover."
    )

    # 4-Step Table Box (Shaded light gray container)
    tbl_iso = doc.add_table(rows=4, cols=2)
    tbl_iso.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_iso.autofit = False

    iso_steps = [
        ("01", "Appointing Party EIR", "Exchange Information Requirements definition, asset information goals and procurement documentation."),
        ("02", "Pre / Post Award BEP", "BIM Execution Plan preparation, CDE architecture set-up, responsibility matrix and software delivery standards."),
        ("03", "Collaborative Production", "Shared, Published and Archived CDE state management, clash detection and ISO 19650 compliant container naming."),
        ("04", "Asset Information Handover", "Asset Information Model verification, COBie data extraction and digital twin handover.")
    ]

    for idx, row in enumerate(tbl_iso.rows):
        cell_num = row.cells[0]
        cell_txt = row.cells[1]

        cell_num.width = Inches(0.9)
        cell_txt.width = Inches(5.8)

        set_cell_background(cell_num, "F1F5F9")
        set_cell_background(cell_txt, "F1F5F9")
        set_cell_margins(cell_num, top=140, bottom=140, left=140, right=100)
        set_cell_margins(cell_txt, top=140, bottom=140, left=100, right=140)

        num, title, desc = iso_steps[idx]

        p_n = cell_num.paragraphs[0]
        p_n.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_n = p_n.add_run(num)
        r_n.font.name = 'Georgia'
        r_n.font.size = Pt(22)
        r_n.font.bold = True
        r_n.font.color.rgb = RGBColor(161, 61, 45)

        p_t = cell_txt.paragraphs[0]
        p_t.paragraph_format.space_after = Pt(2)
        r_t = p_t.add_run(title)
        r_t.font.name = 'Georgia'
        r_t.font.size = Pt(11)
        r_t.font.bold = True
        r_t.font.color.rgb = RGBColor(15, 23, 42)

        p_d = cell_txt.add_paragraph()
        p_d.paragraph_format.space_after = Pt(0)
        r_d = p_d.add_run(desc)
        r_d.font.size = Pt(9)
        r_d.font.color.rgb = RGBColor(71, 85, 105)

    add_page_footer(doc, 7)

    # ==========================================
    # PAGE 8: CAREER JOURNEY - PROFESSIONAL EXPERIENCE
    # ==========================================
    doc.add_page_break()

    add_category_header(doc, "C A R E E R   J O U R N E Y", "Professional Experience")

    exp_roles = [
        ("Associate Estate (Technical)",
         "REDAMCO - Railways Estate Development & Marketing Company, Ministry of Railways",
         "Islamabad, Pakistan  ·  Dec 2025 - Present",
         [
             "Conduct technical appraisals, execution feasibility reviews and structural/infrastructural evaluations for high-value Ministry of Railways estate projects.",
             "Support the Senior Manager Estate and Business Development function on land monetisation strategy, commercial joint ventures, proposal preparation and revenue optimisation.",
             "Perform engineering risk assessments, lease compliance audits and contract reviews across commercial railway land assets nationwide.",
             "Introduce digital project monitoring, GIS asset mapping and BIM-based workflows to improve real-estate asset performance tracking and commercial delivery."
         ]),
        ("Inspector of Works / Infrastructure Engineer",
         "Pakistan Railways (Public Sector Client)",
         "Pakistan  ·  May 2018 - Dec 2025 (7 yrs 7 mos)",
         [
             "Planned, executed and monitored major railway infrastructure works including track renewals, station rehabilitation and bridge maintenance.",
             "Directed land and topographic surveys using GIS systems, cleared right-of-way encroachments and maintained railway land boundary records.",
             "Prepared cost estimates, engineering budgets, technical drawings and structural plans; liaised with government departments to secure project sanctions.",
             "Supervised contractors and verified measurements, quality compliance and interim payment certification against specification."
         ]),
        ("Site Engineer (Civil)",
         "Shah Zaman Constructions (Pvt) Ltd - DHA / Emaar Housing Project",
         "Islamabad, Pakistan  ·  Mar 2017 - Jan 2018 (10 mos)",
         [
             "Prepared Interim Payment Certificates (IPCs), variation orders and claims while maintaining Primavera P6 execution schedules within budget constraints.",
             "Managed Bar Bending Schedules (BBS), material demands, BOQ compliance and subcontractor payment verification."
         ]),
        ("Site Engineer (Civil)",
         "Construction Invadar (Pvt) Ltd - Housing Directorate GHQ (Askari 5, 11 & 14)",
         "Rawalpindi, Pakistan  ·  Oct 2013 - Jul 2016 (2 yrs 9 mos)",
         [
             "Supervised construction of 2 x G+4 residential blocks, luxury villas, internal road networks and site infrastructure.",
             "Managed IPCs, Running Account Receipts (RARs), deviation orders, concrete quality testing and subcontractor billing."
         ]),
        ("Site Engineer (Civil)",
         "Al Raak International LLC",
         "Muscat & Sohar, Sultanate of Oman  ·  May 2011 - Sep 2013 (2 yrs 5 mos)",
         [
             "Executed heavy structural steel mill framing for the Sohar Steel Mill project and luxury residential villas.",
             "Supervised precast concrete erection, RCC slope protection and access ramps, site grading and batching plant coordination."
         ])
    ]

    for title, comp, meta, bullets in exp_roles:
        p_rt = doc.add_paragraph()
        p_rt.paragraph_format.space_before = Pt(6)
        p_rt.paragraph_format.space_after = Pt(1)
        p_rt.paragraph_format.keep_with_next = True
        r_rt = p_rt.add_run(title)
        r_rt.font.name = 'Georgia'
        r_rt.font.size = Pt(12)
        r_rt.font.bold = True
        r_rt.font.color.rgb = RGBColor(15, 23, 42)

        p_cm = doc.add_paragraph()
        p_cm.paragraph_format.space_after = Pt(2)
        p_cm.paragraph_format.keep_with_next = True
        r_cm = p_cm.add_run(comp)
        r_cm.font.size = Pt(9.5)
        r_cm.font.bold = True
        r_cm.font.color.rgb = RGBColor(161, 61, 45)

        p_mt = doc.add_paragraph()
        p_mt.paragraph_format.space_after = Pt(4)
        p_mt.paragraph_format.keep_with_next = True
        r_mt = p_mt.add_run(meta)
        r_mt.font.size = Pt(8.5)
        r_mt.font.italic = True
        r_mt.font.color.rgb = RGBColor(100, 116, 139)

        for b in bullets:
            pb = doc.add_paragraph()
            pb.paragraph_format.space_after = Pt(2)
            pb.paragraph_format.left_indent = Inches(0.15)
            rb = pb.add_run("–  ")
            rb.font.color.rgb = RGBColor(161, 61, 45)
            rt = pb.add_run(b)
            rt.font.size = Pt(9)

    add_page_footer(doc, 8)

    # ==========================================
    # PAGE 9: QUALIFICATIONS & CONTACT
    # ==========================================
    doc.add_page_break()

    add_category_header(doc, "Q U A L I F I C A T I O N S", "Education & Certifications")

    # Academic Qualifications
    p_aq_h = doc.add_paragraph()
    p_aq_h.paragraph_format.space_before = Pt(4)
    p_aq_h.paragraph_format.space_after = Pt(6)
    r_aqh = p_aq_h.add_run("Academic Qualifications")
    r_aqh.font.name = 'Georgia'
    r_aqh.font.size = Pt(13)
    r_aqh.font.bold = True
    r_aqh.font.color.rgb = RGBColor(15, 23, 42)

    academics = [
        ("Applied AI & LLM Engineering", "Edersity, Islamabad  ·  2025 - 2026", "AI agentic workflows, LLM and RAG architecture, AI automation for the AEC sector."),
        ("Post Graduate Diploma - Building Information Modelling & Construction Management", "BRAINS Institute, Peshawar  ·  2025", "Revit, Navisworks 4D/5D, ISO 19650, Primavera P6 and Civil 3D."),
        ("BS (Hons) Civil Technology", "Preston University Kohat - Islamabad Campus  ·  2019", "CGPA 3.6 / 4.0. RCC design, steel structures, highway and tunnel engineering, structural theory."),
        ("Diploma of Associate Engineer (DAE) - Civil", "Government College of Technology, Rasul, Mandi Bahauddin  ·  2009", "70%. Quantity surveying, surveying, soil mechanics and construction execution.")
    ]

    for deg, meta, desc in academics:
        p_d = doc.add_paragraph()
        p_d.paragraph_format.space_after = Pt(1)
        p_d.paragraph_format.keep_with_next = True
        r_dt = p_d.add_run(deg)
        r_dt.font.bold = True
        r_dt.font.size = Pt(9.5)
        r_dt.font.color.rgb = RGBColor(15, 23, 42)

        p_m = doc.add_paragraph()
        p_m.paragraph_format.space_after = Pt(2)
        p_m.paragraph_format.keep_with_next = True
        r_mt = p_m.add_run(meta)
        r_mt.font.size = Pt(8.5)
        r_mt.font.italic = True
        r_mt.font.color.rgb = RGBColor(161, 61, 45)

        p_ds = doc.add_paragraph()
        p_ds.paragraph_format.space_after = Pt(6)
        r_dst = p_ds.add_run(desc)
        r_dst.font.size = Pt(9)
        r_dst.font.color.rgb = RGBColor(71, 85, 105)

    # Certifications & Accreditation
    p_ca_h = doc.add_paragraph()
    p_ca_h.paragraph_format.space_before = Pt(8)
    p_ca_h.paragraph_format.space_after = Pt(6)
    r_cah = p_ca_h.add_run("Certifications & Accreditation")
    r_cah.font.name = 'Georgia'
    r_cah.font.size = Pt(13)
    r_cah.font.bold = True
    r_cah.font.color.rgb = RGBColor(15, 23, 42)

    certs = [
        "Plannerly ISO 19650 Certified Information Manager - Levels 1, 2 & 3 (Expert)",
        "Mastering BIM with ISO 19650 - BIMPACC (2025)",
        "CanBIM Foundations Proficient (S4) - Skill Development Council Canada",
        "Autodesk Civil 3D Certification - Skill Development Council Canada",
        "Primavera P6 Construction Management Diploma - Primavera Institute (2022)",
        "Revit Architecture Certification - PNY Trainings (2024)",
        "AutoCAD 2D & 3D - E-Hunar (2024)",
        "Full-Stack Web Development - Talha Tariq LMS (2025)",
        "AI Agentic Workflows & Automation (n8n) - Skool Community (2025)",
        "Graduate Engineering Technologist - National Technology Council (NTC) Pakistan (2019)"
    ]

    for c in certs:
        p_c = doc.add_paragraph()
        p_c.paragraph_format.space_after = Pt(2)
        p_c.paragraph_format.left_indent = Inches(0.15)
        r_b = p_c.add_run("–  ")
        r_b.font.color.rgb = RGBColor(161, 61, 45)
        r_txt = p_c.add_run(c)
        r_txt.font.size = Pt(9)

    # Contact Section: Get in Touch
    doc.add_paragraph().paragraph_format.space_after = Pt(8)
    
    add_category_header(doc, "C O N T A C T", "Get in Touch")

    p_ct_intro = doc.add_paragraph()
    p_ct_intro.paragraph_format.space_after = Pt(10)
    p_ct_intro.paragraph_format.line_spacing = 1.15
    p_ct_intro.add_run("Available for BIM/VDC information management appointments, infrastructure and estate technical advisory, and AI engineering work for the construction sector.")

    contact_items = [
        ("Email", "engrwaqas034@gmail.com"),
        ("Phone", "+92 345 5862998"),
        ("Location", "Islamabad, Pakistan"),
        ("LinkedIn", "linkedin.com/in/muhammad-waqas-27b232214"),
        ("GitHub", "github.com/engrwaqas034-AI"),
        ("Portfolio", "engrwaqas034-ai.github.io/Personal_Portfolio")
    ]

    for lbl, val in contact_items:
        p_ci = doc.add_paragraph()
        p_ci.paragraph_format.space_after = Pt(3)
        r_lbl = p_ci.add_run(f"{lbl}  —  ")
        r_lbl.font.bold = True
        r_lbl.font.size = Pt(9.5)
        r_lbl.font.color.rgb = RGBColor(15, 23, 42)
        r_val = p_ci.add_run(val)
        r_val.font.size = Pt(9.5)
        if lbl in ["LinkedIn", "GitHub", "Portfolio"]:
            r_val.font.color.rgb = RGBColor(161, 61, 45)
        else:
            r_val.font.color.rgb = RGBColor(71, 85, 105)

    add_page_footer(doc, 9)

    doc.save(output_path)
    print(f"Standard Portfolio DOCX successfully generated at: {output_path}")

if __name__ == "__main__":
    out_dir = r"C:\Users\DELL\.gemini\antigravity\scratch\waqas-cv-portfolio"
    doc_path = os.path.join(out_dir, "Engr_Muhammad_Waqas_Portfolio.docx")
    photo_path = os.path.join(out_dir, "profile_photo.png")
    create_standard_portfolio_docx(doc_path, photo_path)
