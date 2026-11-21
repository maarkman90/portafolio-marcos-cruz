import os
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls


def add_hyperlink(paragraph, url, text, color="1C3D5A", underline=True):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = parse_xml(f'<w:hyperlink {nsdecls("w")} {nsdecls("r")} r:id="{r_id}"/>')
    new_run = parse_xml(f'''
        <w:r {nsdecls("w")}>
            <w:rPr>
                <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>
                <w:color w:val="{color}"/>
                {"<w:u w:val='single'/>" if underline else ""}
                <w:sz w:val="19"/>
            </w:rPr>
            <w:t>{text}</w:t>
        </w:r>
    ''')
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'''
        <w:tcMar {nsdecls("w")}>
            <w:top w:w="{top}" w:type="dxa"/>
            <w:bottom w:w="{bottom}" w:type="dxa"/>
            <w:left w:w="{left}" w:type="dxa"/>
            <w:right w:w="{right}" w:type="dxa"/>
        </w:tcMar>
    ''')
    tcPr.append(tcMar)


def set_cell_shading(cell, color="F4F7F9"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color}"/>')
    tcPr.append(shd)


def set_cell_border_left(cell, color="1C3D5A", sz="20"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'''
        <w:tcBorders {nsdecls("w")}>
            <w:top w:val="none"/>
            <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:bottom w:val="none"/>
            <w:right w:val="none"/>
        </w:tcBorders>
    ''')
    tcPr.append(tcBorders)


def clear_cell_borders(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'''
        <w:tcBorders {nsdecls("w")}>
            <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>
        </w:tcBorders>
    ''')
    tcPr.append(tcBorders)


def add_section_heading(doc, title_text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True

    run = p.add_run(title_text.upper())
    run.font.name = "Calibri"
    run.font.size = Pt(11.5)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0x1C, 0x3D, 0x5A)

    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="1C3D5A"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def build_cv_docx(output_path):
    doc = Document()

    # Page setup
    section = doc.sections[0]
    section.top_margin = Inches(0.6)
    section.bottom_margin = Inches(0.6)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)

    # Base Normal style
    normal_style = doc.styles['Normal']
    normal_style.font.name = 'Calibri'
    normal_style.font.size = Pt(9.5)
    normal_style.font.color.rgb = RGBColor(0x24, 0x29, 0x2F)
    normal_style.paragraph_format.line_spacing = 1.15
    normal_style.paragraph_format.space_after = Pt(2)

    # ----------------------------------------------------
    # HEADER
    # ----------------------------------------------------
    p_name = doc.add_paragraph()
    p_name.paragraph_format.space_before = Pt(0)
    p_name.paragraph_format.space_after = Pt(2)
    p_name.paragraph_format.keep_with_next = True
    r_name = p_name.add_run("Marcos Cruz Amaya")
    r_name.font.name = "Georgia"
    r_name.font.size = Pt(22)
    r_name.font.bold = True
    r_name.font.color.rgb = RGBColor(0x1C, 0x3D, 0x5A)

    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(6)
    p_title.paragraph_format.keep_with_next = True
    r_title = p_title.add_run("AI Solutions Architect · Especialista en IA Aplicada & Agentes (AI Office) · Ingeniero de Software Empresarial")
    r_title.font.name = "Calibri"
    r_title.font.size = Pt(10.5)
    r_title.font.bold = True
    r_title.font.color.rgb = RGBColor(0x1C, 0x3D, 0x5A)

    p_contact = doc.add_paragraph()
    p_contact.paragraph_format.space_before = Pt(0)
    p_contact.paragraph_format.space_after = Pt(8)
    p_contact.paragraph_format.keep_with_next = True

    add_hyperlink(p_contact, "mailto:mark.cos90@gmail.com", "mark.cos90@gmail.com")
    r_sep1 = p_contact.add_run("   |   ")
    r_sep1.font.color.rgb = RGBColor(0x8A, 0x8F, 0x98)

    r_loc = p_contact.add_run("Ciudad de México, México (100% Remoto)")
    r_loc.font.size = Pt(9.5)
    r_loc.font.color.rgb = RGBColor(0x57, 0x60, 0x6A)

    r_sep2 = p_contact.add_run("   |   ")
    r_sep2.font.color.rgb = RGBColor(0x8A, 0x8F, 0x98)
    add_hyperlink(p_contact, "https://linkedin.com/in/marcos-cruz-a5695713b", "LinkedIn")

    r_sep3 = p_contact.add_run("   |   ")
    r_sep3.font.color.rgb = RGBColor(0x8A, 0x8F, 0x98)
    add_hyperlink(p_contact, "https://github.com/maarkman90", "GitHub")

    r_sep4 = p_contact.add_run("   |   ")
    r_sep4.font.color.rgb = RGBColor(0x8A, 0x8F, 0x98)
    add_hyperlink(p_contact, "https://maarkman90.github.io/portafolio-marcos-cruz/", "Portafolio Web")

    pPr = p_contact._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="8" w:color="DFDCD5"/></w:pBdr>')
    pPr.append(pBdr)

    # ----------------------------------------------------
    # RESUMEN PROFESIONAL
    # ----------------------------------------------------
    p_sum = doc.add_paragraph()
    p_sum.paragraph_format.space_before = Pt(8)
    p_sum.paragraph_format.space_after = Pt(10)
    p_sum.paragraph_format.line_spacing = 1.15
    p_sum.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    def add_formatted_runs(paragraph, text_tuples):
        for text, bold, color in text_tuples:
            run = paragraph.add_run(text)
            run.font.name = "Calibri"
            run.font.size = Pt(9.5)
            run.font.bold = bold
            if color:
                run.font.color.rgb = color
            else:
                run.font.color.rgb = RGBColor(0x1F, 0x23, 0x28) if bold else RGBColor(0x24, 0x29, 0x2F)

    summary_parts = [
        ("AI Solutions Architect y Especialista de IA en el departamento de AI Office", True, RGBColor(0x1C, 0x3D, 0x5A)),
        (" con más de 8 años de experiencia en TI y ", False, None),
        ("desarrollo de software empresarial", True, None),
        (". Especialista en diseñar y llevar a producción sistemas de ", False, None),
        ("IA Agéntica (Agentic AI) y arquitecturas RAG", True, RGBColor(0x1C, 0x3D, 0x5A)),
        (" con ", False, None),
        ("Python, FastAPI, LangChain, LangGraph y Google ADK", True, None),
        (", integrando servicios cloud (", False, None),
        ("Azure OpenAI, AI Foundry, AI Search, AWS y Google Cloud", True, None),
        (") y despliegues ", False, None),
        ("On-Premise / Híbridos", True, None),
        (". Combino ", False, None),
        ("evaluación y observabilidad de agentes (LLM Evals)", True, None),
        (", controles ", False, None),
        ("Human-in-the-Loop (HITL)", True, None),
        (", ", False, None),
        ("optimización de costos de inferencia (FinOps de IA)", True, None),
        (" e integración vía ", False, None),
        ("APIs REST", True, None),
        (" con marcos de arquitectura y gobernanza (", False, None),
        ("TOGAF ADM, ArchiMate 3.1, ISO 27001, Security by Design", True, None),
        (") para impulsar estrategias ", False, None),
        ("AI for IT & AI for Business", True, None),
        (" con ROI medible.", False, None),
    ]
    add_formatted_runs(p_sum, summary_parts)

    # ----------------------------------------------------
    # COMPETENCIAS PRINCIPALES (Tabla 2 Columnas con Gap)
    # ----------------------------------------------------
    add_section_heading(doc, "Competencias principales")

    skills_data = [
        (
            "Agentic AI, Orquestación de LLMs & Cloud AI",
            "LangChain, LangGraph, Google ADK, Agentes Autónomos & Multi-Agente, Tool Calling & MCP, Human-in-the-Loop (HITL), LLM Evals & Observabilidad, Azure OpenAI / AI Foundry / AI Search, AWS Bedrock, Google Cloud, FinOps de IA & Local SLMs."
        ),
        (
            "Backend Python, APIs REST & Datos para IA",
            "Desarrollo de Software Empresarial, Python (FastAPI / Servicios Async), Integración de Sistemas vía APIs REST, Modelado y Disponibilización de Datos, Pipelines RAG (Chunking & Embeddings), SQL Relacional, Vector DBs (ChromaDB / FAISS), Git, GitHub, Docker & CI/CD."
        ),
        (
            "Arquitectura Empresarial, Seguridad & Gobernanza",
            "TOGAF® ADM (Level 1 y 2), ArchiMate 3.1, Marco eTOM, AI for IT & AI for Business, Security by Design, Guardrails & Protección PII, Soberanía de Datos, ISO 27001 (SGSI), Control de Acceso basado en Roles (RBAC), Mitigación de Riesgos Operativos."
        ),
        (
            "Technical Business Analysis & Liderazgo de PoCs",
            "Selección de Casos de Uso & Evaluación de ROI, Liderazgo de PoCs a Producción, Análisis As-Is / To-Be / Gap Analysis, Especificaciones Técnicas & Funcionales, Historias de Usuario, Criterios de Aceptación, BPMN 2.0, Gestión de Stakeholders C-Level."
        ),
    ]

    table = doc.add_table(rows=2, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    col_widths = [Inches(3.4), Inches(0.3), Inches(3.4)]
    rows_data = [
        (skills_data[0], skills_data[1]),
        (skills_data[2], skills_data[3])
    ]

    for left_skill, right_skill in rows_data:
        pass

    for row_idx, (left_skill, right_skill) in enumerate(rows_data):
        row = table.rows[row_idx]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

        # Left Cell
        cell_l = row.cells[0]
        cell_l.width = col_widths[0]
        set_cell_margins(cell_l, top=70, bottom=80, left=120, right=100)
        set_cell_shading(cell_l, "F6F8FA")
        set_cell_border_left(cell_l, "1C3D5A", sz="18")

        p_lt = cell_l.paragraphs[0]
        p_lt.paragraph_format.space_before = Pt(0)
        p_lt.paragraph_format.space_after = Pt(2)
        r_lt = p_lt.add_run(left_skill[0])
        r_lt.font.name = "Calibri"
        r_lt.font.size = Pt(9.0)
        r_lt.font.bold = True
        r_lt.font.color.rgb = RGBColor(0x1C, 0x3D, 0x5A)

        p_lb = cell_l.add_paragraph()
        p_lb.paragraph_format.space_before = Pt(0)
        p_lb.paragraph_format.space_after = Pt(0)
        p_lb.paragraph_format.line_spacing = 1.1
        r_lb = p_lb.add_run(left_skill[1])
        r_lb.font.name = "Calibri"
        r_lb.font.size = Pt(8.5)
        r_lb.font.color.rgb = RGBColor(0x4A, 0x55, 0x68)

        # Gap Cell
        cell_m = row.cells[1]
        cell_m.width = col_widths[1]
        clear_cell_borders(cell_m)

        # Right Cell
        cell_r = row.cells[2]
        cell_r.width = col_widths[2]
        set_cell_margins(cell_r, top=70, bottom=80, left=120, right=100)
        set_cell_shading(cell_r, "F6F8FA")
        set_cell_border_left(cell_r, "1C3D5A", sz="18")

        p_rt = cell_r.paragraphs[0]
        p_rt.paragraph_format.space_before = Pt(0)
        p_rt.paragraph_format.space_after = Pt(2)
        r_rt = p_rt.add_run(right_skill[0])
        r_rt.font.name = "Calibri"
        r_rt.font.size = Pt(9.0)
        r_rt.font.bold = True
        r_rt.font.color.rgb = RGBColor(0x1C, 0x3D, 0x5A)

        p_rb = cell_r.add_paragraph()
        p_rb.paragraph_format.space_before = Pt(0)
        p_rb.paragraph_format.space_after = Pt(0)
        p_rb.paragraph_format.line_spacing = 1.1
        r_rb = p_rb.add_run(right_skill[1])
        r_rb.font.name = "Calibri"
        r_rb.font.size = Pt(8.5)
        r_rb.font.color.rgb = RGBColor(0x4A, 0x55, 0x68)

    # ----------------------------------------------------
    # EXPERIENCIA PROFESIONAL
    # ----------------------------------------------------
    add_section_heading(doc, "Experiencia profesional")

    def add_job_header(doc, role_title, period, company_line):
        tbl = doc.add_table(rows=1, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        tbl.rows[0].cells[0].width = Inches(5.1)
        tbl.rows[0].cells[1].width = Inches(2.0)

        for cell in tbl.rows[0].cells:
            clear_cell_borders(cell)
            set_cell_margins(cell, top=0, bottom=0, left=0, right=0)

        p_left = tbl.rows[0].cells[0].paragraphs[0]
        p_left.paragraph_format.space_before = Pt(7)
        p_left.paragraph_format.space_after = Pt(1)
        p_left.paragraph_format.keep_with_next = True
        r_role = p_left.add_run(role_title)
        r_role.font.name = "Calibri"
        r_role.font.size = Pt(10.5)
        r_role.font.bold = True
        r_role.font.color.rgb = RGBColor(0x1F, 0x23, 0x28)

        p_right = tbl.rows[0].cells[1].paragraphs[0]
        p_right.paragraph_format.space_before = Pt(7)
        p_right.paragraph_format.space_after = Pt(1)
        p_right.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_right.paragraph_format.keep_with_next = True
        r_per = p_right.add_run(period)
        r_per.font.name = "Calibri"
        r_per.font.size = Pt(9.0)
        r_per.font.color.rgb = RGBColor(0x71, 0x80, 0x96)

        p_comp = doc.add_paragraph()
        p_comp.paragraph_format.space_before = Pt(0)
        p_comp.paragraph_format.space_after = Pt(4)
        p_comp.paragraph_format.keep_with_next = True

        parts = company_line.split(" · ")
        r_cname = p_comp.add_run(parts[0])
        r_cname.font.name = "Calibri"
        r_cname.font.size = Pt(9.5)
        r_cname.font.bold = True
        r_cname.font.color.rgb = RGBColor(0x1C, 0x3D, 0x5A)

        if len(parts) > 1:
            r_rest = p_comp.add_run(" · " + " · ".join(parts[1:]))
            r_rest.font.name = "Calibri"
            r_rest.font.size = Pt(9.0)
            r_rest.font.color.rgb = RGBColor(0x71, 0x80, 0x96)

    def add_bullet_point(doc, runs_data):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.first_line_indent = Inches(-0.15)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.line_spacing = 1.15

        r_bullet = p.add_run("▪  ")
        r_bullet.font.name = "Calibri"
        r_bullet.font.size = Pt(8)
        r_bullet.font.color.rgb = RGBColor(0x1C, 0x3D, 0x5A)

        for text, bold in runs_data:
            run = p.add_run(text)
            run.font.name = "Calibri"
            run.font.size = Pt(9.0)
            run.font.bold = bold
            run.font.color.rgb = RGBColor(0x1F, 0x23, 0x28) if bold else RGBColor(0x4A, 0x55, 0x68)

    def add_tools_line(doc, tools_text):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(8)

        r_label = p.add_run("Herramientas & Palabras Clave: ")
        r_label.font.name = "Calibri"
        r_label.font.size = Pt(8.5)
        r_label.font.bold = True
        r_label.font.color.rgb = RGBColor(0x57, 0x60, 0x6A)

        r_val = p.add_run(tools_text)
        r_val.font.name = "Calibri"
        r_val.font.size = Pt(8.5)
        r_val.font.italic = True
        r_val.font.color.rgb = RGBColor(0x71, 0x80, 0x96)

    # 1. NTT DATA — AI OFFICE
    add_job_header(
        doc,
        "Especialista de IA (AI Office) & Arquitecto de Soluciones",
        "Jun 2021 – Presente",
        "NTT DATA · Departamento AI Office · México · Tiempo completo"
    )
    add_bullet_point(doc, [
        ("Diseño, desarrollo e integro agentes de IA y pipelines RAG", True),
        (" en ecosistemas corporativos con ", False),
        ("Python, LangChain, LangGraph y Google ADK", True),
        (", incorporando Tool Calling, controles ", False),
        ("Human-in-the-Loop (HITL)", True),
        (", evaluación y observabilidad (", False),
        ("LLM Evals", True),
        (") bajo ", False),
        ("Security by Design", True),
        (".", False)
    ])
    add_bullet_point(doc, [
        ("Impulso la estrategia global y local AI for IT & AI for Business", True),
        (" desde el departamento de ", False),
        ("AI Office", True),
        (", priorizando casos de uso de alto impacto y traduciendo capacidades de negocio en arquitecturas gobernadas bajo ", False),
        ("TOGAF ADM y ArchiMate 3.1", True),
        (".", False)
    ])
    add_bullet_point(doc, [
        ("Evalúo trade-offs técnicos, FinOps de inferencia y retorno de inversión (ROI)", True),
        (", liderando el desarrollo e iteración de ", False),
        ("PoCs funcionales", True),
        (" para validar calidad, latencia y viabilidad antes del paso a producción.", False)
    ])
    add_bullet_point(doc, [
        ("Gobierno la integración de LLMs y servicios cloud de IA (Azure OpenAI, AI Foundry, AI Search, AWS, GCP)", True),
        (" con sistemas core y legados vía ", False),
        ("APIs REST", True),
        (", mitigando riesgos operativos y protegiendo datos sensibles (PII).", False)
    ])
    add_bullet_point(doc, [
        ("Actúo como puente técnico con squads de desarrollo", True),
        (" aplicando ingeniería de software empresarial (backend Python/FastAPI, Git, Docker y CI/CD) en una plataforma corporativa que consolidó ", False),
        ("más de 3,000 procesos de negocio", True),
        (" y ", False),
        ("20,000 activos arquitectónicos", True),
        (".", False)
    ])
    add_tools_line(doc, "AI Office, Agentic AI, LangChain, LangGraph, Google ADK, LLM Evals & Observabilidad, HITL, Azure OpenAI, AI Search, RAG, APIs REST, FastAPI, Python, TOGAF ADM, ArchiMate 3.1, Security by Design, FinOps & ROI")

    # 2. CALLOUT PROYECTOS ESPECIALIZADOS
    tbl_callout = doc.add_table(rows=1, cols=1)
    tbl_callout.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_callout.autofit = False
    cell_box = tbl_callout.rows[0].cells[0]
    cell_box.width = Inches(7.1)
    set_cell_margins(cell_box, top=90, bottom=95, left=140, right=140)
    set_cell_shading(cell_box, "F0F4F8")
    set_cell_border_left(cell_box, "1C3D5A", sz="24")

    p_box_title = cell_box.paragraphs[0]
    p_box_title.paragraph_format.space_before = Pt(0)
    p_box_title.paragraph_format.space_after = Pt(2)
    r_c_title = p_box_title.add_run("Práctica de Proyectos Especializados de IA, Arquitectura & Gobernanza de Datos")
    r_c_title.font.name = "Calibri"
    r_c_title.font.size = Pt(9.5)
    r_c_title.font.bold = True
    r_c_title.font.color.rgb = RGBColor(0x1C, 0x3D, 0x5A)

    p_box_desc = cell_box.add_paragraph()
    p_box_desc.paragraph_format.space_before = Pt(0)
    p_box_desc.paragraph_format.space_after = Pt(0)
    p_box_desc.paragraph_format.line_spacing = 1.15
    r_c_desc = p_box_desc.add_run("Diseño de arquitectura, implementación de soluciones de IA aplicada e ingeniería de software entregados por proyecto.")
    r_c_desc.font.name = "Calibri"
    r_c_desc.font.size = Pt(8.5)
    r_c_desc.font.color.rgb = RGBColor(0x57, 0x60, 0x6A)

    # 2.1 PROYECTOS ESPECIALIZADOS
    add_job_header(
        doc,
        "Arquitecto de Soluciones de IA, Software & Resiliencia",
        "Dic 2025 – Jul 2026",
        "Proyectos especializados · CDMX / Remoto"
    )
    add_bullet_point(doc, [
        ("Arquitectura RAG On-Premise & Optimización de Costos de Inferencia Legal (Ene 2026 – Jul 2026): ", True),
        ("Diseñé e implementé solución de IA 100% local de extremo a extremo para despacho jurídico, integrando motor RAG con base vectorial particionada por expediente y ajuste de Gemma 4 27B sobre hardware Mac Studio M4 Max (64GB). Reduje tiempos de consulta de ", False),
        ("días a 2.4 segundos", True),
        (" con ", False),
        ("$0 en costos recurrentes de APIs", True),
        (" y 100% soberanía de datos confidenciales.", False)
    ])
    add_bullet_point(doc, [
        ("Ingeniería de Software Web & Automatización de Operaciones (Ene 2026 – May 2026): ", True),
        ("Ejecuté Gap Analysis y mapeo As-Is/To-Be en ArchiMate para coordinación operativa técnica; diseñé y desarrollé aplicación web responsive (Python, API REST, asistente automatizado) con control de versiones en Git y despliegue en Docker, reduciendo fricción operativa.", False)
    ])
    add_bullet_point(doc, [
        ("Arquitectura de Datos Segura, RBAC & Resiliencia ISO 27001 (Dic 2025): ", True),
        ("Diseñé la migración de activos críticos dispersos hacia un servidor NAS centralizado en alta disponibilidad, definiendo matriz de control de acceso por roles (RBAC) y respaldos automatizados 3-2-1.", False)
    ])
    add_tools_line(doc, "RAG On-Premise, Gemma 4 27B, ChromaDB / FAISS, Hardware Sizing M4 Max, FinOps de IA, Python, Docker, Git, As-Is / To-Be, BPMN 2.0, NAS, RBAC, ISO 27001")

    # 3. TIC DEFENSE
    add_job_header(
        doc,
        "Consultor de Ciberseguridad y Analista de Riesgos",
        "Feb 2020 – May 2021",
        "TIC Defense · CDMX, México · Rol corporativo (tiempo completo)"
    )
    add_bullet_point(doc, [
        ("Implementé y audité ", False),
        ("Sistemas de Gestión de Seguridad de la Información (ISO 27001)", True),
        (" para dependencias del Gobierno Mexicano.", False)
    ])
    add_bullet_point(doc, [
        ("Evalué brechas de seguridad mediante ", False),
        ("Análisis de Impacto al Negocio (BIA)", True),
        (" y diseñé controles de mitigación y gestión de riesgos corporativos.", False)
    ])
    add_tools_line(doc, "ISO 27001, SGSI, BIA, Ciberseguridad, Sector Público, Gestión de Riesgos TI")

    # 4. SHCP
    add_job_header(
        doc,
        "Technical Business Analyst — Tienda Digital & Procesos de Negocio",
        "Ago 2018 – Ene 2020",
        "Secretaría de Hacienda y Crédito Público (SHCP) · CDMX, México · Rol corporativo (tiempo completo)"
    )
    add_bullet_point(doc, [
        ("Fungí como enlace clave entre las áreas de compras de dependencias federales y los equipos de desarrollo de software para el sistema nacional de compras públicas ", False),
        ("\"Tienda Digital\" (e-procurement)", True),
        (".", False)
    ])
    add_bullet_point(doc, [
        ("Conduje el levantamiento y especificación de requerimientos funcionales y técnicos (", False),
        ("As-Is, To-Be y Gap Analysis", True),
        ("), documentando flujos en BPMN 2.0 y criterios de aceptación para el software.", False)
    ])
    add_bullet_point(doc, [
        ("Validé entregas de desarrollo, coordiné pruebas de usuario (UAT) y lideré la estrategia de gestión del cambio institucional para adopción nacional.", False)
    ])
    add_tools_line(doc, "As-Is / To-Be / Gap Analysis, Requerimientos Funcionales/Técnicos, BPMN 2.0, e-Procurement, Enlace Negocio-TI, UAT, Gestión del Cambio")

    # ----------------------------------------------------
    # EDUCACIÓN, CERTIFICACIONES E IDIOMAS
    # ----------------------------------------------------
    add_section_heading(doc, "Educación, certificaciones e idiomas")

    # Certificación destacada: Google Cloud - Gemini Enterprise Agent Development
    tbl_cert = doc.add_table(rows=1, cols=1)
    tbl_cert.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_cert.autofit = False
    cell_cert = tbl_cert.rows[0].cells[0]
    cell_cert.width = Inches(7.1)
    set_cell_margins(cell_cert, top=90, bottom=90, left=140, right=140)
    set_cell_shading(cell_cert, "F0F4F8")
    set_cell_border_left(cell_cert, "1C3D5A", sz="24")

    p_cert_title = cell_cert.paragraphs[0]
    p_cert_title.paragraph_format.space_before = Pt(0)
    p_cert_title.paragraph_format.space_after = Pt(2)
    r_cert_title = p_cert_title.add_run("Certified Partner Specialist — Gemini Enterprise Agent Development")
    r_cert_title.font.name = "Calibri"
    r_cert_title.font.size = Pt(10)
    r_cert_title.font.bold = True
    r_cert_title.font.color.rgb = RGBColor(0x1F, 0x23, 0x28)

    p_cert_issuer = cell_cert.add_paragraph()
    p_cert_issuer.paragraph_format.space_before = Pt(0)
    p_cert_issuer.paragraph_format.space_after = Pt(2)
    r_cert_issuer = p_cert_issuer.add_run("Google Cloud")
    r_cert_issuer.font.name = "Calibri"
    r_cert_issuer.font.size = Pt(9.0)
    r_cert_issuer.font.bold = True
    r_cert_issuer.font.color.rgb = RGBColor(0x1C, 0x3D, 0x5A)

    p_cert_meta = cell_cert.add_paragraph()
    p_cert_meta.paragraph_format.space_before = Pt(0)
    p_cert_meta.paragraph_format.space_after = Pt(0)
    r_cert_meta = p_cert_meta.add_run("Emitida: 05 Oct 2026  ·  Vigente hasta: 05 Abr 2027  ·  ")
    r_cert_meta.font.name = "Calibri"
    r_cert_meta.font.size = Pt(8.5)
    r_cert_meta.font.color.rgb = RGBColor(0x57, 0x60, 0x6A)
    add_hyperlink(p_cert_meta, "https://www.credly.com/go/S70DahCE", "Verificar credencial en Credly", color="1C3D5A")

    p_sub_label = cell_cert.add_paragraph()
    p_sub_label.paragraph_format.space_before = Pt(6)
    p_sub_label.paragraph_format.space_after = Pt(2)
    r_sub_label = p_sub_label.add_run("Compuesta por 3 skill badges verificables:")
    r_sub_label.font.name = "Calibri"
    r_sub_label.font.size = Pt(8.0)
    r_sub_label.font.bold = True
    r_sub_label.font.color.rgb = RGBColor(0x57, 0x60, 0x6A)

    sub_badges = [
        ("Accelerate Development with Antigravity", "https://www.credly.com/badges/ebf82c97-bd81-43ea-a83b-d01774d5f1b0/public_url"),
        ("Deploy an Agent with Agent Development Kit (ADK)", "https://www.credly.com/badges/31853c00-5814-4253-852e-7e80fdd0ac39/public_url"),
        ("Evaluate and Improve Agent Development Kit Agents", "https://www.credly.com/badges/d84e3e47-bbfc-4508-b72f-cedeaea20334/public_url"),
    ]
    for badge_name, badge_url in sub_badges:
        p_sub = cell_cert.add_paragraph()
        p_sub.paragraph_format.left_indent = Inches(0.15)
        p_sub.paragraph_format.space_before = Pt(0)
        p_sub.paragraph_format.space_after = Pt(1)
        r_bullet = p_sub.add_run("› ")
        r_bullet.font.name = "Calibri"
        r_bullet.font.size = Pt(8.0)
        r_bullet.font.color.rgb = RGBColor(0x1C, 0x3D, 0x5A)
        add_hyperlink(p_sub, badge_url, badge_name, color="57606A")

    edu_items = [
        (
            "Ingeniería Industrial y de Sistemas",
            "Universidad del Valle de México (UVM)",
            "2013 – 2017"
        ),
        (
            "TOGAF® 9 Training Course — Level 1 y 2 Combinado",
            "Enterprise Architecture ADM Framework",
            "Formación especializada"
        ),
        (
            "Idiomas",
            "Español: Nativo  ·  Inglés: Técnico / Intermedio (lectura y documentación técnica fluida)",
            ""
        )
    ]

    for degree, school, year in edu_items:
        tbl_edu = doc.add_table(rows=1, cols=2)
        tbl_edu.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl_edu.autofit = False
        tbl_edu.rows[0].cells[0].width = Inches(5.1)
        tbl_edu.rows[0].cells[1].width = Inches(2.0)

        for cell in tbl_edu.rows[0].cells:
            clear_cell_borders(cell)
            set_cell_margins(cell, top=0, bottom=0, left=0, right=0)

        p_deg = tbl_edu.rows[0].cells[0].paragraphs[0]
        p_deg.paragraph_format.space_before = Pt(4)
        p_deg.paragraph_format.space_after = Pt(1)
        p_deg.paragraph_format.keep_with_next = True
        r_d = p_deg.add_run(degree)
        r_d.font.name = "Calibri"
        r_d.font.size = Pt(10)
        r_d.font.bold = True
        r_d.font.color.rgb = RGBColor(0x1F, 0x23, 0x28)

        p_yr = tbl_edu.rows[0].cells[1].paragraphs[0]
        p_yr.paragraph_format.space_before = Pt(4)
        p_yr.paragraph_format.space_after = Pt(1)
        p_yr.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_yr.paragraph_format.keep_with_next = True
        r_y = p_yr.add_run(year)
        r_y.font.name = "Calibri"
        r_y.font.size = Pt(8.5)
        r_y.font.color.rgb = RGBColor(0x71, 0x80, 0x96)

        p_sch = doc.add_paragraph()
        p_sch.paragraph_format.space_before = Pt(0)
        p_sch.paragraph_format.space_after = Pt(4)
        r_s = p_sch.add_run(school)
        r_s.font.name = "Calibri"
        r_s.font.size = Pt(9.0)
        r_s.font.color.rgb = RGBColor(0x1C, 0x3D, 0x5A)

    # ----------------------------------------------------
    # FOOTER
    # ----------------------------------------------------
    footer = section.footer
    f_p = footer.paragraphs[0]
    f_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    f_p.paragraph_format.space_before = Pt(0)
    f_p.paragraph_format.space_after = Pt(0)
    f_run = f_p.add_run("Marcos Cruz Amaya  |  AI Solutions Architect & Especialista en IA  |  mark.cos90@gmail.com")
    f_run.font.name = "Calibri"
    f_run.font.size = Pt(8.0)
    f_run.font.color.rgb = RGBColor(0x8A, 0x8F, 0x98)

    doc.save(output_path)
    print(f"Document saved successfully to {output_path}")


if __name__ == "__main__":
    script_dir = os.path.dirname(os.path.abspath(__file__))
    build_cv_docx(os.path.join(script_dir, "CV_Marcos_Cruz_Amaya.docx"))
