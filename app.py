import io
import json
import os
import re
import textwrap
from datetime import datetime
from typing import Any, Dict, List, Optional

import requests
import streamlit as st

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    ListFlowable,
    ListItem,
    PageBreak,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)
from reportlab.platypus.tableofcontents import TableOfContents


MODEL_DEFAULT = "poolside/laguna-m.1:free"
OPENROUTER_URL = "https://openrouter.ai/api/v1/chat/completions"
STAGES = [
    "Investigacion",
    "Organizacion de la evidencia",
    "Generacion de hipotesis",
    "Evaluacion abductiva",
    "Elaboracion del plan estrategico",
    "Redaccion del ensayo",
    "Generacion del PDF",
]


# -----------------------------
# Helpers
# -----------------------------
def init_state():
    defaults = {
        "step": 1,
        "entity_type": "Empresa",
        "target_name": "",
        "brief_description": "",
        "context": "",
        "problem": "",
        "goals": "",
        "geo": "",
        "audience": "",
        "evidence_notes": "",
        "style": "Academico riguroso",
        "length": "Media",
        "result": None,
        "analysis_running": False,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def reset_research():
    for key in [
        "step",
        "entity_type",
        "target_name",
        "brief_description",
        "context",
        "problem",
        "goals",
        "geo",
        "audience",
        "evidence_notes",
        "style",
        "length",
        "result",
        "analysis_running",
    ]:
        if key in st.session_state:
            del st.session_state[key]
    st.rerun()


def strip_code_fences(text: str) -> str:
    text = text.strip()
    if text.startswith("```"):
        text = re.sub(r"^```[a-zA-Z]*\n?", "", text)
        text = re.sub(r"\n?```$", "", text)
    return text.strip()


def extract_json(text: str) -> Dict[str, Any]:
    clean = strip_code_fences(text)
    try:
        return json.loads(clean)
    except Exception:
        # fallback: try to locate first JSON object
        m = re.search(r"\{.*\}", clean, flags=re.S)
        if not m:
            raise ValueError("No JSON object found in model response.")
        return json.loads(m.group(0))


def safe_list(value: Any) -> List[Any]:
    if isinstance(value, list):
        return value
    return []


def md_escape(s: str) -> str:
    return s.replace("\n", "\n\n").strip()


def build_user_payload() -> Dict[str, Any]:
    return {
        "entity_type": st.session_state.entity_type,
        "target_name": st.session_state.target_name.strip(),
        "brief_description": st.session_state.brief_description.strip(),
        "context": st.session_state.context.strip(),
        "problem": st.session_state.problem.strip(),
        "goals": st.session_state.goals.strip(),
        "geo": st.session_state.geo.strip(),
        "audience": st.session_state.audience.strip(),
        "evidence_notes": st.session_state.evidence_notes.strip(),
        "style": st.session_state.style,
        "length": st.session_state.length,
    }


def build_system_prompt() -> str:
    return """
Eres un investigador interdisciplinario, analista estrategico, filosofo de la ciencia y ensayista especializado en razonamiento abductivo inspirado en Charles Sanders Peirce.

Tu tarea es producir un informe profesional, academico y utilizable a partir de la informacion del usuario. No inventes fuentes. Si no hay evidencia externa provista, dilo con claridad y formula hipotesis como inferencias, no como hechos.

Debes devolver SOLO JSON valido, sin markdown ni explicaciones, con esta estructura exacta:

{
  "title": "string",
  "subtitle": "string",
  "executive_summary": "string",
  "key_findings": ["string", "string"],
  "evidence_table": [
    {
      "fact": "string",
      "significance": "string",
      "source": "string",
      "confidence": "alta|media|baja"
    }
  ],
  "hypotheses": [
    {
      "hypothesis": "string",
      "why_plausible": "string",
      "tests": ["string", "string"]
    }
  ],
  "abductive_evaluation": "string",
  "strategic_plan": [
    {
      "phase": "string",
      "objective": "string",
      "actions": ["string", "string"],
      "horizon": "corto|medio|largo"
    }
  ],
  "essay": "string",
  "bibliography": ["string", "string"],
  "limitations": ["string", "string"]
}

Reglas:
- Escribe en espanol.
- Tono: riguroso, claro, elegante.
- Si faltan datos, explicita supuestos.
- No cites fuentes inventadas.
- La columna source puede ser "Datos del usuario", "Supuesto razonable" o el nombre de una fuente explicitamente provista.
- El essay debe tener estilo de ensayo publicable, con parrafos completos.
- Mantente enfocado en el caso planteado por el usuario.
""".strip()


def build_messages(payload: Dict[str, Any]) -> List[Dict[str, str]]:
    return [
        {"role": "system", "content": build_system_prompt()},
        {
            "role": "user",
            "content": (
                "Analiza este caso y produce el JSON solicitado.\n\n"
                f"DATOS DEL USUARIO:\n{json.dumps(payload, ensure_ascii=False, indent=2)}"
            ),
        },
    ]


def call_openrouter(api_key: str, model: str, payload: Dict[str, Any]) -> Dict[str, Any]:
    body = {
        "model": model,
        "messages": build_messages(payload),
        "temperature": 0.2,
    }
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
        "Accept": "application/json",
    }
    resp = requests.post(OPENROUTER_URL, headers=headers, json=body, timeout=180)
    resp.raise_for_status()
    data = resp.json()
    content = data["choices"][0]["message"]["content"]
    return extract_json(content)


def build_markdown(result: Dict[str, Any], payload: Dict[str, Any]) -> str:
    lines = []
    lines.append(f"# {result.get('title', 'Informe abductivo')}")
    subtitle = result.get("subtitle", "")
    if subtitle:
        lines.append(f"**{subtitle}**")
    lines.append("")

    lines.append("## Resumen ejecutivo")
    lines.append(result.get("executive_summary", "").strip())
    lines.append("")

    lines.append("## Hallazgos clave")
    for item in safe_list(result.get("key_findings")):
        lines.append(f"- {item}")
    lines.append("")

    lines.append("## Evidencia")
    lines.append("| Hecho | Significado | Fuente | Confianza |")
    lines.append("|---|---|---|---|")
    for row in safe_list(result.get("evidence_table")):
        lines.append(
            f"| {row.get('fact','')} | {row.get('significance','')} | {row.get('source','')} | {row.get('confidence','')} |"
        )
    lines.append("")

    lines.append("## Hipotesis abductivas")
    for i, h in enumerate(safe_list(result.get("hypotheses")), start=1):
        lines.append(f"### Hipotesis {i}")
        lines.append(h.get("hypothesis", ""))
        lines.append("")
        lines.append(h.get("why_plausible", ""))
        lines.append("")
        tests = safe_list(h.get("tests"))
        if tests:
            lines.append("Pruebas o verificaciones:")
            for t in tests:
                lines.append(f"- {t}")
        lines.append("")

    lines.append("## Evaluacion abductiva")
    lines.append(result.get("abductive_evaluation", "").strip())
    lines.append("")

    lines.append("## Plan estrategico")
    for phase in safe_list(result.get("strategic_plan")):
        lines.append(f"### {phase.get('phase','')}")
        lines.append(f"**Objetivo:** {phase.get('objective','')}")
        lines.append("")
        lines.append(f"**Horizonte:** {phase.get('horizon','')}")
        actions = safe_list(phase.get("actions"))
        if actions:
            lines.append("**Acciones:**")
            for a in actions:
                lines.append(f"- {a}")
        lines.append("")

    lines.append("## Ensayo")
    lines.append(result.get("essay", "").strip())
    lines.append("")

    lines.append("## Bibliografia y fuentes")
    for b in safe_list(result.get("bibliography")):
        lines.append(f"- {b}")
    if not safe_list(result.get("bibliography")):
        lines.append("- Sin fuentes externas provistas; el analisis se basa en los datos del usuario y en supuestos explicitos.")
    lines.append("")

    limits = safe_list(result.get("limitations"))
    if limits:
        lines.append("## Limitaciones")
        for lim in limits:
            lines.append(f"- {lim}")
        lines.append("")

    lines.append("## Datos iniciales")
    lines.append("```json")
    lines.append(json.dumps(payload, ensure_ascii=False, indent=2))
    lines.append("```")
    return "\n".join(lines)


def markdown_to_plain_sections(md_text: str) -> List[Dict[str, str]]:
    # Lightweight parser for the essay export sections from the JSON result.
    sections = []
    current = None
    for line in md_text.splitlines():
        if line.startswith("## "):
            if current:
                sections.append(current)
            current = {"heading": line[3:].strip(), "body": ""}
        elif line.startswith("# "):
            if current:
                sections.append(current)
            current = {"heading": line[2:].strip(), "body": ""}
        else:
            if current is None:
                current = {"heading": "Contenido", "body": ""}
            current["body"] += line + "\n"
    if current:
        sections.append(current)
    return sections


# -----------------------------
# DOCX export
# -----------------------------
def add_docx_page_number(paragraph):
    # Minimal field placeholder; Word will usually refresh fields on open.
    run = paragraph.add_run()
    run.add_text("Pagina ")
    run2 = paragraph.add_run()
    run2.add_text("1")


def result_to_docx_bytes(result: Dict[str, Any], payload: Dict[str, Any]) -> bytes:
    doc = Document()

    # Margins
    sec = doc.sections[0]
    sec.top_margin = Inches(0.8)
    sec.bottom_margin = Inches(0.8)
    sec.left_margin = Inches(0.9)
    sec.right_margin = Inches(0.9)

    # Styles
    styles = doc.styles
    styles["Normal"].font.name = "Calibri"
    styles["Normal"].font.size = Pt(11)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = title.add_run(result.get("title", "Informe abductivo"))
    r.bold = True
    r.font.size = Pt(20)

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = sub.add_run(result.get("subtitle", ""))
    r.italic = True
    r.font.size = Pt(11)

    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta.add_run(f"Generado el {datetime.now().strftime('%Y-%m-%d %H:%M')}")

    doc.add_paragraph("")

    doc.add_heading("Resumen ejecutivo", level=1)
    doc.add_paragraph(result.get("executive_summary", ""))

    doc.add_heading("Hallazgos clave", level=1)
    for item in safe_list(result.get("key_findings")):
        doc.add_paragraph(item, style="List Bullet")

    doc.add_heading("Evidencia", level=1)
    evidence = safe_list(result.get("evidence_table"))
    if evidence:
        table = doc.add_table(rows=1, cols=4)
        table.style = "Table Grid"
        hdr = table.rows[0].cells
        hdr[0].text = "Hecho"
        hdr[1].text = "Significado"
        hdr[2].text = "Fuente"
        hdr[3].text = "Confianza"
        for row in evidence:
            cells = table.add_row().cells
            cells[0].text = str(row.get("fact", ""))
            cells[1].text = str(row.get("significance", ""))
            cells[2].text = str(row.get("source", ""))
            cells[3].text = str(row.get("confidence", ""))
    else:
        doc.add_paragraph("Sin evidencia tabulada.")

    doc.add_heading("Hipotesis abductivas", level=1)
    for i, h in enumerate(safe_list(result.get("hypotheses")), start=1):
        doc.add_heading(f"Hipotesis {i}", level=2)
        doc.add_paragraph(h.get("hypothesis", ""))
        doc.add_paragraph(h.get("why_plausible", ""))
        for t in safe_list(h.get("tests")):
            doc.add_paragraph(t, style="List Bullet")

    doc.add_heading("Evaluacion abductiva", level=1)
    doc.add_paragraph(result.get("abductive_evaluation", ""))

    doc.add_heading("Plan estrategico", level=1)
    plan = safe_list(result.get("strategic_plan"))
    if plan:
        table = doc.add_table(rows=1, cols=4)
        table.style = "Table Grid"
        hdr = table.rows[0].cells
        hdr[0].text = "Fase"
        hdr[1].text = "Objetivo"
        hdr[2].text = "Acciones"
        hdr[3].text = "Horizonte"
        for row in plan:
            cells = table.add_row().cells
            cells[0].text = str(row.get("phase", ""))
            cells[1].text = str(row.get("objective", ""))
            cells[2].text = "\n".join(f"- {a}" for a in safe_list(row.get("actions")))
            cells[3].text = str(row.get("horizon", ""))
    else:
        doc.add_paragraph("Sin plan estrategico.")

    doc.add_heading("Ensayo", level=1)
    doc.add_paragraph(result.get("essay", ""))

    doc.add_heading("Bibliografia y fuentes", level=1)
    bibliography = safe_list(result.get("bibliography"))
    if bibliography:
        for b in bibliography:
            doc.add_paragraph(b, style="List Bullet")
    else:
        doc.add_paragraph("Sin fuentes externas provistas; el analisis se basa en los datos del usuario y en supuestos explicitos.")

    limits = safe_list(result.get("limitations"))
    if limits:
        doc.add_heading("Limitaciones", level=1)
        for lim in limits:
            doc.add_paragraph(lim, style="List Bullet")

    doc.add_heading("Datos iniciales", level=1)
    data_table = doc.add_table(rows=0, cols=2)
    data_table.style = "Table Grid"
    for k, v in payload.items():
        row = data_table.add_row().cells
        row[0].text = str(k)
        row[1].text = str(v)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# -----------------------------
# PDF export
# -----------------------------
class ReportDocTemplate(BaseDocTemplate):
    def __init__(self, filename, report_title, **kwargs):
        super().__init__(filename, **kwargs)
        self.report_title = report_title

        frame = Frame(
            self.leftMargin,
            self.bottomMargin,
            self.width,
            self.height,
            id="normal",
        )
        template = PageTemplate(id="main", frames=[frame], onPage=self._on_page)
        self.addPageTemplates([template])

        toc_style = [
            ParagraphStyle(name="TOCLevel1", fontName="Helvetica", fontSize=11, leftIndent=20, firstLineIndent=-10, spaceAfter=4),
            ParagraphStyle(name="TOCLevel2", fontName="Helvetica", fontSize=10, leftIndent=35, firstLineIndent=-10, spaceAfter=2),
        ]
        self._toc = TableOfContents()
        self._toc.levelStyles = toc_style

    def _on_page(self, canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#999999"))
        canvas.setLineWidth(0.5)
        canvas.line(self.leftMargin, A4[1] - 0.6 * inch, A4[0] - self.rightMargin, A4[1] - 0.6 * inch)

        canvas.setFont("Helvetica-Bold", 9)
        canvas.drawString(self.leftMargin, A4[1] - 0.45 * inch, self.report_title[:80])

        canvas.setFont("Helvetica", 8)
        canvas.drawString(self.leftMargin, 0.45 * inch, "Analisis abductivo")
        canvas.drawRightString(A4[0] - self.rightMargin, 0.45 * inch, f"Pagina {canvas.getPageNumber()}")
        canvas.restoreState()

    def afterFlowable(self, flowable):
        if isinstance(flowable, Paragraph) and hasattr(flowable, "style"):
            style_name = getattr(flowable.style, "name", "")
            text = flowable.getPlainText()
            if style_name == "Heading1":
                key = f"h1-{self.page}-{abs(hash(text))}"
                self.canv.bookmarkPage(key)
                self.notify("TOCEntry", (0, text, self.page))
            elif style_name == "Heading2":
                key = f"h2-{self.page}-{abs(hash(text))}"
                self.canv.bookmarkPage(key)
                self.notify("TOCEntry", (1, text, self.page))


def result_to_pdf_bytes(result: Dict[str, Any], payload: Dict[str, Any]) -> bytes:
    buf = io.BytesIO()
    doc = ReportDocTemplate(
        buf,
        report_title=result.get("title", "Informe abductivo"),
        pagesize=A4,
        leftMargin=0.85 * inch,
        rightMargin=0.85 * inch,
        topMargin=0.9 * inch,
        bottomMargin=0.8 * inch,
    )

    styles = getSampleStyleSheet()
    styles.add(
        ParagraphStyle(
            name="TitleX",
            parent=styles["Title"],
            fontName="Helvetica-Bold",
            fontSize=22,
            leading=26,
            alignment=TA_CENTER,
            spaceAfter=16,
        )
    )
    styles.add(
        ParagraphStyle(
            name="SubTitleX",
            parent=styles["Normal"],
            fontName="Helvetica",
            fontSize=11,
            leading=14,
            alignment=TA_CENTER,
            textColor=colors.HexColor("#444444"),
            spaceAfter=12,
        )
    )
    styles.add(
        ParagraphStyle(
            name="BodyX",
            parent=styles["BodyText"],
            fontName="Helvetica",
            fontSize=10.5,
            leading=14,
            spaceAfter=6,
        )
    )
    styles.add(
        ParagraphStyle(
            name="SmallX",
            parent=styles["BodyText"],
            fontName="Helvetica",
            fontSize=9,
            leading=11,
            textColor=colors.HexColor("#555555"),
        )
    )

    story = []

    # Cover page
    story.append(Spacer(1, 1.4 * inch))
    story.append(Paragraph(result.get("title", "Informe abductivo"), styles["TitleX"]))
    if result.get("subtitle"):
        story.append(Paragraph(result["subtitle"], styles["SubTitleX"]))
    story.append(Spacer(1, 0.4 * inch))

    cover_data = [
        ["Tipo", payload.get("entity_type", "")],
        ["Objeto", payload.get("target_name", "")],
        ["Descripcion", payload.get("brief_description", "")],
        ["Contexto", payload.get("context", "")],
        ["Problema", payload.get("problem", "")],
        ["Objetivos", payload.get("goals", "")],
        ["Cobertura geográfica", payload.get("geo", "")],
        ["Audiencia", payload.get("audience", "")],
        ["Fecha", datetime.now().strftime("%Y-%m-%d %H:%M")],
    ]
    cover_table = Table(cover_data, colWidths=[1.9 * inch, 4.8 * inch])
    cover_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#F3F4F6")),
                ("TEXTCOLOR", (0, 0), (-1, -1), colors.black),
                ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
                ("FONTNAME", (1, 0), (1, -1), "Helvetica"),
                ("FONTSIZE", (0, 0), (-1, -1), 9.5),
                ("LEADING", (0, 0), (-1, -1), 12),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D1D5DB")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    story.append(cover_table)
    story.append(PageBreak())

    # TOC
    story.append(Paragraph("Indice", styles["Heading1"]))
    story.append(Spacer(1, 0.1 * inch))
    story.append(doc._toc)
    story.append(PageBreak())

    def add_heading(text: str, level: int = 1):
        style = styles["Heading1"] if level == 1 else styles["Heading2"]
        story.append(Paragraph(text, style))

    def add_para(text: str):
        text = (text or "").strip()
        if not text:
            return
        for block in text.split("\n\n"):
            block = block.strip()
            if block:
                story.append(Paragraph(block.replace("\n", "<br/>"), styles["BodyX"]))

    # Main content
    add_heading("Resumen ejecutivo", 1)
    add_para(result.get("executive_summary", ""))

    add_heading("Hallazgos clave", 1)
    for item in safe_list(result.get("key_findings")):
        story.append(ListFlowable([ListItem(Paragraph(item, styles["BodyX"]))], bulletType="bullet"))

    add_heading("Evidencia", 1)
    evidence = safe_list(result.get("evidence_table"))
    if evidence:
        data = [["Hecho", "Significado", "Fuente", "Confianza"]]
        for row in evidence:
            data.append(
                [
                    str(row.get("fact", "")),
                    str(row.get("significance", "")),
                    str(row.get("source", "")),
                    str(row.get("confidence", "")),
                ]
            )
        t = Table(data, colWidths=[1.85 * inch, 2.55 * inch, 1.35 * inch, 0.9 * inch], repeatRows=1)
        t.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#111827")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 8.5),
                    ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                    ("LEADING", (0, 0), (-1, -1), 10),
                    ("LEFTPADDING", (0, 0), (-1, -1), 5),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        story.append(t)
    else:
        add_para("Sin evidencia tabulada.")

    add_heading("Hipotesis abductivas", 1)
    for i, h in enumerate(safe_list(result.get("hypotheses")), start=1):
        add_heading(f"Hipotesis {i}", 2)
        add_para(h.get("hypothesis", ""))
        add_para(h.get("why_plausible", ""))
        tests = safe_list(h.get("tests"))
        if tests:
            for t in tests:
                story.append(ListFlowable([ListItem(Paragraph(t, styles["BodyX"]))], bulletType="bullet"))

    add_heading("Evaluacion abductiva", 1)
    add_para(result.get("abductive_evaluation", ""))

    add_heading("Plan estrategico", 1)
    plan = safe_list(result.get("strategic_plan"))
    if plan:
        data = [["Fase", "Objetivo", "Acciones", "Horizonte"]]
        for row in plan:
            data.append(
                [
                    str(row.get("phase", "")),
                    str(row.get("objective", "")),
                    "\n".join(f"- {a}" for a in safe_list(row.get("actions"))),
                    str(row.get("horizon", "")),
                ]
            )
        t = Table(data, colWidths=[1.1 * inch, 2.3 * inch, 2.9 * inch, 0.7 * inch], repeatRows=1)
        t.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#111827")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 8.5),
                    ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                    ("LEADING", (0, 0), (-1, -1), 10),
                    ("LEFTPADDING", (0, 0), (-1, -1), 5),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        story.append(t)
    else:
        add_para("Sin plan estrategico.")

    add_heading("Ensayo", 1)
    add_para(result.get("essay", ""))

    add_heading("Bibliografia y fuentes", 1)
    bibliography = safe_list(result.get("bibliography"))
    if bibliography:
        for b in bibliography:
            story.append(ListFlowable([ListItem(Paragraph(b, styles["BodyX"]))], bulletType="bullet"))
    else:
        add_para("Sin fuentes externas provistas; el analisis se basa en los datos del usuario y en supuestos explicitos.")

    limits = safe_list(result.get("limitations"))
    if limits:
        add_heading("Limitaciones", 1)
        for lim in limits:
            story.append(ListFlowable([ListItem(Paragraph(lim, styles["BodyX"]))], bulletType="bullet"))

    story.append(Spacer(1, 0.2 * inch))
    add_heading("Datos iniciales", 1)
    data = [["Campo", "Valor"]]
    for k, v in payload.items():
        data.append([str(k), str(v)])
    t = Table(data, colWidths=[1.8 * inch, 4.9 * inch], repeatRows=1)
    t.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#111827")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 8.5),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ("LEADING", (0, 0), (-1, -1), 10),
            ]
        )
    )
    story.append(t)

    doc.multiBuild(story)
    return buf.getvalue()


# -----------------------------
# UI
# -----------------------------
st.set_page_config(
    page_title="Analisis abductivo IA",
    page_icon="🧠",
    layout="wide",
)

init_state()

st.markdown(
    """
<style>
.block-container { padding-top: 1.2rem; }
.card {
    border: 1px solid rgba(148,163,184,.35);
    border-radius: 18px;
    padding: 1rem;
    background: linear-gradient(180deg, rgba(255,255,255,0.9), rgba(248,250,252,0.95));
    box-shadow: 0 6px 18px rgba(15,23,42,.05);
}
.small-muted { color: #64748b; font-size: 0.92rem; }
</style>
""",
    unsafe_allow_html=True,
)

st.title("Aplicacion de analisis abductivo")
st.caption("Wizard guiado + informe academico exportable a PDF, Markdown y Word.")

with st.sidebar:
    st.header("Configuracion")
    api_key = st.text_input(
        "OpenRouter API Key",
        value=st.secrets.get("OPENROUTER_API_KEY", ""),
        type="password",
        help="Guarda la clave en Streamlit Cloud como OPENROUTER_API_KEY o pegala aqui.",
    )
    model = st.text_input("Modelo", value=st.secrets.get("OPENROUTER_MODEL", MODEL_DEFAULT))
    st.divider()
    st.write("Flujo")
    for i, stage in enumerate(STAGES, start=1):
        st.write(f"{i}. {stage}")
    st.divider()
    if st.button("Nueva investigacion", use_container_width=True):
        reset_research()

progress_val = 0.0
if st.session_state.analysis_running:
    progress_val = 0.35
elif st.session_state.result is not None:
    progress_val = 1.0
elif st.session_state.step == 3:
    progress_val = 0.7
elif st.session_state.step == 2:
    progress_val = 0.4
elif st.session_state.step == 1:
    progress_val = 0.15

st.progress(progress_val, text="Avance general")

col1, col2 = st.columns([1.2, 0.8], gap="large")

with col1:
    st.markdown('<div class="card">', unsafe_allow_html=True)

    if st.session_state.step == 1:
        st.subheader("1) Define el caso")
        st.session_state.entity_type = st.radio(
            "Tipo de caso",
            ["Institucion", "Empresa", "Persona", "Problema", "Tema"],
            horizontal=True,
            index=["Institucion", "Empresa", "Persona", "Problema", "Tema"].index(st.session_state.entity_type)
            if st.session_state.entity_type in ["Institucion", "Empresa", "Persona", "Problema", "Tema"]
            else 1,
        )
        st.session_state.target_name = st.text_input("Nombre / objeto principal", value=st.session_state.target_name)
        st.session_state.brief_description = st.text_area(
            "Descripcion breve",
            value=st.session_state.brief_description,
            height=120,
            placeholder="Resume el caso en 2-5 lineas.",
        )
        c1, c2 = st.columns(2)
        with c1:
            if st.button("Siguiente", type="primary", use_container_width=True):
                if not st.session_state.target_name.strip() and not st.session_state.brief_description.strip():
                    st.error("Completa al menos el nombre/objeto o la descripcion breve.")
                else:
                    st.session_state.step = 2
                    st.rerun()

    elif st.session_state.step == 2:
        st.subheader("2) Aporta el contexto")
        st.session_state.context = st.text_area(
            "Contexto general",
            value=st.session_state.context,
            height=120,
            placeholder="Situacion, antecedentes, tensiones, cambios recientes, etc.",
        )
        st.session_state.problem = st.text_area(
            "Problema o pregunta central",
            value=st.session_state.problem,
            height=110,
            placeholder="Que deseas explicar, diagnosticar o resolver.",
        )
        st.session_state.goals = st.text_area(
            "Objetivo deseado",
            value=st.session_state.goals,
            height=110,
            placeholder="Que resultado quieres obtener con el analisis.",
        )
        st.session_state.geo = st.text_input("Cobertura geografica", value=st.session_state.geo, placeholder="Guatemala, LATAM, global...")
        st.session_state.audience = st.text_input("Audiencia o destinatario", value=st.session_state.audience, placeholder="Directivos, equipo interno, lectores, etc.")
        st.session_state.evidence_notes = st.text_area(
            "Evidencia, notas o fuentes disponibles",
            value=st.session_state.evidence_notes,
            height=140,
            placeholder="Pega aqui hallazgos, datos, enlaces o apuntes. No se inventaran fuentes si no las proporcionas.",
        )
        st.session_state.style = st.selectbox(
            "Estilo del informe",
            ["Academico riguroso", "Estrategico ejecutivo", "Ensayistico filosofico"],
            index=["Academico riguroso", "Estrategico ejecutivo", "Ensayistico filosofico"].index(st.session_state.style)
            if st.session_state.style in ["Academico riguroso", "Estrategico ejecutivo", "Ensayistico filosofico"]
            else 0,
        )
        st.session_state.length = st.selectbox("Extensión", ["Breve", "Media", "Larga"], index=["Breve", "Media", "Larga"].index(st.session_state.length))
        c1, c2 = st.columns(2)
        with c1:
            if st.button("Anterior", use_container_width=True):
                st.session_state.step = 1
                st.rerun()
        with c2:
            if st.button("Siguiente", type="primary", use_container_width=True):
                st.session_state.step = 3
                st.rerun()

    elif st.session_state.step == 3:
        st.subheader("3) Revisa y analiza")
        payload = build_user_payload()
        st.markdown("**Resumen del caso**")
        st.json(payload, expanded=False)

        if st.button("Analizar", type="primary", use_container_width=True, disabled=st.session_state.analysis_running):
            if not api_key.strip():
                st.error("Necesitas una API key de OpenRouter.")
            else:
                st.session_state.analysis_running = True
                placeholder = st.empty()
                bar = st.progress(0, text="Iniciando...")
                try:
                    for i, stage in enumerate(STAGES[:-1], start=1):
                        placeholder.info(f"{i}/{len(STAGES)} - {stage}")
                        bar.progress(i / len(STAGES), text=stage)
                    result = call_openrouter(api_key.strip(), model.strip(), payload)
                    st.session_state.result = result
                    placeholder.success("Analisis completado.")
                    bar.progress(1.0, text=STAGES[-1])
                    st.session_state.analysis_running = False
                    st.session_state.step = 4
                    st.rerun()
                except Exception as e:
                    st.session_state.analysis_running = False
                    placeholder.error(f"Error al analizar: {e}")

        c1, c2 = st.columns(2)
        with c1:
            if st.button("Anterior", use_container_width=True):
                st.session_state.step = 2
                st.rerun()
        with c2:
            st.button("Preparado para exportar", use_container_width=True, disabled=True)

    elif st.session_state.step == 4 and st.session_state.result:
        result = st.session_state.result
        payload = build_user_payload()

        st.success("Resultado listo.")
        tab1, tab2, tab3, tab4, tab5 = st.tabs(
            ["Resumen", "Hipotesis", "Plan", "Ensayo", "Bibliografia"]
        )

        with tab1:
            st.subheader(result.get("title", "Informe abductivo"))
            if result.get("subtitle"):
                st.caption(result["subtitle"])
            st.write(result.get("executive_summary", ""))
            st.markdown("**Hallazgos clave**")
            for item in safe_list(result.get("key_findings")):
                st.write(f"- {item}")

            st.markdown("**Evidencia**")
            st.dataframe(safe_list(result.get("evidence_table")), use_container_width=True)

        with tab2:
            for i, h in enumerate(safe_list(result.get("hypotheses")), start=1):
                st.markdown(f"### Hipotesis {i}")
                st.write(h.get("hypothesis", ""))
                st.write(h.get("why_plausible", ""))
                for t in safe_list(h.get("tests")):
                    st.write(f"- {t}")

            st.markdown("### Evaluacion abductiva")
            st.write(result.get("abductive_evaluation", ""))

        with tab3:
            st.dataframe(safe_list(result.get("strategic_plan")), use_container_width=True)

        with tab4:
            st.text_area("Ensayo", value=result.get("essay", ""), height=420)

        with tab5:
            bib = safe_list(result.get("bibliography"))
            if bib:
                for b in bib:
                    st.write(f"- {b}")
            else:
                st.write("- Sin fuentes externas provistas.")

        md_text = build_markdown(result, payload)
        pdf_bytes = result_to_pdf_bytes(result, payload)
        docx_bytes = result_to_docx_bytes(result, payload)

        st.divider()
        d1, d2, d3 = st.columns(3)
        with d1:
            st.download_button(
                "Exportar Markdown",
                data=md_text.encode("utf-8"),
                file_name="informe_abductivo.md",
                mime="text/markdown",
                use_container_width=True,
            )
        with d2:
            st.download_button(
                "Exportar Word",
                data=docx_bytes,
                file_name="informe_abductivo.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
        with d3:
            st.download_button(
                "Exportar PDF",
                data=pdf_bytes,
                file_name="informe_abductivo.pdf",
                mime="application/pdf",
                use_container_width=True,
            )

        st.button("Nueva investigacion", on_click=reset_research, use_container_width=True)

    st.markdown("</div>", unsafe_allow_html=True)

with col2:
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.subheader("Que hace la app")
    st.write(
        "El usuario responde un cuestionario breve. La app construye un informe con "
        "resumen ejecutivo, evidencia, hipotesis abductivas, plan estrategico, ensayo y exportacion profesional."
    )
    st.markdown("**Estado actual**")
    st.write(f"Paso: {st.session_state.step}")
    st.write(f"Tipo: {st.session_state.entity_type}")
    st.write(f"Objeto: {st.session_state.target_name or 'sin definir'}")
    st.write(f"Analisis listo: {'si' if st.session_state.result else 'no'}")
    st.caption(
        "Nota: si quieres investigacion web real dentro de la app, puedes conectar un buscador externo "
        "en la etapa de evidencia antes de llamar al modelo."
    )
    st.markdown("</div>", unsafe_allow_html=True)
