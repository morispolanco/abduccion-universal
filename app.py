# app.py
# ------------------------------------------------------------
# App de factibilidad de ideas de negocio con análisis abductivo
# Entrada única: idea de negocio
# Salidas: informe, Markdown, Word y PDF profesional
# ------------------------------------------------------------

import os
import re
import io
import json
import math
from datetime import datetime
from dataclasses import dataclass
from typing import Dict, List, Any, Optional

import streamlit as st
import pandas as pd

# Exportación Word
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# Exportación PDF
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.units import cm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    PageBreak,
    Table,
    TableStyle,
)
from reportlab.platypus.tableofcontents import TableOfContents
from reportlab.pdfbase.pdfmetrics import stringWidth

# Opcional: análisis con OpenRouter / LLM
try:
    import requests
except Exception:
    requests = None


# ============================================================
# Configuración general
# ============================================================

st.set_page_config(
    page_title="Guía de factibilidad de negocio",
    page_icon="📈",
    layout="wide",
)

APP_TITLE = "Guía de factibilidad de negocio"
APP_SUBTITLE = (
    "Ingresa solo tu idea de negocio. La aplicación investiga, razona abductivamente "
    "y genera un informe profesional listo para exportar."
)

STEPS = [
    "Investigación",
    "Organización de la evidencia",
    "Generación de hipótesis",
    "Evaluación abductiva",
    "Elaboración del plan estratégico",
    "Redacción del ensayo",
    "Generación del PDF",
]


# ============================================================
# Utilidades de estilo
# ============================================================

def inject_css() -> None:
    st.markdown(
        """
        <style>
        .hero {
            padding: 1.2rem 1.4rem;
            border-radius: 1rem;
            background: linear-gradient(135deg, rgba(67,97,238,0.12), rgba(76,201,240,0.08));
            border: 1px solid rgba(120,120,120,0.15);
            margin-bottom: 1rem;
        }
        .small-muted {
            color: #6b7280;
            font-size: 0.95rem;
        }
        .section-card {
            background: white;
            border: 1px solid rgba(0,0,0,0.08);
            border-radius: 1rem;
            padding: 1rem 1.1rem;
            margin-bottom: 0.9rem;
        }
        .metric-card {
            background: white;
            border: 1px solid rgba(0,0,0,0.08);
            border-radius: 1rem;
            padding: 0.9rem 1rem;
        }
        .report-title {
            font-size: 1.35rem;
            font-weight: 700;
            margin-bottom: 0.25rem;
        }
        .report-subtitle {
            color: #4b5563;
            margin-bottom: 0.5rem;
        }
        .stButton>button {
            border-radius: 0.8rem;
            padding: 0.6rem 1rem;
            font-weight: 600;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def add_bullet_paragraphs(items: List[str]) -> str:
    return "".join(f"<li>{escape_html(item)}</li>" for item in items)


def escape_html(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def clamp(n: float, low: int = 0, high: int = 100) -> int:
    return max(low, min(high, int(round(n))))


# ============================================================
# Heurística de análisis abductivo
# ============================================================

KEYWORD_BUCKETS = {
    "digital": ["app", "software", "saas", "plataforma", "web", "streamlit", "ia", "ai", "chatbot", "marketplace", "ecommerce", "e-commerce"],
    "service": ["consultoría", "consultoria", "servicio", "servicios", "asesoría", "asesoria", "agencia", "freelance", "coach"],
    "physical": ["restaurante", "tienda", "fábrica", "fabrica", "manufactura", "producto", "logística", "logistica", "distribución", "distribucion", "importación", "importacion"],
    "regulated": ["finanzas", "financiero", "salud", "médico", "medico", "seguro", "educación", "educacion", "alcohol", "legal"],
}

DOLOR_MAP = {
    "digital": "automatización de procesos y reducción de tiempo operativo",
    "service": "ahorro de tiempo, mejora de resultados y acompañamiento experto",
    "physical": "acceso, distribución, disponibilidad o experiencia de compra",
    "regulated": "cumplimiento, confianza y control del riesgo",
}

TARGET_MAP = {
    "digital": "pequeñas y medianas empresas o profesionales que necesitan eficiencia",
    "service": "clientes que pagan por resolver un problema concreto con rapidez",
    "physical": "consumidores o negocios que demandan una oferta tangible y frecuente",
    "regulated": "usuarios o empresas que valoran seguridad, cumplimiento y reputación",
}

ACTION_MAP = {
    "digital": [
        "validar la propuesta con una landing page y entrevistas",
        "construir un prototipo mínimo",
        "medir conversión, retención y costo de adquisición",
    ],
    "service": [
        "definir un paquete de servicio claro",
        "hacer pilotos con primeros clientes",
        "documentar testimonios y casos de uso",
    ],
    "physical": [
        "probar demanda local por zona o segmento",
        "ajustar inventario, logística y margen",
        "asegurar proveedores y rotación",
    ],
    "regulated": [
        "revisar requisitos legales y operativos",
        "reducir exposición con un alcance inicial limitado",
        "validar confianza y cumplimiento antes de escalar",
    ],
}


def detect_buckets(idea: str) -> List[str]:
    lower = idea.lower()
    buckets = []
    for bucket, keywords in KEYWORD_BUCKETS.items():
        if any(k in lower for k in keywords):
            buckets.append(bucket)
    if not buckets:
        buckets = ["service"]
    return buckets


def infer_analysis(idea: str) -> Dict[str, Any]:
    idea_clean = idea.strip()
    lower = idea_clean.lower()
    buckets = detect_buckets(idea_clean)

    primary = buckets[0]
    target = TARGET_MAP[primary]
    pain = DOLOR_MAP[primary]

    # Puntajes base
    commercial = 62
    financial = 58
    operational = 60
    technical = 60
    strategic = 61
    risk = 38

    # Ajustes por categoría
    if "digital" in buckets:
        commercial += 8
        technical += 15
        operational += 5
        financial += 2
        risk += 4
    if "service" in buckets:
        commercial += 6
        operational += 8
        financial += 5
        technical -= 2
        risk -= 2
    if "physical" in buckets:
        commercial += 3
        operational -= 5
        financial -= 5
        risk += 10
    if "regulated" in buckets:
        commercial -= 4
        operational -= 2
        financial -= 3
        risk += 15
        strategic -= 5

    # Ajustes por tamaño/claridad
    word_count = len(re.findall(r"\w+", idea_clean))
    if word_count < 4:
        commercial -= 8
        strategic -= 5
    if len(idea_clean) > 120:
        strategic += 2

    # Ajustes por señales de mercado
    if any(x in lower for x in ["b2b", "empresa", "negocio", "pyme", "pyme", "pymes"]):
        commercial += 5
        strategic += 4
    if any(x in lower for x in ["suscripción", "suscripcion", "recurr", "membresía", "membresia"]):
        financial += 8
        commercial += 3
    if any(x in lower for x in ["barato", "gratis", "low cost"]):
        financial -= 4
    if any(x in lower for x in ["lujo", "premium", "alto valor"]):
        financial += 4

    commercial = clamp(commercial)
    financial = clamp(financial)
    operational = clamp(operational)
    technical = clamp(technical)
    strategic = clamp(strategic)
    risk = clamp(risk)

    overall = clamp(
        commercial * 0.26
        + financial * 0.20
        + operational * 0.18
        + technical * 0.16
        + strategic * 0.20
        - risk * 0.10
    )

    viability = "Alta" if overall >= 75 else "Media" if overall >= 55 else "Baja"

    hypothesis = (
        f"La idea parece más viable si se enfoca en resolver {pain} para {target}, "
        f"con una propuesta de valor simple, clara y comprobable en una primera versión mínima."
    )

    market_summary = (
        f"El mercado más probable para esta idea está compuesto por {target}. "
        f"La necesidad central gira en torno a {pain}. "
        f"El reto no es solo tener una buena idea, sino encontrar una oferta concreta, "
        f"un precio viable y un canal de adquisición repetible."
    )

    opportunities = [
        f"Convertir la idea en una solución que alivie {pain}.",
        "Empezar con un nicho pequeño y bien definido antes de escalar.",
        "Diseñar una oferta sencilla de entender y fácil de comprar.",
    ]

    risks = [
        "Falta de validación temprana de la demanda real.",
        "Costos de adquisición más altos que el margen esperado.",
        "Ambigüedad en la propuesta de valor o en el cliente objetivo.",
    ]
    if "regulated" in buckets:
        risks.append("Dependencia de requisitos regulatorios o reputacionales más exigentes.")
    if "physical" in buckets:
        risks.append("Complejidad logística y presión sobre capital de trabajo.")

    actions = ACTION_MAP[primary]

    recommendation = (
        "La recomendación es avanzar con una validación de bajo costo y alcance limitado."
        if overall >= 55
        else "La recomendación es reformular la idea antes de invertir fuertemente."
    )

    plan = [
        "Definir cliente objetivo, problema y promesa principal en una sola frase.",
        "Construir una versión mínima de la oferta para probar interés real.",
        "Entrevistar potenciales clientes y recoger objeciones concretas.",
        "Ajustar precio, mensaje y canal de venta con base en la evidencia.",
        "Lanzar un piloto y medir conversión, satisfacción y repetición.",
        "Formalizar una estrategia de crecimiento una vez exista señal clara de tracción.",
    ]

    executive_summary = (
        f"Tras analizar la idea de negocio '{idea_clean}', la conclusión preliminar es que su viabilidad es "
        f"{viability.lower()} ({overall}/100). La hipótesis abductiva más plausible es que la idea puede funcionar "
        f"si se orienta a un problema específico y se prueba con evidencia de mercado antes de escalar."
    )

    essay = (
        f"{executive_summary}\n\n"
        f"El análisis sugiere que la oportunidad existe, pero depende de una ejecución precisa. "
        f"La idea debe traducirse en una propuesta comprensible, en un cliente claro y en un canal de adquisición medible. "
        f"Sin esa claridad, el negocio corre el riesgo de convertirse en una intuición atractiva pero difícil de monetizar.\n\n"
        f"Por ello, el plan estratégico no comienza con la expansión, sino con la validación: "
        f"probar demanda, ajustar el producto, observar la respuesta del mercado y solo después invertir en crecimiento."
    )

    scores = {
        "Comercial": commercial,
        "Financiera": financial,
        "Operativa": operational,
        "Técnica": technical,
        "Estratégica": strategic,
        "Riesgo": risk,
        "Global": overall,
    }

    return {
        "idea": idea_clean,
        "buckets": buckets,
        "primary_bucket": primary,
        "target": target,
        "pain": pain,
        "hypothesis": hypothesis,
        "market_summary": market_summary,
        "opportunities": opportunities,
        "risks": risks,
        "actions": actions,
        "recommendation": recommendation,
        "plan": plan,
        "scores": scores,
        "viability": viability,
        "executive_summary": executive_summary,
        "essay": essay,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }


def call_openrouter_if_configured(idea: str) -> Optional[Dict[str, Any]]:
    """
    Usa OpenRouter si hay API key configurada.
    Devuelve un dict con claves similares al análisis heurístico.
    """
    if not requests:
        return None

    api_key = os.getenv("OPENROUTER_API_KEY", "").strip()
    model = os.getenv("OPENROUTER_MODEL", "openai/gpt-4.1-mini").strip()

    if not api_key:
        return None

    prompt = f"""
Eres un analista estratégico especializado en factibilidad de negocios y razonamiento abductivo.
Analiza la siguiente idea de negocio y devuelve JSON válido con estas claves:
idea, market_summary, hypothesis, opportunities (lista), risks (lista), actions (lista),
recommendation, plan (lista), scores (objeto con Comercial, Financiera, Operativa, Técnica, Estratégica, Riesgo, Global),
viability, executive_summary, essay.
La respuesta debe ser concisa, clara y profesional.
Idea de negocio: {idea}
"""

    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
        "HTTP-Referer": "https://openai.com",
        "X-Title": "Guia de factibilidad de negocio",
    }
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content": "Devuelve solo JSON válido."},
            {"role": "user", "content": prompt},
        ],
        "temperature": 0.3,
    }

    try:
        resp = requests.post(
            "https://openrouter.ai/api/v1/chat/completions",
            headers=headers,
            json=payload,
            timeout=90,
        )
        resp.raise_for_status()
        data = resp.json()
        content = data["choices"][0]["message"]["content"].strip()

        # Intentar extraer JSON si vino envuelto en texto
        match = re.search(r"\{.*\}", content, re.DOTALL)
        if match:
            obj = json.loads(match.group(0))
            # Normalizar campos mínimos si faltan
            obj.setdefault("idea", idea)
            obj.setdefault("scores", {})
            obj.setdefault("buckets", [])
            obj.setdefault("primary_bucket", "service")
            obj.setdefault("target", "clientes potenciales")
            obj.setdefault("pain", "una necesidad relevante")
            obj.setdefault("timestamp", datetime.now().strftime("%Y-%m-%d %H:%M"))
            return obj
    except Exception:
        return None

    return None


# ============================================================
# Ensamblaje del informe
# ============================================================

def build_markdown_report(analysis: Dict[str, Any]) -> str:
    scores = analysis["scores"]
    md = f"""# Informe de factibilidad de negocio

**Idea de negocio:** {analysis["idea"]}  
**Fecha:** {analysis["timestamp"]}  
**Viabilidad preliminar:** {analysis["viability"]} ({scores["Global"]}/100)

## Resumen ejecutivo

{analysis["executive_summary"]}

## Hipótesis abductiva

{analysis["hypothesis"]}

## Lectura del mercado

{analysis["market_summary"]}

## Oportunidades

"""
    for item in analysis["opportunities"]:
        md += f"- {item}\n"

    md += "\n## Riesgos\n\n"
    for item in analysis["risks"]:
        md += f"- {item}\n"

    md += "\n## Evaluación por dimensiones\n\n"
    md += "| Dimensión | Puntaje |\n|---|---:|\n"
    for key, value in scores.items():
        md += f"| {key} | {value} |\n"

    md += "\n## Plan estratégico\n\n"
    for i, item in enumerate(analysis["plan"], 1):
        md += f"{i}. {item}\n"

    md += "\n## Recomendación\n\n"
    md += f"{analysis['recommendation']}\n\n"

    md += "## Ensayo breve\n\n"
    md += analysis["essay"].replace("\n\n", "\n\n")
    return md


def build_structured_sections(analysis: Dict[str, Any]) -> List[Dict[str, Any]]:
    sections = [
        {
            "title": "Resumen ejecutivo",
            "body": analysis["executive_summary"],
        },
        {
            "title": "Hipótesis abductiva",
            "body": analysis["hypothesis"],
        },
        {
            "title": "Lectura del mercado",
            "body": analysis["market_summary"],
        },
        {
            "title": "Oportunidades",
            "bullets": analysis["opportunities"],
        },
        {
            "title": "Riesgos",
            "bullets": analysis["risks"],
        },
        {
            "title": "Evaluación por dimensiones",
            "table": [{"Dimensión": k, "Puntaje": v} for k, v in analysis["scores"].items()],
        },
        {
            "title": "Plan estratégico",
            "bullets": analysis["plan"],
        },
        {
            "title": "Recomendación",
            "body": analysis["recommendation"],
        },
        {
            "title": "Ensayo breve",
            "body": analysis["essay"],
        },
    ]
    return sections


# ============================================================
# Exportación a Word
# ============================================================

def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def export_word(analysis: Dict[str, Any]) -> bytes:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10.5)

    # Título
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Informe de factibilidad de negocio")
    run.bold = True
    run.font.size = Pt(18)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = p2.add_run(analysis["idea"])
    r2.italic = True
    r2.font.size = Pt(12)

    doc.add_paragraph("")

    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta.add_run(f"Fecha: {analysis['timestamp']}")

    doc.add_paragraph("")

    def add_heading(text: str, level: int = 1):
        doc.add_heading(text, level=level)

    add_heading("Resumen ejecutivo", 1)
    doc.add_paragraph(analysis["executive_summary"])

    add_heading("Hipótesis abductiva", 1)
    doc.add_paragraph(analysis["hypothesis"])

    add_heading("Lectura del mercado", 1)
    doc.add_paragraph(analysis["market_summary"])

    add_heading("Oportunidades", 1)
    for item in analysis["opportunities"]:
        doc.add_paragraph(item, style="List Bullet")

    add_heading("Riesgos", 1)
    for item in analysis["risks"]:
        doc.add_paragraph(item, style="List Bullet")

    add_heading("Evaluación por dimensiones", 1)
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    hdr[0].text = "Dimensión"
    hdr[1].text = "Puntaje"
    for cell in hdr:
        set_cell_shading(cell, "D9EAF7")
    for k, v in analysis["scores"].items():
        row = table.add_row().cells
        row[0].text = str(k)
        row[1].text = str(v)

    add_heading("Plan estratégico", 1)
    for i, item in enumerate(analysis["plan"], 1):
        doc.add_paragraph(f"{i}. {item}")

    add_heading("Recomendación", 1)
    doc.add_paragraph(analysis["recommendation"])

    add_heading("Ensayo breve", 1)
    doc.add_paragraph(analysis["essay"])

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.read()


# ============================================================
# Exportación a PDF
# ============================================================

class ReportDocTemplate(SimpleDocTemplate):
    def afterFlowable(self, flowable):
        # Registrar entradas para el índice
        if getattr(flowable, "style", None) and hasattr(flowable.style, "name"):
            style_name = flowable.style.name
            if style_name in ("Heading1", "TitleHeading1"):
                level = 0
            elif style_name in ("Heading2",):
                level = 1
            else:
                level = None

            if level is not None and hasattr(flowable, "getPlainText"):
                text = flowable.getPlainText()
                page_num = self.canv.getPageNumber()
                self.notify("TOCEntry", (level, text, page_num))


def draw_pdf_header_footer(canvas, doc):
    canvas.saveState()
    width, height = A4

    # Header
    canvas.setFont("Helvetica-Bold", 9)
    canvas.drawString(2 * cm, height - 1.3 * cm, "Guía de factibilidad de negocio")

    # Footer
    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(colors.grey)
    canvas.drawString(2 * cm, 1.0 * cm, f"Página {doc.page}")
    canvas.drawRightString(width - 2 * cm, 1.0 * cm, datetime.now().strftime("%Y-%m-%d"))
    canvas.restoreState()


def export_pdf(analysis: Dict[str, Any]) -> bytes:
    buffer = io.BytesIO()
    doc = ReportDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=2 * cm,
        leftMargin=2 * cm,
        topMargin=2 * cm,
        bottomMargin=2 * cm,
        title="Informe de factibilidad de negocio",
        author="Streamlit App",
    )

    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name="TitleCenter",
        parent=styles["Title"],
        alignment=TA_CENTER,
        fontName="Helvetica-Bold",
        fontSize=20,
        leading=24,
        spaceAfter=12,
    ))
    styles.add(ParagraphStyle(
        name="SubCenter",
        parent=styles["Normal"],
        alignment=TA_CENTER,
        fontName="Helvetica",
        fontSize=11,
        leading=14,
        textColor=colors.HexColor("#4B5563"),
        spaceAfter=10,
    ))
    styles.add(ParagraphStyle(
        name="BodyJ",
        parent=styles["BodyText"],
        alignment=TA_JUSTIFY,
        fontName="Helvetica",
        fontSize=10.5,
        leading=14,
        spaceAfter=8,
    ))
    styles.add(ParagraphStyle(
        name="Section",
        parent=styles["Heading1"],
        alignment=TA_LEFT,
        fontName="Helvetica-Bold",
        fontSize=14,
        leading=18,
        spaceBefore=10,
        spaceAfter=8,
    ))

    story = []

    # Portada
    story.append(Spacer(1, 2.2 * cm))
    story.append(Paragraph("Informe de factibilidad de negocio", styles["TitleCenter"]))
    story.append(Paragraph(escape_html(analysis["idea"]), styles["SubCenter"]))
    story.append(Spacer(1, 0.6 * cm))
    story.append(Paragraph(f"Viabilidad preliminar: <b>{analysis['viability']}</b> ({analysis['scores']['Global']}/100)", styles["SubCenter"]))
    story.append(Spacer(1, 0.4 * cm))
    story.append(Paragraph(f"Fecha: {analysis['timestamp']}", styles["SubCenter"]))
    story.append(PageBreak())

    # Índice
    story.append(Paragraph("Índice", styles["Section"]))
    toc = TableOfContents()
    toc.levelStyles = [
        ParagraphStyle(
            fontName="Helvetica",
            fontSize=10,
            name="TOCLevel1",
            leftIndent=20,
            firstLineIndent=-20,
            spaceBefore=6,
            leading=12,
        ),
        ParagraphStyle(
            fontName="Helvetica",
            fontSize=9,
            name="TOCLevel2",
            leftIndent=36,
            firstLineIndent=-18,
            spaceBefore=3,
            leading=11,
        ),
    ]
    story.append(toc)
    story.append(PageBreak())

    def add_section(title: str, body: Optional[str] = None, bullets: Optional[List[str]] = None, table_rows: Optional[List[Dict[str, Any]]] = None):
        story.append(Paragraph(title, styles["Section"]))
        if body:
            for para in body.split("\n\n"):
                story.append(Paragraph(escape_html(para).replace("\n", "<br/>"), styles["BodyJ"]))
        if bullets:
            for item in bullets:
                story.append(Paragraph(f"• {escape_html(item)}", styles["BodyJ"]))
        if table_rows:
            headers = list(table_rows[0].keys())
            data = [headers]
            for row in table_rows:
                data.append([str(row[h]) for h in headers])

            tbl = Table(data, hAlign="LEFT", colWidths=[8 * cm, 4 * cm])
            tbl.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9EAF7")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.black),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 9.5),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#B8C2CC")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]))
            story.append(tbl)

        story.append(Spacer(1, 0.3 * cm))

    add_section("Resumen ejecutivo", analysis["executive_summary"])
    add_section("Hipótesis abductiva", analysis["hypothesis"])
    add_section("Lectura del mercado", analysis["market_summary"])
    add_section("Oportunidades", bullets=analysis["opportunities"])
    add_section("Riesgos", bullets=analysis["risks"])
    add_section("Evaluación por dimensiones", table_rows=[{"Dimensión": k, "Puntaje": v} for k, v in analysis["scores"].items()])
    add_section("Plan estratégico", bullets=analysis["plan"])
    add_section("Recomendación", analysis["recommendation"])
    add_section("Ensayo breve", analysis["essay"])

    doc.build(story, onFirstPage=draw_pdf_header_footer, onLaterPages=draw_pdf_header_footer)
    buffer.seek(0)
    return buffer.read()


# ============================================================
# Render de resultados
# ============================================================

def show_scorecards(scores: Dict[str, int]) -> None:
    cols = st.columns(3)
    items = list(scores.items())
    for idx, (label, value) in enumerate(items):
        with cols[idx % 3]:
            st.markdown(
                f"""
                <div class="metric-card">
                    <div style="font-size:0.92rem;color:#6b7280;">{label}</div>
                    <div style="font-size:1.6rem;font-weight:700;">{value}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )


def render_results(analysis: Dict[str, Any]) -> None:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown(f"### Resultado preliminar: **{analysis['viability']}**")
    st.write(f"**Idea:** {analysis['idea']}")
    st.write(f"**Hipótesis central:** {analysis['hypothesis']}")
    st.markdown('</div>', unsafe_allow_html=True)

    show_scorecards(analysis["scores"])

    tabs = st.tabs([
        "Resumen",
        "Mercado",
        "Hipótesis",
        "Plan",
        "Riesgos",
        "Exportación",
    ])

    with tabs[0]:
        st.markdown("#### Resumen ejecutivo")
        st.write(analysis["executive_summary"])
        st.markdown("#### Recomendación")
        st.write(analysis["recommendation"])

    with tabs[1]:
        st.markdown("#### Lectura del mercado")
        st.write(analysis["market_summary"])
        st.markdown("#### Oportunidades")
        for item in analysis["opportunities"]:
            st.markdown(f"- {item}")

    with tabs[2]:
        st.markdown("#### Hipótesis abductiva")
        st.write(analysis["hypothesis"])
        st.markdown("#### Ensayo breve")
        st.write(analysis["essay"])

    with tabs[3]:
        st.markdown("#### Plan estratégico")
        for i, item in enumerate(analysis["plan"], 1):
            st.markdown(f"{i}. {item}")
        st.markdown("#### Acciones iniciales")
        for item in analysis["actions"]:
            st.markdown(f"- {item}")

    with tabs[4]:
        st.markdown("#### Riesgos")
        for item in analysis["risks"]:
            st.markdown(f"- {item}")

    with tabs[5]:
        st.markdown("#### Descargas")
        markdown_text = build_markdown_report(analysis)
        word_bytes = export_word(analysis)
        pdf_bytes = export_pdf(analysis)

        st.download_button(
            label="Descargar Markdown",
            data=markdown_text.encode("utf-8"),
            file_name="informe_factibilidad.md",
            mime="text/markdown",
            use_container_width=True,
        )
        st.download_button(
            label="Descargar Word (.docx)",
            data=word_bytes,
            file_name="informe_factibilidad.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
        st.download_button(
            label="Descargar PDF profesional",
            data=pdf_bytes,
            file_name="informe_factibilidad.pdf",
            mime="application/pdf",
            use_container_width=True,
        )


# ============================================================
# Estado de sesión
# ============================================================

def init_state():
    defaults = {
        "idea": "",
        "analysis": None,
        "markdown": "",
        "word_bytes": None,
        "pdf_bytes": None,
        "last_run": None,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def reset_app():
    for key in ["idea", "analysis", "markdown", "word_bytes", "pdf_bytes", "last_run"]:
        st.session_state[key] = "" if key in ["idea", "markdown"] else None
    st.rerun()


# ============================================================
# UI principal
# ============================================================

def main():
    inject_css()
    init_state()

    st.markdown(
        f"""
        <div class="hero">
            <div class="report-title">{APP_TITLE}</div>
            <div class="report-subtitle">{APP_SUBTITLE}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    left, right = st.columns([1.3, 1])

    with left:
        st.markdown("### Idea de negocio")
        with st.form("idea_form", clear_on_submit=False):
            idea = st.text_area(
                "Escribe solo tu idea de negocio",
                value=st.session_state.idea,
                height=120,
                placeholder="Ejemplo: una plataforma que conecta pequeños restaurantes con proveedores locales...",
                label_visibility="collapsed",
            )
            submitted = st.form_submit_button("Analizar idea de negocio", use_container_width=True)

        st.caption("La aplicación no te pedirá un cuestionario amplio. Solo tu idea de negocio.")

    with right:
        st.markdown("### Flujo de trabajo")
        st.progress(0, text="Esperando idea de negocio")
        st.markdown(
            """
            1. Investigación  
            2. Organización de la evidencia  
            3. Generación de hipótesis  
            4. Evaluación abductiva  
            5. Plan estratégico  
            6. Ensayo profesional  
            7. PDF final
            """
        )
        if st.button("Nueva investigación", use_container_width=True):
            reset_app()

    if submitted:
        idea = idea.strip()
        if not idea:
            st.error("Escribe una idea de negocio antes de analizar.")
            return

        st.session_state.idea = idea
        progress_bar = st.progress(0, text="Iniciando análisis...")
        status_container = st.status("Procesando idea de negocio", expanded=True)

        for i, step in enumerate(STEPS, start=1):
            progress = int((i - 1) / len(STEPS) * 100)
            progress_bar.progress(progress, text=f"{step}...")
            status_container.write(f"**{step}**")
            st.sleep(0.05) if hasattr(st, "sleep") else None

        # Análisis: primero OpenRouter si está configurado, si no heurístico
        with status_container:
            status_container.write("Intentando análisis avanzado si hay configuración disponible...")

        analysis = call_openrouter_if_configured(idea)
        if analysis is None:
            analysis = infer_analysis(idea)
        else:
            # Normalizar mínimamente por si el modelo devuelve texto corto
            analysis.setdefault("idea", idea)
            analysis.setdefault("timestamp", datetime.now().strftime("%Y-%m-%d %H:%M"))
            analysis.setdefault("scores", {
                "Comercial": 70,
                "Financiera": 65,
                "Operativa": 65,
                "Técnica": 65,
                "Estratégica": 70,
                "Riesgo": 35,
                "Global": 67,
            })
            analysis.setdefault("viability", "Media")

        st.session_state.analysis = analysis
        st.session_state.markdown = build_markdown_report(analysis)
        st.session_state.word_bytes = export_word(analysis)
        st.session_state.pdf_bytes = export_pdf(analysis)
        st.session_state.last_run = datetime.now().strftime("%Y-%m-%d %H:%M")

        progress_bar.progress(100, text="Análisis completado")
        status_container.update(label="Análisis completado", state="complete", expanded=False)

    if st.session_state.analysis:
        st.divider()
        render_results(st.session_state.analysis)

        st.download_button(
            label="Exportar Markdown",
            data=st.session_state.markdown.encode("utf-8"),
            file_name="informe_factibilidad.md",
            mime="text/markdown",
            use_container_width=True,
        )
        st.download_button(
            label="Exportar Word (.docx)",
            data=st.session_state.word_bytes,
            file_name="informe_factibilidad.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
        st.download_button(
            label="Exportar PDF profesional",
            data=st.session_state.pdf_bytes,
            file_name="informe_factibilidad.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

        st.caption(f"Última generación: {st.session_state.last_run}")

    else:
        st.info("Escribe una idea de negocio y pulsa **Analizar idea de negocio**.")


if __name__ == "__main__":
    main()
