# app.py
# ------------------------------------------------------------
# Guía de factibilidad de negocio
# Entrada: solo sector
# Salidas: idea de negocio sugerida + análisis abductivo
# Exportación: PDF, Word y Markdown
# ------------------------------------------------------------

import os
import re
import io
import json
from datetime import datetime
from typing import Dict, Any, Optional, List

import streamlit as st

# Word
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# PDF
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

try:
    import requests
except Exception:
    requests = None


# ============================================================
# Configuración
# ============================================================

st.set_page_config(
    page_title="Guía de factibilidad de negocio",
    page_icon="📈",
    layout="wide",
)

APP_TITLE = "Guía de factibilidad de negocio"
APP_SUBTITLE = (
    "El usuario elige un sector. La app detecta el dolor o necesidad, "
    "propone una idea de negocio y genera un informe profesional."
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

SECTORS = {
    "Restaurantes": {
        "pain": "baja rotación de clientes, pedidos desordenados y pérdida de ventas por mala atención o mala gestión",
        "solution": "un sistema simple para pedidos, reservas, fidelización o control de inventario",
        "business_idea": "una plataforma ligera para restaurantes que centralice pedidos, reservas y control de inventario",
        "target": "restaurantes pequeños y medianos",
    },
    "Comercio minorista": {
        "pain": "bajas conversiones, problemas de inventario y poca repetición de compra",
        "solution": "una herramienta de venta, recomendación de productos o control de stock",
        "business_idea": "un sistema para comercios minoristas que mejore ventas, stock y recompra",
        "target": "tiendas y comercios de barrio o especializados",
    },
    "Servicios profesionales": {
        "pain": "desorden en la captación de clientes, seguimiento y cobro",
        "solution": "una plataforma para generar leads, automatizar seguimiento y organizar citas",
        "business_idea": "un asistente para profesionales que ordene clientes, citas y cobros",
        "target": "abogados, contadores, consultores, agencias y profesionales independientes",
    },
    "Educación": {
        "pain": "baja retención, poca personalización y dificultades para medir progreso",
        "solution": "una solución de aprendizaje, tutoría o seguimiento académico",
        "business_idea": "una plataforma educativa que personalice el aprendizaje y mida el avance de los estudiantes",
        "target": "escuelas, academias, docentes y estudiantes",
    },
    "Salud": {
        "pain": "demoras, mala coordinación y experiencia fragmentada del paciente",
        "solution": "una app de citas, seguimiento o coordinación de atención",
        "business_idea": "una solución digital para coordinar citas, seguimiento y atención de pacientes",
        "target": "clínicas, consultorios, centros médicos y pacientes",
    },
    "Logística": {
        "pain": "costos altos, retrasos y poca visibilidad operativa",
        "solution": "un sistema de trazabilidad, optimización de rutas o control operativo",
        "business_idea": "una herramienta para optimizar rutas, trazabilidad y control operativo",
        "target": "transportistas, distribuidores y empresas con flotas o entregas",
    },
    "Finanzas": {
        "pain": "falta de control, poca claridad y decisiones tardías",
        "solution": "una herramienta de análisis, alertas o automatización financiera",
        "business_idea": "una plataforma para control financiero, alertas y toma de decisiones",
        "target": "empresas, emprendedores y profesionales que administran flujo de caja",
    },
    "Tecnología / SaaS": {
        "pain": "muchas tareas manuales y necesidad de automatización",
        "solution": "un producto digital que elimine fricción y ahorre tiempo",
        "business_idea": "un software que automatice tareas repetitivas y reduzca fricción operativa",
        "target": "empresas que buscan automatizar procesos",
    },
    "Otro": {
        "pain": "una necesidad no resuelta de forma clara en el mercado",
        "solution": "una propuesta mínima que valide el problema antes de escalar",
        "business_idea": "una solución mínima viable para resolver una necesidad detectada en ese sector",
        "target": "el segmento más afectado dentro del sector elegido",
    },
}


# ============================================================
# Estilo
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
            min-height: 90px;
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


def escape_html(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def clamp(n: float, low: int = 0, high: int = 100) -> int:
    return max(low, min(high, int(round(n))))


def sector_data(sector: str) -> Dict[str, str]:
    return SECTORS.get(sector, SECTORS["Otro"])


# ============================================================
# Análisis
# ============================================================

def infer_analysis(sector: str) -> Dict[str, Any]:
    data = sector_data(sector)

    pain = data["pain"]
    solution = data["solution"]
    business_idea = data["business_idea"]
    target = data["target"]

    commercial = 62
    financial = 58
    operational = 60
    technical = 60
    strategic = 62
    risk = 40

    if sector in ["Tecnología / SaaS"]:
        technical += 15
        strategic += 8
        commercial += 5
    if sector in ["Servicios profesionales", "Finanzas"]:
        commercial += 6
        financial += 4
    if sector in ["Logística", "Salud"]:
        operational += 2
        risk += 4
    if sector in ["Restaurantes", "Comercio minorista"]:
        commercial += 4
        risk += 3

    commercial = clamp(commercial)
    financial = clamp(financial)
    operational = clamp(operational)
    technical = clamp(technical)
    strategic = clamp(strategic)
    risk = clamp(risk)

    overall = clamp(
        commercial * 0.25
        + financial * 0.20
        + operational * 0.18
        + technical * 0.17
        + strategic * 0.20
        - risk * 0.10
    )

    viability = "Alta" if overall >= 75 else "Media" if overall >= 55 else "Baja"

    suggested_business_name = {
        "Restaurantes": "MesaFlow",
        "Comercio minorista": "StockPulse",
        "Servicios profesionales": "ClienteClaro",
        "Educación": "AprendePlus",
        "Salud": "AgendaSalud",
        "Logística": "RutaControl",
        "Finanzas": "CajaSimple",
        "Tecnología / SaaS": "AutoFlow",
        "Otro": "Solución Viable",
    }.get(sector, "Solución Viable")

    hypothesis = (
        f"La explicación más plausible es que el sector {sector} tiene un dolor recurrente: {pain}. "
        f"Por eso, la idea de negocio más prometedora es convertir ese dolor en una solución concreta, "
        f"simple y de adopción rápida para {target}."
    )

    market_summary = (
        f"El mercado muestra una necesidad principal asociada a {pain}. "
        f"Una oportunidad fuerte consiste en ofrecer {solution}, "
        f"porque reduce fricción y permite una propuesta de valor fácilmente entendible."
    )

    opportunities = [
        f"Resolver un problema cotidiano y visible para {target}.",
        "Diseñar una solución mínima, útil y fácil de adoptar.",
        "Entrar por un nicho pequeño antes de escalar.",
    ]

    risks = [
        "Que el problema no sea suficientemente urgente.",
        "Que la solución sea demasiado compleja para el usuario inicial.",
        "Que el precio no coincida con el valor percibido.",
    ]

    recommendation = (
        f"Se recomienda desarrollar {business_idea} como propuesta inicial, "
        f"validando primero demanda real mediante entrevistas y un piloto pequeño."
    )

    plan = [
        f"Confirmar que el dolor real del sector es: {pain}.",
        f"Definir la idea de negocio: {business_idea}.",
        "Probar la propuesta con usuarios o empresas del sector.",
        "Medir interés, adopción y disposición de pago.",
        "Ajustar precio, mensaje y canal de venta.",
        "Escalar solo si la validación es positiva.",
    ]

    essay = (
        f"Tras analizar el sector {sector}, la conclusión preliminar es que la oportunidad de negocio se concentra "
        f"en resolver un dolor claro: {pain}. "
        f"Desde una lógica abductiva, la mejor hipótesis es que el negocio puede prosperar si se formula como "
        f"{business_idea}. "
        f"Esta propuesta es más viable porque habla en el lenguaje del problema, reduce la complejidad percibida "
        f"y facilita la compra."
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
        "sector": sector,
        "pain": pain,
        "solution": solution,
        "business_name": suggested_business_name,
        "business_idea": business_idea,
        "target": target,
        "hypothesis": hypothesis,
        "market_summary": market_summary,
        "opportunities": opportunities,
        "risks": risks,
        "recommendation": recommendation,
        "plan": plan,
        "scores": scores,
        "viability": viability,
        "executive_summary": (
            f"Sector analizado: {sector}. Dolor detectado: {pain}. "
            f"Idea sugerida: {business_idea}. Viabilidad preliminar: {viability.lower()} ({overall}/100)."
        ),
        "essay": essay,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }


def call_openrouter_if_configured(sector: str) -> Optional[Dict[str, Any]]:
    if not requests:
        return None

    api_key = os.getenv("OPENROUTER_API_KEY", "").strip()
    model = os.getenv("OPENROUTER_MODEL", "openai/gpt-4.1-mini").strip()

    if not api_key:
        return None

    data = sector_data(sector)

    prompt = f"""
Eres un analista estratégico especializado en factibilidad de negocios y razonamiento abductivo.

El usuario SOLO eligió un sector. Tu tarea es:
1) Detectar el dolor o necesidad principal del sector.
2) Proponer una idea de negocio concreta que resuelva ese dolor.
3) Evaluar la viabilidad.
4) Generar un informe profesional.

Devuelve JSON válido con estas claves:
sector, pain, solution, business_name, business_idea, target, hypothesis, market_summary,
opportunities (lista), risks (lista), recommendation, plan (lista),
scores (objeto con Comercial, Financiera, Operativa, Técnica, Estratégica, Riesgo, Global),
viability, executive_summary, essay, timestamp.

Sector: {sector}
Dolor orientativo: {data["pain"]}
Solución orientativa: {data["solution"]}
Idea orientativa: {data["business_idea"]}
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
            {"role": "system", "content": "Devuelve solo JSON válido, sin texto adicional."},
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
        data_resp = resp.json()
        content = data_resp["choices"][0]["message"]["content"].strip()

        match = re.search(r"\{.*\}", content, re.DOTALL)
        if match:
            obj = json.loads(match.group(0))
            obj.setdefault("sector", sector)
            obj.setdefault("pain", data["pain"])
            obj.setdefault("solution", data["solution"])
            obj.setdefault("business_idea", data["business_idea"])
            obj.setdefault("business_name", "Solución Viable")
            obj.setdefault("timestamp", datetime.now().strftime("%Y-%m-%d %H:%M"))
            obj.setdefault("scores", {
                "Comercial": 70,
                "Financiera": 65,
                "Operativa": 65,
                "Técnica": 65,
                "Estratégica": 70,
                "Riesgo": 35,
                "Global": 67,
            })
            obj.setdefault("viability", "Media")
            return obj
    except Exception:
        return None

    return None


# ============================================================
# Markdown
# ============================================================

def build_markdown_report(analysis: Dict[str, Any]) -> str:
    scores = analysis["scores"]
    md = f"""# Informe de factibilidad de negocio

**Sector:** {analysis["sector"]}  
**Fecha:** {analysis["timestamp"]}  
**Viabilidad preliminar:** {analysis["viability"]} ({scores["Global"]}/100)

## Resumen ejecutivo

{analysis["executive_summary"]}

## Dolor detectado

{analysis["pain"]}

## Idea de negocio sugerida

**Nombre sugerido:** {analysis["business_name"]}  
**Idea:** {analysis["business_idea"]}

## Solución sugerida

{analysis["solution"]}

## Hipótesis abductiva

{analysis["hypothesis"]}

## Lectura del mercado

{analysis["market_summary"]}

## Oportunidades
"""
    for item in analysis["opportunities"]:
        md += f"- {item}\n"

    md += "\n## Riesgos\n"
    for item in analysis["risks"]:
        md += f"- {item}\n"

    md += "\n## Evaluación por dimensiones\n\n"
    md += "| Dimensión | Puntaje |\n|---|---:|\n"
    for key, value in scores.items():
        md += f"| {key} | {value} |\n"

    md += "\n## Plan estratégico\n"
    for i, item in enumerate(analysis["plan"], 1):
        md += f"{i}. {item}\n"

    md += "\n## Recomendación\n\n"
    md += f"{analysis['recommendation']}\n"

    md += "\n## Ensayo breve\n\n"
    md += analysis["essay"] + "\n"
    return md


# ============================================================
# Word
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

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Informe de factibilidad de negocio")
    run.bold = True
    run.font.size = Pt(18)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = p2.add_run(f"Sector: {analysis['sector']}")
    r2.italic = True
    r2.font.size = Pt(12)

    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p3.add_run(f"Fecha: {analysis['timestamp']}")

    doc.add_paragraph("")

    def heading(text: str, level: int = 1):
        doc.add_heading(text, level=level)

    heading("Resumen ejecutivo", 1)
    doc.add_paragraph(analysis["executive_summary"])

    heading("Dolor detectado", 1)
    doc.add_paragraph(analysis["pain"])

    heading("Idea de negocio sugerida", 1)
    doc.add_paragraph(f"{analysis['business_name']}: {analysis['business_idea']}")

    heading("Solución sugerida", 1)
    doc.add_paragraph(analysis["solution"])

    heading("Hipótesis abductiva", 1)
    doc.add_paragraph(analysis["hypothesis"])

    heading("Lectura del mercado", 1)
    doc.add_paragraph(analysis["market_summary"])

    heading("Oportunidades", 1)
    for item in analysis["opportunities"]:
        doc.add_paragraph(item, style="List Bullet")

    heading("Riesgos", 1)
    for item in analysis["risks"]:
        doc.add_paragraph(item, style="List Bullet")

    heading("Evaluación por dimensiones", 1)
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

    heading("Plan estratégico", 1)
    for i, item in enumerate(analysis["plan"], 1):
        doc.add_paragraph(f"{i}. {item}")

    heading("Recomendación", 1)
    doc.add_paragraph(analysis["recommendation"])

    heading("Ensayo breve", 1)
    doc.add_paragraph(analysis["essay"])

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.read()


# ============================================================
# PDF
# ============================================================

class ReportDocTemplate(SimpleDocTemplate):
    def afterFlowable(self, flowable):
        if hasattr(flowable, "style") and hasattr(flowable, "getPlainText"):
            style_name = getattr(flowable.style, "name", "")
            if style_name == "PDFHeading1":
                self.notify("TOCEntry", (0, flowable.getPlainText(), self.canv.getPageNumber()))
            elif style_name == "PDFHeading2":
                self.notify("TOCEntry", (1, flowable.getPlainText(), self.canv.getPageNumber()))


def draw_pdf_header_footer(canvas, doc):
    canvas.saveState()
    width, height = A4

    canvas.setFont("Helvetica-Bold", 9)
    canvas.drawString(2 * cm, height - 1.3 * cm, "Guía de factibilidad de negocio")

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
        name="PDFTitle",
        parent=styles["Title"],
        alignment=TA_CENTER,
        fontName="Helvetica-Bold",
        fontSize=20,
        leading=24,
        spaceAfter=12,
    ))
    styles.add(ParagraphStyle(
        name="PDFSub",
        parent=styles["Normal"],
        alignment=TA_CENTER,
        fontName="Helvetica",
        fontSize=11,
        leading=14,
        textColor=colors.HexColor("#4B5563"),
        spaceAfter=8,
    ))
    styles.add(ParagraphStyle(
        name="PDFBody",
        parent=styles["BodyText"],
        alignment=TA_JUSTIFY,
        fontName="Helvetica",
        fontSize=10.5,
        leading=14,
        spaceAfter=8,
    ))
    styles.add(ParagraphStyle(
        name="PDFHeading1",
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
    story.append(Spacer(1, 2.1 * cm))
    story.append(Paragraph("Informe de factibilidad de negocio", styles["PDFTitle"]))
    story.append(Paragraph(escape_html(f"{analysis['business_name']}"), styles["PDFSub"]))
    story.append(Paragraph(escape_html(f"Sector: {analysis['sector']}"), styles["PDFSub"]))
    story.append(Paragraph(escape_html(f"Fecha: {analysis['timestamp']}"), styles["PDFSub"]))
    story.append(Paragraph(f"Viabilidad preliminar: <b>{analysis['viability']}</b> ({analysis['scores']['Global']}/100)", styles["PDFSub"]))
    story.append(PageBreak())

    # Índice
    story.append(Paragraph("Índice", styles["PDFHeading1"]))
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

    def add_section(title: str, body: Optional[str] = None,
                    bullets: Optional[List[str]] = None,
                    table_rows: Optional[List[Dict[str, Any]]] = None):
        story.append(Paragraph(title, styles["PDFHeading1"]))

        if body:
            for para in body.split("\n\n"):
                story.append(Paragraph(escape_html(para).replace("\n", "<br/>"), styles["PDFBody"]))

        if bullets:
            for item in bullets:
                story.append(Paragraph(f"• {escape_html(item)}", styles["PDFBody"]))

        if table_rows:
            headers = list(table_rows[0].keys())
            data = [headers]
            for row in table_rows:
                data.append([str(row[h]) for h in headers])

            tbl = Table(data, hAlign="LEFT", colWidths=[9 * cm, 4 * cm])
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

        story.append(Spacer(1, 0.25 * cm))

    add_section("Resumen ejecutivo", analysis["executive_summary"])
    add_section("Dolor detectado", analysis["pain"])
    add_section("Idea de negocio sugerida", f"{analysis['business_name']}: {analysis['business_idea']}")
    add_section("Solución sugerida", analysis["solution"])
    add_section("Hipótesis abductiva", analysis["hypothesis"])
    add_section("Lectura del mercado", analysis["market_summary"])
    add_section("Oportunidades", bullets=analysis["opportunities"])
    add_section("Riesgos", bullets=analysis["risks"])
    add_section("Evaluación por dimensiones", table_rows=[{"Dimensión": k, "Puntaje": v} for k, v in analysis["scores"].items()])
    add_section("Plan estratégico", bullets=analysis["plan"])
    add_section("Recomendación", analysis["recommendation"])
    add_section("Ensayo breve", analysis["essay"])

    doc.multiBuild(story, onFirstPage=draw_pdf_header_footer, onLaterPages=draw_pdf_header_footer)
    buffer.seek(0)
    return buffer.read()


# ============================================================
# Estado
# ============================================================

def init_state():
    defaults = {
        "sector": "Otro",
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
    st.session_state.sector = "Otro"
    st.session_state.analysis = None
    st.session_state.markdown = ""
    st.session_state.word_bytes = None
    st.session_state.pdf_bytes = None
    st.session_state.last_run = None
    st.rerun()


# ============================================================
# Render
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
    st.markdown(
        f"""
        <div class="section-card">
            <div style="font-size:1.25rem;font-weight:700;margin-bottom:0.3rem;">
                Resultado preliminar: {analysis['viability']}
            </div>
            <div><b>Sector:</b> {escape_html(analysis['sector'])}</div>
            <div><b>Dolor detectado:</b> {escape_html(analysis['pain'])}</div>
            <div><b>Idea sugerida:</b> {escape_html(analysis['business_idea'])}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("### Dolor detectado")
    st.write(analysis["pain"])

    st.markdown("### Idea de negocio sugerida")
    st.write(f"{analysis['business_name']}: {analysis['business_idea']}")

    st.markdown("### Solución sugerida")
    st.write(analysis["solution"])

    show_scorecards(analysis["scores"])

    tabs = st.tabs(["Resumen", "Mercado", "Plan", "Riesgos", "Exportación"])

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
        st.markdown("#### Plan estratégico")
        for i, item in enumerate(analysis["plan"], 1):
            st.markdown(f"{i}. {item}")

    with tabs[3]:
        st.markdown("#### Riesgos")
        for item in analysis["risks"]:
            st.markdown(f"- {item}")

    with tabs[4]:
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

    st.caption(f"Última generación: {analysis['timestamp']}")


# ============================================================
# App principal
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
        st.markdown("### Entrada")
        with st.form("analysis_form", clear_on_submit=False):
            sector = st.selectbox(
                "Selecciona el sector",
                list(SECTORS.keys()),
                index=list(SECTORS.keys()).index(st.session_state.sector)
                if st.session_state.sector in SECTORS
                else 0,
            )
            submitted = st.form_submit_button("Analizar sector", use_container_width=True)

        st.caption("Solo eliges el sector. La aplicación detecta el dolor y propone la idea de negocio.")

    with right:
        st.markdown("### Proceso")
        st.progress(0, text="Esperando sector")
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
        st.session_state.sector = sector

        progress_bar = st.progress(0, text="Iniciando análisis...")
        status = st.status("Procesando sector", expanded=True)

        for i, step in enumerate(STEPS, start=1):
            progress = int((i - 1) / len(STEPS) * 100)
            progress_bar.progress(progress, text=f"{step}...")
            status.write(f"**{step}**")

        status.write("Intentando análisis avanzado si hay configuración disponible...")

        analysis = call_openrouter_if_configured(sector)
        if analysis is None:
            analysis = infer_analysis(sector)

        analysis.setdefault("sector", sector)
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
        analysis.setdefault("opportunities", [])
        analysis.setdefault("risks", [])
        analysis.setdefault("plan", [])

        st.session_state.analysis = analysis
        st.session_state.markdown = build_markdown_report(analysis)
        st.session_state.word_bytes = export_word(analysis)
        st.session_state.pdf_bytes = export_pdf(analysis)
        st.session_state.last_run = datetime.now().strftime("%Y-%m-%d %H:%M")

        progress_bar.progress(100, text="Análisis completado")
        status.update(label="Análisis completado", state="complete", expanded=False)

    if st.session_state.analysis:
        st.divider()
        render_results(st.session_state.analysis)
    else:
        st.info("Selecciona un sector y pulsa **Analizar sector**.")


if __name__ == "__main__":
    main()
