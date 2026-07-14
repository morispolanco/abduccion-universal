# app.py
# ------------------------------------------------------------
# Guía de factibilidad de negocio
# Entrada: solo sector
# Salidas: soluciones sugeridas + análisis abductivo
# Restricción: solo mostrar soluciones con Global > 85/100
# Exportación: PDF, Word, Markdown y prompt para Lovable/Hercules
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
    "El usuario elige un sector. La app detecta el dolor, propone soluciones "
    "y solo muestra las que superan 8.5/10."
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

MIN_GLOBAL_SCORE = 85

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
# Lógica de evaluación
# ============================================================

def score_candidate(sector: str, pain: str, solution: str, business_idea: str, target: str) -> Dict[str, Any]:
    text = f"{sector} {pain} {solution} {business_idea} {target}".lower()

    commercial = 72
    financial = 68
    operational = 70
    technical = 68
    strategic = 72
    risk = 28

    if any(x in text for x in ["software", "plataforma", "app", "sistema", "automatización", "automatizacion", "saas"]):
        technical += 10
        strategic += 4
        commercial += 4

    if any(x in text for x in ["suscripción", "suscripcion", "recurrente", "membresía", "membresia"]):
        financial += 10
        commercial += 4

    if any(x in text for x in ["inventario", "logística", "logistica", "rutas", "citas", "reservas", "seguimiento"]):
        operational += 6
        strategic += 4

    if any(x in text for x in ["b2b", "empresa", "pymes", "profesionales", "clínicas", "clinicas", "restaurantes"]):
        commercial += 5
        strategic += 3

    if any(x in text for x in ["regulatorio", "salud", "finanzas", "legal", "cumplimiento"]):
        risk += 8
        strategic -= 2

    word_count = len(re.findall(r"\w+", business_idea))
    if word_count < 6:
        commercial -= 6
        strategic -= 4

    commercial = clamp(commercial)
    financial = clamp(financial)
    operational = clamp(operational)
    technical = clamp(technical)
    strategic = clamp(strategic)
    risk = clamp(risk)

    global_score = clamp(
        commercial * 0.25
        + financial * 0.20
        + operational * 0.18
        + technical * 0.17
        + strategic * 0.20
        - risk * 0.10
    )

    viability = "Alta" if global_score >= 85 else "Media" if global_score >= 65 else "Baja"

    hypothesis = (
        f"La hipótesis más plausible es que el negocio puede prosperar si resuelve "
        f"el dolor '{pain}' con una solución concreta y fácil de adoptar para {target}."
    )

    market_summary = (
        f"El mercado del sector muestra una necesidad asociada a: {pain}. "
        f"La oportunidad consiste en ofrecer: {solution}. "
        f"Esto crea una propuesta de valor más clara y menos costosa de entender."
    )

    opportunities = [
        f"Resolver un dolor visible para {target}.",
        "Diseñar una oferta simple y comprensible.",
        "Validar la demanda con un piloto pequeño antes de escalar.",
    ]

    risks = [
        "Que el problema no sea lo bastante urgente.",
        "Que la solución sea demasiado compleja para adoptarse rápido.",
        "Que el precio no refleje el valor percibido.",
    ]

    recommendation = (
        f"Propuesta recomendada: {business_idea}. "
        f"Debe probarse con usuarios reales y solo escalarse si supera el umbral de 85/100."
    )

    plan = [
        f"Confirmar que el dolor principal del sector es: {pain}.",
        f"Definir la idea de negocio: {business_idea}.",
        "Probar la propuesta con usuarios o empresas del sector.",
        "Medir interés, adopción y disposición de pago.",
        "Ajustar precio, mensaje y canal de venta.",
        "Escalar solo si la validación es positiva.",
    ]

    essay = (
        f"Tras analizar el sector {sector}, la mejor explicación abductiva es que la oportunidad de negocio "
        f"está en resolver el problema '{pain}'. "
        f"Por eso, la idea debe materializarse como {business_idea}. "
        f"Cuando la propuesta reduce fricción, el negocio gana claridad, valor percibido y probabilidad de adopción."
    )

    return {
        "sector": sector,
        "pain": pain,
        "solution": solution,
        "business_idea": business_idea,
        "target": target,
        "scores": {
            "Comercial": commercial,
            "Financiera": financial,
            "Operativa": operational,
            "Técnica": technical,
            "Estratégica": strategic,
            "Riesgo": risk,
            "Global": global_score,
        },
        "viability": viability,
        "hypothesis": hypothesis,
        "market_summary": market_summary,
        "opportunities": opportunities,
        "risks": risks,
        "recommendation": recommendation,
        "plan": plan,
        "executive_summary": (
            f"Sector: {sector}. Dolor detectado: {pain}. "
            f"Idea sugerida: {business_idea}. "
            f"Viabilidad preliminar: {viability.lower()} ({global_score}/100)."
        ),
        "essay": essay,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }


def generate_candidates(sector: str) -> List[Dict[str, Any]]:
    data = sector_data(sector)
    pain = data["pain"]
    target = data["target"]

    templates = [
        {
            "name": "Solución operativa ligera",
            "idea": data["business_idea"],
            "solution": data["solution"],
        },
        {
            "name": "Automatización comercial",
            "idea": f"una herramienta para automatizar procesos comerciales y seguimiento de clientes en {sector.lower()}",
            "solution": f"una capa de automatización para reducir tareas manuales en {sector.lower()}",
        },
        {
            "name": "Sistema de control y visibilidad",
            "idea": f"una plataforma para mejorar el control, la visibilidad y la toma de decisiones en {sector.lower()}",
            "solution": f"un sistema de control que reduzca pérdidas, errores o retrasos en {sector.lower()}",
        },
    ]

    candidates: List[Dict[str, Any]] = []
    for t in templates:
        candidate = score_candidate(
            sector=sector,
            pain=pain,
            solution=t["solution"],
            business_idea=t["idea"],
            target=target,
        )
        candidate["candidate_name"] = t["name"]
        candidates.append(candidate)

    viable = [c for c in candidates if c["scores"]["Global"] > MIN_GLOBAL_SCORE]
    viable.sort(key=lambda x: x["scores"]["Global"], reverse=True)
    return viable


def call_openrouter_if_configured(sector: str) -> Optional[List[Dict[str, Any]]]:
    if not requests:
        return None

    api_key = os.getenv("OPENROUTER_API_KEY", "").strip()
    model = os.getenv("OPENROUTER_MODEL", "openai/gpt-4.1-mini").strip()

    if not api_key:
        return None

    data = sector_data(sector)

    prompt = f"""
Eres un analista estratégico especializado en factibilidad de negocios y razonamiento abductivo.

El usuario solo eligió un sector. Devuelve una lista JSON de 3 propuestas de negocio.
Cada propuesta debe contener:
sector, pain, solution, business_idea, target, scores (Comercial, Financiera, Operativa, Técnica, Estratégica, Riesgo, Global),
viability, hypothesis, market_summary, opportunities, risks, recommendation, plan, executive_summary, essay, timestamp.

Restricción:
- SOLO devuelve propuestas con Global > 85.
- Si una propuesta no supera 85, no la incluyas.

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
        data_resp = resp.json()
        content = data_resp["choices"][0]["message"]["content"].strip()

        match = re.search(r"\[.*\]", content, re.DOTALL)
        if match:
            arr = json.loads(match.group(0))
            viable = []
            for item in arr:
                if item.get("scores", {}).get("Global", 0) > MIN_GLOBAL_SCORE:
                    item.setdefault("sector", sector)
                    item.setdefault("timestamp", datetime.now().strftime("%Y-%m-%d %H:%M"))
                    viable.append(item)
            viable.sort(key=lambda x: x.get("scores", {}).get("Global", 0), reverse=True)
            return viable
    except Exception:
        return None

    return None


# ============================================================
# Prompt para Lovable / Hercules
# ============================================================

def build_builder_prompt(analysis: Dict[str, Any]) -> str:
    sector = analysis["sector"]
    pain = analysis["pain"]
    solution = analysis["solution"]
    business_idea = analysis["business_idea"]
    target = analysis["target"]

    return f"""Crea una aplicación web moderna, responsive y profesional llamada “Guía de factibilidad de negocio”.

OBJETIVO PRINCIPAL
La aplicación debe permitir que el usuario seleccione únicamente un sector económico. No debe pedirle una idea de negocio inicial.
A partir del sector elegido, la app debe:
1) detectar el dolor, necesidad o problema principal del sector,
2) proponer automáticamente una o varias ideas de negocio que resuelvan ese dolor,
3) evaluar la viabilidad de cada solución,
4) mostrar solamente las soluciones con evaluación global superior a 8.5/10,
5) elegir la mejor solución viable y generar un informe profesional,
6) exportar el resultado a PDF profesional, Markdown y Word (.docx),
7) además ofrecer un bloque con el prompt para construir esta misma app en plataformas externas.

FLUJO DE USUARIO
1. Pantalla inicial con un selector de sector.
2. Botón: “Analizar sector”.
3. La aplicación ejecuta automáticamente:
   - investigación del sector,
   - identificación del dolor,
   - generación de ideas de negocio,
   - evaluación abductiva,
   - cálculo de factibilidad,
   - selección de la mejor solución viable.
4. Si ninguna solución supera 8.5/10, mostrar un mensaje claro y sugerir otro sector.
5. Si hay soluciones viables, mostrar:
   - dolor detectado,
   - idea de negocio sugerida,
   - solución propuesta,
   - hipótesis abductiva,
   - resumen del mercado,
   - oportunidades,
   - riesgos,
   - plan estratégico,
   - puntuaciones por dimensión,
   - recomendación final.
6. Permitir exportar todo el informe.

REGLA CLAVE DE FILTRO
Solo deben mostrarse ideas o soluciones con evaluación global superior a 8.5/10.
Si una propuesta no supera ese umbral, debe descartarse automáticamente.

SECTORES DE EJEMPLO
- Restaurantes
- Comercio minorista
- Servicios profesionales
- Educación
- Salud
- Logística
- Finanzas
- Tecnología / SaaS
- Otro

PARA ESTE CASO ESPECÍFICO
Sector analizado: {sector}
Dolor detectado: {pain}
Solución sugerida: {solution}
Idea de negocio sugerida: {business_idea}
Cliente objetivo: {target}

EVALUACIÓN
La app debe puntuar cada propuesta en estas dimensiones:
- Comercial
- Financiera
- Operativa
- Técnica
- Estratégica
- Riesgo
- Global

El cálculo debe ser claro, consistente y orientado a factibilidad real.
La puntuación Global debe usarse para filtrar. Solo se conservan las soluciones con Global > 85/100.

ANÁLISIS ABDUCTIVO
La aplicación debe razonar como un analista estratégico:
- identificar el problema más plausible del sector,
- inferir la solución más probable,
- explicar por qué esa solución es la mejor hipótesis,
- proponer un plan de validación y escalamiento.

INTERFAZ
La interfaz debe ser moderna, limpia y fácil de usar.
Incluir:
- asistente paso a paso tipo wizard,
- barra de progreso,
- tarjetas visuales,
- indicadores de avance,
- botón “Analizar sector”,
- botón “Exportar PDF”,
- botón “Nueva investigación”.

Durante el procesamiento debe mostrar estas etapas:
1. Investigación
2. Organización de la evidencia
3. Generación de hipótesis
4. Evaluación abductiva
5. Elaboración del plan estratégico
6. Redacción del ensayo
7. Generación del PDF

SALIDA DEL INFORME
El informe debe incluir:
- portada,
- índice automático,
- numeración de páginas,
- encabezados y pies de página,
- tablas bien formateadas,
- citas,
- bibliografía,
- diseño limpio y elegante.

ESTRUCTURA DEL INFORME
Debe contener estas secciones:
- Resumen ejecutivo
- Dolor detectado
- Idea de negocio sugerida
- Solución sugerida
- Hipótesis abductiva
- Lectura del mercado
- Oportunidades
- Riesgos
- Evaluación por dimensiones
- Plan estratégico
- Recomendación
- Ensayo breve

REQUISITOS TÉCNICOS
- Crear una app lista para desplegar.
- Mantener el estado de la sesión.
- Generar archivos descargables.
- Si es posible, usar un backend simple para el análisis.
- Si no hay modelo conectado, implementar una lógica heurística funcional para demostrar el flujo completo.
- El sistema debe ser usable sin que el usuario tenga que escribir una idea de negocio inicial.

ESTILO
- Profesional
- Claro
- Elegante
- Orientado a negocios
- En español

PROMPT BASE PARA ESTE CASO
La mejor oportunidad detectada para el sector {sector} es: {business_idea}.
La app debe convertir ese dolor en una solución concreta, viable y exportable.
"""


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

{analysis["business_idea"]}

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
    doc.add_paragraph(analysis["business_idea"])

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

    story.append(Spacer(1, 2.1 * cm))
    story.append(Paragraph("Informe de factibilidad de negocio", styles["PDFTitle"]))
    story.append(Paragraph(escape_html(analysis["business_idea"]), styles["PDFSub"]))
    story.append(Paragraph(escape_html(f"Sector: {analysis['sector']}"), styles["PDFSub"]))
    story.append(Paragraph(escape_html(f"Fecha: {analysis['timestamp']}"), styles["PDFSub"]))
    story.append(Paragraph(
        f"Viabilidad preliminar: <b>{analysis['viability']}</b> ({analysis['scores']['Global']}/100)",
        styles["PDFSub"]
    ))
    story.append(PageBreak())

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
    add_section("Idea de negocio sugerida", analysis["business_idea"])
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
        "prompt_text": "",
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
    st.session_state.prompt_text = ""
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
    st.write(analysis["business_idea"])

    st.markdown("### Solución sugerida")
    st.write(analysis["solution"])

    show_scorecards(analysis["scores"])

    tabs = st.tabs(["Resumen", "Mercado", "Plan", "Riesgos", "Exportación", "Prompt"])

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

    with tabs[5]:
        st.markdown("#### Prompt listo para Lovable.dev o Hercules.app")
        prompt_text = build_builder_prompt(analysis)
        st.text_area("Prompt", value=prompt_text, height=450)
        st.download_button(
            label="Descargar prompt .txt",
            data=prompt_text.encode("utf-8"),
            file_name="prompt_lovable_hercules.txt",
            mime="text/plain",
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

        st.caption("Solo eliges el sector. La aplicación propone soluciones y solo muestra las que superan 8.5/10.")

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

        status.write("Generando candidatos de negocio...")

        viable_candidates = call_openrouter_if_configured(sector)
        if viable_candidates is None:
            viable_candidates = generate_candidates(sector)

        if not viable_candidates:
            progress_bar.progress(100, text="Sin soluciones que superen el umbral")
            status.update(label="No se encontraron soluciones suficientes", state="error", expanded=False)
            st.warning(
                "No se encontró ninguna solución con evaluación global superior a 8.5/10 para ese sector."
            )
            return

        analysis = viable_candidates[0]

        st.session_state.analysis = analysis
        st.session_state.markdown = build_markdown_report(analysis)
        st.session_state.word_bytes = export_word(analysis)
        st.session_state.pdf_bytes = export_pdf(analysis)
        st.session_state.prompt_text = build_builder_prompt(analysis)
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
