from __future__ import annotations

import csv
import hashlib
import io
import json
import math
import os
import re
import sqlite3
import textwrap
import unicodedata
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable, Optional

import pandas as pd
import streamlit as st

try:
    from pypdf import PdfReader
except Exception:  # pragma: no cover
    PdfReader = None

try:
    from docx import Document
except Exception:  # pragma: no cover
    Document = None

try:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import (
        KeepTogether,
        PageBreak,
        Paragraph,
        SimpleDocTemplate,
        Spacer,
        Table,
        TableStyle,
    )
except Exception:  # pragma: no cover
    colors = None

try:
    from openai import OpenAI
except Exception:  # pragma: no cover
    OpenAI = None


APP_NAME = "MedEvidence Critic AI"
APP_VERSION = "0.1.0"
BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "med_evidence_critic.sqlite3"
BUILTIN_KB_PATH = BASE_DIR / "base_conocimiento.txt"
MAX_PAPER_CHARS_FOR_AI = 110_000
MAX_KB_CHARS_FOR_AI = 45_000


# -----------------------------
# Models and configuration
# -----------------------------

@dataclass
class EvidenceFinding:
    domain: str
    item: str
    status: str
    evidence: str
    interpretation: str
    weight: int = 1


@dataclass
class PaperProfile:
    title: str
    abstract: str
    design: str
    design_confidence: str
    reporting_guideline: str
    risk_tool: str
    pico: dict[str, str]
    outcome_importance: list[dict[str, Any]]
    red_flags: list[str]
    findings: list[EvidenceFinding]
    completeness_score: int
    provisional_confidence: str


DESIGNS = {
    "Ensayo clínico aleatorizado": {
        "guideline": "CONSORT 2025",
        "risk_tool": "RoB 2 (Cochrane)",
        "terms": {
            "random": 5,
            "randomized": 5,
            "randomised": 5,
            "aleator": 5,
            "placebo": 2,
            "double blind": 3,
            "doble ciego": 3,
            "allocation conceal": 3,
            "ocultamiento de la asign": 3,
            "intention-to-treat": 3,
            "intention to treat": 3,
        },
    },
    "Revisión sistemática / metaanálisis": {
        "guideline": "PRISMA 2020",
        "risk_tool": "AMSTAR 2",
        "terms": {
            "systematic review": 6,
            "revisión sistemática": 6,
            "meta-analysis": 6,
            "meta analysis": 6,
            "metaanálisis": 6,
            "prisma": 4,
            "forest plot": 2,
            "heterogeneity": 2,
            "heterogeneidad": 2,
        },
    },
    "Estudio de exactitud diagnóstica": {
        "guideline": "STARD",
        "risk_tool": "QUADAS-2",
        "terms": {
            "diagnostic accuracy": 6,
            "exactitud diagnóstica": 6,
            "sensitivity": 3,
            "sensibilidad": 3,
            "specificity": 3,
            "especificidad": 3,
            "reference standard": 4,
            "estándar de referencia": 4,
            "likelihood ratio": 3,
            "cociente de probabilidad": 3,
            "receiver operating": 2,
        },
    },
    "Modelo de predicción / IA clínica": {
        "guideline": "TRIPOD+AI",
        "risk_tool": "PROBAST",
        "terms": {
            "prediction model": 6,
            "modelo predictivo": 6,
            "machine learning": 6,
            "deep learning": 6,
            "artificial intelligence": 5,
            "inteligencia artificial": 5,
            "external validation": 4,
            "validación externa": 4,
            "calibration": 3,
            "calibración": 3,
            "discrimination": 2,
            "area under the curve": 2,
        },
    },
    "Estudio de cohortes": {
        "guideline": "STROBE",
        "risk_tool": "ROBINS-I / JBI según pregunta",
        "terms": {
            "cohort": 6,
            "cohorte": 6,
            "prospective": 3,
            "prospectivo": 3,
            "retrospective": 2,
            "retrospectivo": 2,
            "follow-up": 2,
            "seguimiento": 2,
            "hazard ratio": 2,
        },
    },
    "Casos y controles": {
        "guideline": "STROBE",
        "risk_tool": "JBI / Newcastle-Ottawa",
        "terms": {
            "case-control": 7,
            "case control": 7,
            "casos y controles": 7,
            "odds ratio": 2,
            "matched controls": 2,
            "controles apareados": 2,
        },
    },
    "Estudio transversal": {
        "guideline": "STROBE",
        "risk_tool": "JBI / AXIS",
        "terms": {
            "cross-sectional": 7,
            "cross sectional": 7,
            "transversal": 6,
            "prevalence": 2,
            "prevalencia": 2,
        },
    },
    "Estudio cualitativo": {
        "guideline": "COREQ / SRQR",
        "risk_tool": "CASP cualitativo / JBI",
        "terms": {
            "qualitative": 7,
            "cualitativ": 7,
            "focus group": 3,
            "grupo focal": 3,
            "thematic analysis": 3,
            "análisis temático": 3,
            "interviews": 2,
            "entrevistas": 2,
        },
    },
}


CHECKLISTS: dict[str, list[dict[str, Any]]] = {
    "Ensayo clínico aleatorizado": [
        {"domain": "Aleatorización", "item": "Secuencia aleatoria descrita", "terms": ["random sequence", "computer-generated", "random number", "secuencia aleatoria", "generador aleatorio"], "weight": 2},
        {"domain": "Aleatorización", "item": "Ocultamiento de la asignación", "terms": ["allocation conceal", "central random", "opaque sealed", "ocultamiento", "sobres opacos"], "weight": 2},
        {"domain": "Desviaciones", "item": "Cegamiento apropiado", "terms": ["double blind", "double-blind", "doble ciego", "masked", "enmascar"], "weight": 1},
        {"domain": "Datos faltantes", "item": "Pérdidas y abandonos informados", "terms": ["lost to follow-up", "withdrawal", "dropout", "pérdidas de seguimiento", "abandono"], "weight": 2},
        {"domain": "Análisis", "item": "Intención de tratar", "terms": ["intention-to-treat", "intention to treat", "intención de tratar"], "weight": 2},
        {"domain": "Reporte selectivo", "item": "Registro o protocolo previo", "terms": ["clinicaltrials.gov", "trial registration", "registered", "protocol", "registro del ensayo", "protocolo"], "weight": 2},
        {"domain": "Precisión", "item": "Cálculo del tamaño muestral", "terms": ["sample size calculation", "power calculation", "tamaño muestral", "potencia estadística"], "weight": 1},
        {"domain": "Resultados", "item": "Efecto con intervalo de confianza", "terms": ["95% ci", "95% confidence interval", "ic 95", "intervalo de confianza"], "weight": 2},
        {"domain": "Seguridad", "item": "Eventos adversos informados", "terms": ["adverse event", "serious adverse", "evento adverso", "efecto adverso"], "weight": 1},
    ],
    "Revisión sistemática / metaanálisis": [
        {"domain": "Pregunta", "item": "PICO y criterios de elegibilidad explícitos", "terms": ["eligibility criteria", "inclusion criteria", "criterios de inclusión", "pico"], "weight": 2},
        {"domain": "Protocolo", "item": "Protocolo o registro previo", "terms": ["prospero", "registered protocol", "protocol registration", "protocolo registrado"], "weight": 2},
        {"domain": "Búsqueda", "item": "Búsqueda en múltiples bases", "terms": ["medline", "pubmed", "embase", "cochrane central", "scopus", "web of science", "lilacs"], "weight": 2},
        {"domain": "Selección", "item": "Selección/extracción por duplicado", "terms": ["two reviewers", "independently screened", "dual review", "dos revisores", "de forma independiente"], "weight": 1},
        {"domain": "Sesgo", "item": "Riesgo de sesgo de estudios incluidos", "terms": ["risk of bias", "rob 2", "robins-i", "quadas", "riesgo de sesgo"], "weight": 2},
        {"domain": "Síntesis", "item": "Heterogeneidad evaluada", "terms": ["i2", "i²", "heterogeneity", "heterogeneidad", "tau2", "tau²"], "weight": 2},
        {"domain": "Síntesis", "item": "Método meta-analítico justificado", "terms": ["random-effects", "fixed-effect", "efectos aleatorios", "efecto fijo"], "weight": 1},
        {"domain": "Publicación", "item": "Sesgo de publicación explorado", "terms": ["funnel plot", "egger", "publication bias", "sesgo de publicación"], "weight": 1},
        {"domain": "Certeza", "item": "Certeza del cuerpo de evidencia", "terms": ["grade", "certainty of evidence", "quality of evidence", "certeza de la evidencia"], "weight": 2},
    ],
    "Estudio de exactitud diagnóstica": [
        {"domain": "Pacientes", "item": "Espectro clínico representativo", "terms": ["consecutive patients", "consecutive sample", "pacientes consecutivos", "representative spectrum"], "weight": 2},
        {"domain": "Prueba índice", "item": "Umbral preespecificado", "terms": ["pre-specified threshold", "prespecified threshold", "umbral preespecificado"], "weight": 2},
        {"domain": "Referencia", "item": "Estándar de referencia adecuado", "terms": ["reference standard", "gold standard", "estándar de referencia", "patrón de oro"], "weight": 2},
        {"domain": "Cegamiento", "item": "Interpretación ciega e independiente", "terms": ["blinded to", "without knowledge of", "ciego", "desconocía el resultado"], "weight": 2},
        {"domain": "Flujo", "item": "Todos recibieron el estándar de referencia", "terms": ["all participants underwent", "todos los participantes", "verification"], "weight": 2},
        {"domain": "Flujo", "item": "Intervalo apropiado entre pruebas", "terms": ["time interval", "interval between", "intervalo entre"], "weight": 1},
        {"domain": "Resultados", "item": "Tabla 2x2 o datos reconstruibles", "terms": ["true positive", "false positive", "verdadero positivo", "falso positivo", "2 x 2", "2x2"], "weight": 2},
        {"domain": "Resultados", "item": "Sensibilidad/especificidad con IC95%", "terms": ["sensitivity", "specificity", "sensibilidad", "especificidad", "95% ci", "ic 95"], "weight": 2},
        {"domain": "Aplicación", "item": "Resultados indeterminados informados", "terms": ["indeterminate", "inconclusive", "no concluyente", "indeterminado"], "weight": 1},
    ],
    "Modelo de predicción / IA clínica": [
        {"domain": "Participantes", "item": "Fuente y representatividad de datos", "terms": ["data source", "source of data", "fuente de datos", "representative"], "weight": 2},
        {"domain": "Predictores", "item": "Predictores definidos y medidos sin fuga", "terms": ["predictor definition", "feature definition", "data leakage", "fuga de datos", "predictores"], "weight": 2},
        {"domain": "Desenlace", "item": "Desenlace definido y evaluado apropiadamente", "terms": ["outcome definition", "reference standard", "definición del desenlace"], "weight": 2},
        {"domain": "Muestra", "item": "Justificación del tamaño/eventos por parámetro", "terms": ["sample size", "events per variable", "events per predictor", "tamaño muestral", "eventos por variable"], "weight": 2},
        {"domain": "Datos faltantes", "item": "Manejo de datos faltantes", "terms": ["missing data", "multiple imputation", "complete case", "datos faltantes", "imputación"], "weight": 2},
        {"domain": "Validación", "item": "Validación interna adecuada", "terms": ["bootstrap", "cross-validation", "cross validation", "validación cruzada"], "weight": 1},
        {"domain": "Validación", "item": "Validación externa o temporal", "terms": ["external validation", "temporal validation", "validación externa", "validación temporal"], "weight": 2},
        {"domain": "Rendimiento", "item": "Discriminación informada", "terms": ["area under the curve", "auc", "c-statistic", "discrimination", "discriminación"], "weight": 1},
        {"domain": "Rendimiento", "item": "Calibración informada", "terms": ["calibration plot", "calibration slope", "calibration intercept", "calibración"], "weight": 2},
        {"domain": "Utilidad", "item": "Utilidad clínica/curva de decisión", "terms": ["decision curve", "net benefit", "clinical utility", "curva de decisión", "beneficio neto"], "weight": 1},
        {"domain": "Transparencia", "item": "Modelo reproducible o accesible", "terms": ["source code", "github", "model coefficients", "código fuente", "coeficientes del modelo"], "weight": 1},
        {"domain": "Equidad", "item": "Desempeño por subgrupos/equidad", "terms": ["subgroup performance", "fairness", "bias across", "equidad", "subgrupos"], "weight": 1},
    ],
    "Estudio de cohortes": [
        {"domain": "Selección", "item": "Cohorte representativa y criterios claros", "terms": ["inclusion criteria", "exclusion criteria", "population-based", "criterios de inclusión", "criterios de exclusión"], "weight": 2},
        {"domain": "Exposición", "item": "Exposición medida de forma válida", "terms": ["validated", "standardized", "validado", "estandarizado"], "weight": 1},
        {"domain": "Desenlace", "item": "Desenlace definido y cegado", "terms": ["outcome definition", "adjudication committee", "blinded outcome", "definición del desenlace", "comité de adjudicación"], "weight": 2},
        {"domain": "Temporalidad", "item": "Exposición precede al desenlace", "terms": ["prospective", "baseline", "follow-up", "prospectivo", "línea basal", "seguimiento"], "weight": 1},
        {"domain": "Confusión", "item": "Confusores clave identificados y ajustados", "terms": ["multivariable", "adjusted for", "propensity", "confound", "ajustado por", "confus"], "weight": 2},
        {"domain": "Seguimiento", "item": "Seguimiento suficiente y pérdidas descritas", "terms": ["lost to follow-up", "follow-up rate", "pérdidas de seguimiento"], "weight": 2},
        {"domain": "Datos faltantes", "item": "Manejo de datos faltantes", "terms": ["missing data", "multiple imputation", "datos faltantes", "imputación"], "weight": 1},
        {"domain": "Resultados", "item": "Efecto ajustado con IC95%", "terms": ["adjusted hazard ratio", "adjusted risk ratio", "95% ci", "hazard ratio ajustado", "ic 95"], "weight": 2},
    ],
    "Casos y controles": [
        {"domain": "Casos", "item": "Definición y selección adecuada de casos", "terms": ["case definition", "incident cases", "definición de caso", "casos incidentes"], "weight": 2},
        {"domain": "Controles", "item": "Controles de población fuente comparable", "terms": ["population controls", "community controls", "source population", "controles comunitarios", "población fuente"], "weight": 2},
        {"domain": "Exposición", "item": "Exposición medida igual en ambos grupos", "terms": ["same method", "standardized questionnaire", "mismo método", "cuestionario estandarizado"], "weight": 2},
        {"domain": "Memoria", "item": "Medidas para reducir sesgo de memoria", "terms": ["blinded interviewer", "records-based", "entrevistador ciego", "registros médicos"], "weight": 1},
        {"domain": "Confusión", "item": "Emparejamiento/ajuste apropiado", "terms": ["matched", "conditional logistic", "multivariable", "apareado", "regresión logística"], "weight": 2},
        {"domain": "Resultados", "item": "OR ajustado con IC95%", "terms": ["adjusted odds ratio", "95% ci", "odds ratio ajustado", "ic 95"], "weight": 2},
    ],
    "Estudio transversal": [
        {"domain": "Muestra", "item": "Marco muestral y selección apropiados", "terms": ["sampling frame", "random sample", "marco muestral", "muestreo aleatorio"], "weight": 2},
        {"domain": "Muestra", "item": "Tamaño muestral justificado", "terms": ["sample size calculation", "tamaño muestral"], "weight": 1},
        {"domain": "Medición", "item": "Variables medidas con métodos válidos", "terms": ["validated instrument", "standardized", "instrumento validado", "estandarizado"], "weight": 2},
        {"domain": "No respuesta", "item": "Tasa de respuesta y no respondedores", "terms": ["response rate", "non-response", "tasa de respuesta", "no respuesta"], "weight": 1},
        {"domain": "Confusión", "item": "Análisis ajustado por confusores", "terms": ["multivariable", "adjusted for", "ajustado por", "confus"], "weight": 2},
        {"domain": "Interpretación", "item": "No infiere causalidad indebidamente", "terms": ["cannot infer causality", "association not causation", "no permite inferir causalidad"], "weight": 1},
    ],
    "Estudio cualitativo": [
        {"domain": "Pregunta", "item": "Pregunta cualitativa y enfoque congruentes", "terms": ["phenomenology", "grounded theory", "ethnography", "fenomenología", "teoría fundamentada", "etnografía"], "weight": 2},
        {"domain": "Muestreo", "item": "Estrategia de muestreo justificada", "terms": ["purposive sampling", "theoretical sampling", "muestreo intencional", "muestreo teórico"], "weight": 2},
        {"domain": "Saturación", "item": "Saturación de datos considerada", "terms": ["data saturation", "thematic saturation", "saturación"], "weight": 1},
        {"domain": "Reflexividad", "item": "Rol del investigador/reflexividad", "terms": ["reflexivity", "researcher role", "reflexividad", "rol del investigador"], "weight": 1},
        {"domain": "Análisis", "item": "Proceso analítico transparente", "terms": ["coding framework", "thematic analysis", "triangulation", "codificación", "análisis temático", "triangulación"], "weight": 2},
        {"domain": "Credibilidad", "item": "Verificación por participantes o pares", "terms": ["member checking", "peer debriefing", "validación por participantes"], "weight": 1},
        {"domain": "Resultados", "item": "Citas/datos respaldan los temas", "terms": ["participant quotes", "verbatim quotes", "citas de participantes", "citas textuales"], "weight": 1},
    ],
}

GENERIC_CHECKLIST = [
    {"domain": "Pregunta", "item": "Objetivo o hipótesis explícitos", "terms": ["objective", "aim", "hypothesis", "objetivo", "hipótesis"], "weight": 2},
    {"domain": "Métodos", "item": "Diseño y contexto descritos", "terms": ["study design", "methods", "setting", "diseño del estudio", "métodos", "ámbito"], "weight": 2},
    {"domain": "Población", "item": "Criterios de inclusión/exclusión", "terms": ["inclusion criteria", "exclusion criteria", "criterios de inclusión", "criterios de exclusión"], "weight": 2},
    {"domain": "Resultados", "item": "Estimaciones con intervalos de confianza", "terms": ["95% ci", "confidence interval", "ic 95", "intervalo de confianza"], "weight": 2},
    {"domain": "Limitaciones", "item": "Limitaciones discutidas", "terms": ["limitations", "strengths and limitations", "limitaciones"], "weight": 1},
    {"domain": "Ética", "item": "Aprobación ética/consentimiento cuando corresponde", "terms": ["ethics committee", "institutional review board", "informed consent", "comité de ética", "consentimiento informado"], "weight": 1},
    {"domain": "Transparencia", "item": "Financiamiento y conflictos declarados", "terms": ["funding", "conflict of interest", "competing interests", "financiamiento", "conflicto de interés"], "weight": 1},
]

SYSTEM_PROMPT = """
Actúa como un equipo senior de Medicina Basada en la Evidencia, epidemiología clínica,
bioestadística y práctica asistencial. Analiza exclusivamente el paper suministrado y la
base de conocimiento. No inventes información ausente ni supongas que una omisión de
reporte demuestra que el procedimiento no se realizó.

Principios obligatorios:
1. Separa con etiquetas claras: DATO EXTRAÍDO, CÁLCULO, INFERENCIA y NO INFORMADO.
2. Distingue calidad de reporte, riesgo de sesgo, precisión estadística, relevancia clínica
   y aplicabilidad. No los combines en un único puntaje opaco.
3. No llames "GRADE" a la evaluación de un solo paper. GRADE formal corresponde al
   cuerpo de evidencia por desenlace. Para un paper individual usa "confianza provisional".
4. No uses significación estadística como sinónimo de importancia clínica.
5. Para intervenciones prioriza riesgos absolutos, RR/HR/OR con IC95%, RAR, NNT/NNH y
   desenlaces centrados en el paciente. Advierte cuando solo se informen medidas relativas.
6. Para diagnóstico usa correctamente: LR+ = sensibilidad/(1-especificidad) y
   LR- = (1-sensibilidad)/especificidad. Evalúa espectro, patrón de referencia,
   verificación, cegamiento e indeterminados.
7. Para modelos predictivos/IA exige separación desarrollo-validación, datos faltantes,
   calibración, discriminación, validación externa, utilidad clínica, reproducibilidad,
   equidad y posible fuga de datos.
8. Señala spin, multiplicidad, análisis de subgrupos no preespecificados, desenlaces
   sustitutos, pérdidas, confusión residual, sesgo de publicación y conflictos de interés.
9. Una guía de reporte (CONSORT, PRISMA, STROBE, STARD, TRIPOD+AI) no es por sí sola
   una herramienta de riesgo de sesgo.
10. El veredicto debe expresar qué conducta podría cambiar, en qué pacientes y con qué
    incertidumbre. Nunca reemplaza el juicio clínico ni una guía vigente.

Devuelve JSON válido, sin markdown externo, con estas claves:
{
  "resumen_ejecutivo": "máximo 250 palabras",
  "pregunta_pico": {"poblacion":"", "intervencion_exposicion":"", "comparador":"", "desenlaces":""},
  "diseno_y_metodos": {"diseno":"", "ambito":"", "muestra":"", "seguimiento":"", "analisis":""},
  "resultados_clave": [{"desenlace":"", "estimacion":"", "ic95":"", "p":"", "relevancia_clinica":""}],
  "fortalezas": [""],
  "debilidades_y_sesgos": [{"dominio":"", "hallazgo":"", "impacto_probable":"", "evidencia_textual":""}],
  "estadistica": {"adecuacion":"", "precision":"", "multiplicidad":"", "datos_faltantes":"", "comentarios":""},
  "aplicabilidad": {"similitud_pacientes":"", "factibilidad":"", "beneficio_riesgo_coste":"", "contexto_local":""},
  "confianza_provisional": {"nivel":"Alta|Moderada|Baja|Muy baja", "justificacion":""},
  "veredicto_clinico": {"categoria":"Modifica|Podría modificar|No modifica|Evidencia insuficiente", "texto":""},
  "datos_no_informados": [""],
  "preguntas_para_autores": [""]
}
""".strip()


# -----------------------------
# Text helpers
# -----------------------------

def strip_accents(value: str) -> str:
    return "".join(
        char for char in unicodedata.normalize("NFKD", value)
        if not unicodedata.combining(char)
    )


def normalize_for_search(value: str) -> str:
    value = strip_accents(value.lower())
    value = re.sub(r"\s+", " ", value)
    return value


def clean_text(value: str) -> str:
    value = value.replace("\x00", " ")
    value = re.sub(r"(?<=\w)-\s*\n\s*(?=\w)", "", value)
    value = re.sub(r"[ \t]+", " ", value)
    value = re.sub(r"\n{3,}", "\n\n", value)
    return value.strip()


def extract_text_from_upload(uploaded_file: Any) -> str:
    name = uploaded_file.name.lower()
    data = uploaded_file.getvalue()
    if not data:
        return ""

    if name.endswith(".pdf"):
        if PdfReader is None:
            raise RuntimeError("Falta instalar pypdf para leer PDF.")
        reader = PdfReader(io.BytesIO(data))
        pages: list[str] = []
        for index, page in enumerate(reader.pages):
            try:
                pages.append(page.extract_text() or "")
            except Exception as exc:
                pages.append(f"[No se pudo extraer la página {index + 1}: {exc}]")
        return clean_text("\n\n".join(pages))

    if name.endswith(".docx"):
        if Document is None:
            raise RuntimeError("Falta instalar python-docx para leer DOCX.")
        document = Document(io.BytesIO(data))
        return clean_text("\n".join(paragraph.text for paragraph in document.paragraphs))

    for encoding in ("utf-8", "utf-8-sig", "latin-1"):
        try:
            return clean_text(data.decode(encoding))
        except UnicodeDecodeError:
            continue
    raise RuntimeError("No fue posible decodificar el archivo de texto.")


def load_builtin_kb() -> str:
    try:
        return BUILTIN_KB_PATH.read_text(encoding="utf-8")
    except Exception:
        return ""


def find_snippet(text: str, terms: Iterable[str], radius: int = 180) -> str:
    search_text = normalize_for_search(text)
    for term in terms:
        normalized_term = normalize_for_search(term)
        position = search_text.find(normalized_term)
        if position >= 0:
            start = max(0, position - radius)
            end = min(len(text), position + len(term) + radius)
            snippet = re.sub(r"\s+", " ", text[start:end]).strip()
            return f"…{snippet}…"
    return ""


def term_present(text: str, terms: Iterable[str]) -> bool:
    normalized = normalize_for_search(text)
    return any(normalize_for_search(term) in normalized for term in terms)


def extract_title(text: str, fallback: str = "Paper sin título identificado") -> str:
    lines = [re.sub(r"\s+", " ", line).strip() for line in text[:7000].splitlines()]
    lines = [line for line in lines if line]
    excluded = ("doi", "http", "www.", "abstract", "resumen", "received", "accepted", "copyright")
    candidates: list[str] = []
    for line in lines[:30]:
        lower = line.lower()
        if any(token in lower for token in excluded):
            continue
        words = line.split()
        if 5 <= len(words) <= 35 and 25 <= len(line) <= 260:
            if not re.fullmatch(r"[A-Z\s\d,.;:-]+", line) or len(words) >= 8:
                candidates.append(line)
    return max(candidates, key=len) if candidates else fallback


def extract_section(text: str, start_labels: list[str], end_labels: list[str], max_chars: int = 9000) -> str:
    lowered = text.lower()
    starts = [lowered.find(label.lower()) for label in start_labels]
    starts = [pos for pos in starts if pos >= 0]
    if not starts:
        return ""
    start = min(starts)
    after_start = start
    end_candidates: list[int] = []
    for label in end_labels:
        pos = lowered.find(label.lower(), after_start + 20)
        if pos >= 0:
            end_candidates.append(pos)
    end = min(end_candidates) if end_candidates else min(len(text), start + max_chars)
    return clean_text(text[start:end])[:max_chars]


def extract_abstract(text: str) -> str:
    abstract = extract_section(
        text,
        ["abstract", "resumen", "summary"],
        ["\nintroduction", "\nintroducción", "\n1. introduction", "\n1 introducción"],
        max_chars=7000,
    )
    if abstract:
        abstract = re.sub(r"^(abstract|resumen|summary)\s*[:.-]?\s*", "", abstract, flags=re.I)
    return abstract[:5000]


def split_sentences(text: str) -> list[str]:
    compact = re.sub(r"\s+", " ", text).strip()
    if not compact:
        return []
    return [s.strip() for s in re.split(r"(?<=[.!?])\s+(?=[A-ZÁÉÍÓÚÑ])", compact) if s.strip()]


def extract_pico(text: str, abstract: str) -> dict[str, str]:
    source = abstract or text[:12000]
    sentences = split_sentences(source)

    def select(keywords: list[str], fallback: str = "No identificado automáticamente") -> str:
        scored: list[tuple[int, str]] = []
        for sentence in sentences:
            normalized = normalize_for_search(sentence)
            score = sum(1 for kw in keywords if normalize_for_search(kw) in normalized)
            if score:
                scored.append((score, sentence))
        return max(scored, key=lambda item: (item[0], len(item[1])))[1][:900] if scored else fallback

    population = select(["patients", "participants", "adults", "children", "women", "men", "pacientes", "participantes", "adultos", "mujeres", "hombres", "cohort"])
    intervention = select(["intervention", "treatment", "therapy", "exposure", "index test", "intervención", "tratamiento", "terapia", "exposición", "prueba índice"])
    comparator = select(["compared with", "versus", "vs", "control", "placebo", "standard care", "comparado con", "frente a", "control", "atención habitual"])
    outcomes = select(["primary outcome", "endpoint", "mortality", "hospitalization", "sensitivity", "auc", "desenlace primario", "mortalidad", "hospitalización", "sensibilidad"])
    return {
        "Población": population,
        "Intervención/Exposición": intervention,
        "Comparador": comparator,
        "Desenlaces": outcomes,
    }


# -----------------------------
# Deterministic analysis
# -----------------------------

def detect_design(text: str) -> tuple[str, str, dict[str, int]]:
    normalized = normalize_for_search(text[:100_000])
    scores: dict[str, int] = {}
    for design, config in DESIGNS.items():
        score = 0
        for term, weight in config["terms"].items():
            count = normalized.count(normalize_for_search(term))
            score += min(count, 4) * weight
        scores[design] = score

    ordered = sorted(scores.items(), key=lambda item: item[1], reverse=True)
    best_design, best_score = ordered[0]
    second_score = ordered[1][1] if len(ordered) > 1 else 0
    if best_score < 6:
        return "No determinado", "Baja", scores
    gap = best_score - second_score
    if best_score >= 18 and gap >= 5:
        confidence = "Alta"
    elif best_score >= 10 and gap >= 2:
        confidence = "Moderada"
    else:
        confidence = "Baja"
    return best_design, confidence, scores


def assess_checklist(text: str, design: str) -> list[EvidenceFinding]:
    items = CHECKLISTS.get(design, GENERIC_CHECKLIST)
    findings: list[EvidenceFinding] = []
    for row in items:
        present = term_present(text, row["terms"])
        evidence = find_snippet(text, row["terms"]) if present else "No localizado por búsqueda automática."
        findings.append(
            EvidenceFinding(
                domain=row["domain"],
                item=row["item"],
                status="Reportado" if present else "No localizado",
                evidence=evidence,
                interpretation=(
                    "Hay evidencia textual compatible; requiere confirmación humana en el contexto metodológico."
                    if present
                    else "La ausencia en la extracción no prueba que el procedimiento no se haya realizado; puede ser una omisión de reporte o una limitación de extracción."
                ),
                weight=int(row.get("weight", 1)),
            )
        )
    return findings


def detect_red_flags(text: str, design: str) -> list[str]:
    normalized = normalize_for_search(text)
    flags: list[str] = []

    has_p = bool(re.search(r"\bp\s*[<=>]\s*0?[.,]\d+", text, flags=re.I))
    has_ci = any(term in normalized for term in ["95% ci", "confidence interval", "ic 95", "intervalo de confianza"])
    if has_p and not has_ci:
        flags.append("Se detectaron valores p, pero no se localizaron intervalos de confianza: la precisión del efecto puede estar insuficientemente reportada.")

    if any(term in normalized for term in ["subgroup", "subgrupo", "interaction analysis", "analisis de interaccion"]):
        if not any(term in normalized for term in ["pre-specified", "prespecified", "preespecific", "protocol"]):
            flags.append("Hay análisis de subgrupos sin evidencia textual clara de preespecificación.")

    if any(term in normalized for term in ["surrogate", "biomarker endpoint", "desenlace sustituto", "biomarcador"]):
        flags.append("Se mencionan desenlaces sustitutos/biomarcadores; verificar su relación con desenlaces importantes para el paciente.")

    if any(term in normalized for term in ["multiple comparisons", "multiplicity", "multiple testing", "comparaciones multiples", "multiplicidad"]):
        if not any(term in normalized for term in ["bonferroni", "holm", "false discovery", "adjusted alpha", "ajuste"]):
            flags.append("Se menciona multiplicidad sin localizar un método claro de control del error tipo I.")

    if not any(term in normalized for term in ["conflict of interest", "competing interests", "conflicto de interes", "declaration of interests"]):
        flags.append("No se localizó una declaración de conflictos de interés.")

    if not any(term in normalized for term in ["funding", "financial support", "financiamiento", "funded by"]):
        flags.append("No se localizó la fuente de financiamiento.")

    if design == "Ensayo clínico aleatorizado" and not any(term in normalized for term in ["clinicaltrials.gov", "trial registration", "registered", "registro"]):
        flags.append("No se localizó registro prospectivo del ensayo; revisar riesgo de reporte selectivo.")

    if design == "Modelo de predicción / IA clínica":
        if "auc" in normalized and not any(term in normalized for term in ["calibration", "calibracion"]):
            flags.append("Se informa discriminación/AUC, pero no se localizó calibración.")
        if not any(term in normalized for term in ["external validation", "validacion externa", "temporal validation", "validacion temporal"]):
            flags.append("No se localizó validación externa o temporal del modelo.")
        if any(term in normalized for term in ["train-test split", "training set", "test set", "conjunto de entrenamiento"]):
            if any(term in normalized for term in ["oversampling before split", "smote before", "imputation before split"]):
                flags.append("Posible fuga de datos: verificar que imputación, selección de variables y sobremuestreo se hayan realizado dentro de cada partición de validación.")

    return flags


def calculate_completeness(findings: list[EvidenceFinding]) -> int:
    total = sum(f.weight for f in findings)
    achieved = sum(f.weight for f in findings if f.status == "Reportado")
    return round(100 * achieved / total) if total else 0


def provisional_confidence(findings: list[EvidenceFinding], red_flags: list[str]) -> str:
    score = calculate_completeness(findings)
    high_weight_missing = sum(1 for f in findings if f.status != "Reportado" and f.weight >= 2)
    if score >= 80 and high_weight_missing <= 1 and len(red_flags) <= 1:
        return "Alta"
    if score >= 60 and high_weight_missing <= 3 and len(red_flags) <= 3:
        return "Moderada"
    if score >= 35:
        return "Baja"
    return "Muy baja"


def classify_outcome_importance(score: int) -> str:
    if score >= 7:
        return "Crítico"
    if score >= 4:
        return "Importante"
    return "No importante para la decisión"


def build_paper_profile(text: str, filename: str) -> PaperProfile:
    title = extract_title(text, fallback=Path(filename).stem)
    abstract = extract_abstract(text)
    design, confidence, _ = detect_design(text)
    config = DESIGNS.get(design, {"guideline": "EQUATOR según diseño", "risk_tool": "CASP/JBI según diseño"})
    findings = assess_checklist(text, design)
    red_flags = detect_red_flags(text, design)
    completeness = calculate_completeness(findings)
    pico = extract_pico(text, abstract)
    initial_outcome = pico.get("Desenlaces", "")
    outcome_importance = []
    if initial_outcome and initial_outcome != "No identificado automáticamente":
        outcome_importance.append({"desenlace": initial_outcome, "puntaje": 7, "clasificacion": "Crítico", "estado": "Valor inicial editable"})
    return PaperProfile(
        title=title,
        abstract=abstract,
        design=design,
        design_confidence=confidence,
        reporting_guideline=config["guideline"],
        risk_tool=config["risk_tool"],
        pico=pico,
        outcome_importance=outcome_importance,
        red_flags=red_flags,
        findings=findings,
        completeness_score=completeness,
        provisional_confidence=provisional_confidence(findings, red_flags),
    )


# -----------------------------
# Statistical calculators
# -----------------------------

def safe_div(numerator: float, denominator: float) -> Optional[float]:
    if denominator == 0:
        return None
    return numerator / denominator


def fmt_number(value: Optional[float], digits: int = 3) -> str:
    if value is None or not math.isfinite(value):
        return "No calculable"
    return f"{value:.{digits}f}"


def intervention_metrics(events_t: int, total_t: int, events_c: int, total_c: int) -> dict[str, Any]:
    if min(events_t, total_t, events_c, total_c) < 0:
        raise ValueError("Los valores no pueden ser negativos.")
    if events_t > total_t or events_c > total_c or total_t == 0 or total_c == 0:
        raise ValueError("Eventos y totales no son consistentes.")

    risk_t = events_t / total_t
    risk_c = events_c / total_c
    rr = safe_div(risk_t, risk_c)
    arr = risk_c - risk_t
    rrr = safe_div(arr, risk_c)
    odds_t = safe_div(events_t, total_t - events_t)
    odds_c = safe_div(events_c, total_c - events_c)
    odds_ratio = safe_div(odds_t, odds_c) if odds_t is not None and odds_c is not None else None
    nnt = safe_div(1.0, abs(arr)) if arr != 0 else None
    label = "NNT" if arr > 0 else ("NNH" if arr < 0 else "Sin diferencia absoluta")
    return {
        "Riesgo intervención": risk_t,
        "Riesgo control": risk_c,
        "RR": rr,
        "RAR (control - intervención)": arr,
        "RRR": rrr,
        "OR": odds_ratio,
        label: nnt,
    }


def diagnostic_metrics(tp: int, fp: int, fn: int, tn: int, pretest_probability: float) -> dict[str, Any]:
    if min(tp, fp, fn, tn) < 0:
        raise ValueError("Las celdas no pueden ser negativas.")
    sensitivity = safe_div(tp, tp + fn)
    specificity = safe_div(tn, tn + fp)
    ppv = safe_div(tp, tp + fp)
    npv = safe_div(tn, tn + fn)
    accuracy = safe_div(tp + tn, tp + fp + fn + tn)
    lr_pos = safe_div(sensitivity, 1 - specificity) if sensitivity is not None and specificity is not None else None
    lr_neg = safe_div(1 - sensitivity, specificity) if sensitivity is not None and specificity is not None else None

    pretest_probability = max(0.0, min(1.0, pretest_probability))
    pretest_odds = safe_div(pretest_probability, 1 - pretest_probability)
    post_pos = None
    post_neg = None
    if pretest_odds is not None and lr_pos is not None:
        odds = pretest_odds * lr_pos
        post_pos = safe_div(odds, 1 + odds)
    if pretest_odds is not None and lr_neg is not None:
        odds = pretest_odds * lr_neg
        post_neg = safe_div(odds, 1 + odds)

    return {
        "Sensibilidad": sensitivity,
        "Especificidad": specificity,
        "VPP": ppv,
        "VPN": npv,
        "Exactitud": accuracy,
        "LR+": lr_pos,
        "LR-": lr_neg,
        "Probabilidad postest (+)": post_pos,
        "Probabilidad postest (-)": post_neg,
    }


def continuous_metrics(mean_t: float, sd_t: float, n_t: int, mean_c: float, sd_c: float, n_c: int) -> dict[str, Any]:
    if min(sd_t, sd_c) < 0 or min(n_t, n_c) <= 1:
        raise ValueError("Los DE deben ser no negativos y cada grupo debe tener al menos 2 participantes.")
    md = mean_t - mean_c
    pooled_variance = (((n_t - 1) * sd_t ** 2) + ((n_c - 1) * sd_c ** 2)) / (n_t + n_c - 2)
    pooled_sd = math.sqrt(pooled_variance) if pooled_variance >= 0 else 0
    smd = safe_div(md, pooled_sd)
    se_md = math.sqrt((sd_t ** 2 / n_t) + (sd_c ** 2 / n_c))
    ci_low = md - 1.96 * se_md
    ci_high = md + 1.96 * se_md
    return {
        "Diferencia de medias": md,
        "IC95% inferior": ci_low,
        "IC95% superior": ci_high,
        "Diferencia estandarizada (SMD)": smd,
    }


# -----------------------------
# AI integration
# -----------------------------

def robust_json_loads(raw: str) -> dict[str, Any]:
    raw = raw.strip()
    raw = re.sub(r"^```(?:json)?\s*", "", raw, flags=re.I)
    raw = re.sub(r"\s*```$", "", raw)
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        first = raw.find("{")
        last = raw.rfind("}")
        if first >= 0 and last > first:
            return json.loads(raw[first:last + 1])
        raise


def call_openai_analysis(
    paper_text: str,
    knowledge_text: str,
    profile: PaperProfile,
    api_key: str,
    model: str,
    clinical_context: str,
) -> tuple[dict[str, Any], str]:
    if OpenAI is None:
        raise RuntimeError("Falta instalar el paquete openai.")
    if not api_key:
        raise ValueError("Ingrese una API key o configure OPENAI_API_KEY.")

    client = OpenAI(api_key=api_key)
    profile_summary = {
        "titulo_detectado": profile.title,
        "diseno_detectado": profile.design,
        "confianza_deteccion": profile.design_confidence,
        "guia_reporte": profile.reporting_guideline,
        "herramienta_sesgo": profile.risk_tool,
        "pico_heuristico": profile.pico,
        "alertas_heuristicas": profile.red_flags,
        "hallazgos_heuristicos": [asdict(f) for f in profile.findings],
    }

    user_input = f"""
CONTEXTO CLÍNICO DEL USUARIO
{clinical_context or 'No aportado.'}

PERFIL AUTOMÁTICO PRELIMINAR (debe verificarse contra el texto)
{json.dumps(profile_summary, ensure_ascii=False, indent=2)}

BASE DE CONOCIMIENTO
{knowledge_text[:MAX_KB_CHARS_FOR_AI]}

PAPER
{paper_text[:MAX_PAPER_CHARS_FOR_AI]}
""".strip()

    response = client.responses.create(
        model=model,
        instructions=SYSTEM_PROMPT,
        input=user_input,
        store=False,
    )
    raw = response.output_text
    return robust_json_loads(raw), raw


# -----------------------------
# Persistence and exports
# -----------------------------

def get_connection() -> sqlite3.Connection:
    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    return connection


def ensure_database() -> None:
    with get_connection() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS analyses (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                paper_hash TEXT NOT NULL,
                filename TEXT NOT NULL,
                title TEXT NOT NULL,
                design TEXT NOT NULL,
                created_at TEXT NOT NULL,
                profile_json TEXT NOT NULL,
                ai_json TEXT,
                notes TEXT
            )
            """
        )
        conn.commit()


def save_analysis(filename: str, paper_text: str, profile: PaperProfile, ai_analysis: Optional[dict[str, Any]], notes: str) -> int:
    paper_hash = hashlib.sha256(paper_text.encode("utf-8", errors="ignore")).hexdigest()
    with get_connection() as conn:
        cursor = conn.execute(
            """
            INSERT INTO analyses(paper_hash, filename, title, design, created_at, profile_json, ai_json, notes)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                paper_hash,
                filename,
                profile.title,
                profile.design,
                datetime.now().isoformat(timespec="seconds"),
                json.dumps(profile_to_dict(profile), ensure_ascii=False),
                json.dumps(ai_analysis, ensure_ascii=False) if ai_analysis else None,
                notes,
            ),
        )
        conn.commit()
        return int(cursor.lastrowid)


def list_analyses() -> pd.DataFrame:
    with get_connection() as conn:
        rows = conn.execute(
            "SELECT id, created_at, title, design, filename, notes FROM analyses ORDER BY id DESC"
        ).fetchall()
    return pd.DataFrame([dict(row) for row in rows])


def delete_analysis(record_id: int) -> None:
    with get_connection() as conn:
        conn.execute("DELETE FROM analyses WHERE id = ?", (record_id,))
        conn.commit()


def profile_to_dict(profile: PaperProfile) -> dict[str, Any]:
    output = asdict(profile)
    output["findings"] = [asdict(f) for f in profile.findings]
    return output


def report_markdown(filename: str, profile: PaperProfile, ai_analysis: Optional[dict[str, Any]], notes: str) -> str:
    lines = [
        f"# {APP_NAME} - Informe de lectura crítica",
        "",
        f"**Archivo:** {filename}",
        f"**Título detectado:** {profile.title}",
        f"**Diseño detectado:** {profile.design} (confianza {profile.design_confidence})",
        f"**Guía de reporte sugerida:** {profile.reporting_guideline}",
        f"**Herramienta de riesgo de sesgo sugerida:** {profile.risk_tool}",
        f"**Completitud de reporte heurística:** {profile.completeness_score}%",
        f"**Confianza provisional en este estudio:** {profile.provisional_confidence}",
        "",
        "> La completitud de reporte no equivale a calidad metodológica. La evaluación automática requiere revisión humana.",
        "",
        "## PICO/PECO preliminar",
    ]
    for key, value in profile.pico.items():
        lines.append(f"- **{key}:** {value}")
    lines += ["", "## Importancia de desenlaces (escala 1-9)"]
    if profile.outcome_importance:
        for outcome in profile.outcome_importance:
            lines.append(f"- **{outcome.get('desenlace', '')}:** {outcome.get('puntaje', '')}/9 - {outcome.get('clasificacion', '')}")
    else:
        lines.append("- Pendiente de clasificación por el revisor.")
    lines += ["", "## Alertas preliminares"]
    if profile.red_flags:
        lines.extend([f"- {flag}" for flag in profile.red_flags])
    else:
        lines.append("- No se detectaron alertas automáticas mayores.")
    lines += ["", "## Evaluación estructurada"]
    for finding in profile.findings:
        lines += [
            f"### {finding.domain} - {finding.item}",
            f"- **Estado:** {finding.status}",
            f"- **Evidencia:** {finding.evidence}",
            f"- **Interpretación:** {finding.interpretation}",
            "",
        ]
    if ai_analysis:
        lines += ["", "## Análisis con IA", "", "```json", json.dumps(ai_analysis, ensure_ascii=False, indent=2), "```"]
    if notes:
        lines += ["", "## Notas del revisor", notes]
    lines += [
        "",
        "## Advertencia",
        "Este informe apoya la lectura crítica y no reemplaza la revisión del texto completo, el juicio clínico, las guías vigentes ni una evaluación formal realizada por dos revisores cuando corresponda.",
    ]
    return "\n".join(lines)


def flatten_ai_for_pdf(ai_analysis: dict[str, Any]) -> list[tuple[str, str]]:
    rows: list[tuple[str, str]] = []
    for key, value in ai_analysis.items():
        heading = key.replace("_", " ").title()
        if isinstance(value, (dict, list)):
            text = json.dumps(value, ensure_ascii=False, indent=2)
        else:
            text = str(value)
        rows.append((heading, text))
    return rows


def build_pdf_report(filename: str, profile: PaperProfile, ai_analysis: Optional[dict[str, Any]], notes: str) -> bytes:
    if colors is None:
        raise RuntimeError("Falta instalar reportlab para exportar PDF.")
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=1.6 * cm,
        leftMargin=1.6 * cm,
        topMargin=1.4 * cm,
        bottomMargin=1.4 * cm,
        title=f"Lectura crítica - {profile.title}",
        author=APP_NAME,
    )
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="TitleCenter", parent=styles["Title"], alignment=TA_CENTER, fontSize=17, leading=21, spaceAfter=12))
    styles.add(ParagraphStyle(name="Small", parent=styles["BodyText"], fontSize=8.7, leading=11))
    styles.add(ParagraphStyle(name="Evidence", parent=styles["BodyText"], fontSize=8, leading=10, textColor=colors.HexColor("#344054")))
    story: list[Any] = [
        Paragraph(APP_NAME, styles["TitleCenter"]),
        Paragraph("Informe estructurado de lectura crítica", styles["Heading2"]),
        Spacer(1, 0.2 * cm),
    ]
    summary_data = [
        ["Archivo", filename],
        ["Título", profile.title],
        ["Diseño", f"{profile.design} (confianza {profile.design_confidence})"],
        ["Guía de reporte", profile.reporting_guideline],
        ["Riesgo de sesgo", profile.risk_tool],
        ["Completitud heurística", f"{profile.completeness_score}%"],
        ["Confianza provisional", profile.provisional_confidence],
    ]
    table = Table(summary_data, colWidths=[4.0 * cm, 13.0 * cm])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#EEF4FF")),
        ("TEXTCOLOR", (0, 0), (0, -1), colors.HexColor("#1849A9")),
        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8.5),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#D0D5DD")),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story += [table, Spacer(1, 0.25 * cm)]
    story.append(Paragraph("La completitud de reporte no equivale a calidad metodológica. Toda salida automática requiere revisión humana.", styles["Small"]))

    story += [Spacer(1, 0.25 * cm), Paragraph("PICO/PECO preliminar", styles["Heading2"])]
    for key, value in profile.pico.items():
        story.append(Paragraph(f"<b>{key}:</b> {value}", styles["BodyText"]))

    story += [Spacer(1, 0.2 * cm), Paragraph("Importancia de desenlaces (1-9)", styles["Heading2"])]
    if profile.outcome_importance:
        for outcome in profile.outcome_importance:
            story.append(Paragraph(f"<b>{outcome.get('desenlace', '')}:</b> {outcome.get('puntaje', '')}/9 - {outcome.get('clasificacion', '')}", styles["BodyText"]))
    else:
        story.append(Paragraph("Pendiente de clasificación por el revisor.", styles["BodyText"]))

    story += [Spacer(1, 0.2 * cm), Paragraph("Alertas preliminares", styles["Heading2"])]
    for flag in profile.red_flags or ["No se detectaron alertas automáticas mayores."]:
        story.append(Paragraph(f"• {flag}", styles["BodyText"]))

    story += [Spacer(1, 0.2 * cm), Paragraph("Evaluación estructurada", styles["Heading2"])]
    for finding in profile.findings:
        block = [
            Paragraph(f"<b>{finding.domain} - {finding.item}</b>", styles["BodyText"]),
            Paragraph(f"Estado: {finding.status}", styles["Small"]),
            Paragraph(f"Evidencia: {finding.evidence}", styles["Evidence"]),
            Paragraph(f"Interpretación: {finding.interpretation}", styles["Small"]),
            Spacer(1, 0.12 * cm),
        ]
        story.append(KeepTogether(block))

    if ai_analysis:
        story += [PageBreak(), Paragraph("Análisis con IA", styles["Heading1"])]
        for heading, value in flatten_ai_for_pdf(ai_analysis):
            story.append(Paragraph(heading, styles["Heading2"]))
            escaped = value.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            story.append(Paragraph(escaped.replace("\n", "<br/>"), styles["Small"]))
            story.append(Spacer(1, 0.15 * cm))

    if notes:
        story += [Paragraph("Notas del revisor", styles["Heading2"]), Paragraph(notes.replace("\n", "<br/>"), styles["BodyText"])]

    story += [
        Spacer(1, 0.3 * cm),
        Paragraph(
            "Advertencia: esta herramienta apoya la lectura crítica y no reemplaza la revisión del texto completo, el juicio clínico, las guías vigentes ni una evaluación formal independiente.",
            styles["Small"],
        ),
    ]
    doc.build(story)
    return buffer.getvalue()


# -----------------------------
# Streamlit UI
# -----------------------------

def init_state() -> None:
    defaults = {
        "paper_text": "",
        "paper_filename": "",
        "profile": None,
        "ai_analysis": None,
        "ai_raw": "",
        "extra_kb": "",
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


def badge(text: str) -> str:
    return f"<span style='display:inline-block;padding:0.2rem 0.55rem;border-radius:999px;background:#EEF4FF;color:#1849A9;font-weight:700;font-size:0.82rem'>{text}</span>"


def render_header() -> None:
    st.set_page_config(page_title=APP_NAME, page_icon="🔬", layout="wide")
    st.markdown(
        """
        <style>
        .block-container {padding-top: 1.2rem; padding-bottom: 2rem;}
        .app-subtitle {color:#475467; margin-top:-0.55rem; margin-bottom:1rem;}
        .metric-card {border:1px solid #EAECF0; border-radius:14px; padding:0.8rem 1rem; background:#FFFFFF;}
        .notice {border-left:4px solid #2E90FA; background:#EFF8FF; padding:0.8rem 1rem; border-radius:6px;}
        </style>
        """,
        unsafe_allow_html=True,
    )
    st.title("🔬 MedEvidence Critic AI")
    st.markdown(
        "<div class='app-subtitle'>Lectura crítica médica con trazabilidad, cálculos reproducibles y revisión humana obligatoria.</div>",
        unsafe_allow_html=True,
    )


def render_sidebar() -> tuple[bool, str, str, str]:
    st.sidebar.header("Configuración")
    enable_ai = st.sidebar.toggle("Análisis avanzado con IA", value=False)
    api_key = ""
    model = os.getenv("OPENAI_MODEL", "gpt-5")
    if enable_ai:
        api_key = st.sidebar.text_input(
            "OpenAI API key",
            value=os.getenv("OPENAI_API_KEY", ""),
            type="password",
            help="La clave se usa solo durante esta sesión y no se guarda en la base local.",
        )
        model = st.sidebar.text_input("Modelo", value=model)
        st.sidebar.caption("La llamada se realiza con store=False. El texto enviado sale de la infraestructura local.")
    clinical_context = st.sidebar.text_area(
        "Contexto clínico para aplicabilidad",
        placeholder="Ej.: adultos hipertensos atendidos en Argentina, recursos disponibles, prevalencia basal, tratamientos habituales...",
        height=130,
    )
    st.sidebar.divider()
    st.sidebar.caption(f"Versión {APP_VERSION}")
    return enable_ai, api_key, model, clinical_context


def render_upload_tab(enable_ai: bool, api_key: str, model: str, clinical_context: str) -> None:
    col_paper, col_kb = st.columns([1.25, 0.75])
    with col_paper:
        paper_file = st.file_uploader("Paper científico", type=["pdf", "txt", "md", "docx"], key="paper_upload")
    with col_kb:
        kb_files = st.file_uploader(
            "Base de conocimiento adicional",
            type=["pdf", "txt", "md", "docx"],
            accept_multiple_files=True,
            key="kb_upload",
        )

    st.markdown(
        "<div class='notice'><b>Privacidad:</b> cargue papers, no historias clínicas ni datos identificatorios de pacientes. El análisis local no envía contenido; el módulo IA sí envía el texto seleccionado al proveedor configurado.</div>",
        unsafe_allow_html=True,
    )

    if kb_files:
        pieces: list[str] = []
        for file in kb_files:
            try:
                pieces.append(f"\n\n### FUENTE: {file.name}\n{extract_text_from_upload(file)}")
            except Exception as exc:
                st.warning(f"No se pudo leer {file.name}: {exc}")
        st.session_state.extra_kb = "\n".join(pieces)

    action_col1, action_col2, action_col3 = st.columns([1, 1, 2])
    with action_col1:
        local_clicked = st.button("Analizar localmente", type="primary", use_container_width=True)
    with action_col2:
        ai_clicked = st.button("Analizar con IA", disabled=not enable_ai, use_container_width=True)
    with action_col3:
        st.caption("El análisis local detecta estructura y señales de reporte. La IA realiza la crítica narrativa y debe ser verificada.")

    if local_clicked or ai_clicked:
        if paper_file is None:
            st.error("Cargue un paper antes de analizar.")
            return
        try:
            with st.spinner("Extrayendo y estructurando el paper..."):
                text = extract_text_from_upload(paper_file)
                if len(text) < 400:
                    st.error("Se extrajo muy poco texto. El PDF puede ser escaneado; esta versión no ejecuta OCR automático.")
                    return
                profile = build_paper_profile(text, paper_file.name)
                st.session_state.paper_text = text
                st.session_state.paper_filename = paper_file.name
                st.session_state.profile = profile
                st.session_state.ai_analysis = None
                st.session_state.ai_raw = ""

            if ai_clicked:
                knowledge = load_builtin_kb() + "\n\n" + st.session_state.extra_kb
                with st.spinner("Generando análisis crítico con trazabilidad..."):
                    analysis, raw = call_openai_analysis(
                        paper_text=text,
                        knowledge_text=knowledge,
                        profile=profile,
                        api_key=api_key,
                        model=model,
                        clinical_context=clinical_context,
                    )
                    st.session_state.ai_analysis = analysis
                    st.session_state.ai_raw = raw
            st.success("Análisis completado.")
        except Exception as exc:
            st.exception(exc)

    profile: Optional[PaperProfile] = st.session_state.profile
    if profile is None:
        st.info("Cargue un PDF, TXT, Markdown o DOCX para comenzar.")
        return

    st.divider()
    st.subheader(profile.title)
    st.markdown(
        f"{badge(profile.design)} &nbsp; {badge('Guía: ' + profile.reporting_guideline)} &nbsp; {badge('Sesgo: ' + profile.risk_tool)}",
        unsafe_allow_html=True,
    )
    metric1, metric2, metric3, metric4 = st.columns(4)
    metric1.metric("Confianza en diseño", profile.design_confidence)
    metric2.metric("Completitud de reporte", f"{profile.completeness_score}%")
    metric3.metric("Confianza provisional", profile.provisional_confidence)
    metric4.metric("Alertas", len(profile.red_flags))
    st.caption("La completitud es una señal de reporte, no una puntuación de calidad ni de riesgo de sesgo.")

    tabs = st.tabs(["Resumen y PICO", "Riesgo de sesgo", "Alertas", "Análisis IA", "Texto extraído"])
    with tabs[0]:
        if profile.abstract:
            st.markdown("#### Resumen extraído")
            st.write(profile.abstract)
        st.markdown("#### PICO/PECO preliminar editable")
        for key, value in list(profile.pico.items()):
            profile.pico[key] = st.text_area(key, value=value, height=90, key=f"pico_{key}")

        st.markdown("#### Importancia de desenlaces para la decisión (1-9)")
        st.caption("7-9: crítico; 4-6: importante; 1-3: no importante para la decisión. La valoración es editable y pertenece a la pregunta clínica, no a la certeza del paper.")
        default_outcome = profile.pico.get("Desenlaces", "")
        existing = profile.outcome_importance or []
        updated_outcomes: list[dict[str, Any]] = []
        for index in range(3):
            cols = st.columns([3, 1])
            prior = existing[index] if index < len(existing) else {}
            with cols[0]:
                outcome_name = st.text_input(
                    f"Desenlace {index + 1}",
                    value=prior.get("desenlace", default_outcome if index == 0 and default_outcome != "No identificado automáticamente" else ""),
                    key=f"outcome_name_{index}",
                )
            with cols[1]:
                score = st.slider(
                    f"Importancia {index + 1}",
                    min_value=1,
                    max_value=9,
                    value=int(prior.get("puntaje", 7 if index == 0 else 5)),
                    key=f"outcome_score_{index}",
                )
            if outcome_name.strip():
                updated_outcomes.append({
                    "desenlace": outcome_name.strip(),
                    "puntaje": score,
                    "clasificacion": classify_outcome_importance(score),
                    "estado": "Revisado por usuario",
                })
        profile.outcome_importance = updated_outcomes

    with tabs[1]:
        df = pd.DataFrame([asdict(f) for f in profile.findings])
        df = df.rename(columns={
            "domain": "Dominio",
            "item": "Ítem",
            "status": "Estado",
            "evidence": "Evidencia textual",
            "interpretation": "Interpretación",
            "weight": "Peso",
        })
        st.dataframe(df, use_container_width=True, hide_index=True, height=480)
        st.warning("'No localizado' no significa necesariamente 'no realizado'. Debe comprobarse en el paper y sus suplementos.")

    with tabs[2]:
        if profile.red_flags:
            for flag in profile.red_flags:
                st.warning(flag)
        else:
            st.success("No se detectaron alertas automáticas mayores.")

    with tabs[3]:
        ai_analysis = st.session_state.ai_analysis
        if ai_analysis:
            render_ai_analysis(ai_analysis)
            with st.expander("JSON completo"):
                st.json(ai_analysis)
        elif enable_ai:
            st.info("Pulse “Analizar con IA” para generar la crítica narrativa.")
        else:
            st.info("Active el análisis con IA en la barra lateral.")

    with tabs[4]:
        st.text_area("Texto", st.session_state.paper_text, height=500, disabled=True)


def render_ai_analysis(analysis: dict[str, Any]) -> None:
    executive = analysis.get("resumen_ejecutivo")
    if executive:
        st.markdown("#### Resumen ejecutivo")
        st.write(executive)

    verdict = analysis.get("veredicto_clinico", {})
    confidence = analysis.get("confianza_provisional", {})
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("#### Confianza provisional")
        if isinstance(confidence, dict):
            st.metric("Nivel", confidence.get("nivel", "No informado"))
            st.write(confidence.get("justificacion", ""))
        else:
            st.write(confidence)
    with col2:
        st.markdown("#### Veredicto clínico")
        if isinstance(verdict, dict):
            st.metric("Categoría", verdict.get("categoria", "No informado"))
            st.write(verdict.get("texto", ""))
        else:
            st.write(verdict)

    for key, title in [
        ("fortalezas", "Fortalezas"),
        ("debilidades_y_sesgos", "Debilidades y sesgos"),
        ("resultados_clave", "Resultados clave"),
        ("datos_no_informados", "Datos no informados"),
        ("preguntas_para_autores", "Preguntas para los autores"),
    ]:
        value = analysis.get(key)
        if value:
            with st.expander(title, expanded=key in {"debilidades_y_sesgos", "resultados_clave"}):
                if isinstance(value, list):
                    if value and isinstance(value[0], dict):
                        st.dataframe(pd.DataFrame(value), use_container_width=True, hide_index=True)
                    else:
                        for item in value:
                            st.write(f"• {item}")
                else:
                    st.write(value)

    for key, title in [
        ("estadistica", "Evaluación estadística"),
        ("aplicabilidad", "Aplicabilidad"),
        ("diseno_y_metodos", "Diseño y métodos"),
    ]:
        value = analysis.get(key)
        if value:
            with st.expander(title):
                st.json(value) if isinstance(value, dict) else st.write(value)


def render_calculators_tab() -> None:
    st.subheader("Calculadoras reproducibles")
    st.caption("Los cálculos son independientes del análisis narrativo y quedan visibles para auditoría.")
    calc_type = st.radio("Tipo de análisis", ["Intervención binaria", "Diagnóstico 2×2", "Resultado continuo"], horizontal=True)

    if calc_type == "Intervención binaria":
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("#### Grupo intervención")
            events_t = st.number_input("Eventos intervención", min_value=0, value=10, step=1)
            total_t = st.number_input("Total intervención", min_value=1, value=100, step=1)
        with c2:
            st.markdown("#### Grupo control")
            events_c = st.number_input("Eventos control", min_value=0, value=20, step=1)
            total_c = st.number_input("Total control", min_value=1, value=100, step=1)
        try:
            metrics = intervention_metrics(int(events_t), int(total_t), int(events_c), int(total_c))
            rows = []
            for name, value in metrics.items():
                if "Riesgo" in name or name in {"RAR (control - intervención)", "RRR"}:
                    display = "No calculable" if value is None else f"{100 * value:.2f}%"
                elif name in {"NNT", "NNH"}:
                    display = "No calculable" if value is None else f"{math.ceil(value):d}"
                else:
                    display = fmt_number(value)
                rows.append({"Métrica": name, "Resultado": display})
            st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
            st.info("RAR positiva indica reducción absoluta del riesgo; RAR negativa implica aumento del riesgo y se informa como NNH.")
        except ValueError as exc:
            st.error(str(exc))

    elif calc_type == "Diagnóstico 2×2":
        c1, c2 = st.columns(2)
        with c1:
            tp = st.number_input("Verdaderos positivos", min_value=0, value=80, step=1)
            fp = st.number_input("Falsos positivos", min_value=0, value=20, step=1)
        with c2:
            fn = st.number_input("Falsos negativos", min_value=0, value=10, step=1)
            tn = st.number_input("Verdaderos negativos", min_value=0, value=90, step=1)
        pretest = st.slider("Probabilidad preprueba", min_value=0.0, max_value=1.0, value=0.30, step=0.01)
        try:
            metrics = diagnostic_metrics(int(tp), int(fp), int(fn), int(tn), float(pretest))
            rows = []
            for name, value in metrics.items():
                if name in {"Sensibilidad", "Especificidad", "VPP", "VPN", "Exactitud", "Probabilidad postest (+)", "Probabilidad postest (-)"}:
                    display = "No calculable" if value is None else f"{100 * value:.2f}%"
                else:
                    display = fmt_number(value)
                rows.append({"Métrica": name, "Resultado": display})
            st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
            st.info("Fórmulas: LR+ = sensibilidad/(1-especificidad); LR− = (1-sensibilidad)/especificidad.")
        except ValueError as exc:
            st.error(str(exc))

    else:
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("#### Grupo intervención")
            mean_t = st.number_input("Media intervención", value=120.0)
            sd_t = st.number_input("DE intervención", min_value=0.0, value=15.0)
            n_t = st.number_input("n intervención", min_value=2, value=100, step=1)
        with c2:
            st.markdown("#### Grupo control")
            mean_c = st.number_input("Media control", value=128.0)
            sd_c = st.number_input("DE control", min_value=0.0, value=16.0)
            n_c = st.number_input("n control", min_value=2, value=100, step=1)
        try:
            metrics = continuous_metrics(float(mean_t), float(sd_t), int(n_t), float(mean_c), float(sd_c), int(n_c))
            st.dataframe(
                pd.DataFrame([{"Métrica": k, "Resultado": fmt_number(v)} for k, v in metrics.items()]),
                use_container_width=True,
                hide_index=True,
            )
        except ValueError as exc:
            st.error(str(exc))


def render_export_tab() -> None:
    profile: Optional[PaperProfile] = st.session_state.profile
    if profile is None:
        st.info("Primero analice un paper.")
        return
    notes = st.text_area("Notas del revisor", height=160, key="reviewer_notes")
    md = report_markdown(
        st.session_state.paper_filename,
        profile,
        st.session_state.ai_analysis,
        notes,
    )
    filename_stem = re.sub(r"[^A-Za-z0-9_-]+", "_", Path(st.session_state.paper_filename).stem)[:70]
    col1, col2, col3 = st.columns(3)
    with col1:
        st.download_button(
            "Descargar informe Markdown",
            data=md.encode("utf-8"),
            file_name=f"{filename_stem}_lectura_critica.md",
            mime="text/markdown",
            use_container_width=True,
        )
    with col2:
        try:
            pdf_bytes = build_pdf_report(
                st.session_state.paper_filename,
                profile,
                st.session_state.ai_analysis,
                notes,
            )
            st.download_button(
                "Descargar informe PDF",
                data=pdf_bytes,
                file_name=f"{filename_stem}_lectura_critica.pdf",
                mime="application/pdf",
                use_container_width=True,
            )
        except Exception as exc:
            st.warning(f"PDF no disponible: {exc}")
    with col3:
        if st.button("Guardar en biblioteca", use_container_width=True):
            record_id = save_analysis(
                st.session_state.paper_filename,
                st.session_state.paper_text,
                profile,
                st.session_state.ai_analysis,
                notes,
            )
            st.success(f"Análisis guardado con ID {record_id}.")

    with st.expander("Vista previa del informe"):
        st.markdown(md)


def render_library_tab() -> None:
    df = list_analyses()
    if df.empty:
        st.info("La biblioteca aún está vacía.")
        return
    st.dataframe(df, use_container_width=True, hide_index=True)
    csv_bytes = df.to_csv(index=False).encode("utf-8-sig")
    st.download_button("Exportar índice CSV", csv_bytes, "biblioteca_med_evidence.csv", "text/csv")
    record_id = st.number_input("ID para eliminar", min_value=1, step=1, value=1)
    if st.button("Eliminar registro seleccionado"):
        delete_analysis(int(record_id))
        st.success("Registro eliminado.")
        st.rerun()


def render_methodology_tab() -> None:
    st.subheader("Arquitectura metodológica")
    st.markdown(
        """
        **Flujo de análisis**

        1. Extracción del texto y metadatos.
        2. Detección probabilística del diseño.
        3. Selección de guía de reporte y herramienta de riesgo de sesgo.
        4. Extracción PICO/PECO y señales textuales con evidencia visible.
        5. Cálculos independientes y reproducibles.
        6. Crítica narrativa con IA opcional.
        7. Revisión humana, notas, exportación y biblioteca longitudinal.

        **Separaciones conceptuales obligatorias**

        - CONSORT/PRISMA/STROBE/STARD/TRIPOD+AI evalúan transparencia de reporte.
        - RoB 2, ROBINS-I, QUADAS-2, PROBAST y AMSTAR 2 evalúan dominios metodológicos distintos.
        - La completitud de reporte no demuestra bajo riesgo de sesgo.
        - GRADE formal corresponde a un cuerpo de evidencia por desenlace, no a un artículo aislado.
        """
    )
    st.markdown("#### Base de conocimiento incorporada")
    kb = load_builtin_kb()
    st.write(f"{len(kb):,} caracteres cargados desde `base_conocimiento.txt`.")
    with st.expander("Prompt del sistema"):
        st.code(SYSTEM_PROMPT, language="text")


def main() -> None:
    render_header()
    ensure_database()
    init_state()
    enable_ai, api_key, model, clinical_context = render_sidebar()
    main_tabs = st.tabs(["Analizar paper", "Calculadoras", "Informe y exportación", "Biblioteca", "Metodología"])
    with main_tabs[0]:
        render_upload_tab(enable_ai, api_key, model, clinical_context)
    with main_tabs[1]:
        render_calculators_tab()
    with main_tabs[2]:
        render_export_tab()
    with main_tabs[3]:
        render_library_tab()
    with main_tabs[4]:
        render_methodology_tab()


if __name__ == "__main__":
    main()
