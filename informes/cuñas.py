# -*- coding: utf-8 -*-
r"""
RESEARCH DESK — INFORMES DE MERCADO DESDE WORD FUENTE + PDF
==========================================================

Lee:
- Informe_Diario_Mercados.docx
- Informe_Semanal_Mercados.docx

Genera:
- Informe_Diario.docx
- Informe_Semanal.docx
- PDF final si docx2pdf está disponible
"""

from __future__ import annotations

import importlib.util
import json
import os
import re
import statistics
import time
from copy import deepcopy
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.document import Document as _Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.shared import Cm, Pt, RGBColor, Inches
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph

from google import genai
from google.genai import types

try:
    from docx2pdf import convert as docx2pdf_convert
    DOCX2PDF_AVAILABLE = True
except Exception:
    DOCX2PDF_AVAILABLE = False


CONFIG = {
    "INPUT_DAILY_DOCX": r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\informes_market\Informe_Diario_Mercados.docx",
    "INPUT_WEEKLY_DOCX": r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\informes_market\Informe_Semanal_Mercados.docx",
    "OUT_DIR": r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\informes_market",
    "OUTPUT_DAILY_DOCX": "Informe_Diario.docx",
    "OUTPUT_WEEKLY_DOCX": "Informe_Semanal.docx",
    "OUTPUT_DAILY_PDF": "Informe_Diario.pdf",
    "OUTPUT_WEEKLY_PDF": "Informe_Semanal.pdf",
    "MODEL_NAME": "gemini-2.5-flash-lite",
    "FALLBACK_MODELS": [
        "gemini-2.0-flash",
    ],
    "TEMPERATURE": 0.25,
    "TOP_P": 0.95,
    "MAX_OUTPUT_TOKENS": 12000,
    "MAX_RETRIES": 6,
    "BASE_SLEEP_SECONDS": 4.0,
    "MAX_SLEEP_SECONDS": 40.0,
    "FONT_NAME": "Aptos",
    "USE_ENV_API_KEY": True,
    "GEMINI_API_KEY": "AIzaSyBdBvbA2WiFEsX5FuNVmZKbNb5-jKZjabo",
    "EXPORT_PDF": True,
    "KEEP_PARTIAL_IF_GROUP_FAILS": True,
    "MAX_NEWS_LINES_PER_ASSET_FOR_PROMPT": 25,
    "MAX_CALENDAR_ROWS_PER_ASSET_FOR_PROMPT": 12,
    "MAX_SUPPORT_TABLE_ROWS_RENDER": 18,
    "LOGO_PATH": r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\logo\logo_capitaria.png",
    "AUTHOR_NAME": "Kevin Carrajal Herrera",
    "SHOW_AUTHOR": True,
    "SHOW_EXECUTIVE_SUMMARY": True,
    "SHOW_METHOD_NOTE": True,
    "DISCLAIMER_MODULE_PATH": r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\Disclaimer\disclaimer_capitaria.py",
    "APPEND_DISCLAIMER": True,
    "DISCLAIMER_TITLE": "Nota de Riesgo",
    "RENDER_EMPTY_BLOCKS_WITH_SUPPORT": True,
    "SHOW_DEBUG_BLOCKS": True,
}

COLORS = {
    "primary_hex": "43B649",
    "primary": RGBColor(67, 182, 73),
    "primary_dark": RGBColor(36, 110, 46),
    "primary_soft_text": RGBColor(56, 142, 60),
    "text_main": RGBColor(31, 41, 55),
    "text_muted": RGBColor(107, 114, 128),
    "title_blue": RGBColor(31, 78, 121),
    "light_green_fill": "F4FBF5",
    "border_soft": "D9E8DB",
    "header_fill": "43B649",
    "soft_fill_2": "F8FAF8",
    "danger": RGBColor(192, 80, 77),
    "danger_fill": "FDECEC",
    "danger_dark": RGBColor(176, 0, 32),
    "success_fill": "EAF7EC",
    "success_dark": RGBColor(46, 125, 50),
    "neutral_fill": "F4F6F8",
    "neutral_dark": RGBColor(90, 98, 104),
    "amber_fill": "FFF4D6",
    "amber_dark": RGBColor(166, 118, 0),
    "cover_bg": "F8FBF8",
    "subtle_line": RGBColor(210, 221, 214),
    "legal_fill": "F7F9F8",
    "legal_border": "D6E3D8",
    "legal_title": RGBColor(55, 90, 65),
    "legal_text": RGBColor(82, 90, 96),
}

MAIN_SECTIONS = [
    "Sentimiento hacia el riesgo",
    "Divisas majors",
    "Divisas emergentes",
    "Commodities",
    "Índices",
    "Acciones",
    "Criptomonedas",
]

LLM_GROUPS = {
    "macro_fx": [
        "Sentimiento hacia el riesgo",
        "Divisas majors",
        "Divisas emergentes",
    ],
    "assets": [
        "Commodities",
        "Índices",
        "Acciones",
        "Criptomonedas",
    ],
}

TABLE_EXPLAINERS = {
    "Sentimiento hacia el riesgo": (
        "Material de apoyo. Esta tabla resume el comportamiento reciente de activos sensibles al apetito por riesgo "
        "y refugio. Su lectura permite identificar rápidamente si el mercado está premiando la toma de riesgo, "
        "buscando protección o mostrando una transición entre ambos regímenes."
    ),
    "Divisas majors": (
        "Material de apoyo. Esta tabla funciona como una canasta de divisas majors basada en el cambio diario y/o "
        "semanal de los cruces más relevantes. Sirve para detectar liderazgo relativo, defensividad, rotación "
        "interna del bloque desarrollado y validación del sesgo macro predominante. Las desviaciones más marcadas "
        "respecto del conjunto se destacan visualmente."
    ),
    "Divisas emergentes": (
        "Material de apoyo. Esta tabla resume el comportamiento de divisas emergentes relevantes para el informe. "
        "Permite observar sensibilidad a dólar, tasas, materias primas, riesgo global y factores locales."
    ),
    "Commodities": (
        "Material de apoyo. Esta tabla resume el movimiento reciente de materias primas clave. Ayuda a distinguir "
        "si la narrativa dominante viene por crecimiento, inflación, oferta, geopolítica o demanda defensiva."
    ),
    "Índices": (
        "Material de apoyo. Esta tabla sintetiza el comportamiento relativo de los principales índices. "
        "Permite evaluar amplitud del riesgo, dispersión regional y consistencia del tono del mercado."
    ),
    "Acciones": (
        "Material de apoyo. Esta tabla muestra el comportamiento de acciones destacadas del bloque. "
        "Sirve para observar liderazgo, castigo selectivo y validación temática dentro del mercado accionario."
    ),
    "Criptomonedas": (
        "Material de apoyo. Esta tabla resume el movimiento reciente del bloque cripto. "
        "Permite evaluar si el flujo está respondiendo a liquidez, beta de riesgo, narrativa institucional "
        "o drivers propios del ecosistema."
    ),
}

FALLBACK_BLOCK_TEXT = {
    "Sentimiento hacia el riesgo": (
        "Durante el período analizado no se obtuvo una lectura editorial completa desde el modelo, "
        "pero el material de apoyo sugiere revisar la convivencia entre activos procíclicos, refugios, "
        "rendimientos y cripto para validar si el mercado sostuvo apetito por riesgo, defensividad o una transición entre ambos regímenes."
    ),
    "Divisas majors": (
        "Durante el período analizado no se obtuvo una lectura editorial completa desde el modelo, "
        "pero la tabla de apoyo permite observar liderazgo relativo, defensividad y dispersión dentro del bloque de divisas desarrolladas."
    ),
    "Divisas emergentes": (
        "Durante el período analizado no se obtuvo una lectura editorial completa desde el modelo, "
        "pero el material disponible sigue siendo útil para evaluar sensibilidad regional a dólar, tasas, materias primas y factores locales."
    ),
    "Commodities": (
        "Durante el período analizado no se obtuvo una lectura editorial completa desde el modelo, "
        "pero la tabla de apoyo sigue siendo válida para monitorear señales de crecimiento, inflación, geopolítica y demanda defensiva."
    ),
    "Índices": (
        "Durante el período analizado no se obtuvo una lectura editorial completa desde el modelo, "
        "pero el comportamiento relativo de los índices sigue entregando una señal útil sobre amplitud y consistencia del tono de mercado."
    ),
    "Acciones": (
        "Durante el período analizado no se obtuvo una lectura editorial completa desde el modelo, "
        "pero el material de apoyo permite seguir el liderazgo relativo y la dispersión temática dentro del bloque accionario."
    ),
    "Criptomonedas": (
        "Durante el período analizado no se obtuvo una lectura editorial completa desde el modelo, "
        "pero la tabla de apoyo sigue permitiendo observar sensibilidad del bloque cripto a liquidez, beta de riesgo y narrativa institucional."
    ),
}


def safe_str(x: Any) -> str:
    return str(x or "").strip()


def normalize_spaces(text: str) -> str:
    text = safe_str(text).replace("\xa0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def clean_json_text(text: str) -> str:
    text = safe_str(text)
    text = re.sub(r"^```json\s*", "", text)
    text = re.sub(r"^```\s*", "", text)
    text = re.sub(r"\s*```$", "", text)
    return text.strip()


def extract_json_array(text: str) -> str:
    text = clean_json_text(text)
    start = text.find("[")
    end = text.rfind("]")
    if start != -1 and end != -1 and end > start:
        return text[start:end + 1].strip()
    return text.strip()


def now_timestamp() -> Dict[str, str]:
    now = datetime.now()
    return {
        "full": now.strftime("%Y-%m-%d %H:%M"),
        "pretty": now.strftime("%d-%m-%Y %H:%M"),
        "date": now.strftime("%Y-%m-%d"),
        "time": now.strftime("%H:%M"),
        "month_pretty": now.strftime("%B %Y").capitalize(),
    }


def ensure_dir(path: Path) -> None:
    path.mkdir(parents=True, exist_ok=True)


def is_mostly_numeric_text(text: str) -> bool:
    t = safe_str(text)
    if not t:
        return False
    t2 = re.sub(r"[\d\.\,\-\+\%\:\s]", "", t)
    return len(t2) == 0


def is_retryable_gemini_error(err: Exception) -> bool:
    msg = safe_str(err).lower()
    retry_markers = [
        "503", "unavailable", "high demand", "deadline exceeded", "timeout",
        "internal", "500", "502", "504", "resource exhausted", "rate limit", "429",
    ]
    return any(x in msg for x in retry_markers)


def is_json_like_error(err: Exception) -> bool:
    msg = safe_str(err).lower()
    markers = [
        "unterminated string",
        "expecting",
        "invalid control character",
        "json",
        "delimiter",
        "property name enclosed",
    ]
    return any(x in msg for x in markers)


def backoff_sleep_seconds(attempt: int) -> float:
    base = CONFIG["BASE_SLEEP_SECONDS"]
    max_sleep = CONFIG["MAX_SLEEP_SECONDS"]
    return min(base * (2 ** (attempt - 1)), max_sleep)


def iter_block_items(parent):
    if isinstance(parent, _Document):
        parent_elm = parent.element.body
    elif isinstance(parent, _Cell):
        parent_elm = parent._tc
    else:
        raise ValueError("Tipo de parent no soportado")

    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)


def extract_table_rows(table: Table) -> List[List[str]]:
    rows: List[List[str]] = []
    for row in table.rows:
        rows.append([normalize_spaces(cell.text) for cell in row.cells])
    return rows


def table_to_records(rows: List[List[str]]) -> List[Dict[str, str]]:
    if not rows:
        return []
    header = rows[0]
    records: List[Dict[str, str]] = []
    for row in rows[1:]:
        if not any(safe_str(x) for x in row):
            continue
        item: Dict[str, str] = {}
        for i, h in enumerate(header):
            item[h if h else f"col_{i}"] = row[i] if i < len(row) else ""
        records.append(item)
    return records


def is_performance_table(rows: List[List[str]]) -> bool:
    if not rows:
        return False
    header = " | ".join(rows[0]).lower()
    return "activo" in header and ("cambio diario" in header or "cambio semanal" in header)


def is_calendar_table(rows: List[List[str]]) -> bool:
    if not rows:
        return False
    header = " | ".join(rows[0]).lower()
    return "date" in header and "event" in header and "impact" in header


def parse_source_docx(docx_path: Path, mode: str) -> Dict[str, Any]:
    doc = Document(str(docx_path))

    parsed: Dict[str, Any] = {
        "mode": mode,
        "source_path": str(docx_path),
        "title": "",
        "subtitle": "",
        "sections": [],
    }

    current_section: Optional[Dict[str, Any]] = None
    current_asset: Optional[Dict[str, Any]] = None
    items = list(iter_block_items(doc))
    i = 0

    while i < len(items):
        item = items[i]

        if isinstance(item, Paragraph):
            txt = normalize_spaces(item.text)

            if not txt:
                i += 1
                continue

            if not parsed["title"]:
                parsed["title"] = txt
                i += 1
                continue

            if not parsed["subtitle"] and ("Construido automáticamente" in txt or "Fecha objetivo" in txt or "MT5" in txt):
                parsed["subtitle"] = txt
                i += 1
                continue

            if txt in MAIN_SECTIONS:
                current_section = {
                    "section_title": txt,
                    "performance_table": [],
                    "assets": [],
                }
                parsed["sections"].append(current_section)
                current_asset = None
                i += 1
                continue

            if current_section is not None:
                if txt.startswith("Calendario económico relacionado a"):
                    i += 1
                    continue

                if txt == "Noticias geopolíticas":
                    current_asset = {
                        "asset_title": "Geopolítica",
                        "news_lines": [],
                        "calendar_rows": [],
                    }
                    current_section["assets"].append(current_asset)
                    i += 1
                    continue

                if (
                    txt not in MAIN_SECTIONS
                    and len(txt) <= 60
                    and not is_mostly_numeric_text(txt)
                    and txt not in {
                        "Activo", "Cambio diario (%)", "Cambio semanal (%)",
                        "Date", "Hour_FF", "Event", "Actual", "Forecast", "Previous", "Impact",
                    }
                ):
                    if not txt.startswith("[") and not txt.startswith("•") and "|" not in txt:
                        current_asset = {
                            "asset_title": txt,
                            "news_lines": [],
                            "calendar_rows": [],
                        }
                        current_section["assets"].append(current_asset)
                        i += 1
                        continue

        if isinstance(item, Table) and current_section is not None:
            rows = extract_table_rows(item)

            if is_performance_table(rows):
                current_section["performance_table"] = table_to_records(rows)
                i += 1
                continue

            if is_calendar_table(rows):
                if current_asset is not None:
                    current_asset["calendar_rows"] = table_to_records(rows)
                i += 1
                continue

        if isinstance(item, Paragraph) and current_asset is not None:
            txt = normalize_spaces(item.text)
            if txt and txt not in MAIN_SECTIONS:
                if txt not in {
                    "Activo", "Cambio diario (%)", "Cambio semanal (%)",
                    "Date", "Hour_FF", "Event", "Actual", "Forecast", "Previous", "Impact",
                } and not txt.startswith("Calendario económico relacionado a"):
                    current_asset["news_lines"].append(txt)

        i += 1

    for section in parsed["sections"]:
        cleaned_assets: List[Dict[str, Any]] = []
        seen_titles = set()

        for asset in section["assets"]:
            title = safe_str(asset.get("asset_title"))
            if not title:
                continue

            if title in seen_titles:
                for old in cleaned_assets:
                    if old["asset_title"] == title:
                        old["news_lines"].extend(asset.get("news_lines", []))
                        if not old.get("calendar_rows") and asset.get("calendar_rows"):
                            old["calendar_rows"] = asset["calendar_rows"]
                        break
                continue

            dedup_news = []
            seen_news = set()
            for line in asset.get("news_lines", []):
                key = normalize_spaces(line)
                if key and key not in seen_news:
                    dedup_news.append(key)
                    seen_news.add(key)

            asset["news_lines"] = dedup_news
            cleaned_assets.append(asset)
            seen_titles.add(title)

        section["assets"] = cleaned_assets

    return parsed


def dedupe_sections(parsed: Dict[str, Any]) -> Dict[str, Any]:
    merged: List[Dict[str, Any]] = []
    by_title: Dict[str, Dict[str, Any]] = {}

    for sec in parsed.get("sections", []):
        title = safe_str(sec.get("section_title"))
        if not title:
            continue

        if title not in by_title:
            by_title[title] = {
                "section_title": title,
                "performance_table": sec.get("performance_table", []) or [],
                "assets": sec.get("assets", []) or [],
            }
            merged.append(by_title[title])
        else:
            existing = by_title[title]
            if not existing.get("performance_table") and sec.get("performance_table"):
                existing["performance_table"] = sec.get("performance_table", [])
            existing["assets"].extend(sec.get("assets", []) or [])

    parsed["sections"] = merged
    return parsed


def clean_source_lines(lines: List[str]) -> List[str]:
    cleaned: List[str] = []
    seen = set()

    for line in lines:
        txt = normalize_spaces(line)
        if not txt:
            continue
        if txt in {
            "Sin noticias disponibles para este activo.",
            "Sin eventos de calendario encontrados",
            "Sin datos de performance disponibles.",
        }:
            continue
        if txt.startswith("Calendario económico relacionado a"):
            continue
        key = txt.lower()
        if key not in seen:
            cleaned.append(txt)
            seen.add(key)

    return cleaned


def limit_asset_for_prompt(asset: Dict[str, Any]) -> Dict[str, Any]:
    out = deepcopy(asset)
    out["news_lines"] = clean_source_lines(out.get("news_lines", []))[: CONFIG["MAX_NEWS_LINES_PER_ASSET_FOR_PROMPT"]]
    out["calendar_rows"] = out.get("calendar_rows", [])[: CONFIG["MAX_CALENDAR_ROWS_PER_ASSET_FOR_PROMPT"]]
    return out


def build_group_payload(parsed_doc: Dict[str, Any], group_sections: List[str]) -> List[Dict[str, Any]]:
    payload: List[Dict[str, Any]] = []

    for section in parsed_doc["sections"]:
        if section["section_title"] not in group_sections:
            continue

        payload.append({
            "bloque": section["section_title"],
            "tabla_performance": section.get("performance_table", []),
            "activos": [
                {
                    "activo": asset["asset_title"],
                    "noticias_y_contexto": limit_asset_for_prompt(asset).get("news_lines", []),
                    "calendario": limit_asset_for_prompt(asset).get("calendar_rows", []),
                }
                for asset in section.get("assets", [])
            ],
        })

    return payload


def build_prompt(payload: List[Dict[str, Any]], mode: str, timestamp: Dict[str, str]) -> str:
    if mode == "daily":
        mode_text = """
Debes redactar un informe diario profesional de mercados.

Objetivo diario:
- explicar qué ocurrió hoy o en la sesión
- identificar el driver dominante de cada activo o subsección
- conectar noticias, cambios del bloque y calendario cuando realmente aporten
- construir una tesis clara
- desarrollar una narrativa argumentativa fluida
- transformar las razones en puntos clave breves y valiosos
- explicar la evidencia que sostiene la tesis
- cerrar con una conclusión o hipótesis táctica
- indicar qué vigilar durante el resto de la semana
"""
    else:
        mode_text = """
Debes redactar un informe semanal profesional de mercados.

Objetivo semanal:
- construir storytelling de la semana
- explicar cómo evolucionó la narrativa de mercado
- conectar noticias, comportamiento relativo de activos y calendario cuando realmente aporten
- construir una tesis clara sobre lo que dejó la semana
- desarrollar una narrativa argumentativa fluida
- transformar las razones en puntos clave breves y valiosos
- explicar la evidencia que respalda la tesis
- cerrar con una conclusión o hipótesis para la semana siguiente
- indicar qué vigilar hacia adelante
Si no hay secuencia explícita para todos los días, reconstruye la secuencia solo con la evidencia disponible, sin inventar hechos.
"""

    return f"""
Actúa como un estratega macro senior, analista de divisas, especialista en política monetaria, analista de geopolítica y trader profesional de un Research Desk institucional.

{mode_text}

REGLAS EDITORIALES:
- No menciones noticias irrelevantes solo porque aparecen en el material.
- Omite titulares secundarios, redundantes, marginales o sin impacto real sobre el activo.
- Prioriza únicamente los drivers que realmente explican el comportamiento del activo o bloque.
- Si una noticia no altera la tesis principal, no la incluyas.
- Si aparecen declaraciones de formuladores de política monetaria, debes integrar lo importante que dijeron y explicar por qué eso importa para la divisa, los rendimientos, la liquidez o los activos relacionados.
- Debes prestar especial atención a bancos centrales, tono de política monetaria, sesgo hawkish o dovish, QT, recortes, inflación, crecimiento, empleo, estabilidad financiera y reacción esperada del mercado.
- Cuando corresponda, explica qué parece estar descontando el mercado sobre el banco central.
- No hagas resúmenes mecánicos; construye una lectura editorial.
- No fuerces causalidades.
- No inventes datos, cifras, noticias ni eventos.
- Usa únicamente la información entregada.
- La tesis debe ser una idea central fuerte y clara.
- Las razones_clave deben ser muy fáciles de leer, concretas y accionables.
- Evidencias debe conectar explícitamente noticias, tabla de apoyo y calendario cuando la relación sea real.
- La conclusion_hipotesis debe dejar una lectura táctica o de escenario.
- que_vigilar debe enfocarse en catalizadores concretos.
- Español institucional, elegante, claro y de alta calidad.
- No agregues texto fuera del JSON.

REGLA CRÍTICA DE JERARQUÍA TEMPORAL Y VALIDACIÓN:
- Debes revisar SIEMPRE primero el calendario económico antes de interpretar las noticias.
- El calendario económico no es material secundario: es una fuente de validación factual y temporal.
- Antes de redactar, determina para cada evento del calendario si:
  1. ya ocurrió y tiene dato/resultado publicado,
  2. ya ocurrió pero no tiene dato claro en el material,
  3. aún no ocurre y sigue siendo un catalizador pendiente.
- Si un evento del calendario ya ocurrió y el campo "Actual" contiene información útil, debes tratar ese resultado como el estado vigente del evento.
- Si una noticia dice "se espera", "podría", "anticipan", "el mercado espera", pero el calendario muestra que el evento ya ocurrió, NO debes redactar el informe en futuro. Debes actualizar la lectura al resultado efectivo del evento o, si no hay cifra clara pero sí evidencia de realización, dejar explícito que el evento ya ocurrió.
- Si una noticia previa y el calendario económico no son congruentes temporalmente, debes corregir la narrativa usando el calendario como referencia de actualización.
- Cuando el calendario confirme que un banco central decidió, mantuvo, subió o bajó tasas, debes privilegiar ese hecho por sobre noticias previas que solo hablaban de expectativa.
- Cuando el calendario confirme que un dato macro ya fue publicado, debes privilegiar el resultado publicado por sobre noticias previas que solo hablaban de proyecciones o expectativas.
- Debes fusionar noticia + calendario cuando ambos formen parte de la misma secuencia. Ejemplo: si las noticias decían que se esperaba una subida de tasas y el calendario muestra que la decisión ya ocurrió, la redacción correcta debe reflejar esa transición: desde la expectativa al resultado.
- No debes duplicar ambas cosas como si fueran eventos distintos.
- Si el calendario ya resolvió el evento, la noticia previa solo sirve como contexto, no como hecho principal vigente.
- Si el calendario todavía no resuelve el evento, entonces sí puedes redactarlo como expectativa o catalizador pendiente.
- En caso de duda, distingue explícitamente entre:
  * expectativa previa,
  * resultado ya conocido,
  * evento pendiente.

REGLAS PRÁCTICAS DE INTERPRETACIÓN DEL CALENDARIO:
- Trata los campos del calendario ("Date", "Hour_FF", "Event", "Actual", "Forecast", "Previous", "Impact") como evidencia prioritaria para eventos macro y de bancos centrales.
- Si "Actual" está lleno y no es vacío, considera por defecto que el evento ya tiene resultado.
- Si "Actual" está vacío pero el contexto del material sugiere que el evento ya ocurrió, no escribas como si fuera puramente una expectativa; señala con prudencia que el evento ya pasó pero que el material no entrega suficiente detalle del resultado.
- Si el evento ya ocurrió y hay diferencia entre "Actual" y "Forecast", debes considerar esa sorpresa o desviación como parte relevante de la interpretación, cuando realmente aporte.
- Si el evento aún no ocurrió, puedes usarlo en "que_vigilar" o como catalizador pendiente, pero no como hecho consumado.
- Para reuniones de bancos centrales, inflación, empleo, PIB, PMIs y otros datos de alto impacto, debes hacer una verificación especialmente estricta entre noticia y calendario.

REGLAS DE COBERTURA:
- Debes devolver obligatoriamente, cuando el material exista, un objeto para cada uno de estos bloques:
  * Sentimiento hacia el riesgo
  * Divisas majors
  * Divisas emergentes
  * Commodities
  * Índices
  * Acciones
  * Criptomonedas
- No omitas bloques con material de apoyo.
- Si un bloque tiene poca noticia, usa igualmente la tabla de apoyo para construir una lectura breve y útil.
- Si un activo dentro del bloque tiene poca información, igual devuelve una lectura sobria basada en el comportamiento relativo, calendario o ausencia de catalizadores.

REGLAS DE FLUIDEZ ARGUMENTATIVA:
- La redacción debe sonar como una secuencia analítica continua, no como bloques aislados.
- Debes construir el razonamiento siguiendo esta progresión interna:
  1. tesis
  2. contexto
  3. razones
  4. relevancia
  5. evidencia
  6. significado
  7. conclusión
- Aunque el JSON se entregue en campos separados, el contenido de cada campo debe conectar naturalmente con el siguiente.
- Usa transiciones argumentativas explícitas y naturales para dar continuidad al análisis.
- Evita saltos bruscos entre ideas.
- Evita enumeraciones mecánicas sin articulación narrativa.
- La tesis debe abrir la lectura con una afirmación central.
- Evidencias no debe repetir la tesis: debe demostrarla.
- La conclusion_hipotesis debe derivarse lógicamente de la tesis y de la evidencia.
- El tono debe parecer el de un analista senior escribiendo para clientes o mesa institucional.

TRANSICIONES ARGUMENTATIVAS ESPERADAS:
- De tesis a contexto: "Esto ocurre en un entorno donde...", "Este movimiento se dio en un contexto marcado por..."
- De contexto a razones: "En ese marco...", "Bajo ese contexto...", "A partir de ahí..."
- De razones a relevancia: "Lo relevante es que...", "Esto importa porque..."
- De relevancia a evidencia: "Esto se reflejó en...", "La evidencia que respalda esta lectura es..."
- De evidencia a significado: "En términos de mercado, esto sugiere que...", "En la práctica, esto implica que..."
- De significado a conclusión: "Por ello...", "De cara a adelante...", "En consecuencia..."

INSTRUCCIÓN ESPECIAL SOBRE EL CAMPO "evidencias":
- En "evidencias" debes dejar claro, cuando aplique, si el mercado estaba operando una expectativa y luego el calendario confirmó, negó o matizó esa expectativa.
- Si hubo transición desde expectativa a resultado, debes redactarla explícitamente.
- Ejemplo conceptual correcto:
  "El mercado llegaba con expectativa de una subida de tasas, pero el calendario ya confirma que la decisión ocurrió y que la autoridad monetaria efectivamente elevó la tasa, desplazando la lectura desde anticipación hacia validación del sesgo restrictivo."
- Ejemplo conceptual correcto:
  "Las noticias recogían expectativa alcista para el dato laboral, pero el calendario ya muestra que la publicación ocurrió; por tanto, la lectura debe centrarse en el resultado efectivo y en su diferencia frente a lo esperado."
- No copies estos ejemplos literalmente; úsalos solo como criterio.

DEBES DEVOLVER SOLO JSON VÁLIDO.
Cada objeto debe tener EXACTAMENTE estas claves:
- bloque
- activo
- tesis
- razones_clave
- evidencias
- conclusion_hipotesis
- que_vigilar

FORMATO:
[
  {{
    "bloque": "Divisas majors",
    "activo": "USD",
    "tesis": "texto",
    "razones_clave": ["punto 1", "punto 2", "punto 3"],
    "evidencias": "texto",
    "conclusion_hipotesis": "texto",
    "que_vigilar": ["punto 1", "punto 2", "punto 3"]
  }}
]

Última actualización del proceso:
{timestamp["full"]}

MATERIAL DE ENTRADA:
{json.dumps(payload, ensure_ascii=False, indent=2)}

Devuelve SOLO JSON válido.
""".strip()


def response_schema() -> Dict[str, Any]:
    return {
        "type": "array",
        "items": {
            "type": "object",
            "properties": {
                "bloque": {"type": "string"},
                "activo": {"type": "string"},
                "tesis": {"type": "string"},
                "razones_clave": {"type": "array", "items": {"type": "string"}},
                "evidencias": {"type": "string"},
                "conclusion_hipotesis": {"type": "string"},
                "que_vigilar": {"type": "array", "items": {"type": "string"}},
            },
            "required": [
                "bloque", "activo", "tesis", "razones_clave",
                "evidencias", "conclusion_hipotesis", "que_vigilar",
            ],
        },
    }


def get_api_key() -> str:
    if CONFIG["USE_ENV_API_KEY"]:
        key = os.getenv("GEMINI_API_KEY", "").strip()
        if key:
            return key

    key = safe_str(CONFIG["GEMINI_API_KEY"])
    if key and key != "PON_TU_API_KEY_O_DEJA_SOLO_ENV":
        return key

    raise RuntimeError("No se encontró la API key de Gemini.")


def get_client() -> genai.Client:
    return genai.Client(api_key=get_api_key())


def call_gemini_json(client: genai.Client, prompt: str) -> List[Dict[str, Any]]:
    models_to_try = [CONFIG["MODEL_NAME"], *CONFIG.get("FALLBACK_MODELS", [])]
    last_err = None

    for model_name in models_to_try:
        for attempt in range(1, CONFIG["MAX_RETRIES"] + 1):
            try:
                print(f"   -> Modelo: {model_name} | intento {attempt}/{CONFIG['MAX_RETRIES']}")

                response = client.models.generate_content(
                    model=model_name,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        temperature=CONFIG["TEMPERATURE"],
                        top_p=CONFIG["TOP_P"],
                        max_output_tokens=CONFIG["MAX_OUTPUT_TOKENS"],
                        response_mime_type="application/json",
                        response_json_schema=response_schema(),
                    ),
                )

                raw_text = getattr(response, "text", "") or ""
                text = extract_json_array(raw_text)
                data = json.loads(text)

                if not isinstance(data, list):
                    raise RuntimeError("La respuesta JSON no es una lista.")

                rows: List[Dict[str, Any]] = []
                for item in data:
                    rows.append({
                        "bloque": safe_str(item.get("bloque")),
                        "activo": safe_str(item.get("activo")),
                        "tesis": safe_str(item.get("tesis")),
                        "razones_clave": item.get("razones_clave") if isinstance(item.get("razones_clave"), list) else [],
                        "evidencias": safe_str(item.get("evidencias")),
                        "conclusion_hipotesis": safe_str(item.get("conclusion_hipotesis")),
                        "que_vigilar": item.get("que_vigilar") if isinstance(item.get("que_vigilar"), list) else [],
                    })

                if not rows:
                    raise RuntimeError("Gemini devolvió una lista vacía.")

                return rows

            except Exception as e:
                last_err = e
                retryable = is_retryable_gemini_error(e)
                json_error = is_json_like_error(e)

                if (retryable or json_error) and attempt < CONFIG["MAX_RETRIES"]:
                    wait = backoff_sleep_seconds(attempt)
                    print(f"      Error recuperable con {model_name}: {e}")
                    print(f"      Reintentando en {wait:.1f}s...")
                    time.sleep(wait)
                    continue

                if retryable or json_error:
                    print(f"      Modelo {model_name} agotó reintentos.")
                    break

                print(f"      Error no recuperable con {model_name}: {e}")
                break

    raise RuntimeError(f"No se pudo generar contenido con Gemini: {last_err}")


def set_doc_defaults(doc: Document) -> None:
    style = doc.styles["Normal"]
    style.font.name = CONFIG["FONT_NAME"]
    style.font.size = Pt(10.4)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), CONFIG["FONT_NAME"])

    for section in doc.sections:
        section.top_margin = Cm(1.6)
        section.bottom_margin = Cm(1.4)
        section.left_margin = Cm(1.65)
        section.right_margin = Cm(1.65)


def set_cell_bg(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_border(cell, color: str = "D9E8DB", sz: int = 6) -> None:
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = tcPr.first_child_found_in("w:tcBorders")
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)

    for edge in ("top", "left", "bottom", "right"):
        tag = f"w:{edge}"
        element = tcBorders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            tcBorders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), str(sz))
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def set_paragraph_spacing(paragraph, before=0, after=0, line=1.08):
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = line


def add_logo(paragraph, width_inches: float = 2.2) -> None:
    logo_path = Path(CONFIG["LOGO_PATH"])
    if logo_path.exists():
        run = paragraph.add_run()
        run.add_picture(str(logo_path), width=Inches(width_inches))


def add_header_footer(doc: Document, timestamp: Dict[str, str]) -> None:
    for section in doc.sections:
        header = section.header

        if header.paragraphs:
            header.paragraphs[0].clear()

        hp = header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_paragraph_spacing(hp, before=0, after=0)
        add_logo(hp, width_inches=1.45)

        hp2 = header.add_paragraph()
        hp2.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_paragraph_spacing(hp2, before=0, after=0)
        rr = hp2.add_run(f"Capitaria Research Desk | Última actualización: {timestamp['pretty']}")
        rr.font.size = Pt(8.1)
        rr.font.name = CONFIG["FONT_NAME"]
        rr.font.color.rgb = COLORS["text_muted"]

        footer = section.footer
        fp = footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_spacing(fp, before=0, after=0)
        footer_txt = "Capitaria Latam · Research Desk · Documento interno"
        if CONFIG["SHOW_AUTHOR"]:
            footer_txt += f" · Hecho por {CONFIG['AUTHOR_NAME']}"
        fr = fp.add_run(footer_txt)
        fr.font.size = Pt(7.8)
        fr.font.name = CONFIG["FONT_NAME"]
        fr.font.color.rgb = COLORS["text_muted"]


def add_cover(doc: Document, title: str, subtitle: str, timestamp: Dict[str, str], mode: str) -> None:
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p_logo, before=0, after=3)
    add_logo(p_logo, width_inches=3.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=0, after=2)
    r = p.add_run("CAPITARIA LATAM")
    r.bold = True
    r.font.size = Pt(12.5)
    r.font.color.rgb = COLORS["text_muted"]

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=0, after=4)
    r = p.add_run(title)
    r.bold = True
    r.font.size = Pt(24.5)
    r.font.color.rgb = COLORS["primary_dark"]

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=0, after=3)
    r = p.add_run(subtitle)
    r.italic = True
    r.font.size = Pt(11.2)
    r.font.color.rgb = COLORS["text_muted"]

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=0, after=2)
    mode_label = "Edición diaria" if mode == "daily" else "Edición semanal"
    r = p.add_run(mode_label)
    r.bold = True
    r.font.size = Pt(10.5)
    r.font.color.rgb = COLORS["primary"]

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=0, after=2)
    r = p.add_run(f"Última actualización: {timestamp['pretty']}")
    r.font.size = Pt(10.0)
    r.font.color.rgb = COLORS["text_main"]

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=0, after=4)
    r = p.add_run("Lectura editorial, puntos clave y material de apoyo")
    r.font.size = Pt(10.0)
    r.font.color.rgb = COLORS["text_muted"]

    if CONFIG["SHOW_AUTHOR"]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_spacing(p, before=0, after=5)
        r = p.add_run(f"Hecho por {CONFIG['AUTHOR_NAME']}")
        r.font.size = Pt(9.5)
        r.font.color.rgb = COLORS["text_muted"]

    doc.add_paragraph("")
    doc.add_paragraph("")


def add_warning_note(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=0, after=3)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(9.4)
    r.font.color.rgb = COLORS["danger"]


def add_section_title(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=4, after=2)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(15.8)
    r.font.color.rgb = COLORS["primary_dark"]


def add_asset_title(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=2, after=1)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(12.5)
    r.font.color.rgb = COLORS["text_main"]


def add_editorial_label(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=1, after=0)
    r = p.add_run(text.upper())
    r.bold = True
    r.font.size = Pt(8.9)
    r.font.color.rgb = COLORS["primary"]


def add_justified_paragraph(doc: Document, text: str) -> None:
    txt = normalize_spaces(text)
    if not txt:
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_paragraph_spacing(p, before=0, after=3, line=1.12)
    r = p.add_run(txt)
    r.font.size = Pt(10.15)
    r.font.color.rgb = COLORS["text_main"]


def add_bullet_list(doc: Document, items: List[str]) -> None:
    for item in items:
        txt = normalize_spaces(item)
        if not txt:
            continue
        p = doc.add_paragraph(style="List Bullet")
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_paragraph_spacing(p, before=0, after=1, line=1.06)
        r = p.add_run(txt)
        r.font.size = Pt(10)
        r.font.color.rgb = COLORS["text_main"]


def add_divider_line(doc: Document) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=1, after=1)
    r = p.add_run("─" * 72)
    r.font.size = Pt(8.7)
    r.font.color.rgb = COLORS["text_muted"]


def insert_page_break(doc: Document) -> None:
    p = doc.add_paragraph()
    p.add_run().add_break(WD_BREAK.PAGE)


def add_table_explainer(doc: Document, text: str) -> None:
    if not safe_str(text):
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_paragraph_spacing(p, before=0, after=2)
    r = p.add_run(text)
    r.italic = True
    r.font.size = Pt(9.15)
    r.font.color.rgb = COLORS["text_muted"]


def add_executive_summary(doc: Document, mode: str) -> None:
    if not CONFIG["SHOW_EXECUTIVE_SUMMARY"]:
        return

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=0, after=2)
    r = p.add_run("Resumen ejecutivo")
    r.bold = True
    r.font.size = Pt(13.2)
    r.font.color.rgb = COLORS["primary_dark"]

    summary_lines = [
        "Documento editorial de uso interno orientado a lectura táctica, monitoreo macro y validación de drivers por bloque.",
        "La estructura integra señales de sentimiento, comportamiento relativo de activos, catalizadores macro y lectura de mercado construida con apoyo de modelos de lenguaje.",
        "Las tablas resaltan visualmente movimientos favorables, adversos y desviaciones relevantes dentro de cada universo."
    ]

    if mode == "weekly":
        summary_lines.append(
            "La edición semanal prioriza la evolución de la narrativa, las validaciones cruzadas y la proyección de catalizadores hacia la semana siguiente."
        )
    else:
        summary_lines.append(
            "La edición diaria prioriza lo ocurrido en la sesión, el driver dominante de corto plazo y los puntos que pueden condicionar el resto de la semana."
        )

    for line in summary_lines:
        add_justified_paragraph(doc, line)

    doc.add_paragraph("")


def add_method_note(doc: Document) -> None:
    if not CONFIG["SHOW_METHOD_NOTE"]:
        return

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=0, after=2)
    r = p.add_run("Nota metodológica")
    r.bold = True
    r.font.size = Pt(11.5)
    r.font.color.rgb = COLORS["primary_dark"]

    note = (
        "Este informe combina material base estructurado, tablas de apoyo cuantitativas y síntesis editorial asistida por modelos de lenguaje. "
        "El criterio editorial prioriza causalidad de mercado, relevancia macro y consistencia narrativa, evitando la inclusión de ruido informativo."
    )
    add_justified_paragraph(doc, note)
    doc.add_paragraph("")


def parse_numeric_percent(value: str) -> Optional[float]:
    s = safe_str(value)
    if not s:
        return None

    s = s.replace("%", "").replace("−", "-").replace("+", "").strip()
    s = s.replace(" ", "")

    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")

    try:
        return float(s)
    except Exception:
        return None


def get_performance_columns(headers: List[str]) -> Dict[str, Optional[int]]:
    cols = {"activo": None, "diario": None, "semanal": None}
    for i, h in enumerate(headers):
        hl = safe_str(h).lower()
        if hl == "activo":
            cols["activo"] = i
        elif "cambio diario" in hl:
            cols["diario"] = i
        elif "cambio semanal" in hl:
            cols["semanal"] = i
    return cols


def compute_std_flags(records: List[Dict[str, str]], column_name: str) -> Dict[int, str]:
    vals: List[Tuple[int, float]] = []
    for idx, row in enumerate(records):
        v = parse_numeric_percent(row.get(column_name, ""))
        if v is not None:
            vals.append((idx, v))

    if len(vals) < 2:
        return {}

    num_values = [v for _, v in vals]
    try:
        mean_v = statistics.mean(num_values)
        std_v = statistics.pstdev(num_values)
    except Exception:
        return {}

    if std_v == 0:
        return {}

    flags: Dict[int, str] = {}
    upper = mean_v + std_v
    lower = mean_v - std_v

    for idx, v in vals:
        if v >= upper:
            flags[idx] = "strong_positive"
        elif v <= lower:
            flags[idx] = "strong_negative"
    return flags


def apply_text_style_to_cell(cell, font_size=9.0, bold=False, color: Optional[RGBColor] = None, align=None):
    for p in cell.paragraphs:
        if align is not None:
            p.alignment = align
        set_paragraph_spacing(p, before=0, after=0, line=1.0)
        for run in p.runs:
            run.font.size = Pt(font_size)
            run.bold = bold
            run.font.name = CONFIG["FONT_NAME"]
            if color is not None:
                run.font.color.rgb = color


def style_value_cell(cell, value: Optional[float], strong: Optional[str] = None) -> None:
    if value is None:
        set_cell_bg(cell, "FFFFFF")
        apply_text_style_to_cell(cell, font_size=8.9, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_border(cell, COLORS["border_soft"], 4)
        return

    if strong == "strong_positive":
        set_cell_bg(cell, "DDF3E3")
        apply_text_style_to_cell(cell, font_size=8.9, bold=True, color=COLORS["success_dark"], align=WD_ALIGN_PARAGRAPH.CENTER)
    elif strong == "strong_negative":
        set_cell_bg(cell, "FADCDC")
        apply_text_style_to_cell(cell, font_size=8.9, bold=True, color=COLORS["danger_dark"], align=WD_ALIGN_PARAGRAPH.CENTER)
    elif value > 0:
        set_cell_bg(cell, COLORS["success_fill"])
        apply_text_style_to_cell(cell, font_size=8.9, bold=True, color=COLORS["success_dark"], align=WD_ALIGN_PARAGRAPH.CENTER)
    elif value < 0:
        set_cell_bg(cell, COLORS["danger_fill"])
        apply_text_style_to_cell(cell, font_size=8.9, bold=True, color=COLORS["danger_dark"], align=WD_ALIGN_PARAGRAPH.CENTER)
    else:
        set_cell_bg(cell, COLORS["neutral_fill"])
        apply_text_style_to_cell(cell, font_size=8.9, bold=False, color=COLORS["neutral_dark"], align=WD_ALIGN_PARAGRAPH.CENTER)

    set_cell_border(cell, COLORS["border_soft"], 4)


def add_support_table(doc: Document, block_name: str, title: str, intro: str, records: List[Dict[str, str]]) -> None:
    if not records:
        return

    records = records[: CONFIG["MAX_SUPPORT_TABLE_ROWS_RENDER"]]

    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=1, after=1)
    r = p.add_run(title)
    r.bold = True
    r.font.size = Pt(11.3)
    r.font.color.rgb = COLORS["primary_dark"]

    if intro:
        add_table_explainer(doc, intro)

    headers = list(records[0].keys())
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True

    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = h
        set_cell_bg(hdr[i], COLORS["header_fill"])
        set_cell_border(hdr[i], COLORS["header_fill"], 5)
        hdr[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        apply_text_style_to_cell(
            hdr[i],
            font_size=9.1,
            bold=True,
            color=RGBColor(255, 255, 255),
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )

    perf_cols = get_performance_columns(headers)
    major_flags_daily: Dict[int, str] = {}
    major_flags_weekly: Dict[int, str] = {}

    if block_name == "Divisas majors":
        if perf_cols["diario"] is not None:
            daily_header = headers[perf_cols["diario"]]
            major_flags_daily = compute_std_flags(records, daily_header)
        if perf_cols["semanal"] is not None:
            weekly_header = headers[perf_cols["semanal"]]
            major_flags_weekly = compute_std_flags(records, weekly_header)

    for idx, row in enumerate(records):
        tr = table.add_row().cells
        zebra_fill = COLORS["soft_fill_2"] if idx % 2 == 0 else "FFFFFF"

        for col_idx, h in enumerate(headers):
            value = safe_str(row.get(h))
            tr[col_idx].text = value
            tr[col_idx].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            h_lower = safe_str(h).lower()

            if "activo" == h_lower:
                set_cell_bg(tr[col_idx], zebra_fill)
                set_cell_border(tr[col_idx], COLORS["border_soft"], 4)
                apply_text_style_to_cell(tr[col_idx], font_size=9.0, bold=True, color=COLORS["text_main"], align=WD_ALIGN_PARAGRAPH.LEFT)
                continue

            if "cambio diario" in h_lower or "cambio semanal" in h_lower:
                numeric_value = parse_numeric_percent(value)
                strong_flag = None
                if block_name == "Divisas majors":
                    if "cambio diario" in h_lower:
                        strong_flag = major_flags_daily.get(idx)
                    elif "cambio semanal" in h_lower:
                        strong_flag = major_flags_weekly.get(idx)
                style_value_cell(tr[col_idx], numeric_value, strong=strong_flag)
                continue

            if "impact" in h_lower:
                vl = value.lower()
                if "high" in vl or "alto" in vl:
                    set_cell_bg(tr[col_idx], COLORS["danger_fill"])
                    apply_text_style_to_cell(tr[col_idx], font_size=8.8, bold=True, color=COLORS["danger_dark"], align=WD_ALIGN_PARAGRAPH.CENTER)
                elif "medium" in vl or "medio" in vl:
                    set_cell_bg(tr[col_idx], COLORS["amber_fill"])
                    apply_text_style_to_cell(tr[col_idx], font_size=8.8, bold=True, color=COLORS["amber_dark"], align=WD_ALIGN_PARAGRAPH.CENTER)
                else:
                    set_cell_bg(tr[col_idx], COLORS["neutral_fill"])
                    apply_text_style_to_cell(tr[col_idx], font_size=8.8, color=COLORS["neutral_dark"], align=WD_ALIGN_PARAGRAPH.CENTER)
                set_cell_border(tr[col_idx], COLORS["border_soft"], 4)
                continue

            set_cell_bg(tr[col_idx], zebra_fill)
            set_cell_border(tr[col_idx], COLORS["border_soft"], 4)
            align = WD_ALIGN_PARAGRAPH.CENTER if len(value) <= 18 else WD_ALIGN_PARAGRAPH.LEFT
            apply_text_style_to_cell(tr[col_idx], font_size=8.85, color=COLORS["text_main"], align=align)

    doc.add_paragraph("")


def add_key_points_text(doc: Document, rows: List[Dict[str, Any]], block_name: str) -> None:
    block_rows = [r for r in rows if r["bloque"] == block_name]
    if not block_rows:
        return

    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=1, after=1)
    r = p.add_run("Puntos clave del bloque")
    r.bold = True
    r.font.size = Pt(11.5)
    r.font.color.rgb = COLORS["primary_dark"]

    for row in block_rows:
        asset = safe_str(row.get("activo"))
        reasons = row.get("razones_clave", [])
        main_reason = normalize_spaces(reasons[0]) if reasons else normalize_spaces(row.get("tesis", ""))
        if not main_reason:
            continue

        p = doc.add_paragraph(style="List Bullet")
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_paragraph_spacing(p, before=0, after=1, line=1.06)
        rr = p.add_run(f"{asset}: {main_reason}")
        rr.font.size = Pt(10.1)
        rr.font.color.rgb = COLORS["text_main"]

    doc.add_paragraph("")


def add_argument_block(
    doc: Document,
    tesis: str,
    razones_clave: List[str],
    evidencias: str,
    conclusion_hipotesis: str,
    que_vigilar: List[str],
) -> None:
    add_editorial_label(doc, "Lectura central")
    add_justified_paragraph(doc, tesis)

    if razones_clave:
        add_editorial_label(doc, "Factores que sostienen la lectura")
        add_bullet_list(doc, razones_clave)

    add_editorial_label(doc, "Validación y evidencia de mercado")
    add_justified_paragraph(doc, evidencias)

    add_editorial_label(doc, "Implicancia táctica / conclusión")
    add_justified_paragraph(doc, conclusion_hipotesis)

    if que_vigilar:
        add_editorial_label(doc, "Catalizadores a vigilar")
        add_bullet_list(doc, que_vigilar)


def get_source_section_by_name(parsed: Dict[str, Any], section_name: str) -> Optional[Dict[str, Any]]:
    for section in parsed.get("sections", []):
        if section.get("section_title") == section_name:
            return section
    return None


def sanitize_support_table(records: List[Dict[str, str]]) -> List[Dict[str, str]]:
    sanitized: List[Dict[str, str]] = []
    for row in records or []:
        clean_row: Dict[str, str] = {}
        for k, v in row.items():
            kk = normalize_spaces(k)
            vv = normalize_spaces(v)
            if kk:
                clean_row[kk] = vv
        if clean_row:
            sanitized.append(clean_row)
    return sanitized


def load_disclaimer_text() -> str:
    module_path = Path(CONFIG["DISCLAIMER_MODULE_PATH"])

    if not module_path.exists():
        raise FileNotFoundError(f"No existe el módulo de disclaimer: {module_path}")

    spec = importlib.util.spec_from_file_location("disclaimer_capitaria", str(module_path))
    if spec is None or spec.loader is None:
        raise RuntimeError(f"No se pudo cargar el módulo de disclaimer desde: {module_path}")

    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)

    if hasattr(module, "get_disclaimer_text") and callable(module.get_disclaimer_text):
        text = module.get_disclaimer_text()
        if safe_str(text):
            return normalize_spaces(text).replace(" .", ".")

    if hasattr(module, "DISCLAIMER_TEXT"):
        text = getattr(module, "DISCLAIMER_TEXT")
        if safe_str(text):
            return safe_str(text)

    raise RuntimeError(
        "El módulo disclaimer_capitaria.py debe tener una función get_disclaimer_text() o una constante DISCLAIMER_TEXT."
    )


def add_legal_separator(doc: Document) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=0, after=3)
    r = p.add_run("─" * 86)
    r.font.size = Pt(7.5)
    r.font.color.rgb = COLORS["subtle_line"]


def add_disclaimer_box(doc: Document, paragraphs: List[str]) -> None:
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    cell = table.cell(0, 0)

    set_cell_bg(cell, COLORS["legal_fill"])
    set_cell_border(cell, COLORS["legal_border"], 8)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP

    first_p = cell.paragraphs[0]
    first_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(first_p, before=0, after=2)
    rr = first_p.add_run(CONFIG["DISCLAIMER_TITLE"])
    rr.bold = True
    rr.font.name = CONFIG["FONT_NAME"]
    rr.font.size = Pt(12.0)
    rr.font.color.rgb = COLORS["legal_title"]

    for text in paragraphs:
        txt = normalize_spaces(text)
        if not txt:
            continue
        p = cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        set_paragraph_spacing(p, before=0, after=2, line=1.03)
        r = p.add_run(txt)
        r.font.name = CONFIG["FONT_NAME"]
        r.font.size = Pt(8.05)
        r.font.color.rgb = COLORS["legal_text"]


def add_disclaimer_section(doc: Document) -> None:
    if not CONFIG.get("APPEND_DISCLAIMER", True):
        return

    disclaimer_text = load_disclaimer_text()
    paragraphs = [normalize_spaces(p) for p in disclaimer_text.split("\n\n") if normalize_spaces(p)]
    if not paragraphs:
        return

    insert_page_break(doc)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=0, after=2)
    r = p.add_run("ANEXO LEGAL")
    r.bold = True
    r.font.name = CONFIG["FONT_NAME"]
    r.font.size = Pt(9.4)
    r.font.color.rgb = COLORS["text_muted"]

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=0, after=2)
    r = p.add_run(CONFIG["DISCLAIMER_TITLE"])
    r.bold = True
    r.font.name = CONFIG["FONT_NAME"]
    r.font.size = Pt(18.0)
    r.font.color.rgb = COLORS["legal_title"]

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=0, after=4)
    r = p.add_run("Información legal y de riesgos aplicable al contenido editorial y de mercado incluido en este documento.")
    r.italic = True
    r.font.name = CONFIG["FONT_NAME"]
    r.font.size = Pt(9.2)
    r.font.color.rgb = COLORS["text_muted"]

    add_legal_separator(doc)
    add_disclaimer_box(doc, paragraphs)
    doc.add_paragraph("")

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=2, after=0)
    r = p.add_run("Capitaria Latam · Documento informativo de carácter general")
    r.font.name = CONFIG["FONT_NAME"]
    r.font.size = Pt(7.8)
    r.font.color.rgb = COLORS["text_muted"]


def render_fallback_block(doc: Document, block_name: str, support_table: List[Dict[str, str]]) -> None:
    add_section_title(doc, block_name)

    if support_table:
        add_support_table(
            doc=doc,
            block_name=block_name,
            title="Material de apoyo",
            intro=TABLE_EXPLAINERS.get(block_name, ""),
            records=support_table,
        )

    add_editorial_label(doc, "Lectura editorial de respaldo")
    add_justified_paragraph(
        doc,
        FALLBACK_BLOCK_TEXT.get(
            block_name,
            "No se identificaron señales suficientes para construir una lectura editorial completa en este bloque durante el período analizado."
        )
    )


def build_output_doc(
    mode: str,
    results: List[Dict[str, Any]],
    parsed_source: Dict[str, Any],
    timestamp: Dict[str, str],
    output_path: Path,
    failed_groups: Optional[List[str]] = None,
) -> None:
    doc = Document()
    set_doc_defaults(doc)
    add_header_footer(doc, timestamp)

    title = "Informe de Mercado Diario" if mode == "daily" else "Informe de Mercado Semanal"
    subtitle = "Lectura institucional con puntos clave y material de apoyo"

    add_cover(doc, title, subtitle, timestamp, mode=mode)
    add_executive_summary(doc, mode=mode)
    add_method_note(doc)

    if failed_groups:
        add_warning_note(doc, f"Aviso: documento generado con contenido parcial. Grupos no procesados: {', '.join(failed_groups)}")
        doc.add_paragraph("")

    first_block = True

    for block_name in MAIN_SECTIONS:
        block_rows = [r for r in results if r["bloque"] == block_name]
        source_section = get_source_section_by_name(parsed_source, block_name)
        support_table = sanitize_support_table(source_section.get("performance_table", []) if source_section else [])

        if not block_rows and not support_table and not CONFIG["RENDER_EMPTY_BLOCKS_WITH_SUPPORT"]:
            continue

        if not first_block:
            insert_page_break(doc)
        first_block = False

        if not block_rows:
            render_fallback_block(doc, block_name, support_table)
            continue

        add_section_title(doc, block_name)

        if support_table:
            add_support_table(
                doc=doc,
                block_name=block_name,
                title="Material de apoyo",
                intro=TABLE_EXPLAINERS.get(block_name, ""),
                records=support_table,
            )

        add_key_points_text(doc, results, block_name)

        for idx, row in enumerate(block_rows):
            add_asset_title(doc, safe_str(row.get("activo")))
            add_argument_block(
                doc=doc,
                tesis=safe_str(row.get("tesis")),
                razones_clave=row.get("razones_clave", []),
                evidencias=safe_str(row.get("evidencias")),
                conclusion_hipotesis=safe_str(row.get("conclusion_hipotesis")),
                que_vigilar=row.get("que_vigilar", []),
            )

            if idx < len(block_rows) - 1:
                add_divider_line(doc)

    if CONFIG.get("APPEND_DISCLAIMER", True):
        try:
            add_disclaimer_section(doc)
        except Exception as e:
            print(f"   Aviso: no se pudo agregar el disclaimer final: {e}")

    doc.save(str(output_path))


def export_to_pdf(docx_path: Path, pdf_path: Path) -> None:
    if not DOCX2PDF_AVAILABLE:
        raise RuntimeError("docx2pdf no está instalado o Word no está disponible.")
    docx2pdf_convert(str(docx_path), str(pdf_path))


def run_report(input_docx: Path, mode: str, output_docx: Path, output_pdf: Optional[Path] = None) -> Path:
    timestamp = now_timestamp()
    parsed = parse_source_docx(input_docx, mode=mode)
    parsed = dedupe_sections(parsed)
    client = get_client()

    all_results: List[Dict[str, Any]] = []
    failed_groups: List[str] = []

    for group_name, group_sections in LLM_GROUPS.items():
        print(f"   Procesando grupo: {group_name} -> {group_sections}")
        payload = build_group_payload(parsed, group_sections)
        if not payload:
            print(f"   Sin payload para grupo {group_name}, se omite.")
            continue

        prompt = build_prompt(payload, mode=mode, timestamp=timestamp)

        try:
            rows = call_gemini_json(client, prompt)
            all_results.extend(rows)
            print(f"   OK grupo {group_name}: {len(rows)} elementos generados.")
        except Exception as e:
            print(f"   ERROR grupo {group_name}: {e}")
            failed_groups.append(group_name)
            if not CONFIG["KEEP_PARTIAL_IF_GROUP_FAILS"]:
                raise

    if CONFIG["SHOW_DEBUG_BLOCKS"]:
        print("\nBLOQUES DEVUELTOS POR GEMINI:")
        if all_results:
            for r in all_results:
                print(f" - {r['bloque']} => {r['activo']}")
        else:
            print(" - Sin resultados del modelo")

        print("\nBLOQUES DETECTADOS EN EL WORD FUENTE:")
        for sec in parsed.get("sections", []):
            print(f" - {sec.get('section_title')} | tabla={len(sec.get('performance_table', []))} | activos={len(sec.get('assets', []))}")

    if not all_results and not CONFIG["RENDER_EMPTY_BLOCKS_WITH_SUPPORT"]:
        raise RuntimeError("No se pudo generar ningún bloque del informe.")

    build_output_doc(
        mode=mode,
        results=all_results,
        parsed_source=parsed,
        timestamp=timestamp,
        output_path=output_docx,
        failed_groups=failed_groups,
    )

    if CONFIG["EXPORT_PDF"] and output_pdf is not None:
        try:
            export_to_pdf(output_docx, output_pdf)
            print(f"   PDF exportado: {output_pdf}")
        except Exception as e:
            print(f"   Aviso: no se pudo exportar a PDF: {e}")

    if failed_groups:
        print(f"   Aviso: el informe se generó parcialmente. Grupos fallidos: {failed_groups}")

    return output_docx


def main() -> None:
    daily_input = Path(CONFIG["INPUT_DAILY_DOCX"])
    weekly_input = Path(CONFIG["INPUT_WEEKLY_DOCX"])
    out_dir = Path(CONFIG["OUT_DIR"])

    ensure_dir(out_dir)

    if not daily_input.exists():
        raise FileNotFoundError(f"No existe el Word diario: {daily_input}")

    if not weekly_input.exists():
        raise FileNotFoundError(f"No existe el Word semanal: {weekly_input}")

    disclaimer_module = Path(CONFIG["DISCLAIMER_MODULE_PATH"])
    if CONFIG.get("APPEND_DISCLAIMER", True) and not disclaimer_module.exists():
        raise FileNotFoundError(f"No existe el módulo disclaimer: {disclaimer_module}")

    daily_output_docx = out_dir / CONFIG["OUTPUT_DAILY_DOCX"]
    weekly_output_docx = out_dir / CONFIG["OUTPUT_WEEKLY_DOCX"]
    daily_output_pdf = out_dir / CONFIG["OUTPUT_DAILY_PDF"]
    weekly_output_pdf = out_dir / CONFIG["OUTPUT_WEEKLY_PDF"]

    print("============================================================")
    print("RESEARCH DESK — INFORMES DE MERCADO DESDE WORD FUENTE + PDF")
    print("============================================================")

    print("\n[1/2] Generando informe diario...")
    out_daily = run_report(
        input_docx=daily_input,
        mode="daily",
        output_docx=daily_output_docx,
        output_pdf=daily_output_pdf,
    )
    print(f"OK diario DOCX: {out_daily}")
    if CONFIG["EXPORT_PDF"]:
        print(f"OK diario PDF : {daily_output_pdf}")

    print("\n[2/2] Generando informe semanal...")
    out_weekly = run_report(
        input_docx=weekly_input,
        mode="weekly",
        output_docx=weekly_output_docx,
        output_pdf=weekly_output_pdf,
    )
    print(f"OK semanal DOCX: {out_weekly}")
    if CONFIG["EXPORT_PDF"]:
        print(f"OK semanal PDF : {weekly_output_pdf}")

    print("\nProceso completado.")


if __name__ == "__main__":
    main()