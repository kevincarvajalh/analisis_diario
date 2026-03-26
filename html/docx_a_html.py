# -*- coding: utf-8 -*-
"""
DOCX -> HTML | Informe Diario Capitaria
--------------------------------------
Convierte un archivo .docx de informe diario a un HTML elegante,
estructurado y listo para usar en Lovable o en una landing propia.

Requisitos:
    pip install python-docx

Uso:
    python docx_a_html_informe_diario.py

Salida:
    - Informe_Diario.html

Autor:
    Adaptado para Kevin / Capitaria
"""

from __future__ import annotations

import os
import re
import html
from pathlib import Path
from typing import Iterator, List, Tuple, Union

from docx import Document
from docx.document import Document as _Document
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph
from docx.oxml.text.paragraph import CT_P
from docx.oxml.table import CT_Tbl


# ============================================================
# CONFIG
# ============================================================

INPUT_DOCX = r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\informes_market\Informe_Diario.docx"
OUTPUT_HTML = r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\informes_market\Informe_Diario.html"

BRAND_COLOR = "#43b649"
BRAND_DARK = "#2f8d39"
TEXT_COLOR = "#15202b"
MUTED = "#5b6673"
BG = "#f5f8f6"
CARD = "#ffffff"
BORDER = "#dce7df"


# ============================================================
# HEURÍSTICAS DE ESTRUCTURA
# ============================================================

MAIN_SECTION_TITLES = {
    "Resumen ejecutivo",
    "Nota metodológica",
    "Sentimiento hacia el riesgo",
    "Divisas majors",
    "Divisas emergentes",
    "Commodities",
    "Índices",
    "Indices",
    "Acciones",
    "Criptomonedas",
    "Criptomonedas principales",
    "Renta fija",
    "Calendario económico",
    "Calendario economico",
    "Anexo legal",
    "Disclaimer",
}

SUBSECTION_TITLES = {
    "Material de apoyo",
    "Puntos clave del bloque",
    "LECTURA CENTRAL",
    "FACTORES QUE SOSTIENEN LA LECTURA",
    "VALIDACIÓN Y EVIDENCIA DE MERCADO",
    "VALIDACION Y EVIDENCIA DE MERCADO",
    "IMPLICANCIA TÁCTICA / CONCLUSIÓN",
    "IMPLICANCIA TACTICA / CONCLUSION",
    "CATALIZADORES A VIGILAR",
}

KNOWN_ASSET_CODES = {
    "USD", "EUR", "GBP", "JPY", "CHF", "AUD", "NZD", "CAD",
    "CLP", "MXN", "BRL", "COP", "PEN",
    "XAUUSD", "XAGUSD", "WTI", "BRENT", "GOLD", "SILVER",
    "SP500", "NASDAQ", "DAX", "IBEX", "IPSA", "BTC", "ETH",
    "USDX", "US10Y"
}

META_PREFIXES = (
    "Última actualización:",
    "Ultima actualizacion:",
    "Edición diaria",
    "Edicion diaria",
    "Hecho por",
)

SEPARATOR_CHARS = {"─", "-", "_", "—"}


# ============================================================
# UTILIDADES DOCX
# ============================================================

def iter_block_items(parent: Union[_Document, _Cell]) -> Iterator[Union[Paragraph, Table]]:
    """
    Itera párrafos y tablas en el orden real del documento.
    """
    if isinstance(parent, _Document):
        parent_elm = parent.element.body
    else:
        parent_elm = parent._tc

    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)


def safe_text(text: str) -> str:
    return html.escape(text.strip(), quote=True)


def slugify(text: str) -> str:
    text = text.strip().lower()
    text = re.sub(r"[^\w\s-]", "", text, flags=re.UNICODE)
    text = re.sub(r"[\s_-]+", "-", text)
    return text.strip("-") or "seccion"


def is_separator(text: str) -> bool:
    t = text.strip()
    if len(t) < 8:
        return False
    chars = set(t)
    return chars.issubset(SEPARATOR_CHARS)


def is_main_section(text: str) -> bool:
    return text.strip() in MAIN_SECTION_TITLES


def is_subsection(text: str) -> bool:
    return text.strip() in SUBSECTION_TITLES


def looks_like_asset_heading(text: str) -> bool:
    t = text.strip()
    if not t:
        return False

    if t in KNOWN_ASSET_CODES:
        return True

    if len(t) <= 12 and t.upper() == t and re.fullmatch(r"[A-Z0-9/+.-]+", t):
        return True

    return False


def is_meta_line(text: str) -> bool:
    t = text.strip()
    return any(t.startswith(prefix) for prefix in META_PREFIXES)


def paragraph_to_html(text: str) -> str:
    t = safe_text(text)

    # bullets improvisados
    if re.match(r"^[•\-]\s+", text.strip()):
        t = safe_text(re.sub(r"^[•\-]\s+", "", text.strip()))
        return f"<li>{t}</li>"

    return f"<p>{t}</p>"


def convert_table_to_html(table: Table) -> str:
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            cell_text_parts = []
            for p in cell.paragraphs:
                txt = p.text.strip()
                if txt:
                    cell_text_parts.append(safe_text(txt))
            cell_text = "<br>".join(cell_text_parts) if cell_text_parts else "&nbsp;"
            cells.append(cell_text)
        rows.append(cells)

    if not rows:
        return ""

    header = rows[0]
    body = rows[1:] if len(rows) > 1 else []

    html_parts = ['<div class="table-wrap">', '<table class="report-table">']
    html_parts.append("<thead><tr>")
    for cell in header:
        html_parts.append(f"<th>{cell}</th>")
    html_parts.append("</tr></thead>")

    if body:
        html_parts.append("<tbody>")
        for row in body:
            html_parts.append("<tr>")
            for cell in row:
                html_parts.append(f"<td>{cell}</td>")
            html_parts.append("</tr>")
        html_parts.append("</tbody>")

    html_parts.append("</table></div>")
    return "".join(html_parts)


# ============================================================
# PARSER A ESTRUCTURA HTML
# ============================================================

class HtmlBuilder:
    def __init__(self) -> None:
        self.parts: List[str] = []
        self.toc: List[Tuple[str, str, str]] = []  # (level, title, id)
        self.current_list_open = False
        self.current_section_open = False
        self.current_asset_open = False

    def close_list(self) -> None:
        if self.current_list_open:
            self.parts.append("</ul>")
            self.current_list_open = False

    def close_asset(self) -> None:
        self.close_list()
        if self.current_asset_open:
            self.parts.append("</div>")
            self.current_asset_open = False

    def close_section(self) -> None:
        self.close_asset()
        if self.current_section_open:
            self.parts.append("</section>")
            self.current_section_open = False

    def add_cover_block(self, title: str, subtitle: str, meta_lines: List[str]) -> None:
        meta_html = "".join(f"<div class='meta-chip'>{safe_text(x)}</div>" for x in meta_lines if x.strip())
        self.parts.append(
            f"""
            <header class="cover">
                <div class="cover-brand">CAPITARIA LATAM</div>
                <h1>{safe_text(title)}</h1>
                <p class="cover-subtitle">{safe_text(subtitle)}</p>
                <div class="cover-meta">{meta_html}</div>
            </header>
            """
        )

    def add_main_section(self, title: str) -> None:
        self.close_section()
        sec_id = slugify(title)
        self.toc.append(("main", title, sec_id))
        self.parts.append(f'<section class="main-section" id="{sec_id}">')
        self.parts.append(f'<h2>{safe_text(title)}</h2>')
        self.current_section_open = True

    def add_subsection(self, title: str) -> None:
        self.close_asset()
        sub_id = slugify(title + "-" + str(len(self.toc) + 1))
        self.toc.append(("sub", title, sub_id))
        self.parts.append(f'<h3 id="{sub_id}">{safe_text(title)}</h3>')

    def add_asset_block(self, title: str) -> None:
        self.close_asset()
        block_id = slugify(title + "-" + str(len(self.toc) + 1))
        self.toc.append(("asset", title, block_id))
        self.parts.append(f'<div class="asset-card" id="{block_id}">')
        self.parts.append(f'<h4>{safe_text(title)}</h4>')
        self.current_asset_open = True

    def add_paragraph(self, text: str) -> None:
        stripped = text.strip()
        if not stripped:
            return

        if re.match(r"^[•\-]\s+", stripped):
            if not self.current_list_open:
                self.parts.append('<ul class="bullet-list">')
                self.current_list_open = True
            self.parts.append(paragraph_to_html(stripped))
            return

        # líneas tipo "USD: Fortaleza..."
        if re.match(r"^[A-ZÁÉÍÓÚÜÑ0-9/+.-]{2,15}\s*:\s+", stripped):
            if not self.current_list_open:
                self.parts.append('<ul class="bullet-list bullet-strong">')
                self.current_list_open = True
            left, right = stripped.split(":", 1)
            self.parts.append(
                f"<li><strong>{safe_text(left)}:</strong> {safe_text(right.strip())}</li>"
            )
            return

        self.close_list()
        self.parts.append(paragraph_to_html(stripped))

    def add_table(self, table_html: str) -> None:
        self.close_list()
        self.parts.append(table_html)

    def add_divider(self) -> None:
        self.close_list()
        self.parts.append('<div class="asset-divider"></div>')

    def finalize(self) -> str:
        self.close_section()
        return "\n".join(self.parts)


# ============================================================
# EXTRACCIÓN DEL DOCX
# ============================================================

def extract_docx_to_body_html(docx_path: str) -> Tuple[str, List[Tuple[str, str, str]]]:
    doc = Document(docx_path)
    builder = HtmlBuilder()

    non_empty_paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]

    title = "Informe de Mercado Diario"
    subtitle = "Lectura institucional con puntos clave y material de apoyo"
    meta_lines: List[str] = []

    if len(non_empty_paragraphs) >= 3:
        if "Informe" in non_empty_paragraphs[1]:
            title = non_empty_paragraphs[1]
        if len(non_empty_paragraphs) >= 3:
            subtitle = non_empty_paragraphs[2]

    for line in non_empty_paragraphs[:8]:
        if is_meta_line(line):
            meta_lines.append(line)

    builder.add_cover_block(title, subtitle, meta_lines)

    for block in iter_block_items(doc):
        if isinstance(block, Paragraph):
            text = block.text.strip()
            if not text:
                continue

            # saltar portada textual ya usada
            if text in {"CAPITARIA LATAM", title, subtitle}:
                continue
            if text in meta_lines:
                continue

            if is_separator(text):
                builder.add_divider()
                continue

            if is_main_section(text):
                builder.add_main_section(text)
                continue

            if is_subsection(text):
                builder.add_subsection(text)
                continue

            if looks_like_asset_heading(text):
                builder.add_asset_block(text)
                continue

            builder.add_paragraph(text)

        elif isinstance(block, Table):
            table_html = convert_table_to_html(block)
            if table_html:
                builder.add_table(table_html)

    return builder.finalize(), builder.toc


# ============================================================
# HTML COMPLETO
# ============================================================

def build_toc_html(toc_items: List[Tuple[str, str, str]]) -> str:
    if not toc_items:
        return ""

    parts = ['<nav class="toc"><div class="toc-title">Índice del informe</div><ul>']
    for level, title, anchor in toc_items:
        cls = f"toc-{level}"
        parts.append(f'<li class="{cls}"><a href="#{anchor}">{safe_text(title)}</a></li>')
    parts.append("</ul></nav>")
    return "".join(parts)


def build_full_html(docx_path: str) -> str:
    body_html, toc_items = extract_docx_to_body_html(docx_path)
    toc_html = build_toc_html(toc_items)

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>Informe de Mercado Diario | Capitaria</title>
    <style>
        :root {{
            --brand: {BRAND_COLOR};
            --brand-dark: {BRAND_DARK};
            --text: {TEXT_COLOR};
            --muted: {MUTED};
            --bg: {BG};
            --card: {CARD};
            --border: {BORDER};
            --shadow: 0 12px 40px rgba(21, 32, 43, 0.08);
            --radius: 18px;
            --content-w: 1240px;
        }}

        * {{
            box-sizing: border-box;
        }}

        html {{
            scroll-behavior: smooth;
        }}

        body {{
            margin: 0;
            font-family: Inter, Segoe UI, Arial, Helvetica, sans-serif;
            background:
                radial-gradient(circle at top left, rgba(67,182,73,0.10), transparent 28%),
                linear-gradient(180deg, #f8fbf8 0%, var(--bg) 100%);
            color: var(--text);
        }}

        .topbar {{
            position: sticky;
            top: 0;
            z-index: 50;
            backdrop-filter: blur(10px);
            background: rgba(255,255,255,0.90);
            border-bottom: 1px solid rgba(0,0,0,0.05);
        }}

        .topbar-inner {{
            max-width: var(--content-w);
            margin: 0 auto;
            padding: 14px 24px;
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 16px;
        }}

        .brand {{
            display: flex;
            align-items: center;
            gap: 12px;
            font-weight: 700;
            letter-spacing: 0.03em;
        }}

        .brand-badge {{
            width: 12px;
            height: 12px;
            border-radius: 999px;
            background: var(--brand);
            box-shadow: 0 0 0 6px rgba(67,182,73,0.12);
        }}

        .brand small {{
            display: block;
            font-size: 12px;
            color: var(--muted);
            font-weight: 600;
            letter-spacing: 0.08em;
            text-transform: uppercase;
        }}

        .page-shell {{
            max-width: var(--content-w);
            margin: 0 auto;
            padding: 32px 24px 72px;
        }}

        .hero-note {{
            margin-bottom: 22px;
            color: var(--muted);
            font-size: 14px;
        }}

        .layout {{
            display: grid;
            grid-template-columns: 280px minmax(0, 1fr);
            gap: 28px;
            align-items: start;
        }}

        .sidebar {{
            position: sticky;
            top: 82px;
        }}

        .toc {{
            background: rgba(255,255,255,0.86);
            border: 1px solid var(--border);
            border-radius: var(--radius);
            padding: 18px 16px;
            box-shadow: var(--shadow);
        }}

        .toc-title {{
            font-size: 13px;
            font-weight: 800;
            text-transform: uppercase;
            letter-spacing: 0.08em;
            color: var(--brand-dark);
            margin-bottom: 14px;
        }}

        .toc ul {{
            list-style: none;
            margin: 0;
            padding: 0;
        }}

        .toc li {{
            margin: 8px 0;
        }}

        .toc a {{
            text-decoration: none;
            color: var(--text);
            font-size: 14px;
            line-height: 1.4;
        }}

        .toc a:hover {{
            color: var(--brand-dark);
        }}

        .toc-main a {{
            font-weight: 700;
        }}

        .toc-sub {{
            padding-left: 10px;
        }}

        .toc-asset {{
            padding-left: 22px;
        }}

        .report-wrap {{
            background: var(--card);
            border: 1px solid var(--border);
            border-radius: 28px;
            box-shadow: var(--shadow);
            overflow: hidden;
        }}

        .report-header {{
            padding: 18px 24px;
            border-bottom: 1px solid var(--border);
            background: linear-gradient(180deg, rgba(67,182,73,0.08), rgba(67,182,73,0.02));
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 16px;
            flex-wrap: wrap;
        }}

        .report-header-left {{
            display: flex;
            flex-direction: column;
            gap: 6px;
        }}

        .report-kicker {{
            color: var(--brand-dark);
            font-size: 12px;
            font-weight: 800;
            text-transform: uppercase;
            letter-spacing: 0.08em;
        }}

        .report-title {{
            font-size: 18px;
            font-weight: 700;
        }}

        .report-body {{
            padding: 32px;
        }}

        .cover {{
            padding: 10px 0 22px;
            border-bottom: 1px solid var(--border);
            margin-bottom: 28px;
        }}

        .cover-brand {{
            color: var(--brand-dark);
            font-size: 13px;
            font-weight: 800;
            letter-spacing: 0.14em;
            text-transform: uppercase;
            margin-bottom: 12px;
        }}

        .cover h1 {{
            margin: 0 0 12px;
            font-size: clamp(32px, 4vw, 48px);
            line-height: 1.08;
            letter-spacing: -0.03em;
        }}

        .cover-subtitle {{
            margin: 0 0 18px;
            color: var(--muted);
            font-size: 18px;
            max-width: 760px;
        }}

        .cover-meta {{
            display: flex;
            flex-wrap: wrap;
            gap: 10px;
        }}

        .meta-chip {{
            padding: 10px 14px;
            border-radius: 999px;
            background: rgba(67,182,73,0.10);
            border: 1px solid rgba(67,182,73,0.18);
            color: var(--brand-dark);
            font-size: 13px;
            font-weight: 600;
        }}

        .main-section {{
            margin-bottom: 34px;
        }}

        .main-section h2 {{
            margin: 0 0 18px;
            font-size: 28px;
            line-height: 1.15;
            color: var(--brand-dark);
            letter-spacing: -0.02em;
            padding-bottom: 10px;
            border-bottom: 2px solid rgba(67,182,73,0.16);
        }}

        h3 {{
            margin: 24px 0 12px;
            font-size: 18px;
            color: var(--text);
            letter-spacing: -0.01em;
        }}

        h4 {{
            margin: 0 0 14px;
            font-size: 16px;
            color: var(--brand-dark);
            text-transform: uppercase;
            letter-spacing: 0.06em;
        }}

        p {{
            margin: 0 0 14px;
            font-size: 15.5px;
            line-height: 1.72;
            color: var(--text);
        }}

        .asset-card {{
            margin: 22px 0;
            padding: 18px 18px 6px;
            border: 1px solid rgba(67,182,73,0.14);
            background: linear-gradient(180deg, rgba(67,182,73,0.05), rgba(67,182,73,0.015));
            border-radius: 18px;
        }}

        .asset-divider {{
            height: 1px;
            background: linear-gradient(90deg, transparent, rgba(67,182,73,0.24), transparent);
            margin: 18px 0;
        }}

        .bullet-list {{
            margin: 0 0 18px 0;
            padding-left: 22px;
        }}

        .bullet-list li {{
            margin: 0 0 10px;
            line-height: 1.65;
        }}

        .bullet-strong li {{
            margin-bottom: 12px;
        }}

        .table-wrap {{
            width: 100%;
            overflow-x: auto;
            margin: 16px 0 22px;
            border: 1px solid var(--border);
            border-radius: 16px;
        }}

        .report-table {{
            width: 100%;
            border-collapse: collapse;
            background: #fff;
            min-width: 680px;
        }}

        .report-table thead th {{
            background: var(--brand);
            color: #fff;
            padding: 14px 14px;
            font-size: 13px;
            text-align: left;
            white-space: nowrap;
            border-right: 1px solid rgba(255,255,255,0.16);
        }}

        .report-table tbody td {{
            padding: 12px 14px;
            border-top: 1px solid #ebf0ec;
            vertical-align: top;
            font-size: 14px;
            line-height: 1.5;
        }}

        .report-table tbody tr:nth-child(even) {{
            background: #f8fbf8;
        }}

        .footer-note {{
            margin-top: 28px;
            padding: 18px 20px;
            border-radius: 18px;
            background: rgba(21,32,43,0.03);
            border: 1px solid var(--border);
            color: var(--muted);
            font-size: 13px;
            line-height: 1.6;
        }}

        .floating-top {{
            position: fixed;
            right: 20px;
            bottom: 20px;
            width: 48px;
            height: 48px;
            border: 0;
            border-radius: 999px;
            background: var(--brand);
            color: #fff;
            font-size: 18px;
            cursor: pointer;
            box-shadow: var(--shadow);
        }}

        @media (max-width: 1024px) {{
            .layout {{
                grid-template-columns: 1fr;
            }}

            .sidebar {{
                position: static;
            }}

            .toc {{
                margin-bottom: 12px;
            }}
        }}

        @media (max-width: 640px) {{
            .page-shell {{
                padding: 20px 14px 60px;
            }}

            .report-body {{
                padding: 20px;
            }}

            .cover h1 {{
                font-size: 30px;
            }}

            .cover-subtitle {{
                font-size: 16px;
            }}

            .main-section h2 {{
                font-size: 24px;
            }}

            p {{
                font-size: 15px;
            }}

            .report-table {{
                min-width: 560px;
            }}
        }}
    </style>
</head>
<body>
    <div class="topbar">
        <div class="topbar-inner">
            <div class="brand">
                <span class="brand-badge"></span>
                <div>
                    CAPITARIA
                    <small>Research Desk</small>
                </div>
            </div>
            <div style="color: var(--muted); font-size: 13px;">
                Visualización HTML institucional del informe diario
            </div>
        </div>
    </div>

    <main class="page-shell">
        <div class="hero-note">
            Documento transformado desde Word a HTML con estructura editorial para lectura táctica.
        </div>

        <div class="layout">
            <aside class="sidebar">
                {toc_html}
            </aside>

            <section class="report-wrap">
                <div class="report-header">
                    <div class="report-header-left">
                        <div class="report-kicker">Informe Diario</div>
                        <div class="report-title">Capitaria | Lectura institucional de mercados</div>
                    </div>
                </div>

                <div class="report-body">
                    {body_html}

                    <div class="footer-note">
                        Este HTML fue generado automáticamente desde un documento Word.
                        Puedes usarlo como base para Lovable, una landing propia o una vista institucional interna.
                    </div>
                </div>
            </section>
        </div>
    </main>

    <button class="floating-top" onclick="window.scrollTo({{top: 0, behavior: 'smooth'}})" title="Volver arriba">↑</button>
</body>
</html>
"""


# ============================================================
# MAIN
# ============================================================

def ensure_output_dir(output_path: str) -> None:
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)


def main() -> None:
    if not os.path.exists(INPUT_DOCX):
        raise FileNotFoundError(f"No se encontró el archivo de entrada: {INPUT_DOCX}")

    ensure_output_dir(OUTPUT_HTML)

    html_content = build_full_html(INPUT_DOCX)

    with open(OUTPUT_HTML, "w", encoding="utf-8") as f:
        f.write(html_content)

    print("=" * 70)
    print("OK | HTML generado correctamente")
    print(f"Entrada : {INPUT_DOCX}")
    print(f"Salida  : {OUTPUT_HTML}")
    print("=" * 70)


if __name__ == "__main__":
    main()