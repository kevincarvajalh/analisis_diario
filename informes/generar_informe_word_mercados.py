# -*- coding: utf-8 -*-
"""
MODULO — INFORME WORD DIARIO Y SEMANAL DESDE EXCELS
===================================================

Qué hace:
- Lee:
    1) ResearchDesk_MT5_Visual.xlsx
    2) Export_Final_Noticias_Twitter_FAST.xlsx
    3) CALENDARIO_FF_TRADINGVIEW_ACTUAL_Y_PROXIMA.xlsx (hoja "Semana Actual")
- Genera:
    * Informe semanal .docx
    * Informe diario .docx
- Relaciona:
    * cambios diarios / semanales por activo
    * noticias por activo
    * calendario económico pendiente / de la semana para divisas y emergentes
- Da formato profesional al Word:
    * portada
    * tablas elegantes
    * subtítulos por bloque y por activo
    * tablas con resaltado estadístico (z-score)
    * bullets de noticias con hora, categoría, autor y link

Instalar:
py -m pip install pandas openpyxl python-docx

Uso:
py generar_informe_word_mercados.py
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple
import math
import statistics

import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.paragraph import Paragraph


# =========================================================
# CONFIG
# =========================================================
CONFIG = {
    "RESEARCH_XLSX": r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\excel_mt5\ResearchDesk_MT5_Visual.xlsx",
    "NEWS_XLSX": r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\multi_scraping\outputs\export_final_noticias_twitter_fast\Export_Final_Noticias_Twitter_FAST.xlsx",
    "CALENDAR_XLSX": r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\multi_scraping\outputs\datos_de_la_semana\CALENDARIO_FF_TRADINGVIEW_ACTUAL_Y_PROXIMA.xlsx",
    "CALENDAR_SHEET": "Semana Actual",
    "OUTPUT_DIR": r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\informes_market",
    "WEEKLY_FILENAME": "Informe_Semanal_Mercados.docx",
    "DAILY_FILENAME": "Informe_Diario_Mercados.docx",
    "MAX_NEWS_PER_ASSET_WEEKLY": 12,
    "MAX_NEWS_PER_ASSET_DAILY": 8,
    "MAX_NEWS_GEOPOLITICS_WEEKLY": 15,
    "MAX_CALENDAR_ROWS_PER_CCY": 12,
    "INCLUDE_FULL_LINK": True,
    "DAILY_DATE_OVERRIDE": "",  # ejemplo: "2026-03-12". Si está vacío usa la fecha más reciente hallada en noticias.
    "FONT_NAME": "Calibri",
}


# =========================================================
# MAPAS
# =========================================================
BLOCKS = [
    {
        "title": "Sentimiento hacia el riesgo",
        "research_sheet": "Sentimiento_Visual",
        "news_assets": [("Geopolitica", "Geopolítica")],
        "calendar_currencies": [],
    },
    {
        "title": "Divisas majors",
        "research_sheet": "DivisasMajors_Visual",
        "news_assets": [
            ("USD", "USD"),
            ("EUR", "EUR"),
            ("GBP", "GBP"),
            ("AUD", "AUD"),
            ("NZD", "NZD"),
            ("CAD", "CAD"),
            ("JPY", "JPY"),
            ("CHF", "CHF"),
        ],
        "calendar_currencies": ["USD", "EUR", "GBP", "AUD", "NZD", "CAD", "JPY", "CHF"],
    },
    {
        "title": "Divisas emergentes",
        "research_sheet": "DivisasEmergentes_Visual",
        "news_assets": [
            ("CLP", "CLP"),
            ("MXN", "MXN"),
            ("PEN", "PEN"),
            ("UYU", "UYU"),
        ],
        "calendar_currencies": ["CLP", "MXN"],
    },
    {
        "title": "Commodities",
        "research_sheet": "Commodities_Visual",
        "news_assets": [
            ("Petroleo", "Petróleo"),
            ("Oro", "Oro"),
            ("Plata", "Plata"),
            ("Cobre", "Cobre"),
        ],
        "calendar_currencies": [],
    },
    {
        "title": "Índices",
        "research_sheet": "Indices_Visual",
        "news_assets": [("Indices", "Índices")],
        "calendar_currencies": [],
    },
    {
        "title": "Acciones",
        "research_sheet": "Acciones_Visual",
        "news_assets": [
            ("Apple", "Apple"),
            ("Microsoft", "Microsoft"),
            ("Nvidia", "Nvidia"),
            ("Alphabet", "Alphabet"),
            ("Amazon", "Amazon"),
            ("Meta", "Meta"),
            ("Tesla", "Tesla"),
            ("Palantir", "Palantir"),
            ("SMCI", "SMCI"),
            ("IONQ", "IONQ"),
            ("SOUN", "SOUN"),
            ("RGTI", "RGTI"),
            ("QBTS", "QBTS"),
            ("RKLB", "RKLB"),
        ],
        "calendar_currencies": [],
    },
    {
        "title": "Criptomonedas",
        "research_sheet": "Cripto_Visual",
        "news_assets": [
            ("Bitcoin", "Bitcoin"),
            ("Ethereum", "Ethereum"),
            ("Cardano", "Cardano"),
            ("Polkadot", "Polkadot"),
            ("XRP", "XRP"),
            ("Litecoin", "Litecoin"),
        ],
        "calendar_currencies": [],
    },
]

RESEARCH_BLOCK_SORT = {
    "Sentimiento_Visual": ["USDX", "US10Y", "WTI", "XAUUSD", "XAGUSD", "AUDJPY", "AUDCHF", "NZDJPY", "NZDCHF", "BTCUSD", "SP"],
    "DivisasEmergentes_Visual": ["USDCLP", "USDMXN", "USDPEN", "USDUYU"],
    "Commodities_Visual": ["WTI", "XAUUSD", "XAGUSD", "COBRE", "XCUUSD"],
    "Indices_Visual": ["SP", "DAX", "UK100", "NK"],
}

CALENDAR_CCY_NAME_MAP = {
    "USD": "USD",
    "EUR": "EUR",
    "GBP": "GBP",
    "AUD": "AUD",
    "NZD": "NZD",
    "CAD": "CAD",
    "JPY": "JPY",
    "CHF": "CHF",
    "CLP": "CLP",
    "MXN": "MXN",
}

RESEARCH_TO_NEWS_SHEET = {
    "WTI": "Petroleo",
    "XAUUSD": "Oro",
    "XAGUSD": "Plata",
    "COBRE": "Cobre",
    "XCUUSD": "Cobre",
    "SP": "Indices",
    "DAX": "Indices",
    "UK100": "Indices",
    "NK": "Indices",
    "USDCLP": "CLP",
    "USDMXN": "MXN",
    "USDPEN": "PEN",
    "USDUYU": "UYU",
    "BTCUSD": "Bitcoin",
    "ETHUSD": "Ethereum",
    "ADAUSD": "Cardano",
    "DOTUSD": "Polkadot",
    "XRPUSD": "XRP",
    "LTCUSD": "Litecoin",
    "DOGEUSD": None,
    "USDX": "USD",
    "US10Y": "USD",
}


# =========================================================
# MODELOS
# =========================================================
@dataclass
class AppData:
    research_path: Path
    news_path: Path
    calendar_path: Path
    output_dir: Path
    research_xl: pd.ExcelFile
    news_xl: pd.ExcelFile
    calendar_df: pd.DataFrame


# =========================================================
# HELPERS DATA
# =========================================================
def _safe_str(x) -> str:
    return str(x or "").strip()


def _to_float(x) -> Optional[float]:
    try:
        if x is None:
            return None
        if isinstance(x, str) and not x.strip():
            return None
        v = float(x)
        if math.isfinite(v):
            return v
    except Exception:
        return None
    return None


def read_app_data() -> AppData:
    research_path = Path(CONFIG["RESEARCH_XLSX"])
    news_path = Path(CONFIG["NEWS_XLSX"])
    calendar_path = Path(CONFIG["CALENDAR_XLSX"])
    output_dir = Path(CONFIG["OUTPUT_DIR"])

    for p in [research_path, news_path, calendar_path]:
        if not p.exists():
            raise FileNotFoundError(f"No existe el archivo: {p}")

    output_dir.mkdir(parents=True, exist_ok=True)

    research_xl = pd.ExcelFile(research_path)
    news_xl = pd.ExcelFile(news_path)

    calendar_xl = pd.ExcelFile(calendar_path)
    calendar_sheet = CONFIG["CALENDAR_SHEET"]

    if calendar_sheet not in calendar_xl.sheet_names:
        raise ValueError(
            f"No se encontró la hoja '{calendar_sheet}' en {calendar_path}. "
            f"Hojas disponibles: {calendar_xl.sheet_names}"
        )

    calendar_df = pd.read_excel(calendar_path, sheet_name=calendar_sheet)

    return AppData(
        research_path=research_path,
        news_path=news_path,
        calendar_path=calendar_path,
        output_dir=output_dir,
        research_xl=research_xl,
        news_xl=news_xl,
        calendar_df=calendar_df,
    )


def load_sheet(xl_path: Path, sheet_name: str) -> pd.DataFrame:
    try:
        df = pd.read_excel(xl_path, sheet_name=sheet_name)
        return df.copy()
    except Exception:
        return pd.DataFrame()


def normalize_news_dates(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if "fecha" in out.columns:
        out["_fecha_dt"] = pd.to_datetime(out["fecha"], errors="coerce")
    else:
        out["_fecha_dt"] = pd.NaT
    return out


def get_latest_news_date(news_path: Path) -> Optional[pd.Timestamp]:
    all_df = load_sheet(news_path, "Todas")
    if all_df.empty or "fecha" not in all_df.columns:
        return None
    dt = pd.to_datetime(all_df["fecha"], errors="coerce").dropna()
    if dt.empty:
        return None
    return dt.max()


def filter_news_daily(df: pd.DataFrame, target_date: pd.Timestamp) -> pd.DataFrame:
    if df.empty:
        return df.copy()
    out = normalize_news_dates(df)
    return out.loc[out["_fecha_dt"].dt.date == target_date.date()].copy()


def sort_news(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if "fecha" in out.columns and "hora" in out.columns:
        out["_dt"] = pd.to_datetime(
            out["fecha"].astype(str).fillna("") + " " + out["hora"].astype(str).fillna(""),
            errors="coerce",
        )
        out = out.sort_values("_dt", ascending=False, na_position="last")
    elif "fecha" in out.columns:
        out["_dt"] = pd.to_datetime(out["fecha"], errors="coerce")
        out = out.sort_values("_dt", ascending=False, na_position="last")
    return out.reset_index(drop=True)


def get_calendar_currency_view(calendar_df: pd.DataFrame, currency: str) -> pd.DataFrame:
    if calendar_df is None or calendar_df.empty:
        return pd.DataFrame(columns=["Date", "Hour_FF", "Currency", "Event", "Actual", "Forecast", "Previous", "Impact"])

    out = calendar_df.copy()

    if "Currency" not in out.columns:
        return pd.DataFrame(columns=["Date", "Hour_FF", "Currency", "Event", "Actual", "Forecast", "Previous", "Impact"])

    out["Currency"] = out["Currency"].astype(str).str.upper().str.strip()
    out = out.loc[out["Currency"] == currency.upper()].copy()
    if out.empty:
        return out

    if "Date" not in out.columns:
        out["Date"] = ""

    if "Hour_FF" not in out.columns:
        out["Hour_FF"] = ""

    out["_date_dt"] = pd.to_datetime(out["Date"], format="%d-%m-%Y", errors="coerce")
    out = out.sort_values(["_date_dt", "Hour_FF"], ascending=[True, True], na_position="last")
    return out.drop(columns=["_date_dt"], errors="ignore").reset_index(drop=True)


def get_visual_df(research_path: Path, sheet_name: str) -> pd.DataFrame:
    df = load_sheet(research_path, sheet_name)
    if df.empty:
        return df

    cols = [c for c in df.columns]
    if "Activo" not in cols:
        return pd.DataFrame(columns=["Activo", "Diario_%", "Semanal_%"])

    for c in ["Diario_%", "Semanal_%"]:
        if c not in df.columns:
            df[c] = None

    order = RESEARCH_BLOCK_SORT.get(sheet_name)
    if order:
        df["_ord"] = pd.Categorical(df["Activo"].astype(str), categories=order, ordered=True)
        df = df.sort_values("_ord", na_position="last").drop(columns=["_ord"], errors="ignore")

    return df[["Activo", "Diario_%", "Semanal_%"]].copy()


# =========================================================
# HELPERS WORD
# =========================================================
def set_cell_shading(cell, fill: str):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_paragraph_spacing(paragraph: Paragraph, before=0, after=0, line=1.0):
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = line


def set_doc_defaults(doc: Document):
    style = doc.styles["Normal"]
    style.font.name = CONFIG["FONT_NAME"]
    style.font.size = Pt(10.5)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), CONFIG["FONT_NAME"])

    for section in doc.sections:
        section.top_margin = Cm(1.8)
        section.bottom_margin = Cm(1.8)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)


def add_title(doc: Document, title: str, subtitle: str = ""):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(title)
    r.bold = True
    r.font.size = Pt(20)
    r.font.color.rgb = RGBColor(31, 78, 121)
    set_paragraph_spacing(p, after=2)

    if subtitle:
        p2 = doc.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r2 = p2.add_run(subtitle)
        r2.italic = True
        r2.font.size = Pt(11)
        r2.font.color.rgb = RGBColor(89, 89, 89)
        set_paragraph_spacing(p2, after=10)


def add_section_heading(doc: Document, text: str):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(14)
    r.font.color.rgb = RGBColor(31, 78, 121)
    set_paragraph_spacing(p, before=6, after=4)


def add_subheading(doc: Document, text: str):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(11.5)
    r.font.color.rgb = RGBColor(55, 55, 55)
    set_paragraph_spacing(p, before=3, after=2)


def add_note(doc: Document, text: str):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.italic = True
    r.font.size = Pt(9.5)
    r.font.color.rgb = RGBColor(95, 95, 95)
    set_paragraph_spacing(p, after=4)


def compute_stats(values: List[Optional[float]]) -> Tuple[float, float]:
    clean = [v for v in values if v is not None and math.isfinite(v)]
    if not clean:
        return 0.0, 0.0
    if len(clean) == 1:
        return clean[0], 0.0
    mean = statistics.mean(clean)
    std = statistics.pstdev(clean)
    return mean, std


def add_performance_table(doc: Document, df: pd.DataFrame, mode: str):
    if df is None or df.empty:
        add_note(doc, "Sin datos de performance disponibles.")
        return

    col = "Semanal_%" if mode == "weekly" else "Diario_%"
    values = [_to_float(v) for v in df[col].tolist()]
    mean, std = compute_stats(values)

    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    hdr = table.rows[0].cells
    hdr[0].text = "Activo"
    hdr[1].text = "Cambio semanal (%)" if mode == "weekly" else "Cambio diario (%)"

    for c in hdr:
        set_cell_shading(c, "1F4E79")
        for p in c.paragraphs:
            for r in p.runs:
                r.bold = True
                r.font.color.rgb = RGBColor(255, 255, 255)
                r.font.size = Pt(10.5)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    for _, row in df.iterrows():
        activo = _safe_str(row.get("Activo"))
        val = _to_float(row.get(col))

        tr = table.add_row().cells
        tr[0].text = activo
        tr[1].text = "" if val is None else f"{val:.2f}"

        if val is not None and std > 0:
            if val >= mean + std:
                set_cell_shading(tr[1], "E2F0D9")
            elif val <= mean - std:
                set_cell_shading(tr[1], "FCE4D6")
            else:
                set_cell_shading(tr[1], "FFF2CC")
        else:
            set_cell_shading(tr[1], "F3F6FA")

    doc.add_paragraph("")


def format_news_line(row: pd.Series) -> str:
    fecha = _safe_str(row.get("fecha"))
    hora = _safe_str(row.get("hora"))
    autor = _safe_str(row.get("twitter_autor"))
    categoria = _safe_str(row.get("categoria"))
    noticia = _safe_str(row.get("noticia_espanol"))
    link = _safe_str(row.get("link"))

    base = f"[{fecha} {hora}] {autor} | {categoria} | {noticia}"
    if CONFIG["INCLUDE_FULL_LINK"] and link:
        base += f" | {link}"
    return base


def add_news_list(doc: Document, df: pd.DataFrame, max_rows: int):
    if df is None or df.empty:
        add_note(doc, "Sin noticias disponibles para este activo.")
        return

    out = sort_news(df).head(max_rows)

    for _, row in out.iterrows():
        p = doc.add_paragraph(style="List Bullet")
        run = p.add_run(format_news_line(row))
        run.font.size = Pt(9.5)
        set_paragraph_spacing(p, after=1)


def add_calendar_table(doc: Document, df: pd.DataFrame, currency: str):
    if df is None or df.empty:
        add_note(doc, f"Sin eventos de calendario encontrados para {currency}.")
        return

    expected_cols = ["Date", "Hour_FF", "Event", "Actual", "Forecast", "Previous", "Impact"]
    for c in expected_cols:
        if c not in df.columns:
            df[c] = ""

    use = df[expected_cols].head(CONFIG["MAX_CALENDAR_ROWS_PER_CCY"]).copy()

    table = doc.add_table(rows=1, cols=len(use.columns))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    for i, col in enumerate(use.columns):
        cell = table.rows[0].cells[i]
        cell.text = str(col)
        set_cell_shading(cell, "D9EAF7")
        for p in cell.paragraphs:
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(9)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for _, row in use.iterrows():
        tr = table.add_row().cells
        for i, col in enumerate(use.columns):
            tr[i].text = _safe_str(row[col])

        impact = _safe_str(row.get("Impact")).lower()
        if "high" in impact:
            set_cell_shading(tr[-1], "F4CCCC")
        elif "medium" in impact:
            set_cell_shading(tr[-1], "FFF2CC")
        else:
            set_cell_shading(tr[-1], "E2F0D9")

    doc.add_paragraph("")


def add_asset_block(doc: Document, asset_label: str, news_df: pd.DataFrame, calendar_df: Optional[pd.DataFrame], mode: str):
    add_subheading(doc, asset_label)
    add_news_list(
        doc,
        news_df,
        CONFIG["MAX_NEWS_PER_ASSET_WEEKLY"] if mode == "weekly" else CONFIG["MAX_NEWS_PER_ASSET_DAILY"],
    )

    if calendar_df is not None:
        add_note(doc, f"Calendario económico relacionado a {asset_label}")
        add_calendar_table(doc, calendar_df, asset_label)


def insert_page_break(doc: Document):
    p = doc.add_paragraph()
    p.add_run().add_break(WD_BREAK.PAGE)


# =========================================================
# LOGICA REPORTES
# =========================================================
def resolve_news_sheet_from_research_asset(asset_name: str) -> Optional[str]:
    asset = _safe_str(asset_name)
    if asset in RESEARCH_TO_NEWS_SHEET:
        return RESEARCH_TO_NEWS_SHEET[asset]
    return asset


def get_news_df(news_path: Path, sheet_name: str) -> pd.DataFrame:
    if not sheet_name:
        return pd.DataFrame()
    df = load_sheet(news_path, sheet_name)
    return df.copy()


def build_block_report(doc: Document, data: AppData, block: Dict, mode: str, target_date: Optional[pd.Timestamp]):
    add_section_heading(doc, block["title"])

    visual_df = get_visual_df(data.research_path, block["research_sheet"])
    add_performance_table(doc, visual_df, mode=mode)

    if block["title"] == "Sentimiento hacia el riesgo":
        geo_df = get_news_df(data.news_path, "Geopolitica")
        if mode == "daily" and target_date is not None:
            geo_df = filter_news_daily(geo_df, target_date)
        add_subheading(doc, "Noticias geopolíticas")
        add_news_list(
            doc,
            geo_df,
            CONFIG["MAX_NEWS_GEOPOLITICS_WEEKLY"] if mode == "weekly" else CONFIG["MAX_NEWS_PER_ASSET_DAILY"],
        )
        return

    for news_sheet, label in block["news_assets"]:
        news_df = get_news_df(data.news_path, news_sheet)
        if mode == "daily" and target_date is not None:
            news_df = filter_news_daily(news_df, target_date)

        cal_df = None
        for ccy in block.get("calendar_currencies", []):
            if ccy == label or ccy == news_sheet:
                cal_df = get_calendar_currency_view(data.calendar_df, ccy)
                break

        add_asset_block(doc, label, news_df, cal_df, mode=mode)


def build_doc(data: AppData, mode: str) -> Path:
    doc = Document()
    set_doc_defaults(doc)

    latest_date = None
    if CONFIG["DAILY_DATE_OVERRIDE"]:
        latest_date = pd.to_datetime(CONFIG["DAILY_DATE_OVERRIDE"], errors="coerce")
    else:
        latest_date = get_latest_news_date(data.news_path)

    subtitle = "Construido automáticamente desde MT5 + noticias Twitter + calendario económico."

    if mode == "daily":
        title = "Informe Diario de Mercados"
        if latest_date is not None and not pd.isna(latest_date):
            subtitle += f" Fecha objetivo diaria: {latest_date.date()}"
    else:
        title = "Informe Semanal de Mercados"

    add_title(doc, title, subtitle)

    for i, block in enumerate(BLOCKS):
        build_block_report(doc, data, block, mode=mode, target_date=latest_date if mode == "daily" else None)
        if i < len(BLOCKS) - 1:
            insert_page_break(doc)

    out_path = data.output_dir / (CONFIG["WEEKLY_FILENAME"] if mode == "weekly" else CONFIG["DAILY_FILENAME"])
    doc.save(out_path)
    return out_path


# =========================================================
# MAIN
# =========================================================
def main():
    data = read_app_data()

    weekly = build_doc(data, mode="weekly")
    daily = build_doc(data, mode="daily")

    print("✅ Informes generados correctamente.")
    print(f"Semanal: {weekly}")
    print(f"Diario : {daily}")


if __name__ == "__main__":
    main()