# -*- coding: utf-8 -*-
"""
NOTICIAS COMMODITIES — TWITTER/X (NITTER) + CLASIFICADOR COMMODITIES MODULAR + INCREMENTAL
-------------------------------------------------------------------------------------------
✅ Usa solo Nitter
✅ Usa incremental por feed
✅ Reutiliza:
   - clasificador_activos.py  (bloque commodities)
   - traduccion.py (con traducción incremental semanal)
   - salida_datos.py
   - incremental.py
✅ Filtra solo noticias de commodities permitidos
✅ Exporta Excel final:
   NOTICIAS_COMMODITIES_twitter.xlsx

REQUISITOS:
- incremental.py disponible
- clasificador_activos.py disponible
- traduccion.py disponible con:
    translate_dataframe_column_weekly_incremental
- pandas, requests, bs4, xlsxwriter instalados

NOTA IMPORTANTE:
Este runner intenta usar alguno de estos clasificadores, en este orden:
1) classify_commodity_text
2) classify_commodities_text
3) classify_commodity_dataframe (fallback parcial)
4) classify_commodities_dataframe (fallback parcial)

Lo ideal es que en clasificador_activos.py exista una función tipo:
    classify_commodity_text(texto) -> (activo, categoria, motivo)
o
    classify_commodities_text(texto) -> (activo, categoria, motivo)
"""

from __future__ import annotations

import os
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta
from email.utils import parsedate_to_datetime
from pathlib import Path
from typing import Any, Dict, List, Tuple

import pandas as pd
import requests
from bs4 import BeautifulSoup


# =========================================================
# PATHS
# =========================================================
CURRENT_FILE = Path(__file__).resolve()
PROJECT_ROOT = CURRENT_FILE.parents[2]

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

CONFIG_DIR = Path(
    r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\Informe semanal\Modulo_codigos\Configuraciones"
)

if str(CONFIG_DIR) not in sys.path:
    sys.path.insert(0, str(CONFIG_DIR))

OUTPUT_DIR = Path(
    r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\Informe semanal\output\Excels\Noticias_Commodities"
)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

RAW_OUT_DIR = OUTPUT_DIR / "_twitter_commodities_raw"
RAW_OUT_DIR.mkdir(parents=True, exist_ok=True)

CACHE_DIR = RAW_OUT_DIR / "_cache_fast"
CACHE_DIR.mkdir(parents=True, exist_ok=True)


# =========================================================
# IMPORTS INTERNOS
# =========================================================
from incremental import update_incremental_feed, get_current_week_key
import clasificador_activos as ca

from traduccion import translate_dataframe_column_weekly_incremental

from salida_datos import (
    build_news_row,
    rows_to_dataframe,
    normalize_classified_output,
    normalize_audit_output,
    filter_by_allowed_assets,
    split_current_vs_previous_week,
    export_news_excel,
    BASE_COLUMNS,
    AUDIT_COLUMNS,
)


# =========================================================
# CONFIG GENERAL
# =========================================================
DEFAULT_TIMEOUT_SECONDS = 20
MAX_RETRIES_PER_URL = 2
RETRY_SLEEP_SECONDS = 1.5
RAW_MAX_WORKERS = min(8, max(4, os.cpu_count() or 4))

NITTER_MIRRORS = [
    "https://nitter.net",
    "https://nitter.poast.org",
]

HTTP_HEADERS = {
    "User-Agent": "Mozilla/5.0",
    "Accept": "application/rss+xml, application/xml, text/xml;q=0.9, */*;q=0.8",
}

RE_SPACES = re.compile(r"\s+")

COMMON_COLUMNS = [
    "fecha",
    "hora",
    "titulo",
    "autor",
    "fuente",
    "source_origin",
    "categoria_base",
    "descripcion_original",
    "link",
    "rss_url",
    "feed_name",
    "twitter_handle",
    "backend_usado",
]

# Ajusta estos nombres a los mismos labels que devuelva tu clasificador
COMMODITIES_PERMITIDOS = [
    "GOLD",
    "SILVER",
    "WTI",
    "BRENT",
    "NATGAS",
    "COPPER",
    "PALLADIUM",
    "PLATINUM",
    "ALUMINUM",
    "IRON_ORE",
    "WHEAT",
    "CORN",
    "SOYBEANS",
    "COFFEE",
    "SUGAR",
    "COCOA",
    "COTTON",
]


# =========================================================
# FUENTES SOLO COMMODITIES / ENERGÍA / METALES / AGRÍCOLAS
# =========================================================
SOURCES: List[Dict[str, str]] = [
    {"feed_name": "financialjuice",     "handle": "financialjuice",   "autor": "FinancialJuice",     "categoria_base": "commodities"},
    {"feed_name": "livesquawk",         "handle": "LiveSquawk",       "autor": "LiveSquawk",         "categoria_base": "commodities"},
    {"feed_name": "walter_bloomberg",   "handle": "WalterBloomberg",  "autor": "Walter Bloomberg",   "categoria_base": "commodities"},
    {"feed_name": "deitaone",           "handle": "DeItaone",         "autor": "DeItaone",           "categoria_base": "commodities"},
    {"feed_name": "zerohedge",          "handle": "zerohedge",        "autor": "ZeroHedge",          "categoria_base": "commodities"},
    {"feed_name": "barchart",           "handle": "Barchart",         "autor": "Barchart",           "categoria_base": "commodities"},
    {"feed_name": "oilprice",           "handle": "OilandEnergy",     "autor": "OilPrice",           "categoria_base": "commodities"},
    {"feed_name": "argusmedia",         "handle": "ArgusMedia",       "autor": "Argus Media",        "categoria_base": "commodities"},
    {"feed_name": "kitconews",          "handle": "KitcoNewsNOW",     "autor": "Kitco News",         "categoria_base": "commodities"},
    {"feed_name": "kitcometals",        "handle": "KitcoMetals",      "autor": "Kitco Metals",       "categoria_base": "commodities"},
    {"feed_name": "mining",             "handle": "MINING",           "autor": "Mining.com",         "categoria_base": "commodities"},
    {"feed_name": "fastmarkets",        "handle": "Fastmarkets",      "autor": "Fastmarkets",        "categoria_base": "commodities"},
    {"feed_name": "platts",             "handle": "SPGlobalPlatts",   "autor": "S&P Global Platts",  "categoria_base": "commodities"},
    {"feed_name": "agweb",              "handle": "AgWebEditors",     "autor": "AgWeb",              "categoria_base": "commodities"},
    {"feed_name": "usda",               "handle": "USDA",             "autor": "USDA",               "categoria_base": "commodities"},
    {"feed_name": "iea",                "handle": "IEA",              "autor": "IEA",                "categoria_base": "commodities"},
    {"feed_name": "opecsecretariat",    "handle": "OPECSecretariat",  "autor": "OPEC",               "categoria_base": "commodities"},
    {"feed_name": "eia",                "handle": "EIAgov",           "autor": "EIA",                "categoria_base": "commodities"},
]


# =========================================================
# HELPERS
# =========================================================
def _safe_str(x: Any) -> str:
    return str(x or "").strip()


def _empty_feed_df() -> pd.DataFrame:
    return pd.DataFrame(columns=COMMON_COLUMNS)


def _history_pickle_path(week_key: str) -> Path:
    return CACHE_DIR / f"twitter_commodities_{week_key}_history.pkl"


def _new_pickle_path(week_key: str) -> Path:
    return CACHE_DIR / f"twitter_commodities_{week_key}_new.pkl"


def _summary_pickle_path(week_key: str) -> Path:
    return CACHE_DIR / f"twitter_commodities_{week_key}_summary.pkl"


def _write_pickle_safe(df: pd.DataFrame, path: Path) -> None:
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        (df.copy() if df is not None else pd.DataFrame()).to_pickle(path, protocol=5)
    except Exception:
        pass


def build_nitter_urls(handle: str) -> List[str]:
    handle = _safe_str(handle)
    return [f"{base}/{handle}/rss" for base in NITTER_MIRRORS]


def clean_html_text(html: Any) -> str:
    html = _safe_str(html)
    if not html:
        return ""

    if re.match(r"^https?://", html, flags=re.IGNORECASE):
        return html

    if "<" not in html and ">" not in html:
        return RE_SPACES.sub(" ", html).strip()

    text = BeautifulSoup(html, "html.parser").get_text(" ", strip=True)
    return RE_SPACES.sub(" ", text).strip()


def parse_pubdate(pub_date_text: str) -> tuple[str, str]:
    fecha = ""
    hora = ""

    try:
        dt = parsedate_to_datetime(pub_date_text)
        fecha = dt.strftime("%Y-%m-%d")
        hora = dt.strftime("%H:%M:%S")
    except Exception:
        pass

    return fecha, hora


def sort_feed_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return df.copy() if df is not None else pd.DataFrame(columns=COMMON_COLUMNS)

    out = df.copy()

    if "fecha" in out.columns and "hora" in out.columns:
        out["_dt"] = pd.to_datetime(
            out["fecha"].fillna("").astype(str) + " " + out["hora"].fillna("").astype(str),
            errors="coerce",
        )
        out = out.sort_values(by="_dt", ascending=False).drop(columns=["_dt"], errors="ignore").reset_index(drop=True)

    return out


def safe_export_excel(df: pd.DataFrame, output_path: Path, sheet_name: str = "Datos") -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    df_out = df.copy() if df is not None else pd.DataFrame()

    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        df_out.to_excel(writer, sheet_name=sheet_name[:31], index=False)

    return output_path


def normalize_commodity_result(asset: Any) -> str:
    asset = _safe_str(asset).upper()
    if not asset:
        return "N/A"
    return asset


def merge_texts_fallback(*parts: Any) -> str:
    vals = [_safe_str(x) for x in parts if _safe_str(x)]
    return " | ".join(vals).strip()


def _get_merge_texts_callable():
    fn = getattr(ca, "merge_texts", None)
    if callable(fn):
        return fn
    return merge_texts_fallback


MERGE_TEXTS = _get_merge_texts_callable()


# =========================================================
# CLASIFICADOR COMMODITIES WRAPPER
# =========================================================
def classify_headline_commodity_only(
    headline_en: str,
    force_commodity: bool = False,
    extra_text: str = "",
) -> Tuple[str, str, str]:
    """
    Wrapper flexible para distintos nombres de función en clasificador_activos.py
    """

    txt = MERGE_TEXTS(headline_en, extra_text)

    # Opción 1: classify_commodity_text
    fn = getattr(ca, "classify_commodity_text", None)
    if callable(fn):
        try:
            asset, category, reason = fn(txt)
            asset = normalize_commodity_result(asset)
            if force_commodity and asset == "N/A":
                return "N/A", "Extra", "Sin match commodity explícito"
            return asset, _safe_str(category) or "Extra", _safe_str(reason)
        except Exception:
            pass

    # Opción 2: classify_commodities_text
    fn = getattr(ca, "classify_commodities_text", None)
    if callable(fn):
        try:
            asset, category, reason = fn(txt)
            asset = normalize_commodity_result(asset)
            if force_commodity and asset == "N/A":
                return "N/A", "Extra", "Sin match commodity explícito"
            return asset, _safe_str(category) or "Extra", _safe_str(reason)
        except Exception:
            pass

    # Opción 3: fallback dataframe classify_commodity_dataframe
    fn = getattr(ca, "classify_commodity_dataframe", None)
    if callable(fn):
        try:
            temp = pd.DataFrame([{"titular_en": txt}])
            out = fn(temp.copy())

            if out is not None and not out.empty:
                row = out.iloc[0]
                asset = normalize_commodity_result(
                    row.get("activo_asociado", row.get("activo", row.get("asset", "N/A")))
                )
                category = _safe_str(
                    row.get("categoria", row.get("category", "Extra"))
                )
                reason = _safe_str(
                    row.get("motivo", row.get("reason", "Clasificado vía dataframe"))
                )
                if force_commodity and asset == "N/A":
                    return "N/A", "Extra", "Sin match commodity explícito"
                return asset, category or "Extra", reason
        except Exception:
            pass

    # Opción 4: fallback dataframe classify_commodities_dataframe
    fn = getattr(ca, "classify_commodities_dataframe", None)
    if callable(fn):
        try:
            temp = pd.DataFrame([{"titular_en": txt}])
            out = fn(temp.copy())

            if out is not None and not out.empty:
                row = out.iloc[0]
                asset = normalize_commodity_result(
                    row.get("activo_asociado", row.get("activo", row.get("asset", "N/A")))
                )
                category = _safe_str(
                    row.get("categoria", row.get("category", "Extra"))
                )
                reason = _safe_str(
                    row.get("motivo", row.get("reason", "Clasificado vía dataframe"))
                )
                if force_commodity and asset == "N/A":
                    return "N/A", "Extra", "Sin match commodity explícito"
                return asset, category or "Extra", reason
        except Exception:
            pass

    if force_commodity:
        return "N/A", "Extra", "Sin clasificador commodity disponible"

    return "N/A", "Extra", "Sin clasificador commodity disponible"


# =========================================================
# PARSE RSS
# =========================================================
def _parse_rss_items_to_df(
    xml_text: str,
    source_cfg: Dict[str, str],
    rss_url: str,
    backend_usado: str,
) -> pd.DataFrame:
    handle = _safe_str(source_cfg.get("handle"))
    autor = _safe_str(source_cfg.get("autor")) or handle
    categoria_base = _safe_str(source_cfg.get("categoria_base"))

    soup = BeautifulSoup(xml_text, "xml")
    items = soup.find_all("item")

    if not items:
        return _empty_feed_df()

    rows: List[Dict[str, str]] = []

    for it in items:
        title = _safe_str(it.title.text if it.title else "")
        description = _safe_str(it.description.text if it.description else "")
        link = _safe_str(it.link.text if it.link else "")
        pub = _safe_str(it.pubDate.text if it.pubDate else "")

        fecha, hora = parse_pubdate(pub)

        descripcion_original = clean_html_text(description)
        if not descripcion_original:
            descripcion_original = title

        rows.append(
            {
                "fecha": fecha,
                "hora": hora,
                "titulo": title,
                "autor": autor,
                "fuente": "Twitter",
                "source_origin": "Twitter",
                "categoria_base": categoria_base,
                "descripcion_original": descripcion_original,
                "link": link,
                "rss_url": rss_url,
                "feed_name": _safe_str(source_cfg.get("feed_name")),
                "twitter_handle": handle,
                "backend_usado": backend_usado,
            }
        )

    df = pd.DataFrame(rows, columns=COMMON_COLUMNS)

    if not df.empty:
        df["link"] = df["link"].fillna("").astype(str).str.strip()
        df = df.drop_duplicates(subset=["link"], keep="first")

    return sort_feed_dataframe(df)


def _build_session() -> requests.Session:
    session = requests.Session()
    session.headers.update(HTTP_HEADERS)
    adapter = requests.adapters.HTTPAdapter(pool_connections=32, pool_maxsize=32, max_retries=0)
    session.mount("http://", adapter)
    session.mount("https://", adapter)
    return session


def _try_fetch_one_url(session: requests.Session, url: str, timeout: int) -> Tuple[bool, str]:
    last_error = ""

    for attempt in range(1, MAX_RETRIES_PER_URL + 1):
        try:
            r = session.get(url, timeout=timeout)
            r.raise_for_status()
            return True, r.text
        except Exception as e:
            last_error = str(e)
            if attempt < MAX_RETRIES_PER_URL:
                time.sleep(RETRY_SLEEP_SECONDS)

    return False, last_error


# =========================================================
# FETCH DE UNA FUENTE
# =========================================================
def fetch_twitter_rss_source(
    source_cfg: Dict[str, str],
    session: requests.Session,
    timeout: int = DEFAULT_TIMEOUT_SECONDS,
) -> pd.DataFrame:
    handle = _safe_str(source_cfg.get("handle"))

    for nitter_url in build_nitter_urls(handle):
        ok, payload = _try_fetch_one_url(session, nitter_url, timeout)

        if not ok:
            print(f"[WARN NITTER][{handle}] {nitter_url} -> {payload}")
            continue

        df_nitter = _parse_rss_items_to_df(
            xml_text=payload,
            source_cfg=source_cfg,
            rss_url=nitter_url,
            backend_usado="Nitter",
        )

        if not df_nitter.empty:
            print(f"[OK NITTER][{handle}] filas={len(df_nitter)}")
            return df_nitter

        print(f"[WARN NITTER][{handle}] feed vacío -> {nitter_url}")

    print(f"[ERROR NITTER][{handle}] todos los mirrors fallaron o devolvieron vacío")
    return _empty_feed_df()


# =========================================================
# CLASIFICACIÓN SOLO COMMODITIES
# =========================================================
def classify_twitter_commodities_df(
    df: pd.DataFrame,
    source_name: str = "Twitter",
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    Devuelve:
    - df_ok_raw: con titular_en para traducir después
    - df_audit_raw: con titular_en y motivo
    """
    if df is None or df.empty:
        return rows_to_dataframe([]), rows_to_dataframe([])

    ok_rows: List[Dict[str, Any]] = []
    audit_rows: List[Dict[str, Any]] = []

    for _, row in df.iterrows():
        titulo = _safe_str(row.get("titulo"))
        descripcion = _safe_str(row.get("descripcion_original"))
        link = _safe_str(row.get("link"))

        texto_base = MERGE_TEXTS(titulo, descripcion)

        activo_asociado, categoria, motivo = classify_headline_commodity_only(
            texto_base,
            force_commodity=False,
            extra_text=link,
        )

        row_out = build_news_row(
            fecha=_safe_str(row.get("fecha")),
            activo_asociado=activo_asociado,
            categoria=categoria,
            titular_en=titulo,
            link_completo=link,
            origen_scrapeo=source_name,
            motivo=motivo,
        )

        if activo_asociado in COMMODITIES_PERMITIDOS:
            ok_rows.append(row_out)
        else:
            audit_rows.append(row_out)

    df_ok = rows_to_dataframe(ok_rows)
    df_audit = rows_to_dataframe(audit_rows)

    if not df_ok.empty and "link_completo" in df_ok.columns:
        df_ok = df_ok.drop_duplicates(subset=["link_completo"], keep="first").reset_index(drop=True)

    if not df_audit.empty and "link_completo" in df_audit.columns:
        df_audit = df_audit.drop_duplicates(subset=["link_completo"], keep="first").reset_index(drop=True)

    return df_ok, df_audit


# =========================================================
# PROCESAR UNA FUENTE CON INCREMENTAL
# =========================================================
def process_source(source_cfg: Dict[str, str]) -> Dict[str, Any]:
    feed_name = _safe_str(source_cfg.get("feed_name"))
    week_key = get_current_week_key()

    session = _build_session()
    try:
        df_current = fetch_twitter_rss_source(source_cfg, session=session)
    finally:
        try:
            session.close()
        except Exception:
            pass

    inc = update_incremental_feed(
        feed_name=feed_name,
        df_current=df_current,
        key_columns=["link"],
        week_key=week_key,
        save_history_excel=True,
    )

    df_new = inc["df_new"]
    df_history = inc["df_history"]

    per_feed_file = RAW_OUT_DIR / f"{feed_name}_{week_key}_new.xlsx"
    safe_export_excel(df_new, per_feed_file, sheet_name="Nuevas")

    backend_usado = ""
    if df_current is not None and not df_current.empty and "backend_usado" in df_current.columns:
        vals = df_current["backend_usado"].dropna().astype(str).unique().tolist()
        backend_usado = ",".join(vals)

    return {
        "feed_name": feed_name,
        "handle": _safe_str(source_cfg.get("handle")),
        "week_key": week_key,
        "rows_total_feed": len(df_current),
        "rows_new": len(df_new),
        "backend_usado": backend_usado,
        "df_current": df_current,
        "df_new": df_new,
        "df_history": df_history,
        "state_file": inc.get("state_file", ""),
        "history_file": inc.get("history_file", ""),
        "per_feed_new_file": str(per_feed_file),
    }


# =========================================================
# RUNNER GENERAL
# =========================================================
def run_all_sources() -> Dict[str, Any]:
    week_key = get_current_week_key()

    results: List[Dict[str, Any]] = []
    all_new_frames: List[pd.DataFrame] = []
    all_history_frames: List[pd.DataFrame] = []

    max_workers = min(RAW_MAX_WORKERS, max(1, len(SOURCES)))

    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        future_map = {ex.submit(process_source, source_cfg): source_cfg for source_cfg in SOURCES}

        for future in as_completed(future_map):
            source_cfg = future_map[future]
            feed_name = _safe_str(source_cfg.get("feed_name"))

            try:
                result = future.result()
                results.append(result)

                if result["df_new"] is not None and not result["df_new"].empty:
                    all_new_frames.append(result["df_new"])

                if result["df_history"] is not None and not result["df_history"].empty:
                    all_history_frames.append(result["df_history"])

            except Exception as e:
                print(f"[ERROR THREAD][{feed_name}] {e}")

    order_map = {cfg["feed_name"]: i for i, cfg in enumerate(SOURCES)}
    results = sorted(results, key=lambda x: order_map.get(x["feed_name"], 999999))

    df_all_new = pd.concat(all_new_frames, ignore_index=True) if all_new_frames else pd.DataFrame(columns=COMMON_COLUMNS)
    df_all_history = pd.concat(all_history_frames, ignore_index=True) if all_history_frames else pd.DataFrame(columns=COMMON_COLUMNS)

    if not df_all_new.empty:
        df_all_new = sort_feed_dataframe(df_all_new)
        if "link" in df_all_new.columns:
            df_all_new = df_all_new.drop_duplicates(subset=["link"], keep="first").reset_index(drop=True)

    if not df_all_history.empty:
        df_all_history = sort_feed_dataframe(df_all_history)
        if "link" in df_all_history.columns:
            df_all_history = df_all_history.drop_duplicates(subset=["link"], keep="first").reset_index(drop=True)

    combined_new_file = RAW_OUT_DIR / f"twitter_commodities_{week_key}_new.xlsx"
    combined_history_file = RAW_OUT_DIR / f"twitter_commodities_{week_key}_history.xlsx"

    safe_export_excel(df_all_new, combined_new_file, sheet_name="Nuevas")
    safe_export_excel(df_all_history, combined_history_file, sheet_name="Historico")

    _write_pickle_safe(df_all_new, _new_pickle_path(week_key))
    _write_pickle_safe(df_all_history, _history_pickle_path(week_key))

    summary_rows = [
        {
            "feed_name": r["feed_name"],
            "handle": r["handle"],
            "week_key": r["week_key"],
            "backend_usado": r["backend_usado"],
            "rows_total_feed": r["rows_total_feed"],
            "rows_new": r["rows_new"],
            "per_feed_new_file": r["per_feed_new_file"],
            "state_file": r["state_file"],
            "history_file": r["history_file"],
        }
        for r in results
    ]

    df_summary = pd.DataFrame(summary_rows)
    summary_file = RAW_OUT_DIR / f"twitter_commodities_{week_key}_summary.xlsx"
    safe_export_excel(df_summary, summary_file, sheet_name="Resumen")
    _write_pickle_safe(df_summary, _summary_pickle_path(week_key))

    return {
        "week_key": week_key,
        "sources_count": len(SOURCES),
        "rows_new_total": 0 if df_all_new.empty else len(df_all_new),
        "rows_history_total": 0 if df_all_history.empty else len(df_all_history),
        "summary": summary_rows,
        "df_all_new": df_all_new,
        "df_all_history": df_all_history,
        "df_summary": df_summary,
        "combined_new_file": str(combined_new_file),
        "combined_history_file": str(combined_history_file),
        "summary_file": str(summary_file),
        "raw_max_workers": max_workers,
    }


# =========================================================
# CONSOLIDADO FINAL CLASIFICADO
# =========================================================
def build_final_commodities_excel(
    df_history: pd.DataFrame,
    df_summary: pd.DataFrame,
    output_path: Path,
) -> Path:
    hoy = datetime.now().date()
    fecha_inicio_semana_actual = hoy - timedelta(days=hoy.weekday())
    fecha_inicio_semana_pasada = fecha_inicio_semana_actual - timedelta(days=7)
    week_key = get_current_week_key()

    df_ok_raw, df_audit_raw = classify_twitter_commodities_df(df_history, source_name="Twitter")

    if not df_ok_raw.empty:
        df_ok_raw = filter_by_allowed_assets(df_ok_raw, allowed_assets=COMMODITIES_PERMITIDOS)
        df_ok_raw = df_ok_raw.drop_duplicates(subset=["link_completo"], keep="first").reset_index(drop=True)

        df_ok_raw = translate_dataframe_column_weekly_incremental(
            df=df_ok_raw,
            source_col="titular_en",
            target_col="titular_espanol",
            source="auto",
            target="es",
            batch_size=60,
            week_key=week_key,
            only_translate_missing_targets=True,
        )

    if not df_audit_raw.empty:
        df_audit_raw = df_audit_raw.drop_duplicates(subset=["link_completo"], keep="first").reset_index(drop=True)

        df_audit_raw = translate_dataframe_column_weekly_incremental(
            df=df_audit_raw,
            source_col="titular_en",
            target_col="titular_espanol",
            source="auto",
            target="es",
            batch_size=60,
            week_key=week_key,
            only_translate_missing_targets=True,
        )

    df_ok = normalize_classified_output(df_ok_raw)
    df_audit = normalize_audit_output(df_audit_raw)

    df_semana_actual, df_semana_pasada = split_current_vs_previous_week(
        df=df_ok,
        current_week_start=fecha_inicio_semana_actual,
        previous_week_start=fecha_inicio_semana_pasada,
    )

    df_semana_actual = normalize_classified_output(df_semana_actual)
    df_semana_pasada = normalize_classified_output(df_semana_pasada)
    df_audit = normalize_audit_output(df_audit)

    metadata_df = pd.DataFrame({
        "campo": [
            "fecha_ejecucion",
            "hora_ejecucion",
            "week_key",
            "fuentes_totales",
            "commodities_permitidos",
            "archivo_salida",
        ],
        "valor": [
            datetime.now().strftime("%Y-%m-%d"),
            datetime.now().strftime("%H:%M:%S"),
            week_key,
            str(len(SOURCES)),
            ", ".join(sorted(COMMODITIES_PERMITIDOS)),
            str(output_path),
        ],
    })

    export_news_excel(
        file_path=output_path,
        sheets={
            "Noticias_Semana_Actual": df_semana_actual if not df_semana_actual.empty else pd.DataFrame(columns=BASE_COLUMNS),
            "Noticias_Semana_Pasada": df_semana_pasada if not df_semana_pasada.empty else pd.DataFrame(columns=BASE_COLUMNS),
            "Titulares_Auditoria": df_audit if not df_audit.empty else pd.DataFrame(columns=AUDIT_COLUMNS),
            "Resumen_Fuentes": df_summary if df_summary is not None else pd.DataFrame(),
            "Metadata": metadata_df,
        },
    )

    return output_path


# =========================================================
# MAIN
# =========================================================
def main():
    t0 = time.perf_counter()

    result = run_all_sources()

    final_output = OUTPUT_DIR / "NOTICIAS_COMMODITIES_twitter.xlsx"
    build_final_commodities_excel(
        df_history=result["df_all_history"],
        df_summary=result["df_summary"],
        output_path=final_output,
    )

    elapsed = time.perf_counter() - t0

    print("=======================================")
    print("NOTICIAS COMMODITIES — TWITTER/X")
    print("=======================================")
    print(f"Semana: {result['week_key']}")
    print(f"Fuentes: {result['sources_count']}")
    print(f"Workers: {result['raw_max_workers']}")
    print(f"Nuevas totales: {result['rows_new_total']}")
    print(f"Histórico total: {result['rows_history_total']}")
    print(f"Resumen raw: {result['summary_file']}")
    print(f"Consolidado nuevas raw: {result['combined_new_file']}")
    print(f"Consolidado histórico raw: {result['combined_history_file']}")
    print(f"Excel final commodities: {final_output}")
    print(f"Tiempo total: {elapsed:.2f}s")


if __name__ == "__main__":
    main()