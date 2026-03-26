# -*- coding: utf-8 -*-
"""
RUNNER — TWITTER/X NITTER MULTI FUENTES (RAW + INCREMENTAL) | OPTIMIZADO
------------------------------------------------------------------------
✅ Usa solo Nitter
✅ NO usa RSSHub
✅ NO usa market_config
✅ NO usa traduccion
✅ NO usa salida_datos
✅ SOLO usa incremental
✅ Guarda histórico semanal incremental por feed
✅ Exporta:
   - un Excel por feed con SOLO filas nuevas
   - un Excel consolidado con SOLO filas nuevas de todos los feeds
   - un Excel consolidado con el histórico semanal acumulado de todos los feeds
✅ Paraleliza fetch/proceso por fuente
✅ Reutiliza Session HTTP
✅ Cachea histórico consolidado en pickle
✅ Menos copias innecesarias
✅ Mantiene PEN y UYU en las fuentes

REQUISITOS:
- configuraciones/incremental.py disponible
- pandas, requests, bs4, xlsxwriter instalados
"""

from __future__ import annotations

import os
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from email.utils import parsedate_to_datetime
from pathlib import Path
from typing import Any, Dict, List, Tuple

import pandas as pd
import requests
from bs4 import BeautifulSoup


# =========================================================
# PATHS DEL PROYECTO
# =========================================================
CURRENT_FILE = Path(__file__).resolve()
PROJECT_ROOT = CURRENT_FILE.parents[2]  # multi_scraping/

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))


# =========================================================
# IMPORTS INTERNOS
# =========================================================
try:
    from configuraciones.incremental import (
        update_incremental_feed,
        get_current_week_key,
    )
except Exception as e:
    raise ImportError("No se pudo importar configuraciones.incremental.") from e


# =========================================================
# CONFIG GENERAL
# =========================================================
DEFAULT_TIMEOUT_SECONDS = 20
MAX_RETRIES_PER_URL = 2
RETRY_SLEEP_SECONDS = 1.5

# No conviene exagerar con Nitter
RAW_MAX_WORKERS = min(8, max(4, os.cpu_count() or 4))

OUT_DIR = PROJECT_ROOT / "outputs" / "twitter_runner"
OUT_DIR.mkdir(parents=True, exist_ok=True)

CACHE_DIR = OUT_DIR / "_cache_fast"
CACHE_DIR.mkdir(parents=True, exist_ok=True)

NITTER_MIRRORS = [
    "https://nitter.net",
    "https://nitter.poast.org",
]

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

HTTP_HEADERS = {
    "User-Agent": "Mozilla/5.0",
    "Accept": "application/rss+xml, application/xml, text/xml;q=0.9, */*;q=0.8",
}

RE_SPACES = re.compile(r"\s+")


# =========================================================
# FUENTES
# =========================================================
SOURCES: List[Dict[str, str]] = [
    # =========================
    # MACRO / FX / BC / DATOS
    # =========================
    {"feed_name": "nick_timiraos",        "handle": "NickTimiraos",      "autor": "Nick Timiraos",      "categoria_base": "macro"},
    {"feed_name": "forexfactory_twitter", "handle": "ForexFactory",      "autor": "Forex Factory",      "categoria_base": "forex"},
    {"feed_name": "financialjuice",       "handle": "financialjuice",    "autor": "FinancialJuice",     "categoria_base": "macro"},
    {"feed_name": "fxhedgers",            "handle": "Fxhedgers",         "autor": "Fxhedgers",          "categoria_base": "forex"},
    {"feed_name": "livesquawk",           "handle": "LiveSquawk",        "autor": "LiveSquawk",         "categoria_base": "macro"},
    {"feed_name": "walter_bloomberg",     "handle": "WalterBloomberg",   "autor": "Walter Bloomberg",   "categoria_base": "macro"},
    {"feed_name": "deitaone",             "handle": "DeItaone",          "autor": "DeItaone",           "categoria_base": "macro"},
    {"feed_name": "forexlive",            "handle": "investingLive_",    "autor": "ForexLive",          "categoria_base": "forex"},
    {"feed_name": "fxstreetnews",         "handle": "FXStreetNews",      "autor": "FXStreet News",      "categoria_base": "datos_economicos"},

    # =========================
    # ACCIONES / SMALL CAPS
    # =========================
    {"feed_name": "barchart",             "handle": "Barchart",          "autor": "Barchart",           "categoria_base": "acciones"},
    {"feed_name": "unusual_whales",       "handle": "unusual_whales",    "autor": "Unusual Whales",     "categoria_base": "acciones"},
    {"feed_name": "stockmktnewz",         "handle": "StockMKTNewz",      "autor": "StockMKTNewz",       "categoria_base": "small_caps"},

    # =========================
    # CRYPTO
    # =========================
    {"feed_name": "bitcoinmagazine",      "handle": "BitcoinMagazine",   "autor": "Bitcoin Magazine",   "categoria_base": "crypto"},
    {"feed_name": "glassnode",            "handle": "glassnode",         "autor": "glassnode",          "categoria_base": "crypto"},
    {"feed_name": "cryptoquant",          "handle": "cryptoquant_com",   "autor": "CryptoQuant",        "categoria_base": "crypto"},

    # =========================
    # COMMODITIES
    # =========================
    {"feed_name": "javier_blas",          "handle": "JavierBlas",        "autor": "Javier Blas",        "categoria_base": "commodities"},
    {"feed_name": "ole_hansen",           "handle": "Ole_S_Hansen",      "autor": "Ole Hansen",         "categoria_base": "commodities"},
    {"feed_name": "goldtelegraph",        "handle": "GoldTelegraph_",    "autor": "Gold Telegraph",     "categoria_base": "commodities"},

    # =========================
    # GEOPOLITICA
    # =========================
    {"feed_name": "sentdefender",         "handle": "sentdefender",      "autor": "Sentdefender",       "categoria_base": "geopolitica"},
    {"feed_name": "elintnews",            "handle": "ELINTNews",         "autor": "ELINT News",         "categoria_base": "geopolitica"},
    {"feed_name": "osinttechnical",       "handle": "Osinttechnical",    "autor": "OSINTtechnical",     "categoria_base": "geopolitica"},

    # =========================
    # BONOS / RATES
    # =========================
    {"feed_name": "biancoresearch",       "handle": "BiancoResearch",    "autor": "Bianco Research",    "categoria_base": "bonos"},
    {"feed_name": "lisa_abramowicz",      "handle": "lisaabramowicz1",   "autor": "Lisa Abramowicz",    "categoria_base": "bonos"},

    # =========================
    # LATAM / CLP / MXN
    # =========================
    {"feed_name": "banxico",              "handle": "Banxico",           "autor": "Banxico",            "categoria_base": "mxn"},
    {"feed_name": "dfinanciero",          "handle": "DFinanciero",       "autor": "Diario Financiero",  "categoria_base": "clp"},
    {"feed_name": "pulso",                "handle": "PulsoLT",           "autor": "Pulso",              "categoria_base": "clp"},
    {"feed_name": "exante",               "handle": "ExAnteCL",          "autor": "Ex-Ante",            "categoria_base": "clp"},
    {"feed_name": "bloomberg_linea",      "handle": "BloombergLinea_",   "autor": "Bloomberg Línea",    "categoria_base": "clp"},

    # =========================
    # PERU / PEN
    # =========================
    {"feed_name": "gestion_peru",         "handle": "Gestionpe",         "autor": "Gestion Peru",       "categoria_base": "pen"},
    {"feed_name": "andina_peru",          "handle": "Agencia_Andina",    "autor": "Andina",             "categoria_base": "pen"},
    {"feed_name": "mef_peru",             "handle": "MEF_Peru",          "autor": "MEF Peru",           "categoria_base": "pen"},
    {"feed_name": "bcrp_peru",            "handle": "bcrpoficial",       "autor": "BCRP",               "categoria_base": "pen"},
    {"feed_name": "peru21_economia",      "handle": "peru21noticias",    "autor": "Peru21",             "categoria_base": "pen"},
    {"feed_name": "larepublica_peru",     "handle": "larepublica_pe",    "autor": "La Republica Peru",  "categoria_base": "pen"},

    # =========================
    # URUGUAY / UYU
    # =========================
    {"feed_name": "elobservador_uy",      "handle": "ObservadorUY",      "autor": "El Observador",      "categoria_base": "uyu"},
    {"feed_name": "elpais_uy",            "handle": "elpaisuy",          "autor": "El Pais Uruguay",    "categoria_base": "uyu"},
    {"feed_name": "mef_uruguay",          "handle": "MEF_Uruguay",       "autor": "MEF Uruguay",        "categoria_base": "uyu"},
    {"feed_name": "bcu_uruguay",          "handle": "BancoCentral_Uy",   "autor": "BCU",                "categoria_base": "uyu"},
    {"feed_name": "ambito_uruguay",       "handle": "Ambitocom",         "autor": "Ambito",             "categoria_base": "uyu"},
    {"feed_name": "presidencia_uy",       "handle": "compresidencia",    "autor": "Presidencia UY",     "categoria_base": "uyu"},
]


# =========================================================
# HELPERS
# =========================================================
def _safe_str(x: Any) -> str:
    return str(x or "").strip()


def _empty_feed_df() -> pd.DataFrame:
    return pd.DataFrame(columns=COMMON_COLUMNS)


def _history_pickle_path(week_key: str) -> Path:
    return CACHE_DIR / f"twitter_all_sources_{week_key}_history.pkl"


def _new_pickle_path(week_key: str) -> Path:
    return CACHE_DIR / f"twitter_all_sources_{week_key}_new.pkl"


def _summary_pickle_path(week_key: str) -> Path:
    return CACHE_DIR / f"twitter_all_sources_{week_key}_summary.pkl"


def _read_pickle_safe(path: Path) -> pd.DataFrame:
    if not path.exists():
        return pd.DataFrame()
    try:
        return pd.read_pickle(path)
    except Exception:
        return pd.DataFrame()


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
    text = RE_SPACES.sub(" ", text).strip()
    return text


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
    df_out = df.copy() if df is not None else pd.DataFrame(columns=COMMON_COLUMNS)

    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        df_out.to_excel(writer, sheet_name=sheet_name[:31], index=False)

    return output_path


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
# PROCESAR UNA FUENTE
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

    per_feed_file = OUT_DIR / f"{feed_name}_{week_key}_new.xlsx"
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
        "state_file": inc["state_file"],
        "history_file": inc["history_file"],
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

    # orden estable del resumen según SOURCES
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

    combined_new_file = OUT_DIR / f"twitter_all_sources_{week_key}_new.xlsx"
    combined_history_file = OUT_DIR / f"twitter_all_sources_{week_key}_history.xlsx"

    safe_export_excel(df_all_new, combined_new_file, sheet_name="Nuevas")
    safe_export_excel(df_all_history, combined_history_file, sheet_name="Historico")

    # cache rápido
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
    summary_file = OUT_DIR / f"twitter_all_sources_{week_key}_summary.xlsx"
    safe_export_excel(df_summary, summary_file, sheet_name="Resumen")
    _write_pickle_safe(df_summary, _summary_pickle_path(week_key))

    return {
        "week_key": week_key,
        "sources_count": len(SOURCES),
        "rows_new_total": 0 if df_all_new.empty else len(df_all_new),
        "rows_history_total": 0 if df_all_history.empty else len(df_all_history),
        "summary": summary_rows,
        "combined_new_file": str(combined_new_file),
        "combined_history_file": str(combined_history_file),
        "summary_file": str(summary_file),
        "raw_max_workers": max_workers,
    }


# =========================================================
# MAIN
# =========================================================
if __name__ == "__main__":
    t0 = time.perf_counter()
    result = run_all_sources()
    elapsed = time.perf_counter() - t0

    print("=======================================")
    print("RUNNER TWITTER RAW + INCREMENTAL")
    print("=======================================")
    print(f"Semana: {result['week_key']}")
    print(f"Fuentes: {result['sources_count']}")
    print(f"Workers: {result['raw_max_workers']}")
    print(f"Nuevas totales: {result['rows_new_total']}")
    print(f"Histórico total: {result['rows_history_total']}")
    print(f"Resumen: {result['summary_file']}")
    print(f"Consolidado nuevas: {result['combined_new_file']}")
    print(f"Consolidado histórico: {result['combined_history_file']}")
    print(f"Tiempo total: {elapsed:.2f}s")