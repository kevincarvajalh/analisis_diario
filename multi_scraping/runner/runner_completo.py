# -*- coding: utf-8 -*-
r"""
RUNNER — TWITTER -> TRADUCCIÓN INCREMENTAL -> CLASIFICACIÓN INCREMENTAL -> EXPORT FINAL ÚNICO FAST
---------------------------------------------------------------------------------------------------
✅ Ejecuta el pipeline de Twitter/X incremental (raw)
✅ Lee SIEMPRE el histórico semanal REAL desde el Excel del runner raw
✅ Traducción incremental: solo traduce noticias nuevas
✅ Clasificación incremental: solo clasifica noticias nuevas
✅ Usa cache rápido en pickle SOLO como apoyo interno del runner final
✅ Deduplicación fuerte por market_config
✅ Deduplicación adicional por similitud usando market_config
✅ Exporta UN SOLO EXCEL final con:
   - hoja maestra "Todas"
   - hojas segmentadas por activo / bloque
   - hoja "Auditoria"
   - hoja "Resumen"
✅ Ordena de la noticia más reciente a la más antigua
✅ Toda la lógica de clasificación y deduplicación depende de market_config.py
✅ El Excel final SIEMPRE usa el mismo nombre:
   - Export_Final_Noticias_Twitter_FAST.xlsx
"""

from __future__ import annotations

import json
import os
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Any, Dict, List, Set, Tuple

import pandas as pd


# =========================================================
# PATHS DEL PROYECTO
# =========================================================
CURRENT_FILE = Path(__file__).resolve()
PROJECT_ROOT = CURRENT_FILE.parents[1]  # multi_scraping/

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))


# =========================================================
# IMPORTS INTERNOS
# =========================================================
try:
    from rss_fuentes.twiter.runner_twitter_raw_incremental import run_all_sources
    from configuraciones.traduccion import translate_dataframe_column
    from configuraciones.incremental import get_current_week_key
    from configuraciones.market_config import (
        get_default_classifier,
        classify_text,
        dedupe_classified_items_with_similarity,
    )
except Exception as e:
    raise ImportError(
        f"No se pudieron importar los módulos requeridos. PROJECT_ROOT={PROJECT_ROOT}"
    ) from e


# =========================================================
# CONFIG
# =========================================================
OUT_DIR = PROJECT_ROOT / "outputs" / "export_final_noticias_twitter_fast"
OUT_DIR.mkdir(parents=True, exist_ok=True)

CACHE_DIR = OUT_DIR / "_cache_fast"
CACHE_DIR.mkdir(parents=True, exist_ok=True)

FINAL_SHEET_NAME = "Todas"
AUDIT_SHEET_NAME = "Auditoria"
SUMMARY_SHEET_NAME = "Resumen"
FINAL_OUTPUT_FILENAME = "Export_Final_Noticias_Twitter_FAST.xlsx"
TRANSLATION_BATCH_SIZE = 120

ALLOW_SECONDARY_SHEETS = False
KEEP_UNCLASSIFIED = True

# Dedupe previa del runner
DEDUP_BY_NEWS_TEXT = False

# Dedupe fuerte final por market_config
APPLY_SIMILARITY_DEDUP_MASTER = True
APPLY_SIMILARITY_DEDUP_SEGMENTS = False

SIMILARITY_DEDUP_MAX_ROWS_MASTER = 30000
SIMILARITY_DEDUP_MAX_ROWS_SEGMENT = 0
SIMILARITY_BLOCK_MIN_SIZE = 2
SIMILARITY_BLOCK_MAX_SIZE = 250

CLASSIFY_MAX_WORKERS = min(16, max(4, os.cpu_count() or 4))
SIMILARITY_MAX_WORKERS = min(16, max(4, os.cpu_count() or 4))

CLASSIFIER = get_default_classifier()

ASSET_SHEET_ORDER = [
    "USD", "EUR", "GBP", "AUD", "NZD", "CAD", "JPY", "CHF",
    "CLP", "MXN", "PEN", "UYU",
    "WTI", "XAUUSD", "XAGUSD", "XCUUSD", "XPDUSD",
    "GEOPOLITICA",
    "INDICES",
    "AAPL", "MSFT", "NVDA", "GOOGL", "AMZN", "META", "TSLA", "PLTR",
    "SMCI", "IONQ", "SOUN", "RGTI", "QBTS", "RKLB",
    "BTCUSD", "ETHUSD", "ADAUSD", "DOTUSD", "XRPUSD", "LTCUSD",
    "SIN_CLASIFICAR",
]

SHEET_DISPLAY_MAP = {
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
    "PEN": "PEN",
    "UYU": "UYU",
    "WTI": "Petroleo",
    "XAUUSD": "Oro",
    "XAGUSD": "Plata",
    "XCUUSD": "Cobre",
    "XPDUSD": "Paladio",
    "GEOPOLITICA": "Geopolitica",
    "INDICES": "Indices",
    "AAPL": "Apple",
    "MSFT": "Microsoft",
    "NVDA": "Nvidia",
    "GOOGL": "Alphabet",
    "AMZN": "Amazon",
    "META": "Meta",
    "TSLA": "Tesla",
    "PLTR": "Palantir",
    "SMCI": "SMCI",
    "IONQ": "IONQ",
    "SOUN": "SOUN",
    "RGTI": "RGTI",
    "QBTS": "QBTS",
    "RKLB": "RKLB",
    "BTCUSD": "Bitcoin",
    "ETHUSD": "Ethereum",
    "ADAUSD": "Cardano",
    "DOTUSD": "Polkadot",
    "XRPUSD": "XRP",
    "LTCUSD": "Litecoin",
    "SIN_CLASIFICAR": "SinClasificar",
}

OUTPUT_BASE_COLUMNS = [
    "fecha",
    "hora",
    "fuente",
    "twitter_autor",
    "activo_asociado",
    "categoria",
    "noticia_espanol",
    "link",
]

AUDIT_COLUMNS = [
    "fecha",
    "hora",
    "fuente",
    "twitter_autor",
    "titulo_original",
    "noticia_espanol",
    "activo_asociado",
    "categoria",
    "discard_reason",
    "audit_bucket",
    "importance_score",
    "link",
]

RE_SPACES = re.compile(r"\s+")
RE_QUOTES = re.compile(r"[“”\"'`´]")


# =========================================================
# LOGGING
# =========================================================
def _log(msg: str) -> None:
    print(msg, flush=True)


def _stage(title: str) -> float:
    _log("")
    _log("=" * 70)
    _log(title)
    _log("=" * 70)
    return time.perf_counter()


def _stage_done(start_t: float, extra: str = "") -> None:
    elapsed = time.perf_counter() - start_t
    suffix = f" | {extra}" if extra else ""
    _log(f"[OK] {elapsed:.2f}s{suffix}")


# =========================================================
# HELPERS
# =========================================================
def _safe_str(x: Any) -> str:
    return str(x or "").strip()


def _normalize_text(text: Any) -> str:
    s = _safe_str(text).lower()
    s = RE_SPACES.sub(" ", s)
    return s.strip()


def _normalize_news_text(text: Any) -> str:
    s = _normalize_text(text)
    s = RE_QUOTES.sub("", s)
    s = RE_SPACES.sub(" ", s).strip()
    return s


def _read_excel_safe(path: str | Path) -> pd.DataFrame:
    path = Path(path)
    if not path.exists():
        return pd.DataFrame()
    try:
        return pd.read_excel(path)
    except Exception:
        return pd.DataFrame()


def _read_pickle_safe(path: str | Path) -> pd.DataFrame:
    path = Path(path)
    if not path.exists():
        return pd.DataFrame()
    try:
        return pd.read_pickle(path)
    except Exception:
        return pd.DataFrame()


def _write_pickle_safe(df: pd.DataFrame, path: str | Path) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    (df.copy() if df is not None else pd.DataFrame()).to_pickle(path, protocol=5)
    return path


def _history_pickle_path_from_excel(path_excel: str | Path) -> Path:
    return Path(path_excel).with_suffix(".pkl")


def _read_history_fast(path_excel: str | Path) -> pd.DataFrame:
    """
    CORRECCIÓN CLAVE:
    - Lee SIEMPRE el Excel histórico REAL generado por el runner raw.
    - Solo después refresca un pickle hermano para debug/soporte.
    - Nunca prioriza un pickle viejo por encima del Excel.
    """
    path_excel = Path(path_excel)

    df = _read_excel_safe(path_excel)
    if df.empty:
        return df

    try:
        _write_pickle_safe(df, _history_pickle_path_from_excel(path_excel))
    except Exception:
        pass

    return df


def _drop_duplicate_columns(df: pd.DataFrame) -> pd.DataFrame:
    if df is None:
        return pd.DataFrame()
    if df.empty:
        return df.copy()
    out = df.copy()
    out = out.loc[:, ~out.columns.duplicated(keep="first")].copy()
    return out


def _ensure_series_column(df: pd.DataFrame, col: str, default: str = "") -> pd.Series:
    if df is None:
        return pd.Series(dtype="object")

    if col not in df.columns:
        return pd.Series([default] * len(df), index=df.index, dtype="object")

    data = df[col]

    if isinstance(data, pd.DataFrame):
        if data.shape[1] == 0:
            return pd.Series([default] * len(df), index=df.index, dtype="object")
        data = data.iloc[:, 0]

    return data.fillna(default).astype(str)


def _ensure_dt_column(df: pd.DataFrame) -> pd.DataFrame:
    if df is None:
        return pd.DataFrame()
    if df.empty:
        return df.copy()

    out = df.copy()
    if "_dt" not in out.columns:
        out["_dt"] = pd.to_datetime(
            _ensure_series_column(out, "fecha", "") + " " + _ensure_series_column(out, "hora", ""),
            errors="coerce",
        )
    return out


def _sort_recent_first(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=df.columns if df is not None else [])
    out = _ensure_dt_column(df)
    out = out.sort_values(by="_dt", ascending=False, na_position="last").reset_index(drop=True)
    return out


def _base_output_columns() -> List[str]:
    return OUTPUT_BASE_COLUMNS[:]


def _get_translated_cache_file(week_key: str) -> Path:
    return CACHE_DIR / f"twitter_translated_{week_key}.pkl"


def _get_classified_cache_file(week_key: str) -> Path:
    return CACHE_DIR / f"twitter_classified_{week_key}.pkl"


def _split_secondary_assets(value: Any) -> List[str]:
    if isinstance(value, list):
        return [_safe_str(x) for x in value if _safe_str(x)]

    text = _safe_str(value)
    if not text:
        return []

    try:
        parsed = json.loads(text)
        if isinstance(parsed, list):
            return [_safe_str(x) for x in parsed if _safe_str(x)]
    except Exception:
        pass

    return [_safe_str(x) for x in text.split(",") if _safe_str(x)]


def _build_fingerprints_fast(df: pd.DataFrame) -> pd.Series:
    out = _drop_duplicate_columns(df)
    link_s = _ensure_series_column(out, "link", "").str.strip()
    mask_link = link_s != ""

    fp = pd.Series(index=out.index, dtype="object")
    fp.loc[mask_link] = "link::" + link_s.loc[mask_link]

    mask_no = ~mask_link
    if mask_no.any():
        sub = out.loc[mask_no]
        fp.loc[mask_no] = (
            "text::"
            + _ensure_series_column(sub, "fecha", "").map(_normalize_text)
            + "|"
            + _ensure_series_column(sub, "hora", "").map(_normalize_text)
            + "|"
            + _ensure_series_column(sub, "fuente", "").map(_normalize_text)
            + "|"
            + _ensure_series_column(sub, "twitter_autor", "").map(_normalize_text)
            + "|"
            + _ensure_series_column(sub, "activo_asociado", "").map(_normalize_text)
            + "|"
            + _ensure_series_column(sub, "categoria", "").map(_normalize_text)
            + "|"
            + _ensure_series_column(sub, "noticia_espanol", "").map(_normalize_news_text)
        )
    return fp


def _build_pre_dedupe_fp(df: pd.DataFrame) -> pd.Series:
    out = _drop_duplicate_columns(df)
    return (
        _ensure_series_column(out, "fecha", "").map(_normalize_text)
        + "|"
        + _ensure_series_column(out, "hora", "").map(_normalize_text)
        + "|"
        + _ensure_series_column(out, "fuente", "").map(_normalize_text)
        + "|"
        + _ensure_series_column(out, "twitter_autor", "").map(_normalize_text)
        + "|"
        + _ensure_series_column(out, "activo_asociado", "").map(_normalize_text)
        + "|"
        + _ensure_series_column(out, "categoria", "").map(_normalize_text)
        + "|"
        + _ensure_series_column(out, "noticia_espanol", "").map(_normalize_news_text)
        + "|"
        + _ensure_series_column(out, "link", "").map(_normalize_text)
    )


def _dedupe_by_link_and_news_text(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=df.columns if df is not None else [])

    out = _drop_duplicate_columns(df).copy()

    if "link" not in out.columns:
        out["link"] = ""
    if "noticia_espanol" not in out.columns:
        out["noticia_espanol"] = ""

    out["link"] = _ensure_series_column(out, "link", "").str.strip()
    out["noticia_espanol"] = _ensure_series_column(out, "noticia_espanol", "").str.strip()

    out = _sort_recent_first(out)
    out["_pre_fp"] = _build_pre_dedupe_fp(out)
    out = out.drop_duplicates(subset=["_pre_fp"], keep="first")
    out = out.drop(columns=["_pre_fp"], errors="ignore")
    out = _sort_recent_first(out)
    return out.reset_index(drop=True)


# =========================================================
# FINGERPRINTS DE ETAPAS
# =========================================================
def _ensure_translation_columns(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy() if df is not None else pd.DataFrame()
    out = _drop_duplicate_columns(out)

    for col in [
        "fecha",
        "hora",
        "titulo",
        "autor",
        "fuente",
        "link",
        "descripcion_original",
        "descripcion_espanol",
        "source_origin",
    ]:
        if col not in out.columns:
            out[col] = ""
        else:
            out[col] = _ensure_series_column(out, col, "")
    return out


def _add_translation_fp(df: pd.DataFrame) -> pd.DataFrame:
    out = _ensure_translation_columns(df)
    if out.empty:
        out["_translation_fp"] = pd.Series(dtype="object")
        return out

    link_s = _ensure_series_column(out, "link", "").str.strip()
    fecha_s = _ensure_series_column(out, "fecha", "").map(_normalize_text)
    hora_s = _ensure_series_column(out, "hora", "").map(_normalize_text)
    titulo_s = _ensure_series_column(out, "titulo", "").map(_normalize_text)
    desc_s = _ensure_series_column(out, "descripcion_original", "").map(_normalize_text)
    autor_s = _ensure_series_column(out, "autor", "").map(_normalize_text)
    fuente_s = _ensure_series_column(out, "fuente", "").map(_normalize_text)

    fallback = "text::" + fecha_s + "|" + hora_s + "|" + titulo_s + "|" + desc_s + "|" + autor_s + "|" + fuente_s
    out["_translation_fp"] = fallback
    mask_link = link_s != ""
    out.loc[mask_link, "_translation_fp"] = "link::" + link_s.loc[mask_link]
    return out


def _add_classification_fp(df: pd.DataFrame) -> pd.DataFrame:
    out = _ensure_translation_columns(df)
    if out.empty:
        out["_classification_fp"] = pd.Series(dtype="object")
        return out

    link_s = _ensure_series_column(out, "link", "").str.strip()
    fecha_s = _ensure_series_column(out, "fecha", "").map(_normalize_text)
    hora_s = _ensure_series_column(out, "hora", "").map(_normalize_text)
    titulo_s = _ensure_series_column(out, "titulo", "").map(_normalize_text)
    desc_es_s = _ensure_series_column(out, "descripcion_espanol", "").map(_normalize_text)
    desc_or_s = _ensure_series_column(out, "descripcion_original", "").map(_normalize_text)
    fuente_s = _ensure_series_column(out, "fuente", "").map(_normalize_text)

    fallback = "text::" + fecha_s + "|" + hora_s + "|" + titulo_s + "|" + desc_es_s + "|" + desc_or_s + "|" + fuente_s
    out["_classification_fp"] = fallback
    mask_link = link_s != ""
    out.loc[mask_link, "_classification_fp"] = "link::" + link_s.loc[mask_link]
    return out


# =========================================================
# TRADUCCIÓN INCREMENTAL
# =========================================================
def _translate_incremental_weekly_fast(df_raw_history: pd.DataFrame, week_key: str) -> pd.DataFrame:
    df_raw = _add_translation_fp(df_raw_history)
    translated_file = _get_translated_cache_file(week_key)

    df_old_translated = _read_pickle_safe(translated_file)
    df_old_translated = _add_translation_fp(df_old_translated)

    if df_raw.empty:
        return _sort_recent_first(df_old_translated)

    old_fp_set = set(df_old_translated["_translation_fp"].tolist()) if not df_old_translated.empty else set()
    df_pending = df_raw.loc[~df_raw["_translation_fp"].isin(old_fp_set)].copy()

    _log(f"Filas raw total: {len(df_raw)}")
    _log(f"Filas traducidas cache: {len(df_old_translated)}")
    _log(f"Filas nuevas a traducir: {len(df_pending)}")

    if not df_pending.empty:
        need_translation = _ensure_series_column(df_pending, "descripcion_espanol", "").str.strip() == ""

        if need_translation.any():
            df_to_translate = df_pending.loc[need_translation].copy()

            df_translated = translate_dataframe_column(
                df=df_to_translate,
                source_col="descripcion_original",
                target_col="descripcion_espanol",
                source="auto",
                target="es",
                batch_size=TRANSLATION_BATCH_SIZE,
            )

            if "descripcion_espanol" in df_translated.columns:
                translated_series = _ensure_series_column(df_translated, "descripcion_espanol", "")
                df_pending.loc[need_translation, "descripcion_espanol"] = translated_series.values

        empty_mask = _ensure_series_column(df_pending, "descripcion_espanol", "").str.strip() == ""
        df_pending.loc[empty_mask, "descripcion_espanol"] = _ensure_series_column(
            df_pending.loc[empty_mask], "descripcion_original", ""
        ).values

    frames = [x for x in [df_pending, df_old_translated] if x is not None and not x.empty]
    if not frames:
        return pd.DataFrame()

    df_merged = pd.concat(frames, ignore_index=True)
    df_merged = _drop_duplicate_columns(df_merged)
    df_merged = df_merged.drop_duplicates(subset=["_translation_fp"], keep="first")

    raw_fp_set = set(df_raw["_translation_fp"].tolist())
    df_merged = df_merged.loc[df_merged["_translation_fp"].isin(raw_fp_set)].copy()
    df_merged = _sort_recent_first(df_merged).reset_index(drop=True)

    _write_pickle_safe(df_merged, translated_file)
    return df_merged


# =========================================================
# CLASIFICACIÓN INCREMENTAL
# =========================================================
def _normalize_classified_dataframe(df_std: pd.DataFrame) -> pd.DataFrame:
    internal_cols = [
        "fecha",
        "hora",
        "fuente",
        "twitter_autor",
        "category",
        "descripcion_espanol",
        "link",
        "primary_asset",
        "secondary_assets",
        "titulo_original",
        "autor",
        "source_origin",
        "categoria",
        "activo_relacionado",
        "activos_secundarios",
        "_classification_fp",
        "discarded",
        "discard_reason",
        "audit_bucket",
        "importance_score",
    ]

    if df_std is None or df_std.empty:
        return pd.DataFrame(columns=internal_cols)

    out = df_std.copy()
    out = _drop_duplicate_columns(out)

    column_aliases = {
        "activo_relacionado": "primary_asset",
        "divisa": "primary_asset",
        "activos_secundarios": "secondary_assets",
        "categoria": "category",
        "noticia_espanol": "descripcion_espanol",
        "descripcion_es": "descripcion_espanol",
        "titulo": "titulo_original",
    }

    for old_col, new_col in column_aliases.items():
        if old_col in out.columns and new_col not in out.columns:
            out[new_col] = _ensure_series_column(out, old_col, "")

    if "twitter_autor" not in out.columns:
        if "autor" in out.columns:
            out["twitter_autor"] = _ensure_series_column(out, "autor", "")
        else:
            out["twitter_autor"] = ""

    required_defaults = {
        "fecha": "",
        "hora": "",
        "fuente": "Twitter",
        "twitter_autor": "",
        "category": "",
        "descripcion_espanol": "",
        "link": "",
        "primary_asset": "",
        "secondary_assets": "",
        "titulo_original": "",
        "autor": "",
        "source_origin": "",
        "_classification_fp": "",
        "discarded": False,
        "discard_reason": "",
        "audit_bucket": "",
        "importance_score": 0,
    }

    for col, default in required_defaults.items():
        if col not in out.columns:
            out[col] = default
        else:
            if col == "discarded":
                out[col] = out[col].fillna(False)
            elif col == "importance_score":
                out[col] = pd.to_numeric(out[col], errors="coerce").fillna(0)
            else:
                out[col] = _ensure_series_column(out, col, default)

    secondary_norm: List[str] = []
    for value in _ensure_series_column(out, "secondary_assets", "").tolist():
        assets = _split_secondary_assets(value)
        secondary_norm.append(",".join(assets))
    out["secondary_assets"] = secondary_norm

    out["categoria"] = _ensure_series_column(out, "category", "").str.strip()
    out["activo_relacionado"] = _ensure_series_column(out, "primary_asset", "").str.strip()
    out["activos_secundarios"] = _ensure_series_column(out, "secondary_assets", "").str.strip()

    for col in internal_cols:
        if col not in out.columns:
            out[col] = ""

    return out[internal_cols].copy()


def _classify_one_record(row: Dict[str, Any]) -> Dict[str, Any]:
    fecha = _safe_str(row.get("fecha"))
    hora = _safe_str(row.get("hora"))
    titulo = _safe_str(row.get("titulo"))
    autor = _safe_str(row.get("autor"))
    fuente = _safe_str(row.get("fuente")) or "Twitter"
    source_origin = _safe_str(row.get("source_origin"))
    descripcion_original = _safe_str(row.get("descripcion_original"))
    descripcion_espanol = _safe_str(row.get("descripcion_espanol"))
    link = _safe_str(row.get("link"))
    fp = _safe_str(row.get("_classification_fp"))

    texto_para_clasificar = descripcion_espanol or descripcion_original

    result = classify_text(
        title=titulo,
        description=texto_para_clasificar,
        author=autor,
        source_origin=source_origin,
        link=link,
        fecha=fecha,
        hora=hora,
    )

    return {
        "fecha": fecha,
        "hora": hora,
        "fuente": fuente,
        "twitter_autor": autor,
        "category": _safe_str(result.get("category")),
        "descripcion_espanol": descripcion_espanol or descripcion_original,
        "link": link,
        "primary_asset": _safe_str(result.get("primary_asset")),
        "secondary_assets": ",".join(result.get("secondary_assets", []) or []),
        "titulo_original": titulo,
        "autor": autor,
        "source_origin": source_origin,
        "_classification_fp": fp,
        "discarded": bool(result.get("discarded", False)),
        "discard_reason": _safe_str(result.get("discard_reason")),
        "audit_bucket": _safe_str(result.get("audit_bucket")),
        "importance_score": result.get("importance_score", 0) or 0,
    }


def _classify_rows_with_market_config(df_pending: pd.DataFrame) -> pd.DataFrame:
    if df_pending is None or df_pending.empty:
        return pd.DataFrame()

    records = df_pending.to_dict(orient="records")

    if len(records) == 1:
        out_rows = [_classify_one_record(records[0])]
    else:
        workers = min(CLASSIFY_MAX_WORKERS, max(2, len(records)))
        with ThreadPoolExecutor(max_workers=workers) as ex:
            out_rows = list(ex.map(_classify_one_record, records, chunksize=64))

    df_out = pd.DataFrame(out_rows)
    return _normalize_classified_dataframe(df_out)


def _classify_incremental_weekly_fast(df_translated_history: pd.DataFrame, week_key: str) -> pd.DataFrame:
    df_translated = _add_classification_fp(df_translated_history)
    classified_file = _get_classified_cache_file(week_key)

    df_old_classified = _read_pickle_safe(classified_file)
    df_old_classified = _normalize_classified_dataframe(df_old_classified)

    if df_translated.empty:
        return _sort_recent_first(df_old_classified)

    old_fp_set = set(df_old_classified["_classification_fp"].tolist()) if not df_old_classified.empty else set()
    df_pending = df_translated.loc[~df_translated["_classification_fp"].isin(old_fp_set)].copy()

    _log(f"Filas traducidas total: {len(df_translated)}")
    _log(f"Filas clasificadas cache: {len(df_old_classified)}")
    _log(f"Filas nuevas a clasificar: {len(df_pending)}")

    df_new_classified = _classify_rows_with_market_config(df_pending)

    frames = [x for x in [df_new_classified, df_old_classified] if x is not None and not x.empty]
    if not frames:
        return pd.DataFrame(columns=df_old_classified.columns if not df_old_classified.empty else [])

    df_merged = pd.concat(frames, ignore_index=True)
    df_merged = _drop_duplicate_columns(df_merged)
    df_merged = df_merged.drop_duplicates(subset=["_classification_fp"], keep="first")

    translated_fp_set = set(df_translated["_classification_fp"].tolist())
    df_merged = df_merged.loc[df_merged["_classification_fp"].isin(translated_fp_set)].copy()
    df_merged = _sort_recent_first(df_merged).reset_index(drop=True)

    _write_pickle_safe(df_merged, classified_file)
    return df_merged


# =========================================================
# SIMILITUD POR BLOQUES
# =========================================================
def _prepare_similarity_blocks(df: pd.DataFrame) -> Tuple[List[pd.DataFrame], List[pd.DataFrame]]:
    if df is None or df.empty:
        return [], []

    out = _sort_recent_first(df)
    out["_fecha_bloque"] = pd.to_datetime(out["_dt"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
    out["_activo_bloque"] = _ensure_series_column(out, "activo_asociado", "").str.upper().str.strip()
    out["_categoria_bloque"] = _ensure_series_column(out, "categoria", "").str.lower().str.strip()

    small_or_single: List[pd.DataFrame] = []
    similarity_blocks: List[pd.DataFrame] = []

    grouped = out.groupby(
        ["_activo_bloque", "_categoria_bloque", "_fecha_bloque"],
        dropna=False,
        sort=False,
    )

    for _, g in grouped:
        if g.empty:
            continue
        if len(g) < SIMILARITY_BLOCK_MIN_SIZE:
            small_or_single.append(g)
            continue
        if len(g) > SIMILARITY_BLOCK_MAX_SIZE:
            g = _sort_recent_first(g)
            for start in range(0, len(g), SIMILARITY_BLOCK_MAX_SIZE):
                part = g.iloc[start:start + SIMILARITY_BLOCK_MAX_SIZE].copy()
                if len(part) < SIMILARITY_BLOCK_MIN_SIZE:
                    small_or_single.append(part)
                else:
                    similarity_blocks.append(part)
        else:
            similarity_blocks.append(g)

    return small_or_single, similarity_blocks


def _run_similarity_on_block(df_block: pd.DataFrame) -> pd.DataFrame:
    if df_block is None or df_block.empty:
        return pd.DataFrame()
    if len(df_block) < SIMILARITY_BLOCK_MIN_SIZE:
        return df_block.copy()

    records = df_block.to_dict(orient="records")
    records = dedupe_classified_items_with_similarity(records, threshold=0.60)
    if not records:
        return pd.DataFrame(columns=df_block.columns)
    return pd.DataFrame(records)


def _dedupe_similarity_by_blocks(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=df.columns if df is not None else [])

    out = _drop_duplicate_columns(df)
    out = _sort_recent_first(out)

    small_or_single, similarity_blocks = _prepare_similarity_blocks(out)

    results: List[pd.DataFrame] = []

    if small_or_single:
        results.extend([g.copy() for g in small_or_single])

    if similarity_blocks:
        workers = min(SIMILARITY_MAX_WORKERS, max(2, len(similarity_blocks)))
        if len(similarity_blocks) == 1:
            results.append(_run_similarity_on_block(similarity_blocks[0]))
        else:
            with ThreadPoolExecutor(max_workers=workers) as ex:
                results.extend(list(ex.map(_run_similarity_on_block, similarity_blocks, chunksize=1)))

    if not results:
        return pd.DataFrame(columns=out.columns)

    result = pd.concat(results, ignore_index=True)
    result = _sort_recent_first(result)
    result = result.drop(
        columns=["_fecha_bloque", "_activo_bloque", "_categoria_bloque"],
        errors="ignore",
    )
    return result.reset_index(drop=True)


# =========================================================
# HOJA MAESTRA
# =========================================================
def _prepare_master_output(df_std: pd.DataFrame) -> pd.DataFrame:
    if df_std is None or df_std.empty:
        return pd.DataFrame(columns=_base_output_columns())

    out = _normalize_classified_dataframe(df_std)
    out = _drop_duplicate_columns(out)
    out = out.loc[out["discarded"] != True].copy()

    if out.empty:
        return pd.DataFrame(columns=_base_output_columns())

    final_df = pd.DataFrame(index=out.index)
    final_df["fecha"] = _ensure_series_column(out, "fecha", "").str.strip()
    final_df["hora"] = _ensure_series_column(out, "hora", "").str.strip()
    final_df["fuente"] = "Twitter"
    final_df["twitter_autor"] = _ensure_series_column(out, "twitter_autor", "").str.strip()
    final_df["activo_asociado"] = _ensure_series_column(out, "primary_asset", "").str.strip()
    final_df["categoria"] = _ensure_series_column(out, "category", "").str.strip()
    final_df["noticia_espanol"] = _ensure_series_column(out, "descripcion_espanol", "").str.strip()
    final_df["link"] = _ensure_series_column(out, "link", "").str.strip()
    final_df["source_origin"] = _ensure_series_column(out, "source_origin", "").str.strip()
    final_df["author"] = _ensure_series_column(out, "twitter_autor", "").str.strip()
    final_df["importance_score"] = pd.to_numeric(
        _ensure_series_column(out, "importance_score", "0"), errors="coerce"
    ).fillna(0)

    final_df = _dedupe_by_link_and_news_text(final_df)

    if APPLY_SIMILARITY_DEDUP_MASTER and len(final_df) <= SIMILARITY_DEDUP_MAX_ROWS_MASTER:
        final_df = _dedupe_similarity_by_blocks(final_df)

    if final_df.empty:
        return pd.DataFrame(columns=_base_output_columns())

    final_df = _sort_recent_first(final_df)
    final_df["_fingerprint"] = _build_fingerprints_fast(final_df)
    final_df = final_df.drop_duplicates(subset=["_fingerprint"], keep="first").reset_index(drop=True)
    final_df = _sort_recent_first(final_df)

    drop_cols = ["_fingerprint", "_dt", "source_origin", "author", "importance_score"]
    final_df = final_df.drop(columns=[c for c in drop_cols if c in final_df.columns], errors="ignore")
    final_df = final_df[_base_output_columns()].copy()
    return final_df.reset_index(drop=True)


# =========================================================
# AUDITORÍA
# =========================================================
def _prepare_audit_output(df_std: pd.DataFrame) -> pd.DataFrame:
    if df_std is None or df_std.empty:
        return pd.DataFrame(columns=AUDIT_COLUMNS)

    out = _normalize_classified_dataframe(df_std)
    out = _drop_duplicate_columns(out)
    out = out.loc[out["discarded"] == True].copy()

    if out.empty:
        return pd.DataFrame(columns=AUDIT_COLUMNS)

    audit_df = pd.DataFrame(index=out.index)
    audit_df["fecha"] = _ensure_series_column(out, "fecha", "").str.strip()
    audit_df["hora"] = _ensure_series_column(out, "hora", "").str.strip()
    audit_df["fuente"] = "Twitter"
    audit_df["twitter_autor"] = _ensure_series_column(out, "twitter_autor", "").str.strip()
    audit_df["titulo_original"] = _ensure_series_column(out, "titulo_original", "").str.strip()
    audit_df["noticia_espanol"] = _ensure_series_column(out, "descripcion_espanol", "").str.strip()
    audit_df["activo_asociado"] = _ensure_series_column(out, "primary_asset", "").str.strip()
    audit_df["categoria"] = _ensure_series_column(out, "category", "").str.strip()
    audit_df["discard_reason"] = _ensure_series_column(out, "discard_reason", "").str.strip()
    audit_df["audit_bucket"] = _ensure_series_column(out, "audit_bucket", "").str.strip()
    audit_df["importance_score"] = pd.to_numeric(
        _ensure_series_column(out, "importance_score", "0"), errors="coerce"
    ).fillna(0)
    audit_df["link"] = _ensure_series_column(out, "link", "").str.strip()

    audit_df = _sort_recent_first(audit_df)
    audit_df = audit_df.drop(columns=["_dt"], errors="ignore")
    return audit_df[AUDIT_COLUMNS].reset_index(drop=True)


# =========================================================
# RESUMEN
# =========================================================
def _prepare_summary_output(
    df_classified_history: pd.DataFrame,
    df_master: pd.DataFrame,
    audit_df: pd.DataFrame,
) -> pd.DataFrame:
    total_hist = 0 if df_classified_history is None else len(df_classified_history)
    total_master = 0 if df_master is None else len(df_master)
    total_audit = 0 if audit_df is None else len(audit_df)

    rows: List[Dict[str, Any]] = [
        {"metrica": "filas_historico_clasificado", "valor": total_hist},
        {"metrica": "filas_master_final", "valor": total_master},
        {"metrica": "filas_auditoria", "valor": total_audit},
    ]

    if df_classified_history is not None and not df_classified_history.empty:
        tmp = _normalize_classified_dataframe(df_classified_history)

        if "discard_reason" in tmp.columns:
            counts_reason = (
                tmp.loc[tmp["discarded"] == True, "discard_reason"]
                .fillna("")
                .astype(str)
                .value_counts()
                .to_dict()
            )
            for k, v in counts_reason.items():
                rows.append({"metrica": f"descartado::{k}", "valor": int(v)})

        if "primary_asset" in tmp.columns:
            counts_asset = (
                tmp.loc[tmp["discarded"] != True, "primary_asset"]
                .fillna("")
                .astype(str)
                .value_counts()
                .to_dict()
            )
            for k, v in counts_asset.items():
                rows.append({"metrica": f"clasificado::{k or 'VACIO'}", "valor": int(v)})

        if "category" in tmp.columns:
            counts_cat = (
                tmp.loc[tmp["discarded"] != True, "category"]
                .fillna("")
                .astype(str)
                .value_counts()
                .to_dict()
            )
            for k, v in counts_cat.items():
                rows.append({"metrica": f"categoria::{k or 'VACIA'}", "valor": int(v)})

    return pd.DataFrame(rows)


# =========================================================
# SEGMENTACIÓN
# =========================================================
def _normalize_asset_code(asset: str) -> str:
    asset_n = _safe_str(asset).strip().upper()
    if asset_n in {"GEOPOLÍTICA", "GEOPOLITICA"}:
        return "GEOPOLITICA"
    return asset_n


def _should_force_geo_sheet(row: Dict[str, Any]) -> bool:
    primary_asset = _normalize_asset_code(row.get("primary_asset"))
    category = _normalize_text(row.get("category"))

    if primary_asset == "GEOPOLITICA":
        return True
    if not primary_asset and category == "geopolitica":
        return True
    return False


def _should_force_clp_sheet(row: Dict[str, Any]) -> bool:
    primary_asset = _normalize_asset_code(row.get("primary_asset"))
    category = _normalize_text(row.get("category"))
    titulo = _normalize_text(row.get("titulo_original"))
    noticia = _normalize_news_text(row.get("descripcion_espanol"))
    autor = _normalize_text(row.get("twitter_autor") or row.get("autor"))

    if primary_asset == "CLP":
        return True

    chile_signals = [
        "chile", "chileno", "clp", "peso chileno", "banco central de chile",
        "hacienda", "mario marcel", "rosanna costa", "boric", "kast",
        "congreso", "eleccion", "elecciones", "presidencial", "constitucional"
    ]

    hay_senal_chile = any(x in titulo or x in noticia or x in autor for x in chile_signals)
    es_categoria_politica = category in {
        "gobierno", "geopolitica", "declaracion",
        "datoeconomico", "extraoficial", "politica_local"
    }

    return hay_senal_chile and es_categoria_politica


def _should_force_pen_sheet(row: Dict[str, Any]) -> bool:
    primary_asset = _normalize_asset_code(row.get("primary_asset"))
    category = _normalize_text(row.get("category"))
    titulo = _normalize_text(row.get("titulo_original"))
    noticia = _normalize_news_text(row.get("descripcion_espanol"))
    autor = _normalize_text(row.get("twitter_autor") or row.get("autor"))

    if primary_asset == "PEN":
        return True

    peru_signals = [
        "peru", "perú", "pen", "sol peruano", "nuevo sol",
        "bcrp", "banco central de reserva del peru", "banco central de reserva del perú",
        "mef peru", "ministerio de economia y finanzas", "ministerio de economía y finanzas",
        "lima", "congreso peru", "congreso del peru", "congreso del perú",
        "dina boluarte", "boluarte", "gestion", "gestión"
    ]

    hay_senal_peru = any(x in titulo or x in noticia or x in autor for x in peru_signals)
    es_categoria_politica = category in {
        "gobierno", "geopolitica", "declaracion",
        "datoeconomico", "extraoficial", "politica_local"
    }

    return hay_senal_peru and es_categoria_politica


def _should_force_uyu_sheet(row: Dict[str, Any]) -> bool:
    primary_asset = _normalize_asset_code(row.get("primary_asset"))
    category = _normalize_text(row.get("category"))
    titulo = _normalize_text(row.get("titulo_original"))
    noticia = _normalize_news_text(row.get("descripcion_espanol"))
    autor = _normalize_text(row.get("twitter_autor") or row.get("autor"))

    if primary_asset == "UYU":
        return True

    uruguay_signals = [
        "uruguay", "uruguayo", "uyu", "peso uruguayo", "moneda uruguaya",
        "bcu", "banco central del uruguay",
        "mef uruguay", "ministerio de economia y finanzas", "ministerio de economía y finanzas",
        "montevideo", "presidencia uruguay", "presidencia uy",
        "el observador", "el pais uruguay", "el país uruguay"
    ]

    hay_senal_uruguay = any(x in titulo or x in noticia or x in autor for x in uruguay_signals)
    es_categoria_politica = category in {
        "gobierno", "geopolitica", "declaracion",
        "datoeconomico", "extraoficial", "politica_local"
    }

    return hay_senal_uruguay and es_categoria_politica


def _infer_sheet_assets_from_record(row: Dict[str, Any]) -> Set[str]:
    assets: Set[str] = set()

    primary_asset = _normalize_asset_code(row.get("primary_asset"))
    secondary_assets = [_normalize_asset_code(x) for x in _split_secondary_assets(row.get("secondary_assets"))]

    if primary_asset:
        assets.add(primary_asset)

    if ALLOW_SECONDARY_SHEETS and secondary_assets:
        for sec in secondary_assets:
            if sec and sec != primary_asset:
                assets.add(sec)

    if _should_force_geo_sheet(row):
        assets.add("GEOPOLITICA")

    if _should_force_clp_sheet(row):
        assets.add("CLP")

    if _should_force_pen_sheet(row):
        assets.add("PEN")

    if _should_force_uyu_sheet(row):
        assets.add("UYU")

    if not assets and KEEP_UNCLASSIFIED:
        assets.add("SIN_CLASIFICAR")

    return assets


def _prepare_segment_record(row: Dict[str, Any], sheet_asset: str) -> Dict[str, Any]:
    return {
        "fecha": _safe_str(row.get("fecha")),
        "hora": _safe_str(row.get("hora")),
        "fuente": "Twitter",
        "twitter_autor": _safe_str(row.get("twitter_autor") or row.get("autor")),
        "activo_asociado": _normalize_asset_code(sheet_asset),
        "categoria": _safe_str(row.get("category")),
        "noticia_espanol": _safe_str(row.get("descripcion_espanol")),
        "link": _safe_str(row.get("link")),
        "source_origin": _safe_str(row.get("source_origin")),
        "author": _safe_str(row.get("twitter_autor") or row.get("autor")),
        "importance_score": row.get("importance_score", 0) or 0,
    }


def _dedupe_segment_table(df_asset: pd.DataFrame) -> pd.DataFrame:
    if df_asset is None or df_asset.empty:
        return pd.DataFrame(columns=df_asset.columns if df_asset is not None else [])

    out = _drop_duplicate_columns(df_asset)
    out = _dedupe_by_link_and_news_text(out)

    if APPLY_SIMILARITY_DEDUP_SEGMENTS and SIMILARITY_DEDUP_MAX_ROWS_SEGMENT > 0 and len(out) <= SIMILARITY_DEDUP_MAX_ROWS_SEGMENT:
        out = _dedupe_similarity_by_blocks(out)

    out = _sort_recent_first(out)
    out["_fingerprint"] = _build_fingerprints_fast(out)
    out = out.drop_duplicates(subset=["_fingerprint"], keep="first")
    out = out.drop(columns=["_fingerprint", "_dt"], errors="ignore")
    return out.reset_index(drop=True)


def _build_segmented_tables(df_std: pd.DataFrame) -> Dict[str, pd.DataFrame]:
    tables: Dict[str, List[Dict[str, Any]]] = {k: [] for k in ASSET_SHEET_ORDER}

    if df_std is None or df_std.empty:
        return {
            SHEET_DISPLAY_MAP[k]: pd.DataFrame(columns=_base_output_columns())
            for k in ASSET_SHEET_ORDER
        }

    out = _normalize_classified_dataframe(df_std)
    out = out.loc[out["discarded"] != True].copy()
    out["link"] = _ensure_series_column(out, "link", "").str.strip()

    records = out.to_dict(orient="records")

    for row in records:
        row_assets = _infer_sheet_assets_from_record(row)

        for asset in row_assets:
            if asset not in tables:
                tables[asset] = []

            row_data = _prepare_segment_record(row, sheet_asset=asset)
            tables[asset].append(row_data)

    result: Dict[str, pd.DataFrame] = {}

    for asset_code in ASSET_SHEET_ORDER:
        rows = tables.get(asset_code, [])
        df_asset = pd.DataFrame(rows)

        if df_asset.empty:
            result[SHEET_DISPLAY_MAP[asset_code]] = pd.DataFrame(columns=_base_output_columns())
            continue

        df_asset = _drop_duplicate_columns(df_asset)
        df_asset = _dedupe_segment_table(df_asset)
        df_asset = _sort_recent_first(df_asset)

        for extra_col in ["importance_score", "source_origin", "author", "_dt"]:
            if extra_col in df_asset.columns:
                df_asset = df_asset.drop(columns=[extra_col], errors="ignore")

        df_asset = df_asset[_base_output_columns()]
        result[SHEET_DISPLAY_MAP[asset_code]] = df_asset.reset_index(drop=True)

    return result


# =========================================================
# EXPORT EXCEL
# =========================================================
def _auto_fit_excel_columns(writer, sheet_name: str, df: pd.DataFrame, min_width: int = 12, max_width: int = 90) -> None:
    workbook = writer.book
    worksheet = writer.sheets[sheet_name]

    header_format = workbook.add_format({
        "bold": True,
        "text_wrap": True,
        "valign": "top",
        "border": 1,
        "bg_color": "#D9EAF7",
    })

    body_format = workbook.add_format({
        "text_wrap": True,
        "valign": "top",
        "border": 1,
    })

    if df is None:
        df = pd.DataFrame()

    df_safe = _drop_duplicate_columns(df)

    for col_idx, col_name in enumerate(df_safe.columns):
        max_len = len(str(col_name))

        if not df_safe.empty:
            col_data = df_safe.iloc[:, col_idx]
            if isinstance(col_data, pd.DataFrame):
                col_data = col_data.iloc[:, 0]

            series_as_str = col_data.fillna("").astype(str)
            col_max_len = int(series_as_str.map(len).max()) if not series_as_str.empty else 0
            max_len = max(max_len, col_max_len)

        width = max(min_width, min(max_len + 2, max_width))
        worksheet.set_column(col_idx, col_idx, width, body_format)
        worksheet.write(0, col_idx, col_name, header_format)

    worksheet.freeze_panes(1, 0)
    worksheet.autofilter(0, 0, max(len(df_safe), 1), max(len(df_safe.columns) - 1, 0))


def _export_excel_with_segments(
    df_master: pd.DataFrame,
    segmented_tables: Dict[str, pd.DataFrame],
    audit_df: pd.DataFrame,
    summary_df: pd.DataFrame,
    output_path: Path,
) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)

    df_master = _drop_duplicate_columns(df_master)

    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        df_master.to_excel(writer, sheet_name=FINAL_SHEET_NAME[:31], index=False)
        _auto_fit_excel_columns(writer, FINAL_SHEET_NAME[:31], df_master)

        for asset_code in ASSET_SHEET_ORDER:
            sheet_name = SHEET_DISPLAY_MAP[asset_code][:31]
            df_sheet = segmented_tables.get(sheet_name, pd.DataFrame(columns=_base_output_columns()))
            df_sheet = _drop_duplicate_columns(df_sheet)
            df_sheet.to_excel(writer, sheet_name=sheet_name, index=False)
            _auto_fit_excel_columns(writer, sheet_name, df_sheet)

        audit_df = _drop_duplicate_columns(audit_df)
        audit_df.to_excel(writer, sheet_name=AUDIT_SHEET_NAME[:31], index=False)
        _auto_fit_excel_columns(writer, AUDIT_SHEET_NAME[:31], audit_df)

        summary_df = _drop_duplicate_columns(summary_df)
        summary_df.to_excel(writer, sheet_name=SUMMARY_SHEET_NAME[:31], index=False)
        _auto_fit_excel_columns(writer, SUMMARY_SHEET_NAME[:31], summary_df)

    return output_path


# =========================================================
# PIPELINE PRINCIPAL
# =========================================================
def build_weekly_twitter_report() -> Dict[str, Any]:
    t0_total = time.perf_counter()

    t0 = _stage("ETAPA 1 — RAW RUNNER")
    raw_result = run_all_sources()
    _stage_done(
        t0,
        extra=(
            f"week_key={raw_result.get('week_key', '')} | "
            f"rows_history_total={raw_result.get('rows_history_total', 0)} | "
            f"history={raw_result.get('combined_history_file', '')}"
        )
    )

    combined_history_file = raw_result.get("combined_history_file", "")
    week_key = _safe_str(raw_result.get("week_key")) or get_current_week_key()

    t0 = _stage("ETAPA 2 — LEER HISTÓRICO RAW")
    df_raw_history = _read_history_fast(combined_history_file)
    _stage_done(t0, extra=f"filas={len(df_raw_history)}")

    output_file = OUT_DIR / FINAL_OUTPUT_FILENAME

    if df_raw_history.empty:
        _log("⚠️ Histórico RAW vacío. Se exportará archivo vacío.")

        df_master = pd.DataFrame(columns=_base_output_columns())
        segmented_tables = {
            SHEET_DISPLAY_MAP[k]: pd.DataFrame(columns=_base_output_columns())
            for k in ASSET_SHEET_ORDER
        }
        audit_df = pd.DataFrame(columns=AUDIT_COLUMNS)
        summary_df = pd.DataFrame([{"metrica": "sin_datos", "valor": 1}])

        t0 = _stage("ETAPA 3 — EXPORTAR EXCEL VACÍO")
        _export_excel_with_segments(df_master, segmented_tables, audit_df, summary_df, output_file)
        _stage_done(t0, extra=str(output_file))

        return {
            "week_key": week_key,
            "rows_raw_history": 0,
            "rows_translated_history": 0,
            "rows_classified_history": 0,
            "rows_master": 0,
            "rows_audit": 0,
            "raw_history_file": combined_history_file,
            "translated_cache_file": str(_get_translated_cache_file(week_key)),
            "classified_cache_file": str(_get_classified_cache_file(week_key)),
            "output_file": str(output_file),
        }

    t0 = _stage("ETAPA 3 — TRADUCCIÓN INCREMENTAL FAST")
    df_translated_history = _translate_incremental_weekly_fast(df_raw_history, week_key)
    _stage_done(t0, extra=f"filas_traducidas={len(df_translated_history)}")

    t0 = _stage("ETAPA 4 — CLASIFICACIÓN INCREMENTAL FAST")
    df_classified_history = _classify_incremental_weekly_fast(df_translated_history, week_key)
    _stage_done(t0, extra=f"filas_clasificadas={len(df_classified_history)}")

    t0 = _stage("ETAPA 5 — HOJA MAESTRA")
    df_master = _prepare_master_output(df_classified_history)
    _stage_done(t0, extra=f"filas_master={len(df_master)}")

    t0 = _stage("ETAPA 6 — AUDITORÍA")
    audit_df = _prepare_audit_output(df_classified_history)
    _stage_done(t0, extra=f"filas_auditoria={len(audit_df)}")

    t0 = _stage("ETAPA 7 — SEGMENTACIÓN")
    segmented_tables = _build_segmented_tables(df_classified_history)
    _stage_done(t0, extra=f"hojas={len(segmented_tables)}")

    t0 = _stage("ETAPA 8 — RESUMEN")
    summary_df = _prepare_summary_output(df_classified_history, df_master, audit_df)
    _stage_done(t0, extra=f"filas_resumen={len(summary_df)}")

    t0 = _stage("ETAPA 9 — EXPORTAR EXCEL FINAL")
    _export_excel_with_segments(df_master, segmented_tables, audit_df, summary_df, output_file)
    _stage_done(t0, extra=str(output_file))

    total_elapsed = time.perf_counter() - t0_total
    _log("")
    _log(f"TIEMPO TOTAL: {total_elapsed:.2f}s")

    return {
        "week_key": week_key,
        "rows_raw_history": len(df_raw_history),
        "rows_translated_history": len(df_translated_history),
        "rows_classified_history": len(df_classified_history),
        "rows_master": len(df_master),
        "rows_audit": len(audit_df),
        "raw_history_file": combined_history_file,
        "translated_cache_file": str(_get_translated_cache_file(week_key)),
        "classified_cache_file": str(_get_classified_cache_file(week_key)),
        "output_file": str(output_file),
    }


# =========================================================
# API
# =========================================================
def api_health() -> Dict[str, Any]:
    return {
        "module": "runner_twitter_export_final_unico_fast_market_config",
        "status": "ok",
        "project_root": str(PROJECT_ROOT),
        "output_dir": str(OUT_DIR),
        "cache_dir": str(CACHE_DIR),
        "current_week_key": get_current_week_key(),
        "final_output_filename": FINAL_OUTPUT_FILENAME,
        "final_columns": _base_output_columns(),
        "sheets": [FINAL_SHEET_NAME] + [SHEET_DISPLAY_MAP[k] for k in ASSET_SHEET_ORDER] + [AUDIT_SHEET_NAME, SUMMARY_SHEET_NAME],
        "classify_workers": CLASSIFY_MAX_WORKERS,
        "similarity_workers": SIMILARITY_MAX_WORKERS,
        "similarity_block_max_size": SIMILARITY_BLOCK_MAX_SIZE,
    }


def api_run() -> Dict[str, Any]:
    return build_weekly_twitter_report()


# =========================================================
# MAIN
# =========================================================
if __name__ == "__main__":
    print("=======================================", flush=True)
    print("RUNNER TWITTER EXPORT FINAL FAST", flush=True)
    print("=======================================", flush=True)
    print(api_health(), flush=True)
    print("", flush=True)

    result = api_run()

    print("=== RESULTADO ===", flush=True)
    print(f"Semana: {result['week_key']}", flush=True)
    print(f"Filas histórico raw: {result['rows_raw_history']}", flush=True)
    print(f"Filas histórico traducido: {result['rows_translated_history']}", flush=True)
    print(f"Filas histórico clasificado: {result['rows_classified_history']}", flush=True)
    print(f"Filas hoja maestra: {result['rows_master']}", flush=True)
    print(f"Filas auditoría: {result['rows_audit']}", flush=True)
    print(f"Archivo raw histórico: {result['raw_history_file']}", flush=True)
    print(f"Cache traducido: {result['translated_cache_file']}", flush=True)
    print(f"Cache clasificado: {result['classified_cache_file']}", flush=True)
    print(f"Archivo final: {result['output_file']}", flush=True)