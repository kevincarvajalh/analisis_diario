# -*- coding: utf-8 -*-
"""
MÓDULO — SALIDA DE DATOS ESTÁNDAR (ADAPTADO A MARKET CONFIG NUEVO)
------------------------------------------------------------------
"""

from __future__ import annotations

from pathlib import Path
from typing import Dict, List, Any, Iterable, Optional

import json
import pandas as pd


# =========================================================
# IMPORTS MARKET CONFIG
# =========================================================
try:
    from configuraciones.market_config import (
        classify_text,
        get_group_for_asset,
        EXPORT_DEFAULTS,
    )
except ImportError:
    from .market_config import (
        classify_text,
        get_group_for_asset,
        EXPORT_DEFAULTS,
    )


# =========================================================
# MAPAS LOCALES DE HOJAS
# =========================================================
GOOGLE_SHEET_MAP: Dict[str, str] = {
    "USD": "Google_USD",
    "EUR": "Google_EUR",
    "GBP": "Google_GBP",
    "AUD": "Google_AUD",
    "NZD": "Google_NZD",
    "CAD": "Google_CAD",
    "JPY": "Google_JPY",
    "CHF": "Google_CHF",
    "CLP": "Google_CLP",
    "MXN": "Google_MXN",
    "WTI": "Google_WTI",
    "XAUUSD": "Google_XAUUSD",
    "XAGUSD": "Google_XAGUSD",
    "XCUUSD": "Google_XCUUSD",
    "XPDUSD": "Google_XPDUSD",
    "BTCUSD": "Google_BTCUSD",
    "ETHUSD": "Google_ETHUSD",
    "XRPUSD": "Google_XRPUSD",
    "LTCUSD": "Google_LTCUSD",
    "AAPL": "Google_AAPL",
    "MSFT": "Google_MSFT",
    "NVDA": "Google_NVDA",
    "GOOGL": "Google_GOOGL",
    "AMZN": "Google_AMZN",
    "META": "Google_META",
    "TSLA": "Google_TSLA",
    "PLTR": "Google_PLTR",
    "SMCI": "Google_SMCI",
    "IONQ": "Google_IONQ",
    "SOUN": "Google_SOUN",
    "RGTI": "Google_RGTI",
    "QBTS": "Google_QBTS",
    "RKLB": "Google_RKLB",
    "INDICES": "Google_Indices",
    "GEOPOLÍTICA": "Google_Geopolitica",
}

CONSOLIDATED_SHEET_MAP: Dict[str, str] = {
    "WTI": "WTI_Total",
    "XAUUSD": "XAUUSD_Total",
    "XAGUSD": "XAGUSD_Total",
    "XCUUSD": "XCUUSD_Total",
    "XPDUSD": "XPDUSD_Total",
    "BTCUSD": "BTCUSD_Total",
    "ETHUSD": "ETHUSD_Total",
    "XRPUSD": "XRPUSD_Total",
    "LTCUSD": "LTCUSD_Total",
    "AAPL": "AAPL_Total",
    "MSFT": "MSFT_Total",
    "NVDA": "NVDA_Total",
    "GOOGL": "GOOGL_Total",
    "AMZN": "AMZN_Total",
    "META": "META_Total",
    "TSLA": "TSLA_Total",
    "PLTR": "PLTR_Total",
    "SMCI": "SMCI_Total",
    "IONQ": "IONQ_Total",
    "SOUN": "SOUN_Total",
    "RGTI": "RGTI_Total",
    "QBTS": "QBTS_Total",
    "RKLB": "RKLB_Total",
    "CLP": "CLP_Total",
    "MXN": "MXN_Total",
    "INDICES": "Indices_Total",
    "GEOPOLÍTICA": "Geo_Total",
}

FX_SHEET_MAP: Dict[str, str] = {
    "USD": "FX_USD",
    "EUR": "FX_EUR",
    "GBP": "FX_GBP",
    "AUD": "FX_AUD",
    "NZD": "FX_NZD",
    "CAD": "FX_CAD",
    "JPY": "FX_JPY",
    "CHF": "FX_CHF",
}


# =========================================================
# COLUMNAS OFICIALES
# =========================================================
STANDARD_COLUMNS = [
    "fecha",
    "hora",
    "titulo",
    "autor",
    "fuente",
    "source_origin",
    "source_mentioned",
    "activo_relacionado",
    "activos_secundarios",
    "grupo_activo",
    "categoria",
    "entidades_detectadas",
    "descripcion",
    "descripcion_espanol",
    "link",
    "importance_score",
    "asset_scores",
    "category_scores",
]


def empty_dataframe() -> pd.DataFrame:
    return pd.DataFrame(columns=STANDARD_COLUMNS)


def _safe_str(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _safe_json(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    try:
        return json.dumps(value, ensure_ascii=False)
    except Exception:
        return str(value)


def _join_entities(entities: List[Dict[str, Any]]) -> str:
    if not entities:
        return ""
    names = []
    for e in entities:
        name = e.get("display_name") or e.get("entity_code") or ""
        if name:
            names.append(str(name))
    return ", ".join(names)


def _join_secondary_assets(assets: Any) -> str:
    if assets is None:
        return ""
    if isinstance(assets, list):
        return ", ".join(str(x) for x in assets if str(x).strip())
    if isinstance(assets, str):
        return assets.strip()
    return str(assets).strip()


def _get_first_non_empty(item: Dict[str, Any], candidates: List[str]) -> str:
    for key in candidates:
        value = item.get(key)
        if value is not None and str(value).strip():
            return str(value).strip()
    return ""


def _normalize_input_item(item: Dict[str, Any]) -> Dict[str, Any]:
    return {
        "fecha": _get_first_non_empty(item, ["fecha", "date", "published_date"]),
        "hora": _get_first_non_empty(item, ["hora", "time", "published_time"]),
        "titulo": _get_first_non_empty(item, ["titulo", "title", "headline"]),
        "autor": _get_first_non_empty(item, ["autor", "author"]),
        "fuente": _get_first_non_empty(item, ["fuente", "source", "feed"]),
        "source_origin": _get_first_non_empty(item, ["source_origin", "fuente", "source", "feed"]),
        "descripcion": _get_first_non_empty(item, ["descripcion", "description", "summary", "snippet", "descripcion_original"]),
        "descripcion_espanol": _get_first_non_empty(item, ["descripcion_espanol", "description_es", "summary_es"]),
        "link": _get_first_non_empty(item, ["link", "url"]),
        "activo_relacionado": _get_first_non_empty(item, ["activo_relacionado", "primary_asset"]),
        "activos_secundarios": item.get("activos_secundarios", item.get("secondary_assets", [])),
        "grupo_activo": _get_first_non_empty(item, ["grupo_activo", "asset_group"]),
        "categoria": _get_first_non_empty(item, ["categoria", "category"]),
        "source_mentioned": _get_first_non_empty(item, ["source_mentioned"]),
        "entidades_detectadas": item.get("entidades_detectadas", item.get("entities_found", [])),
        "importance_score": item.get("importance_score", ""),
        "asset_scores": item.get("asset_scores", ""),
        "category_scores": item.get("category_scores", ""),
    }


def build_standard_row(item: Dict[str, Any], auto_classify: bool = True) -> Dict[str, Any]:
    raw = _normalize_input_item(item)

    fecha = raw["fecha"]
    hora = raw["hora"]
    titulo = raw["titulo"]
    autor = raw["autor"]
    fuente = raw["fuente"]
    source_origin = raw["source_origin"]
    descripcion = raw["descripcion"]
    descripcion_espanol = raw["descripcion_espanol"]
    link = raw["link"]

    activo_relacionado = raw["activo_relacionado"]
    activos_secundarios = raw["activos_secundarios"]
    grupo_activo = raw["grupo_activo"]
    categoria = raw["categoria"]
    source_mentioned = raw["source_mentioned"]
    entidades_detectadas = raw["entidades_detectadas"]
    importance_score = raw["importance_score"]
    asset_scores = raw["asset_scores"]
    category_scores = raw["category_scores"]

    if auto_classify:
        classification = classify_text(
            title=titulo,
            description=descripcion_espanol or descripcion,
            author=autor,
            source_origin=source_origin or fuente,
        )

        if not activo_relacionado:
            activo_relacionado = classification.get("primary_asset", "")

        if not activos_secundarios:
            activos_secundarios = classification.get("secondary_assets", [])

        if not categoria:
            categoria = classification.get("category", "")

        if not source_mentioned:
            source_mentioned = classification.get("source_mentioned", "")

        if not entidades_detectadas:
            entidades_detectadas = classification.get("entities_found", [])

        if importance_score in ("", None):
            importance_score = classification.get("importance_score", "")

        if asset_scores in ("", None, {}):
            asset_scores = classification.get("asset_scores", {})

        if category_scores in ("", None, {}):
            category_scores = classification.get("category_scores", {})

        if not grupo_activo and activo_relacionado:
            grupo_activo = get_group_for_asset(activo_relacionado) or ""

    if isinstance(entidades_detectadas, list):
        entidades_detectadas = _join_entities(entidades_detectadas)

    activos_secundarios = _join_secondary_assets(activos_secundarios)

    return {
        "fecha": _safe_str(fecha),
        "hora": _safe_str(hora),
        "titulo": _safe_str(titulo),
        "autor": _safe_str(autor),
        "fuente": _safe_str(fuente),
        "source_origin": _safe_str(source_origin),
        "source_mentioned": _safe_str(source_mentioned),
        "activo_relacionado": _safe_str(activo_relacionado),
        "activos_secundarios": _safe_str(activos_secundarios),
        "grupo_activo": _safe_str(grupo_activo),
        "categoria": _safe_str(categoria),
        "entidades_detectadas": _safe_str(entidades_detectadas),
        "descripcion": _safe_str(descripcion),
        "descripcion_espanol": _safe_str(descripcion_espanol),
        "link": _safe_str(link),
        "importance_score": importance_score if importance_score != "" else "",
        "asset_scores": _safe_json(asset_scores),
        "category_scores": _safe_json(category_scores),
    }


def build_dataframe_from_items(
    items: Iterable[Dict[str, Any]],
    auto_classify: bool = True,
) -> pd.DataFrame:
    rows = [build_standard_row(item, auto_classify=auto_classify) for item in items]
    if not rows:
        return empty_dataframe()
    df = pd.DataFrame(rows)
    return standardize_output(df)


def ensure_structure(df: Optional[pd.DataFrame]) -> pd.DataFrame:
    if df is None or df.empty:
        return empty_dataframe()

    out = df.copy()

    for col in STANDARD_COLUMNS:
        if col not in out.columns:
            out[col] = ""

    return out[STANDARD_COLUMNS]


def enrich_existing_dataframe(
    df: pd.DataFrame,
    auto_classify: bool = True,
) -> pd.DataFrame:
    if df is None or df.empty:
        return empty_dataframe()

    records = df.to_dict(orient="records")
    return build_dataframe_from_items(records, auto_classify=auto_classify)


def standardize_output(df: Optional[pd.DataFrame]) -> pd.DataFrame:
    df = ensure_structure(df)
    return df.reset_index(drop=True)


def clean_standard_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    df = standardize_output(df).copy()

    text_cols = [
        "fecha",
        "hora",
        "titulo",
        "autor",
        "fuente",
        "source_origin",
        "source_mentioned",
        "activo_relacionado",
        "activos_secundarios",
        "grupo_activo",
        "categoria",
        "entidades_detectadas",
        "descripcion",
        "descripcion_espanol",
        "link",
        "asset_scores",
        "category_scores",
    ]

    for col in text_cols:
        df[col] = df[col].fillna("").astype(str).str.strip()

    if "importance_score" in df.columns:
        df["importance_score"] = pd.to_numeric(df["importance_score"], errors="coerce").fillna(0)

    return df


def export_to_excel(
    df: pd.DataFrame,
    output_path: str | Path,
    sheet_name: str = "Datos",
) -> Path:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    df_out = clean_standard_dataframe(df)
    engine = EXPORT_DEFAULTS.get("excel_engine", "xlsxwriter")

    with pd.ExcelWriter(output_path, engine=engine) as writer:
        df_out.to_excel(writer, sheet_name=str(sheet_name)[:31], index=False)

    return output_path


def export_multiple_tables(
    tables: Dict[str, pd.DataFrame],
    output_path: str | Path,
) -> Path:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    engine = EXPORT_DEFAULTS.get("excel_engine", "xlsxwriter")

    with pd.ExcelWriter(output_path, engine=engine) as writer:
        if not tables:
            empty_dataframe().to_excel(writer, sheet_name="Datos", index=False)
            return output_path

        for sheet_name, df in tables.items():
            df_out = clean_standard_dataframe(df)
            safe_name = str(sheet_name)[:31] if sheet_name else "Datos"
            df_out.to_excel(writer, sheet_name=safe_name, index=False)

    return output_path


def split_tables_by_asset(df: pd.DataFrame) -> Dict[str, pd.DataFrame]:
    df = clean_standard_dataframe(df)

    if df.empty:
        return {}

    tables: Dict[str, pd.DataFrame] = {}
    assets = [a for a in df["activo_relacionado"].dropna().astype(str).unique() if a.strip()]

    for asset in sorted(assets):
        part = df[df["activo_relacionado"].astype(str).str.strip() == asset].copy()
        tables[asset] = standardize_output(part)

    return tables


def export_by_asset_tables(
    df: pd.DataFrame,
    output_path: str | Path,
) -> Path:
    tables = split_tables_by_asset(df)
    return export_multiple_tables(tables, output_path)


def get_fx_sheet_name(asset_code: str) -> Optional[str]:
    return FX_SHEET_MAP.get(asset_code)


def split_fx_tables(df: pd.DataFrame) -> Dict[str, pd.DataFrame]:
    df = clean_standard_dataframe(df)

    if df.empty:
        return {}

    tables: Dict[str, pd.DataFrame] = {}

    for asset in sorted(df["activo_relacionado"].dropna().astype(str).unique()):
        asset = asset.strip()
        if not asset:
            continue

        fx_sheet_name = get_fx_sheet_name(asset)
        if not fx_sheet_name:
            continue

        part = df[df["activo_relacionado"].astype(str).str.strip() == asset].copy()
        if not part.empty:
            tables[fx_sheet_name] = standardize_output(part)

    return tables


def export_fx_tables(
    df: pd.DataFrame,
    output_path: str | Path,
) -> Path:
    tables = split_fx_tables(df)
    return export_multiple_tables(tables, output_path)


def get_google_sheet_name(asset_code: str) -> Optional[str]:
    return GOOGLE_SHEET_MAP.get(asset_code)


def split_google_tables(df: pd.DataFrame) -> Dict[str, pd.DataFrame]:
    df = clean_standard_dataframe(df)

    if df.empty:
        return {}

    tables: Dict[str, pd.DataFrame] = {}

    for asset in sorted(df["activo_relacionado"].dropna().astype(str).unique()):
        asset = asset.strip()
        if not asset:
            continue

        google_sheet_name = get_google_sheet_name(asset)
        if not google_sheet_name:
            continue

        part = df[df["activo_relacionado"].astype(str).str.strip() == asset].copy()
        if not part.empty:
            tables[google_sheet_name] = standardize_output(part)

    return tables


def export_google_tables(
    df: pd.DataFrame,
    output_path: str | Path,
) -> Path:
    tables = split_google_tables(df)
    return export_multiple_tables(tables, output_path)


def get_consolidated_sheet_name(asset_code: str) -> Optional[str]:
    return CONSOLIDATED_SHEET_MAP.get(asset_code)


def split_consolidated_tables(df: pd.DataFrame) -> Dict[str, pd.DataFrame]:
    df = clean_standard_dataframe(df)

    if df.empty:
        return {}

    tables: Dict[str, pd.DataFrame] = {}

    for asset in sorted(df["activo_relacionado"].dropna().astype(str).unique()):
        asset = asset.strip()
        if not asset:
            continue

        consolidated_sheet_name = get_consolidated_sheet_name(asset)
        if not consolidated_sheet_name:
            continue

        part = df[df["activo_relacionado"].astype(str).str.strip() == asset].copy()
        if not part.empty:
            tables[consolidated_sheet_name] = standardize_output(part)

    return tables


def export_consolidated_tables(
    df: pd.DataFrame,
    output_path: str | Path,
) -> Path:
    tables = split_consolidated_tables(df)
    return export_multiple_tables(tables, output_path)


def get_top_news(
    df: pd.DataFrame,
    n: int = 10,
) -> pd.DataFrame:
    df = clean_standard_dataframe(df)
    if df.empty:
        return empty_dataframe()

    if "importance_score" not in df.columns:
        return df.head(n).copy()

    return (
        df.sort_values(
            by=["importance_score", "fecha", "hora"],
            ascending=[False, False, False],
            kind="stable",
        )
        .head(n)
        .reset_index(drop=True)
    )


def get_top_news_by_asset(
    df: pd.DataFrame,
    n_per_asset: int = 5,
) -> Dict[str, pd.DataFrame]:
    df = clean_standard_dataframe(df)
    if df.empty:
        return {}

    tables: Dict[str, pd.DataFrame] = {}

    for asset in sorted(df["activo_relacionado"].dropna().astype(str).unique()):
        asset = asset.strip()
        if not asset:
            continue

        part = df[df["activo_relacionado"].astype(str).str.strip() == asset].copy()
        part = part.sort_values(
            by=["importance_score", "fecha", "hora"],
            ascending=[False, False, False],
            kind="stable",
        ).head(n_per_asset)

        tables[asset] = standardize_output(part)

    return tables


def api_health() -> Dict[str, Any]:
    return {
        "module": "salida_datos_market_config_adapter",
        "status": "ok",
        "columnas_estandar": STANDARD_COLUMNS,
        "excel_engine": EXPORT_DEFAULTS.get("excel_engine", "xlsxwriter"),
    }


if __name__ == "__main__":
    print("=== HEALTH ===")
    print(api_health())