# -*- coding: utf-8 -*-
"""
MÓDULO — TRADUCCIÓN
-------------------
✅ Traducción reutilizable con GoogleTranslator (deep_translator)
✅ Traducción en lotes
✅ Traducción segura: si falla, deja el texto original
✅ Traducción de listas
✅ Traducción de columnas en DataFrame
✅ Traducción de múltiples tablas (dict de DataFrames)
✅ Útil para titulares, descripciones y contenido largo
"""

from __future__ import annotations

from typing import Any

import pandas as pd
from deep_translator import GoogleTranslator


# ----------------------------------------------------------------------------------------------------
# 🧠 HELPERS
# ----------------------------------------------------------------------------------------------------
def safe_str(x: Any) -> str:
    return str(x or "").strip()


def unique_clean_texts(texts: list[Any]) -> list[str]:
    """
    Limpia textos, elimina vacíos y deduplica manteniendo orden.
    """
    clean = []
    seen = set()

    for t in texts or []:
        txt = safe_str(t)
        if not txt:
            continue
        if txt in seen:
            continue
        seen.add(txt)
        clean.append(txt)

    return clean


# ----------------------------------------------------------------------------------------------------
# 🌐 TRADUCCIÓN BASE
# ----------------------------------------------------------------------------------------------------
def safe_translate_texts(
    texts: list[Any],
    source: str = "auto",
    target: str = "es",
    batch_size: int = 60,
) -> dict[str, str]:
    """
    Traduce una lista de textos en bloques.

    Devuelve:
        {
            "texto original": "texto traducido",
            ...
        }

    Si falla la traducción:
    - deja el texto original
    - nunca rompe el flujo
    """
    clean = unique_clean_texts(texts)
    if not clean:
        return {}

    out_map: dict[str, str] = {}
    translator = GoogleTranslator(source=source, target=target)

    for i in range(0, len(clean), batch_size):
        chunk = clean[i:i + batch_size]

        try:
            translated = translator.translate_batch(chunk)

            if translated is None:
                translated = chunk

            if isinstance(translated, str):
                translated = [translated]

            if len(translated) != len(chunk):
                translated = chunk

        except Exception:
            translated = chunk

        for orig, trans in zip(chunk, translated):
            trans_clean = safe_str(trans)
            out_map[orig] = trans_clean if trans_clean else orig

    return out_map


def translate_text(
    text: Any,
    source: str = "auto",
    target: str = "es",
) -> str:
    """
    Traduce un solo texto de forma segura.
    """
    txt = safe_str(text)
    if not txt:
        return ""

    try:
        translator = GoogleTranslator(source=source, target=target)
        translated = translator.translate(txt)
        translated = safe_str(translated)
        return translated if translated else txt
    except Exception:
        return txt


# ----------------------------------------------------------------------------------------------------
# 📊 DATAFRAMES
# ----------------------------------------------------------------------------------------------------
def translate_dataframe_columns(
    df: pd.DataFrame,
    columns_map: dict[str, str],
    source: str = "auto",
    target: str = "es",
    batch_size: int = 60,
    keep_original_if_target_exists: bool = True,
) -> pd.DataFrame:
    """
    Traduce columnas de un DataFrame.

    Parámetros:
    - df: DataFrame origen
    - columns_map: {"columna_origen": "columna_destino"}
      Ejemplo:
      {
          "titular_original": "titular_espanol",
          "descripcion_original": "descripcion_espanol"
      }

    Si keep_original_if_target_exists=True:
    - si la columna destino ya existe, la rellena
    - si no existe, la crea

    Devuelve un DataFrame nuevo.
    """
    if df is None or df.empty:
        return df.copy() if df is not None else pd.DataFrame()

    out = df.copy()

    for source_col, target_col in columns_map.items():
        if source_col not in out.columns:
            continue

        texts = out[source_col].fillna("").astype(str).tolist()
        translations = safe_translate_texts(
            texts=texts,
            source=source,
            target=target,
            batch_size=batch_size,
        )

        translated_series = out[source_col].map(lambda x: translations.get(safe_str(x), safe_str(x)))

        if keep_original_if_target_exists and target_col in out.columns:
            out[target_col] = translated_series.fillna(out[source_col].fillna(""))
        else:
            out[target_col] = translated_series

    return out


def translate_dataframe_column(
    df: pd.DataFrame,
    source_col: str,
    target_col: str,
    source: str = "auto",
    target: str = "es",
    batch_size: int = 60,
) -> pd.DataFrame:
    """
    Wrapper simple para traducir una sola columna.
    """
    return translate_dataframe_columns(
        df=df,
        columns_map={source_col: target_col},
        source=source,
        target=target,
        batch_size=batch_size,
    )


# ----------------------------------------------------------------------------------------------------
# 📚 DICCIONARIO DE TABLAS
# ----------------------------------------------------------------------------------------------------
def translate_tables(
    tables: dict[str, pd.DataFrame],
    columns_map: dict[str, str],
    source: str = "auto",
    target: str = "es",
    batch_size: int = 60,
) -> dict[str, pd.DataFrame]:
    """
    Traduce múltiples DataFrames almacenados en un dict.

    Ejemplo:
        tables = {
            "Google_USD": df1,
            "Google_EUR": df2,
        }

        columns_map = {
            "titulo_original": "titulo_espanol",
            "descripcion_original": "descripcion_espanol",
        }
    """
    if not tables:
        return {}

    out: dict[str, pd.DataFrame] = {}

    # Reunimos todos los textos de todas las tablas para traducir una sola vez
    all_texts: list[str] = []

    for _, df in tables.items():
        if df is None or df.empty:
            continue
        for source_col in columns_map.keys():
            if source_col in df.columns:
                all_texts.extend(df[source_col].fillna("").astype(str).tolist())

    translations = safe_translate_texts(
        texts=all_texts,
        source=source,
        target=target,
        batch_size=batch_size,
    )

    # Aplicamos traducciones
    for table_name, df in tables.items():
        if df is None or df.empty:
            out[table_name] = df.copy() if df is not None else pd.DataFrame()
            continue

        tmp = df.copy()

        for source_col, target_col in columns_map.items():
            if source_col not in tmp.columns:
                continue

            tmp[target_col] = tmp[source_col].map(
                lambda x: translations.get(safe_str(x), safe_str(x))
            )

        out[table_name] = tmp

    return out


# ----------------------------------------------------------------------------------------------------
# 📰 CASOS DE USO COMUNES
# ----------------------------------------------------------------------------------------------------
def translate_titles_and_descriptions(
    df: pd.DataFrame,
    title_source_col: str = "titulo_original",
    title_target_col: str = "titulo_espanol",
    desc_source_col: str = "descripcion_original",
    desc_target_col: str = "descripcion_espanol",
    source: str = "auto",
    target: str = "es",
    batch_size: int = 60,
) -> pd.DataFrame:
    """
    Traduce titulares y descripciones de un DataFrame.
    """
    return translate_dataframe_columns(
        df=df,
        columns_map={
            title_source_col: title_target_col,
            desc_source_col: desc_target_col,
        },
        source=source,
        target=target,
        batch_size=batch_size,
    )


def translate_investinglive_titles(
    df: pd.DataFrame,
    source_col: str = "titular_original",
    target_col: str = "titular_espanol",
    source: str = "auto",
    target: str = "es",
    batch_size: int = 60,
) -> pd.DataFrame:
    """
    Traduce titulares de InvestingLive.
    """
    return translate_dataframe_column(
        df=df,
        source_col=source_col,
        target_col=target_col,
        source=source,
        target=target,
        batch_size=batch_size,
    )


def translate_google_news_tables(
    tables: dict[str, pd.DataFrame],
    source: str = "auto",
    target: str = "es",
    batch_size: int = 60,
) -> dict[str, pd.DataFrame]:
    """
    Traduce tablas de Google News con columnas estándar.
    """
    return translate_tables(
        tables=tables,
        columns_map={
            "titulo_original": "titulo_espanol",
            "descripcion_original": "descripcion_espanol",
        },
        source=source,
        target=target,
        batch_size=batch_size,
    )


# ----------------------------------------------------------------------------------------------------
# 🚀 API SIMPLE
# ----------------------------------------------------------------------------------------------------
def api_health() -> dict[str, Any]:
    return {
        "module": "traduccion",
        "ok": True,
        "features": [
            "translate_text",
            "safe_translate_texts",
            "translate_dataframe_column",
            "translate_dataframe_columns",
            "translate_tables",
            "translate_google_news_tables",
            "translate_investinglive_titles",
        ],
    }


def api_translate_list(
    texts: list[Any],
    source: str = "auto",
    target: str = "es",
    batch_size: int = 60,
) -> dict[str, Any]:
    translations = safe_translate_texts(
        texts=texts,
        source=source,
        target=target,
        batch_size=batch_size,
    )
    return {
        "ok": True,
        "count": len(translations),
        "translations": translations,
    }