# -*- coding: utf-8 -*-
"""
MÓDULO — INCREMENTAL SEMANAL / ESTADO DE FEEDS
----------------------------------------------
✅ Acumula noticias nuevas durante la semana aunque el RSS ya no las muestre
✅ Detecta filas nuevas usando claves únicas
✅ Mantiene histórico semanal local
✅ Reinicia automáticamente al comenzar una nueva semana
✅ Exporta funciones reutilizables para feeds tipo Twitter / RSS / Nitter

LÓGICA:
- Cada feed tiene:
    - estado semanal (seen keys)
    - histórico semanal acumulado
- La semana se identifica por el inicio de semana configurable
- Si cambia la semana:
    - se empieza desde cero automáticamente
"""

from __future__ import annotations

from pathlib import Path
from typing import Iterable, List, Optional, Dict, Any
from datetime import datetime, timedelta
import hashlib
import json

import pandas as pd


# =========================================================
# CONFIG BASE
# =========================================================
CONFIG_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = CONFIG_DIR.parent

STATE_DIR = PROJECT_ROOT / "state"
STATE_DIR.mkdir(parents=True, exist_ok=True)

HISTORY_DIR = PROJECT_ROOT / "outputs" / "_history"
HISTORY_DIR.mkdir(parents=True, exist_ok=True)

DEFAULT_KEY_COLUMNS = ["link"]
DEFAULT_HISTORY_SHEET = "Historico"

# 0 = lunes, 6 = domingo
WEEK_START_DAY = 6


# =========================================================
# HELPERS GENERALES
# =========================================================
def _safe_str(x: Any) -> str:
    return str(x or "").strip()


def _normalize_text_basic(x: Any) -> str:
    s = _safe_str(x).lower()
    s = " ".join(s.split())
    return s


def _normalize_key_value(x: Any) -> str:
    return _normalize_text_basic(x)


def _hash_text(text: str) -> str:
    return hashlib.sha256(_safe_str(text).encode("utf-8")).hexdigest()


def _ensure_parent(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)


def _drop_duplicate_columns(df: pd.DataFrame) -> pd.DataFrame:
    if df is None:
        return pd.DataFrame()
    if df.empty:
        return df.copy()
    return df.loc[:, ~df.columns.duplicated()].copy()


def _ensure_dataframe(df: Optional[pd.DataFrame], columns: Optional[List[str]] = None) -> pd.DataFrame:
    if df is None:
        return pd.DataFrame(columns=columns or [])
    if not isinstance(df, pd.DataFrame):
        return pd.DataFrame(df, columns=columns)
    out = df.copy()
    out = _drop_duplicate_columns(out)
    if columns:
        for col in columns:
            if col not in out.columns:
                out[col] = ""
    return out


def _safe_read_json(path: Path) -> Dict[str, Any]:
    if not path.exists():
        return {}

    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _safe_write_json(path: Path, data: Dict[str, Any]) -> None:
    _ensure_parent(path)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def _safe_read_excel(path: Path, sheet_name: str = DEFAULT_HISTORY_SHEET) -> pd.DataFrame:
    if not path.exists():
        return pd.DataFrame()

    try:
        df = pd.read_excel(path, sheet_name=sheet_name)
        return _drop_duplicate_columns(df)
    except Exception:
        try:
            df = pd.read_excel(path)
            return _drop_duplicate_columns(df)
        except Exception:
            return pd.DataFrame()


def _safe_write_excel(df: pd.DataFrame, path: Path, sheet_name: str = DEFAULT_HISTORY_SHEET) -> Path:
    _ensure_parent(path)
    df_out = _ensure_dataframe(df)
    with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
        df_out.to_excel(writer, sheet_name=sheet_name[:31], index=False)
    return path


# =========================================================
# HELPERS DE SEMANA
# =========================================================
def get_week_start_from_datetime(dt: datetime, week_start_day: int = WEEK_START_DAY) -> datetime:
    """
    Devuelve el inicio de semana para una fecha dada.
    week_start_day:
        0 = lunes
        6 = domingo
    """
    dt = dt.replace(hour=0, minute=0, second=0, microsecond=0)
    days_since_week_start = (dt.weekday() - week_start_day) % 7
    return dt - timedelta(days=days_since_week_start)


def get_current_week_key(week_start_day: int = WEEK_START_DAY) -> str:
    """
    Clave semanal basada en la fecha de inicio de semana.
    Ejemplo: 2026-03-08 si la semana comienza domingo.
    """
    week_start = get_week_start_from_datetime(datetime.now(), week_start_day=week_start_day)
    return week_start.strftime("%Y-%m-%d")


def build_week_key_from_date_str(date_str: str, week_start_day: int = WEEK_START_DAY) -> str:
    """
    Convierte una fecha YYYY-MM-DD a su clave semanal.
    Si falla, usa la semana actual.
    """
    try:
        dt = datetime.strptime(_safe_str(date_str), "%Y-%m-%d")
        return get_week_start_from_datetime(dt, week_start_day=week_start_day).strftime("%Y-%m-%d")
    except Exception:
        return get_current_week_key(week_start_day=week_start_day)


# =========================================================
# HELPERS DE CLAVES INCREMENTALES
# =========================================================
def _build_row_key(row: pd.Series, key_columns: Iterable[str]) -> str:
    parts: List[str] = []

    for col in key_columns:
        value = _normalize_key_value(row.get(col, ""))
        if value:
            parts.append(value)

    joined = "||".join(parts)
    if joined:
        return joined

    fallback_fields = [
        _normalize_key_value(row.get("titulo", "")),
        _normalize_key_value(row.get("descripcion", "")),
        _normalize_key_value(row.get("descripcion_original", "")),
        _normalize_key_value(row.get("descripcion_espanol", "")),
        _normalize_key_value(row.get("fecha", "")),
        _normalize_key_value(row.get("hora", "")),
        _normalize_key_value(row.get("autor", "")),
        _normalize_key_value(row.get("fuente", "")),
        _normalize_key_value(row.get("twitter_handle", "")),
        _normalize_key_value(row.get("feed_name", "")),
    ]

    fallback_text = "||".join([x for x in fallback_fields if x])
    return _hash_text(fallback_text)


def add_incremental_key(
    df: pd.DataFrame,
    key_columns: Optional[Iterable[str]] = None,
    key_col_name: str = "_incremental_key",
) -> pd.DataFrame:
    out = _ensure_dataframe(df)

    if out.empty:
        if key_col_name not in out.columns:
            out[key_col_name] = pd.Series(dtype="object")
        return out

    key_columns = list(key_columns or DEFAULT_KEY_COLUMNS)
    out[key_col_name] = out.apply(lambda row: _build_row_key(row, key_columns), axis=1)
    return out


# =========================================================
# RUTAS SEMANALES
# =========================================================
def get_state_file(feed_name: str, week_key: Optional[str] = None) -> Path:
    resolved_week_key = _safe_str(week_key) or get_current_week_key()
    return STATE_DIR / f"{_safe_str(feed_name).lower()}_{resolved_week_key}_state.json"


def get_history_file(feed_name: str, week_key: Optional[str] = None) -> Path:
    resolved_week_key = _safe_str(week_key) or get_current_week_key()
    return HISTORY_DIR / f"{_safe_str(feed_name).lower()}_{resolved_week_key}_historico.xlsx"


# =========================================================
# ESTADO SEMANAL
# =========================================================
def load_seen_keys(feed_name: str, week_key: Optional[str] = None) -> set[str]:
    state_file = get_state_file(feed_name, week_key=week_key)
    data = _safe_read_json(state_file)
    keys = data.get("seen_keys", [])
    if not isinstance(keys, list):
        return set()
    return {str(x).strip() for x in keys if str(x).strip()}


def save_seen_keys(
    feed_name: str,
    seen_keys: Iterable[str],
    week_key: Optional[str] = None,
) -> Path:
    resolved_week_key = _safe_str(week_key) or get_current_week_key()
    state_file = get_state_file(feed_name, week_key=resolved_week_key)

    cleaned_keys = sorted({str(x).strip() for x in seen_keys if str(x).strip()})

    data = {
        "feed_name": feed_name,
        "week_key": resolved_week_key,
        "seen_keys": cleaned_keys,
        "seen_keys_count": len(cleaned_keys),
    }
    _safe_write_json(state_file, data)
    return state_file


# =========================================================
# HISTÓRICO SEMANAL
# =========================================================
def load_history(
    feed_name: str,
    week_key: Optional[str] = None,
    sheet_name: str = DEFAULT_HISTORY_SHEET,
) -> pd.DataFrame:
    history_file = get_history_file(feed_name, week_key=week_key)
    return _safe_read_excel(history_file, sheet_name=sheet_name)


def save_history(
    feed_name: str,
    df: pd.DataFrame,
    week_key: Optional[str] = None,
    sheet_name: str = DEFAULT_HISTORY_SHEET,
) -> Path:
    history_file = get_history_file(feed_name, week_key=week_key)
    df_out = _ensure_dataframe(df)
    return _safe_write_excel(df_out, history_file, sheet_name=sheet_name)


# =========================================================
# HELPERS DE ORDEN
# =========================================================
def _sort_by_datetime_columns(df: pd.DataFrame, sort_desc: bool = True) -> pd.DataFrame:
    out = _ensure_dataframe(df)

    if out.empty:
        return out

    if "fecha" in out.columns and "hora" in out.columns:
        out["_dt"] = pd.to_datetime(
            out["fecha"].fillna("").astype(str) + " " + out["hora"].fillna("").astype(str),
            errors="coerce",
        )
        out = out.sort_values(by="_dt", ascending=not sort_desc, na_position="last")
        out = out.drop(columns=["_dt"], errors="ignore")
        return out.reset_index(drop=True)

    if "fecha" in out.columns:
        out["_dt"] = pd.to_datetime(out["fecha"].fillna("").astype(str), errors="coerce")
        out = out.sort_values(by="_dt", ascending=not sort_desc, na_position="last")
        out = out.drop(columns=["_dt"], errors="ignore")
        return out.reset_index(drop=True)

    return out.reset_index(drop=True)


# =========================================================
# FILTRADO INCREMENTAL
# =========================================================
def get_new_rows(
    df: pd.DataFrame,
    feed_name: str,
    key_columns: Optional[Iterable[str]] = None,
    week_key: Optional[str] = None,
    key_col_name: str = "_incremental_key",
) -> pd.DataFrame:
    """
    Devuelve solo las filas nuevas respecto al estado semanal guardado.
    """
    out = _ensure_dataframe(df)

    if out.empty:
        return out

    out = add_incremental_key(out, key_columns=key_columns, key_col_name=key_col_name)
    seen = load_seen_keys(feed_name, week_key=week_key)

    out[key_col_name] = out[key_col_name].fillna("").astype(str).str.strip()
    mask_new = ~out[key_col_name].isin(seen)

    out = out.loc[mask_new].copy()
    out = out.drop_duplicates(subset=[key_col_name], keep="first")
    return out.reset_index(drop=True)


def update_state_with_df(
    df: pd.DataFrame,
    feed_name: str,
    key_columns: Optional[Iterable[str]] = None,
    week_key: Optional[str] = None,
    key_col_name: str = "_incremental_key",
) -> Path:
    """
    Actualiza el estado semanal usando las filas entregadas.
    """
    out = _ensure_dataframe(df)

    if out.empty:
        return get_state_file(feed_name, week_key=week_key)

    out = add_incremental_key(out, key_columns=key_columns, key_col_name=key_col_name)

    seen = load_seen_keys(feed_name, week_key=week_key)
    new_keys = {
        str(x).strip()
        for x in out[key_col_name].fillna("").astype(str).tolist()
        if str(x).strip()
    }
    seen.update(new_keys)

    return save_seen_keys(feed_name, seen, week_key=week_key)


def merge_with_history(
    feed_name: str,
    df_new: pd.DataFrame,
    key_columns: Optional[Iterable[str]] = None,
    week_key: Optional[str] = None,
    key_col_name: str = "_incremental_key",
    sort_desc: bool = True,
) -> pd.DataFrame:
    """
    Une nuevas filas con el histórico semanal local, sin duplicados.
    """
    df_hist = _ensure_dataframe(load_history(feed_name, week_key=week_key))
    df_new = _ensure_dataframe(df_new)

    if df_hist.empty and df_new.empty:
        return pd.DataFrame()

    df_new_k = add_incremental_key(df_new, key_columns=key_columns, key_col_name=key_col_name) if not df_new.empty else pd.DataFrame()
    df_hist_k = add_incremental_key(df_hist, key_columns=key_columns, key_col_name=key_col_name) if not df_hist.empty else pd.DataFrame()

    if not df_new_k.empty:
        df_new_k = _drop_duplicate_columns(df_new_k)

    if not df_hist_k.empty:
        df_hist_k = _drop_duplicate_columns(df_hist_k)

    frames = [x for x in [df_new_k, df_hist_k] if x is not None and not x.empty]

    if not frames:
        return pd.DataFrame()

    df_merged = pd.concat(frames, ignore_index=True)
    df_merged = _drop_duplicate_columns(df_merged)

    if key_col_name not in df_merged.columns:
        df_merged = add_incremental_key(df_merged, key_columns=key_columns, key_col_name=key_col_name)

    df_merged[key_col_name] = df_merged[key_col_name].fillna("").astype(str).str.strip()
    df_merged = df_merged.drop_duplicates(subset=[key_col_name], keep="first")

    df_merged = _sort_by_datetime_columns(df_merged, sort_desc=sort_desc)
    return df_merged.reset_index(drop=True)


def update_incremental_feed(
    feed_name: str,
    df_current: pd.DataFrame,
    key_columns: Optional[Iterable[str]] = None,
    week_key: Optional[str] = None,
    key_col_name: str = "_incremental_key",
    save_history_excel: bool = True,
) -> Dict[str, Any]:
    """
    Pipeline incremental completo semanal:
    1) detecta filas nuevas
    2) actualiza estado semanal
    3) mezcla con histórico semanal
    4) guarda histórico semanal
    """
    resolved_week_key = _safe_str(week_key) or get_current_week_key()
    df_current = _ensure_dataframe(df_current)

    df_new = get_new_rows(
        df=df_current,
        feed_name=feed_name,
        key_columns=key_columns,
        week_key=resolved_week_key,
        key_col_name=key_col_name,
    )

    if df_new.empty:
        df_history = _ensure_dataframe(load_history(feed_name, week_key=resolved_week_key))
        return {
            "week_key": resolved_week_key,
            "new_rows": 0,
            "df_new": df_new.reset_index(drop=True),
            "df_history": df_history.reset_index(drop=True),
            "state_file": str(get_state_file(feed_name, week_key=resolved_week_key)),
            "history_file": str(get_history_file(feed_name, week_key=resolved_week_key)),
        }

    update_state_with_df(
        df=df_new,
        feed_name=feed_name,
        key_columns=key_columns,
        week_key=resolved_week_key,
        key_col_name=key_col_name,
    )

    df_history = merge_with_history(
        feed_name=feed_name,
        df_new=df_new,
        key_columns=key_columns,
        week_key=resolved_week_key,
        key_col_name=key_col_name,
    )

    if save_history_excel:
        save_history(feed_name, df_history, week_key=resolved_week_key)

    return {
        "week_key": resolved_week_key,
        "new_rows": len(df_new),
        "df_new": df_new.reset_index(drop=True),
        "df_history": df_history.reset_index(drop=True),
        "state_file": str(get_state_file(feed_name, week_key=resolved_week_key)),
        "history_file": str(get_history_file(feed_name, week_key=resolved_week_key)),
    }


# =========================================================
# UTILIDADES DE CONSULTA
# =========================================================
def get_incremental_status(feed_name: str, week_key: Optional[str] = None) -> Dict[str, Any]:
    resolved_week_key = _safe_str(week_key) or get_current_week_key()
    seen = load_seen_keys(feed_name, week_key=resolved_week_key)
    hist = load_history(feed_name, week_key=resolved_week_key)

    return {
        "feed_name": feed_name,
        "week_key": resolved_week_key,
        "seen_keys_count": len(seen),
        "history_rows": 0 if hist is None or hist.empty else len(hist),
        "state_file": str(get_state_file(feed_name, week_key=resolved_week_key)),
        "history_file": str(get_history_file(feed_name, week_key=resolved_week_key)),
    }


def reset_incremental_week(feed_name: str, week_key: Optional[str] = None) -> Dict[str, Any]:
    """
    Reinicio manual opcional de una semana concreta.
    """
    resolved_week_key = _safe_str(week_key) or get_current_week_key()

    state_file = get_state_file(feed_name, week_key=resolved_week_key)
    history_file = get_history_file(feed_name, week_key=resolved_week_key)

    if state_file.exists():
        state_file.unlink()

    if history_file.exists():
        history_file.unlink()

    return {
        "feed_name": feed_name,
        "week_key": resolved_week_key,
        "state_deleted": not state_file.exists(),
        "history_deleted": not history_file.exists(),
    }


# =========================================================
# API HEALTH
# =========================================================
def api_health() -> Dict[str, Any]:
    return {
        "module": "incremental_weekly",
        "status": "ok",
        "state_dir": str(STATE_DIR),
        "history_dir": str(HISTORY_DIR),
        "default_key_columns": DEFAULT_KEY_COLUMNS,
        "week_start_day": WEEK_START_DAY,
        "current_week_key": get_current_week_key(),
    }


# =========================================================
# TEST
# =========================================================
if __name__ == "__main__":
    print(api_health())