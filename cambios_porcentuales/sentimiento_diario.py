# -*- coding: utf-8 -*-
r"""
CMST — Performance DIARIA + SEMANAL (PNGs + Excel Auditoría)
------------------------------------------------------------
• Métricas calculadas:
    1) Diario_ClosePrev_%   = % desde el último close diario disponible hasta el último precio intradía
    2) Diario_Open_%        = % desde el open diario actual hasta el último precio intradía
    3) Semanal_ClosePrev_%  = % desde el close semanal previo hasta el último precio intradía
    4) Semanal_Open_%       = % desde el open semanal actual hasta el último precio intradía

• Genera:
   1) PNG visual DIARIO
   2) PNG visual SEMANAL
   3) Excel profesional con:
        - Visual_Diario
        - Visual_Semanal
        - Auditoria
        - Sentimiento
        - 7 Magnificas
        - Resumen
        - Errores
        - README

Output:
C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\PNGs_activos\pills_diario
"""

from __future__ import annotations

import time
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple

import numpy as np
import pandas as pd
import yfinance as yf
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch


# ==========================================================
# CONFIG
# ==========================================================
CONFIG = {
    "OUT_DIR": r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\PNGs_activos\pills_diario",
    "OUT_FILE_PNG_DAILY": "market_sentiment_assets_daily_pills.png",
    "OUT_FILE_PNG_WEEKLY": "market_sentiment_assets_weekly_pills.png",
    "OUT_FILE_XLSX": "market_sentiment_assets_daily_weekly_audit.xlsx",

    "CAPITARIA_GREEN": "#43b649",

    "SOURCE_LINE_DAILY": "Fuente: Yahoo Finance · Diario (close/open to last intradia)",
    "SOURCE_LINE_WEEKLY": "Fuente: Yahoo Finance · Semanal (close/open to last intradia)",
    "FOOTER_LINE": "Capitaria Latam · Research Desk · Kevin Carvajal",

    "LOOKBACK_DAYS_DAILY": 40,
    "RETRY_SLEEP": 0.8,

    # Método usado en hojas visuales y PNGs
    # "close" -> usa ClosePrev
    # "open"  -> usa Open actual
    "METODO_VISUAL_PRINCIPAL": "close",

    # Orden de grupos en salidas
    "GROUP_ORDER": {
        "Sentimiento": 1,
        "7 Magnificas": 2,
    }
}


# ==========================================================
# ACTIVOS
# ==========================================================
ASSETS = [
    # -------------------------
    # Sentimiento / macro
    # -------------------------
    {"ticker": "^GSPC",      "name": "S&P 500",    "group": "Sentimiento"},
    {"ticker": "^NDX",       "name": "Nasdaq 100", "group": "Sentimiento"},
    {"ticker": "^TNX",       "name": "UST10Y",     "group": "Sentimiento"},
    {"ticker": "BTC-USD",    "name": "Bitcoin",    "group": "Sentimiento"},

    {"ticker": "AUDJPY=X",   "name": "AUDJPY",     "group": "Sentimiento"},
    {"ticker": "AUDCHF=X",   "name": "AUDCHF",     "group": "Sentimiento"},
    {"ticker": "NZDJPY=X",   "name": "NZDJPY",     "group": "Sentimiento"},
    {"ticker": "NZDCHF=X",   "name": "NZDCHF",     "group": "Sentimiento"},

    {"ticker": "CL=F",       "name": "WTI",        "group": "Sentimiento"},
    {"ticker": "SI=F",       "name": "Plata",      "group": "Sentimiento"},
    {"ticker": "GC=F",       "name": "Oro",        "group": "Sentimiento"},
    {"ticker": "HG=F",       "name": "Cobre",      "group": "Sentimiento"},
    {"ticker": "^VIX",       "name": "VIX",        "group": "Sentimiento"},

    # -------------------------
    # 7 Magníficas
    # -------------------------
    {"ticker": "AAPL",       "name": "Apple",      "group": "7 Magnificas"},
    {"ticker": "MSFT",       "name": "Microsoft",  "group": "7 Magnificas"},
    {"ticker": "NVDA",       "name": "Nvidia",     "group": "7 Magnificas"},
    {"ticker": "AMZN",       "name": "Amazon",     "group": "7 Magnificas"},
    {"ticker": "META",       "name": "Meta",       "group": "7 Magnificas"},
    {"ticker": "GOOGL",      "name": "Alphabet",   "group": "7 Magnificas"},
    {"ticker": "TSLA",       "name": "Tesla",      "group": "7 Magnificas"},
]


# ==========================================================
# ESTILO PNG
# ==========================================================
TBL = {
    "FIGSIZE": (5.1, 9.2),
    "DPI": 300,

    "TITLE_SIZE": 14.5,
    "SUB_SIZE": 8.3,
    "HEADER_SIZE": 8.0,
    "NAME_SIZE": 9.0,
    "VALUE_SIZE": 9.2,
    "GROUP_SIZE": 9.2,

    "PILL_ROUND": 0.025,
    "PILL_PAD": 0.012,

    "PILL_H": 0.018,
    "PILL_W": 0.52,

    "X_NAME": 0.09,
    "X_PILL": 0.39,

    "ROWS_TOP": 0.84,
    "ROWS_BOTTOM": 0.12,

    "POS_LIGHT": (200/255, 230/255, 210/255),
    "POS_DARK":  (31/255, 122/255,  63/255),

    "NEG_LIGHT": (242/255, 190/255, 190/255),
    "NEG_DARK":  (170/255,  20/255,  20/255),
}

plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Calibri", "Arial", "DejaVu Sans"]


# ==========================================================
# HELPERS GENERALES
# ==========================================================
def blend(c1, c2, t):
    t = np.clip(t, 0, 1)
    return (
        c1[0] * (1 - t) + c2[0] * t,
        c1[1] * (1 - t) + c2[1] * t,
        c1[2] * (1 - t) + c2[2] * t,
    )


def pill_color(v: float, max_abs: float):
    if max_abs <= 0 or pd.isna(max_abs):
        return (1, 1, 1), "#111"

    x = np.clip(v / max_abs, -1, 1)

    if x >= 0:
        c = blend(TBL["POS_LIGHT"], TBL["POS_DARK"], x)
        txt = "white" if x > 0.6 else "#111"
    else:
        c = blend(TBL["NEG_LIGHT"], TBL["NEG_DARK"], -x)
        txt = "white" if -x > 0.6 else "#111"

    return c, txt


def safe_float(x: Any) -> Optional[float]:
    try:
        if x is None:
            return None
        if pd.isna(x):
            return None
        return float(x)
    except Exception:
        return None


def pct_change(base: Optional[float], current: Optional[float]) -> Optional[float]:
    if base is None or current is None or base == 0:
        return None
    return ((current - base) / base) * 100.0


def flatten_download_df(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()

    out = df.copy()

    if isinstance(out.columns, pd.MultiIndex):
        preferred = []
        for col in out.columns:
            parts = [str(x) for x in col if str(x) not in {"", "None"}]
            chosen = None
            for p in parts:
                if p in {"Open", "High", "Low", "Close", "Adj Close", "Volume"}:
                    chosen = p
                    break
            if chosen is None:
                chosen = parts[0] if parts else str(col)
            preferred.append(chosen)
        out.columns = preferred

    rename_candidates = {}
    for col in out.columns:
        col_s = str(col).strip().lower()
        if col_s.startswith("open"):
            rename_candidates[col] = "Open"
        elif col_s.startswith("high"):
            rename_candidates[col] = "High"
        elif col_s.startswith("low"):
            rename_candidates[col] = "Low"
        elif col_s.startswith("close"):
            rename_candidates[col] = "Close"
        elif col_s.startswith("adj close"):
            rename_candidates[col] = "Adj Close"
        elif col_s.startswith("volume"):
            rename_candidates[col] = "Volume"

    if rename_candidates:
        out = out.rename(columns=rename_candidates)

    keep = [c for c in ["Open", "High", "Low", "Close", "Adj Close", "Volume"] if c in out.columns]
    if keep:
        out = out[keep].copy()

    return out


def yahoo_download_one(ticker: str, period: str, interval: str) -> pd.DataFrame:
    try:
        df = yf.download(
            tickers=ticker,
            period=period,
            interval=interval,
            auto_adjust=False,
            progress=False,
            threads=False,
            group_by="column",
        )
        if not isinstance(df, pd.DataFrame) or df.empty:
            return pd.DataFrame()
        return flatten_download_df(df.copy())
    except Exception:
        return pd.DataFrame()


# ==========================================================
# DESCARGAS YAHOO
# ==========================================================
def get_last_intraday_with_source(ticker: str) -> Tuple[Optional[float], str]:
    attempts = [("1d", "1m"), ("5d", "5m")]
    for period, interval in attempts:
        try:
            df = yahoo_download_one(ticker, period, interval)
            if not df.empty and "Close" in df.columns:
                s = pd.to_numeric(df["Close"], errors="coerce").dropna()
                if not s.empty:
                    return float(s.iloc[-1]), f"{period}/{interval}"
        except Exception:
            pass
        time.sleep(CONFIG["RETRY_SLEEP"])
    return None, ""


def get_daily_bases(ticker: str) -> Tuple[Optional[float], Optional[float], str]:
    """
    Retorna:
    - prev_close diario
    - open diario actual
    - detalle fuente
    """
    try:
        df = yahoo_download_one(ticker, f"{CONFIG['LOOKBACK_DAYS_DAILY']}d", "1d")
        if df.empty:
            return None, None, "daily_1d_empty"

        if "Close" not in df.columns or "Open" not in df.columns:
            return None, None, "daily_1d_missing_cols"

        close_s = pd.to_numeric(df["Close"], errors="coerce").dropna()
        open_s = pd.to_numeric(df["Open"], errors="coerce").dropna()

        if close_s.empty or open_s.empty:
            return None, None, "daily_1d_no_values"

        prev_close = float(close_s.iloc[-2]) if len(close_s) >= 2 else None
        curr_open = float(open_s.iloc[-1]) if len(open_s) >= 1 else None

        return prev_close, curr_open, "daily_1d_ok"
    except Exception:
        return None, None, "daily_1d_error"


def get_weekly_bases(ticker: str) -> Tuple[Optional[float], Optional[float], str]:
    """
    Retorna:
    - prev_close semanal
    - open semanal actual
    - detalle fuente
    """
    try:
        df = yahoo_download_one(ticker, "12mo", "1wk")
        if df.empty:
            return None, None, "weekly_1wk_empty"

        if "Close" not in df.columns or "Open" not in df.columns:
            return None, None, "weekly_1wk_missing_cols"

        close_s = pd.to_numeric(df["Close"], errors="coerce").dropna()
        open_s = pd.to_numeric(df["Open"], errors="coerce").dropna()

        if close_s.empty or open_s.empty:
            return None, None, "weekly_1wk_no_values"

        prev_close = float(close_s.iloc[-2]) if len(close_s) >= 2 else None
        curr_open = float(open_s.iloc[-1]) if len(open_s) >= 1 else None

        return prev_close, curr_open, "weekly_1wk_ok"
    except Exception:
        return None, None, "weekly_1wk_error"


# ==========================================================
# ARMADO DE FILAS
# ==========================================================
def build_rows_and_errors() -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    rows: List[Dict[str, Any]] = []
    errors: List[Dict[str, Any]] = []

    ts_run = pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S")

    for asset in ASSETS:
        ticker = asset["ticker"]
        name = asset["name"]
        group = asset["group"]

        last_intraday, last_source = get_last_intraday_with_source(ticker)
        daily_prev_close, daily_open, daily_status = get_daily_bases(ticker)
        weekly_prev_close, weekly_open, weekly_status = get_weekly_bases(ticker)

        daily_closeprev_pct = pct_change(daily_prev_close, last_intraday)
        daily_open_pct = pct_change(daily_open, last_intraday)
        weekly_closeprev_pct = pct_change(weekly_prev_close, last_intraday)
        weekly_open_pct = pct_change(weekly_open, last_intraday)

        ok_any_metric = any(
            v is not None
            for v in [daily_closeprev_pct, daily_open_pct, weekly_closeprev_pct, weekly_open_pct]
        )

        row = {
            "timestamp_descarga": ts_run,
            "group": group,
            "ticker": ticker,
            "name": name,

            "current_last": last_intraday,
            "current_last_source": last_source,

            "daily_prev_close": daily_prev_close,
            "daily_open": daily_open,
            "weekly_prev_close": weekly_prev_close,
            "weekly_open": weekly_open,

            "daily_closeprev_pct": daily_closeprev_pct,
            "daily_open_pct": daily_open_pct,
            "weekly_closeprev_pct": weekly_closeprev_pct,
            "weekly_open_pct": weekly_open_pct,

            "daily_status": daily_status,
            "weekly_status": weekly_status,
            "status": "ok" if ok_any_metric else "error",
        }

        if ok_any_metric:
            rows.append(row)
        else:
            row_err = row.copy()
            row_err["error_detail"] = (
                f"Sin metricas validas | intraday={last_source or 'none'} | "
                f"daily={daily_status} | weekly={weekly_status}"
            )
            errors.append(row_err)

    return rows, errors


# ==========================================================
# DATAFRAMES
# ==========================================================
def enrich_audit_table(rows: List[Dict[str, Any]]) -> pd.DataFrame:
    cols = [
        "timestamp_descarga",
        "group",
        "ticker",
        "name",
        "current_last",
        "current_last_source",
        "daily_prev_close",
        "daily_open",
        "weekly_prev_close",
        "weekly_open",
        "daily_closeprev_pct",
        "daily_open_pct",
        "weekly_closeprev_pct",
        "weekly_open_pct",
        "daily_status",
        "weekly_status",
        "status",
    ]

    if not rows:
        return pd.DataFrame(columns=cols)

    df = pd.DataFrame(rows).copy()

    num_cols = [
        "current_last",
        "daily_prev_close",
        "daily_open",
        "weekly_prev_close",
        "weekly_open",
        "daily_closeprev_pct",
        "daily_open_pct",
        "weekly_closeprev_pct",
        "weekly_open_pct",
    ]
    for c in num_cols:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce")

    group_order = CONFIG["GROUP_ORDER"]
    df["_group_order"] = df["group"].map(group_order).fillna(99)
    df = df.sort_values(["_group_order", "group", "name"], ascending=[True, True, True]).reset_index(drop=True)
    df = df.drop(columns=["_group_order"], errors="ignore")

    for c in cols:
        if c not in df.columns:
            df[c] = np.nan

    return df[cols].copy()


def build_visual_tables(df_audit: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
    if df_audit.empty:
        base_cols = ["group", "ticker", "name", "change_pct", "change_pct_txt", "sentido", "rank_group"]
        return pd.DataFrame(columns=base_cols), pd.DataFrame(columns=base_cols)

    df = df_audit.copy()

    if CONFIG["METODO_VISUAL_PRINCIPAL"] == "open":
        df["change_daily"] = df["daily_open_pct"]
        df["change_weekly"] = df["weekly_open_pct"]
        metodo_lbl = "Open"
    else:
        df["change_daily"] = df["daily_closeprev_pct"]
        df["change_weekly"] = df["weekly_closeprev_pct"]
        metodo_lbl = "ClosePrev"

    daily = df[["group", "ticker", "name", "change_daily"]].copy()
    daily = daily.rename(columns={"change_daily": "change_pct"})
    daily["change_pct_txt"] = daily["change_pct"].map(lambda x: f"{x:+.2f}%" if pd.notna(x) else "")
    daily["sentido"] = daily["change_pct"].map(
        lambda x: "Alcista" if pd.notna(x) and x > 0 else ("Bajista" if pd.notna(x) and x < 0 else "Neutral")
    )
    daily["rank_group"] = daily.groupby("group")["change_pct"].rank(method="first", ascending=False)

    weekly = df[["group", "ticker", "name", "change_weekly"]].copy()
    weekly = weekly.rename(columns={"change_weekly": "change_pct"})
    weekly["change_pct_txt"] = weekly["change_pct"].map(lambda x: f"{x:+.2f}%" if pd.notna(x) else "")
    weekly["sentido"] = weekly["change_pct"].map(
        lambda x: "Alcista" if pd.notna(x) and x > 0 else ("Bajista" if pd.notna(x) and x < 0 else "Neutral")
    )
    weekly["rank_group"] = weekly.groupby("group")["change_pct"].rank(method="first", ascending=False)

    group_order = CONFIG["GROUP_ORDER"]

    for dfx in (daily, weekly):
        dfx["_group_order"] = dfx["group"].map(group_order).fillna(99)
        dfx.sort_values(["_group_order", "group", "change_pct"], ascending=[True, True, False], inplace=True)
        dfx.reset_index(drop=True, inplace=True)
        dfx.drop(columns=["_group_order"], inplace=True, errors="ignore")

    print(f"Metodo visual principal usado: {metodo_lbl}")
    return daily, weekly


def build_summary(df_daily: pd.DataFrame, df_weekly: pd.DataFrame, df_audit: pd.DataFrame, df_errors: pd.DataFrame) -> pd.DataFrame:
    rows = []

    groups = sorted(set(df_audit["group"].dropna().tolist())) if not df_audit.empty else []

    for group in groups:
        dfg_d = df_daily[df_daily["group"] == group].copy()
        dfg_w = df_weekly[df_weekly["group"] == group].copy()

        if dfg_d.empty and dfg_w.empty:
            continue

        mejor_d = dfg_d.sort_values("change_pct", ascending=False).iloc[0]["name"] if not dfg_d.empty else ""
        peor_d = dfg_d.sort_values("change_pct", ascending=True).iloc[0]["name"] if not dfg_d.empty else ""
        mejor_w = dfg_w.sort_values("change_pct", ascending=False).iloc[0]["name"] if not dfg_w.empty else ""
        peor_w = dfg_w.sort_values("change_pct", ascending=True).iloc[0]["name"] if not dfg_w.empty else ""

        rows.append({
            "bloque": group,
            "activos_ok": len(df_audit[df_audit["group"] == group]),
            "promedio_diario": dfg_d["change_pct"].mean() if not dfg_d.empty else np.nan,
            "promedio_semanal": dfg_w["change_pct"].mean() if not dfg_w.empty else np.nan,
            "mejor_diario": mejor_d,
            "peor_diario": peor_d,
            "mejor_semanal": mejor_w,
            "peor_semanal": peor_w,
        })

    rows.append({
        "bloque": "TOTAL",
        "activos_ok": len(df_audit),
        "promedio_diario": df_daily["change_pct"].mean() if not df_daily.empty else np.nan,
        "promedio_semanal": df_weekly["change_pct"].mean() if not df_weekly.empty else np.nan,
        "mejor_diario": df_daily.sort_values("change_pct", ascending=False).iloc[0]["name"] if not df_daily.empty else "",
        "peor_diario": df_daily.sort_values("change_pct", ascending=True).iloc[0]["name"] if not df_daily.empty else "",
        "mejor_semanal": df_weekly.sort_values("change_pct", ascending=False).iloc[0]["name"] if not df_weekly.empty else "",
        "peor_semanal": df_weekly.sort_values("change_pct", ascending=True).iloc[0]["name"] if not df_weekly.empty else "",
    })

    rows.append({
        "bloque": "ERRORES",
        "activos_ok": len(df_errors),
        "promedio_diario": np.nan,
        "promedio_semanal": np.nan,
        "mejor_diario": "",
        "peor_diario": "",
        "mejor_semanal": "",
        "peor_semanal": "",
    })

    out = pd.DataFrame(rows)
    if not out.empty:
        out["promedio_diario_txt"] = out["promedio_diario"].map(lambda x: f"{x:+.2f}%" if pd.notna(x) else "")
        out["promedio_semanal_txt"] = out["promedio_semanal"].map(lambda x: f"{x:+.2f}%" if pd.notna(x) else "")
    return out


def build_error_df(errors: List[Dict[str, Any]]) -> pd.DataFrame:
    if not errors:
        return pd.DataFrame(columns=[
            "timestamp_descarga", "group", "ticker", "name", "error_detail",
            "current_last_source", "daily_status", "weekly_status", "status"
        ])

    df = pd.DataFrame(errors).copy()
    cols = [
        "timestamp_descarga", "group", "ticker", "name", "error_detail",
        "current_last_source", "daily_status", "weekly_status", "status"
    ]
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    return df[cols].copy()


# ==========================================================
# PNG
# ==========================================================
def plot_table(df_visual: pd.DataFrame, out_path: str, title: str, subtitle: str, source_line: str):
    if df_visual is None or df_visual.empty:
        return

    df = df_visual.copy()
    max_abs = np.nanmax(np.abs(df["change_pct"].values)) if not df["change_pct"].isna().all() else 0.0

    fig, ax = plt.subplots(figsize=TBL["FIGSIZE"], dpi=TBL["DPI"])
    ax.axis("off")

    ax.text(
        0.5, 0.965,
        title,
        ha="center",
        fontsize=TBL["TITLE_SIZE"],
        fontweight="bold",
        color=CONFIG["CAPITARIA_GREEN"],
        transform=ax.transAxes
    )

    ax.text(
        0.5, 0.937,
        subtitle,
        ha="center",
        fontsize=TBL["SUB_SIZE"],
        color="#666",
        transform=ax.transAxes
    )

    ax.text(
        TBL["X_NAME"],
        0.89,
        "Activo",
        fontsize=TBL["HEADER_SIZE"],
        fontweight="bold",
        transform=ax.transAxes
    )

    ax.text(
        TBL["X_PILL"] + TBL["PILL_W"] / 2,
        0.89,
        "Cambio %",
        ha="center",
        fontsize=TBL["HEADER_SIZE"],
        fontweight="bold",
        transform=ax.transAxes
    )

    top = TBL["ROWS_TOP"]
    bottom = TBL["ROWS_BOTTOM"]
    step = (top - bottom) / max(len(df), 1)

    current_group = None
    i_visual = 0

    for _, row in df.iterrows():
        group = row["group"]

        if group != current_group:
            y_group = top - i_visual * step
            ax.text(
                TBL["X_NAME"],
                y_group,
                group,
                fontsize=TBL["GROUP_SIZE"],
                fontweight="bold",
                color=CONFIG["CAPITARIA_GREEN"],
                transform=ax.transAxes
            )
            i_visual += 0.8
            current_group = group

        y = top - i_visual * step
        i_visual += 1

        v = safe_float(row["change_pct"])
        if v is None:
            v = 0.0

        c, txt = pill_color(v, max_abs)

        ax.text(
            TBL["X_NAME"],
            y,
            str(row["name"]),
            fontsize=TBL["NAME_SIZE"],
            fontweight="bold",
            transform=ax.transAxes
        )

        pill = FancyBboxPatch(
            (TBL["X_PILL"], y - TBL["PILL_H"] / 2),
            TBL["PILL_W"],
            TBL["PILL_H"],
            boxstyle=f"round,pad={TBL['PILL_PAD']},rounding_size={TBL['PILL_ROUND']}",
            linewidth=0,
            facecolor=c,
            transform=ax.transAxes
        )
        ax.add_patch(pill)

        ax.text(
            TBL["X_PILL"] + TBL["PILL_W"] / 2,
            y,
            f"{v:+.2f}%",
            ha="center",
            va="center",
            fontsize=TBL["VALUE_SIZE"],
            fontweight="bold",
            color=txt,
            transform=ax.transAxes
        )

    ax.text(
        0.10,
        0.055,
        source_line,
        fontsize=7,
        color="#888",
        transform=ax.transAxes
    )

    ax.text(
        0.10,
        0.032,
        CONFIG["FOOTER_LINE"],
        fontsize=7,
        color="#888",
        transform=ax.transAxes
    )

    plt.savefig(out_path, bbox_inches="tight")
    plt.close()


# ==========================================================
# EXCEL PROFESIONAL
# ==========================================================
def write_sheet_with_format(writer: pd.ExcelWriter, df: pd.DataFrame, sheet_name: str):
    df_out = df.copy()
    sheet = sheet_name[:31]
    df_out.to_excel(writer, sheet_name=sheet, index=False)

    workbook = writer.book
    worksheet = writer.sheets[sheet]

    fmt_header = workbook.add_format({
        "bold": True,
        "font_color": "white",
        "bg_color": CONFIG["CAPITARIA_GREEN"],
        "border": 1,
        "align": "center",
        "valign": "vcenter",
        "text_wrap": True,
    })

    fmt_text = workbook.add_format({
        "border": 1,
        "align": "left",
        "valign": "vcenter",
    })

    fmt_num = workbook.add_format({
        "border": 1,
        "align": "right",
        "valign": "vcenter",
        "num_format": "0.0000",
    })

    fmt_pct_pos = workbook.add_format({
        "border": 1,
        "align": "center",
        "valign": "vcenter",
        "font_color": "#1f7a3f",
        "bold": True,
        "num_format": "0.00",
    })

    fmt_pct_neg = workbook.add_format({
        "border": 1,
        "align": "center",
        "valign": "vcenter",
        "font_color": "#aa1414",
        "bold": True,
        "num_format": "0.00",
    })

    fmt_pct_neu = workbook.add_format({
        "border": 1,
        "align": "center",
        "valign": "vcenter",
        "font_color": "#333333",
        "bold": True,
        "num_format": "0.00",
    })

    fmt_blank = workbook.add_format({
        "border": 1,
        "align": "center",
        "valign": "vcenter",
    })

    for col_num, value in enumerate(df_out.columns.values):
        worksheet.write(0, col_num, value, fmt_header)

    col_idx = {col: i for i, col in enumerate(df_out.columns)}

    pct_like_cols = {
        "change_pct", "daily_closeprev_pct", "daily_open_pct", "weekly_closeprev_pct",
        "weekly_open_pct", "promedio_diario", "promedio_semanal"
    }

    txt_pct_cols = {"change_pct_txt", "promedio_diario_txt", "promedio_semanal_txt"}

    num_cols = {
        "current_last", "daily_prev_close", "daily_open", "weekly_prev_close", "weekly_open",
        "daily_closeprev_pct", "daily_open_pct", "weekly_closeprev_pct", "weekly_open_pct",
        "change_pct", "rank_group", "promedio_diario", "promedio_semanal", "activos_ok"
    }

    def is_valid_number(x):
        v = safe_float(x)
        return v is not None and np.isfinite(v)

    for r in range(1, len(df_out) + 1):
        row_vals = df_out.iloc[r - 1]

        for col_name, c in col_idx.items():
            cell_value = row_vals.iloc[c]

            if col_name in txt_pct_cols:
                ref_val = None
                if col_name == "change_pct_txt" and "change_pct" in row_vals.index:
                    ref_val = safe_float(row_vals["change_pct"])
                elif col_name == "promedio_diario_txt" and "promedio_diario" in row_vals.index:
                    ref_val = safe_float(row_vals["promedio_diario"])
                elif col_name == "promedio_semanal_txt" and "promedio_semanal" in row_vals.index:
                    ref_val = safe_float(row_vals["promedio_semanal"])

                if ref_val is None or not np.isfinite(ref_val):
                    worksheet.write(r, c, cell_value, fmt_pct_neu)
                elif ref_val > 0:
                    worksheet.write(r, c, cell_value, fmt_pct_pos)
                elif ref_val < 0:
                    worksheet.write(r, c, cell_value, fmt_pct_neg)
                else:
                    worksheet.write(r, c, cell_value, fmt_pct_neu)

            elif col_name in num_cols:
                if is_valid_number(cell_value):
                    worksheet.write_number(r, c, float(cell_value), fmt_num)
                else:
                    worksheet.write_blank(r, c, None, fmt_blank)

            elif col_name in pct_like_cols:
                ref_val = safe_float(cell_value)
                if ref_val is None or not np.isfinite(ref_val):
                    worksheet.write_blank(r, c, None, fmt_blank)
                elif ref_val > 0:
                    worksheet.write_number(r, c, float(ref_val), fmt_pct_pos)
                elif ref_val < 0:
                    worksheet.write_number(r, c, float(ref_val), fmt_pct_neg)
                else:
                    worksheet.write_number(r, c, float(ref_val), fmt_pct_neu)

            else:
                if cell_value is None or (isinstance(cell_value, float) and not np.isfinite(cell_value)):
                    worksheet.write_blank(r, c, None, fmt_blank)
                else:
                    worksheet.write(r, c, cell_value, fmt_text)

    widths = {
        "timestamp_descarga": 22,
        "group": 18,
        "ticker": 14,
        "name": 18,
        "current_last": 14,
        "current_last_source": 16,
        "daily_prev_close": 16,
        "daily_open": 14,
        "weekly_prev_close": 16,
        "weekly_open": 14,
        "daily_closeprev_pct": 16,
        "daily_open_pct": 14,
        "weekly_closeprev_pct": 17,
        "weekly_open_pct": 15,
        "daily_status": 16,
        "weekly_status": 16,
        "status": 10,
        "error_detail": 44,
        "change_pct": 12,
        "change_pct_txt": 12,
        "sentido": 12,
        "rank_group": 10,
        "bloque": 18,
        "activos_ok": 10,
        "promedio_diario": 15,
        "promedio_diario_txt": 15,
        "promedio_semanal": 16,
        "promedio_semanal_txt": 16,
        "mejor_diario": 18,
        "peor_diario": 18,
        "mejor_semanal": 18,
        "peor_semanal": 18,
        "Campo": 26,
        "Descripcion": 80,
    }

    for col_name, width in widths.items():
        if col_name in col_idx:
            worksheet.set_column(col_idx[col_name], col_idx[col_name], width)

    if len(df_out.columns) > 0:
        worksheet.freeze_panes(1, 0)
        worksheet.autofilter(0, 0, len(df_out), len(df_out.columns) - 1)


def export_excel(
    df_visual_daily: pd.DataFrame,
    df_visual_weekly: pd.DataFrame,
    df_audit: pd.DataFrame,
    df_errors: pd.DataFrame,
    df_summary: pd.DataFrame,
    out_path: str,
):
    with pd.ExcelWriter(
        out_path,
        engine="xlsxwriter",
        engine_kwargs={"options": {"nan_inf_to_errors": True}}
    ) as writer:
        write_sheet_with_format(writer, df_visual_daily, "Visual_Diario")
        write_sheet_with_format(writer, df_visual_weekly, "Visual_Semanal")
        write_sheet_with_format(writer, df_audit, "Auditoria")

        df_sent = df_audit[df_audit["group"] == "Sentimiento"].copy().reset_index(drop=True) if not df_audit.empty else pd.DataFrame()
        df_7mag = df_audit[df_audit["group"] == "7 Magnificas"].copy().reset_index(drop=True) if not df_audit.empty else pd.DataFrame()

        if not df_sent.empty:
            write_sheet_with_format(writer, df_sent, "Sentimiento")
        if not df_7mag.empty:
            write_sheet_with_format(writer, df_7mag, "7 Magnificas")

        if not df_summary.empty:
            write_sheet_with_format(writer, df_summary, "Resumen")

        if not df_errors.empty:
            write_sheet_with_format(writer, df_errors, "Errores")

        readme = pd.DataFrame({
            "Campo": [
                "Metodo visual principal",
                "Visual_Diario.change_pct",
                "Visual_Semanal.change_pct",
                "daily_closeprev_pct",
                "daily_open_pct",
                "weekly_closeprev_pct",
                "weekly_open_pct",
                "current_last",
                "current_last_source",
                "Errores",
            ],
            "Descripcion": [
                CONFIG["METODO_VISUAL_PRINCIPAL"],
                "Si metodo=close usa daily_closeprev_pct; si metodo=open usa daily_open_pct",
                "Si metodo=close usa weekly_closeprev_pct; si metodo=open usa weekly_open_pct",
                "% desde el ultimo close diario disponible hasta el ultimo precio intradia",
                "% desde el open diario actual hasta el ultimo precio intradia",
                "% desde el close semanal previo hasta el ultimo precio intradia",
                "% desde el open semanal actual hasta el ultimo precio intradia",
                "Ultimo precio intradia disponible via Yahoo",
                "Indica si el last vino de 1d/1m o 5d/5m",
                "Activos sin metricas validas",
            ]
        })
        write_sheet_with_format(writer, readme, "README")


# ==========================================================
# MAIN
# ==========================================================
def main():
    out_dir = Path(CONFIG["OUT_DIR"])
    out_dir.mkdir(parents=True, exist_ok=True)

    png_daily_path = out_dir / CONFIG["OUT_FILE_PNG_DAILY"]
    png_weekly_path = out_dir / CONFIG["OUT_FILE_PNG_WEEKLY"]
    xlsx_path = out_dir / CONFIG["OUT_FILE_XLSX"]

    print("Descargando datos...")
    rows, errors = build_rows_and_errors()

    df_audit = enrich_audit_table(rows)
    df_errors = build_error_df(errors)
    df_visual_daily, df_visual_weekly = build_visual_tables(df_audit)
    df_summary = build_summary(df_visual_daily, df_visual_weekly, df_audit, df_errors)

    if df_audit.empty:
        print("⚠️ No hay datos válidos para exportar.")
        if not df_errors.empty:
            print("Se detectaron errores en todos los activos.")
        return

    print("Generando PNG diario...")
    plot_table(
        df_visual_daily,
        str(png_daily_path),
        title="CMST Components – Diario",
        subtitle="Lectura cross-asset del tono de mercado y liderazgo tecnológico",
        source_line=CONFIG["SOURCE_LINE_DAILY"],
    )

    print("Generando PNG semanal...")
    plot_table(
        df_visual_weekly,
        str(png_weekly_path),
        title="CMST Components – Semanal",
        subtitle="Lectura cross-asset del tono de mercado y liderazgo tecnológico",
        source_line=CONFIG["SOURCE_LINE_WEEKLY"],
    )

    print("Generando Excel auditoría...")
    export_excel(
        df_visual_daily=df_visual_daily,
        df_visual_weekly=df_visual_weekly,
        df_audit=df_audit,
        df_errors=df_errors,
        df_summary=df_summary,
        out_path=str(xlsx_path),
    )

    print("")
    print("✅ Listo.")
    print("PNG diario generado:", png_daily_path)
    print("PNG semanal generado:", png_weekly_path)
    print("Excel auditoría generado:", xlsx_path)
    print(f"Activos OK: {len(df_audit)}")
    print(f"Activos con error: {len(df_errors)}")


if __name__ == "__main__":
    main()