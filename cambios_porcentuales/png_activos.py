# -*- coding: utf-8 -*-
r"""
RESEARCH DESK — PNGs (Diario + Semanal) + TOP MOVERS (Cross-Asset) + Librería de Funciones
========================================================================================
Objetivo:
✅ Mantener tu panel actual (FX, LatAm, 7MAG, Índices, Commodities, Tasas, Crypto) tal cual.
✅ Agregar MATERIAL DE APOYO #1: "Top Movers Cross-Asset"
   - Top 10 ganadores + Top 10 perdedores (mezclando TODO)
   - Se genera en DIARIO y SEMANAL (2 PNGs extra)
✅ Dejar funciones reutilizables para que después otros scripts solo importen y llamen funciones.

Qué hace:
- Diario: Open vela 1d -> Last (1m/5m) o fallback close 1d
- Semanal: Open vela 1wk -> Last (1m/5m) o fallback close 1d
- No usa hora Chile para definir el open: usa el open que entrega Yahoo.

Instalar:
py -m pip install yfinance pandas numpy matplotlib openpyxl

Notas:
- Mantengo tu look & feel original.
- Agrego una sección "CONFIG" arriba para que ajustes (incluido tamaño para Word).
"""

from __future__ import annotations

# =========================================================
# CONFIG (TODO AL INICIO)
# =========================================================
import math
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
import pandas as pd

import matplotlib
matplotlib.use("Agg")  # ✅ evita Tkinter en Windows
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

import yfinance as yf


CONFIG = {
    # ---- Salidas
    "BASE_OUT": r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\PNGs_activos",

    # ---- Tamaño (si quieres que caiga cómodo en Word, baja FIG_WIDTH_IN a 4.3 aprox)
    # Mantengo el original por defecto:
    "FIG_WIDTH_IN": 7.2,
    "DPI": 280,
    "AUTO_HEIGHT": True,
    "FIG_HEIGHT_BASE_IN": 4.6,
    "FIG_HEIGHT_PER_ROW_IN": 0.62,

    # ---- Top Movers (Cross-Asset)
    "TOP_GANADORES": 10,
    "TOP_PERDEDORES": 10,

    # ---- Footer
    "FOOTER_TEXT": "Capitaria Latam · Research Desk · Kevin Carvajal",
}

STAMP = datetime.now().strftime("%Y%m%d_%H%M")

BASE_OUT = Path(CONFIG["BASE_OUT"])
OUT_DAILY = BASE_OUT / "diario"
OUT_WEEKLY = BASE_OUT / "semanal"
OUT_DAILY.mkdir(parents=True, exist_ok=True)
OUT_WEEKLY.mkdir(parents=True, exist_ok=True)


# =========================================================
# STYLE (desk) — mismo estilo, pero parametrizado con CONFIG
# =========================================================
STYLE = {
    "FIG_WIDTH_IN": CONFIG["FIG_WIDTH_IN"],
    "DPI": CONFIG["DPI"],
    "AUTO_HEIGHT": CONFIG["AUTO_HEIGHT"],
    "FIG_HEIGHT_BASE_IN": CONFIG["FIG_HEIGHT_BASE_IN"],
    "FIG_HEIGHT_PER_ROW_IN": CONFIG["FIG_HEIGHT_PER_ROW_IN"],

    "MARGIN_LEFT": 0.08,
    "MARGIN_RIGHT": 0.06,
    "MARGIN_TOP": 0.06,
    "MARGIN_BOTTOM": 0.06,

    "TITLE_Y": 0.965,
    "SUBTITLE_Y": 0.92,
    "HEADER_Y": 0.84,

    "ROW_GAP_FACTOR": 1.18,
    "BAR_HEIGHT_FACTOR": 0.72,
    "BAR_ROUNDING": 0.02,
    "BAR_PAD": 0.012,

    "FOOTER_Y": 0.055,
    "FOOTER_TEXT": CONFIG["FOOTER_TEXT"],

    "BG": "white",
    "TITLE_COLOR": "#1F7A3F",
    "SUBTITLE_COLOR": "#6A6A6A",
    "TEXT_DARK": "#1A1A1A",
    "HEADER_COLOR": "#111111",
    "FOOTER_COLOR": "#8A8A8A",

    "X_LABEL": 0.10,
    "X_BAR": 0.38,
    "BAR_W": 0.54,

    "FONT_SCALE": 1.18,
    "FONT_TITLE": 19,
    "FONT_SUBTITLE": 11,
    "FONT_HEADER": 11,
    "FONT_LABEL": 12,
    "FONT_VALUE": 11,
    "FONT_FOOTER": 8.5,
}

plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Calibri", "Arial", "DejaVu Sans"]


# =========================================================
# UNIVERSO (tal cual tu original)
# =========================================================
G10_CCY = ["NZD", "AUD", "GBP", "CAD", "EUR", "CHF", "JPY", "USD"]

G10_PAIRS = [
    "EURUSD", "GBPUSD", "AUDUSD", "NZDUSD",
    "USDCAD", "USDCHF", "USDJPY",
    "EURGBP", "EURAUD", "EURNZD", "EURCAD", "EURCHF", "EURJPY",
    "GBPAUD", "GBPNZD", "GBPCAD", "GBPCHF", "GBPJPY",
    "AUDNZD", "AUDCAD", "AUDCHF", "AUDJPY",
    "NZDCAD", "NZDCHF", "NZDJPY",
    "CADCHF", "CADJPY",
    "CHFJPY",
]
YF_FX_SUFFIX = "=X"

LATAM_FX = {
    "USDCLP": "CLP=X",
    "USDMXN": "MXN=X",
    "USDCOP": "COP=X",
    "USDPEN": "PEN=X",
    "USDBRL": "BRL=X",
}

EQUITIES_7MAG = {
    "AAPL": "AAPL",
    "MSFT": "MSFT",
    "NVDA": "NVDA",
    "AMZN": "AMZN",
    "META": "META",
    "GOOGL": "GOOGL",
    "TSLA": "TSLA",
}

GLOBAL_INDICES = {
    "S&P 500": "^GSPC",
    "Nasdaq": "^IXIC",
    "Dow": "^DJI",
    "Russell 2000": "^RUT",
    "DAX (DE)": "^GDAXI",
    "CAC 40 (FR)": "^FCHI",
    "FTSE 100 (UK)": "^FTSE",
    "EuroStoxx 50": "^STOXX50E",
    "Nikkei 225 (JP)": "^N225",
    "Hang Seng (HK)": "^HSI",
    "Shanghai (CN)": "000001.SS",
    "Sensex (IN)": "^BSESN",
}

COMMODITIES = {
    "WTI": "CL=F",
    "Brent": "BZ=F",
    "NatGas": "NG=F",
    "Cobre": "HG=F",
    "Oro": "GC=F",
    "Plata": "SI=F",
    "Platino": "PL=F",
    "Paladio": "PA=F",
}

RATES = {
    "UST 2Y (proxy)": "^IRX",
    "UST 10Y": "^TNX",
    "UST 30Y": "^TYX",
}

CRYPTO = {
    "BTC": "BTC-USD",
    "ETH": "ETH-USD",
}


# =========================================================
# ====== LIBRERÍA DE FUNCIONES REUTILIZABLES (PARA OTROS SCRIPTS)
# =========================================================
def es_multiindice(df: pd.DataFrame) -> bool:
    return isinstance(df.columns, pd.MultiIndex)

def col(df: pd.DataFrame, columna: str, ticker: str) -> pd.Series:
    if es_multiindice(df):
        return df[(columna, ticker)]
    return df[columna]

def descargar_lote(tickers: List[str], period: str, interval: str) -> pd.DataFrame:
    tickers = sorted(list({t for t in tickers if t}))
    if not tickers:
        return pd.DataFrame()
    return yf.download(
        tickers=tickers,
        period=period,
        interval=interval,
        auto_adjust=False,
        progress=False,
        threads=True,
        group_by="column",
    )

def open_ultima_vela(df_velas: pd.DataFrame, ticker: str) -> Optional[float]:
    """Open de la ÚLTIMA vela en el dataframe (1d o 1wk)."""
    try:
        s = col(df_velas, "Open", ticker).dropna()
        if s.empty:
            return None
        return float(s.iloc[-1])
    except Exception:
        return None

def last_intradia(df_intra: pd.DataFrame, ticker: str) -> Optional[float]:
    try:
        s = col(df_intra, "Close", ticker).dropna()
        if s.empty:
            return None
        return float(s.iloc[-1])
    except Exception:
        return None

def close_diario(df_1d: pd.DataFrame, ticker: str) -> Optional[float]:
    try:
        s = col(df_1d, "Close", ticker).dropna()
        if s.empty:
            return None
        return float(s.iloc[-1])
    except Exception:
        return None

def cambio_pct(open_: Optional[float], last: Optional[float]) -> Optional[float]:
    if open_ is None or last is None or open_ == 0:
        return None
    return ((last - open_) / open_) * 100.0

def ajustar_yield_si_corresponde(ticker: str, v: Optional[float]) -> Optional[float]:
    # Yahoo entrega ^TNX, ^TYX, ^IRX en décimas (ej 45 ~ 4.5%)
    if v is None:
        return None
    if ticker in {"^TNX", "^TYX", "^IRX"}:
        return v / 10.0
    return v

def construir_snapshot(nombre_a_ticker: Dict[str, str], modo: str) -> pd.DataFrame:
    """
    Tabla estándar Open -> Last:
    - modo = 'daily' usa Open última vela 1d
    - modo = 'weekly' usa Open última vela 1wk
    """
    tickers = list(nombre_a_ticker.values())

    df_1m = descargar_lote(tickers, period="1d", interval="1m")
    if df_1m.empty:
        df_1m = descargar_lote(tickers, period="5d", interval="5m")

    df_1d = descargar_lote(tickers, period="15d", interval="1d")
    df_1wk = descargar_lote(tickers, period="9mo", interval="1wk")

    filas = []
    for activo, tk in nombre_a_ticker.items():
        op_raw = open_ultima_vela(df_1d, tk) if modo == "daily" else open_ultima_vela(df_1wk, tk)

        last_raw = last_intradia(df_1m, tk)
        if last_raw is None:
            last_raw = close_diario(df_1d, tk)

        op = ajustar_yield_si_corresponde(tk, op_raw)
        last = ajustar_yield_si_corresponde(tk, last_raw)

        chg = cambio_pct(op, last)
        filas.append({"Activo": activo, "Ticker": tk, "Open": op, "Last": last, "Cambio_%": chg})

    df = pd.DataFrame(filas)
    df["__sort"] = df["Cambio_%"].fillna(-1e9)
    df = df.sort_values("__sort", ascending=False).drop(columns="__sort").reset_index(drop=True)
    return df

def top_movers_cross_asset(segmentos: Dict[str, pd.DataFrame], top_n: int, bottom_n: int) -> pd.DataFrame:
    """
    Recibe dict {Segmento: df_snapshot} y devuelve un df con:
    Segmento, Activo, Ticker, Open, Last, Cambio_%
    Top N ganadores + Bottom N perdedores (global, mezclando todo).
    """
    partes = []
    for seg, df in segmentos.items():
        if df is None or df.empty:
            continue
        d = df.copy()
        d.insert(0, "Segmento", seg)
        partes.append(d[["Segmento", "Activo", "Ticker", "Open", "Last", "Cambio_%"]])

    if not partes:
        return pd.DataFrame(columns=["Segmento", "Activo", "Ticker", "Open", "Last", "Cambio_%"])

    todo = pd.concat(partes, ignore_index=True)
    todo["Cambio_%"] = pd.to_numeric(todo["Cambio_%"], errors="coerce")
    todo = todo.dropna(subset=["Cambio_%"]).reset_index(drop=True)
    if todo.empty:
        return todo

    ordenado = todo.sort_values("Cambio_%", ascending=False)
    top = ordenado.head(top_n)
    bottom = ordenado.tail(bottom_n).sort_values("Cambio_%", ascending=True)

    out = pd.concat([top, bottom], ignore_index=True).reset_index(drop=True)
    return out

def valor_a_color(v: float, max_abs: float):
    if max_abs == 0:
        return "#ffffff"
    x = v / max_abs
    x = max(-1, min(1, x))
    if x >= 0:
        lg = np.array([196, 232, 206]) / 255
        dg = np.array([31, 122, 63]) / 255
        c = lg + x * (dg - lg)
    else:
        lr = np.array([248, 205, 205]) / 255
        dr = np.array([170, 35, 35]) / 255
        c = lr + (-x) * (dr - lr)
    return tuple(c)

def graficar_snapshot(df: pd.DataFrame, titulo: str, subtitulo: str, salida: Path, fmt="{:+.2f}%"):
    salida.parent.mkdir(parents=True, exist_ok=True)
    df = df.copy()
    df = df.dropna(subset=["Cambio_%"]).reset_index(drop=True)
    df["Cambio_%"] = df["Cambio_%"].astype(float)

    vals = df["Cambio_%"].values
    max_abs = float(np.max(np.abs(vals))) if len(vals) else 0.0
    n = len(df)

    w = STYLE["FIG_WIDTH_IN"]
    dpi = STYLE["DPI"]
    h = (
        max(STYLE["FIG_HEIGHT_BASE_IN"], STYLE["FIG_HEIGHT_BASE_IN"] + n * STYLE["FIG_HEIGHT_PER_ROW_IN"])
        if STYLE["AUTO_HEIGHT"] else STYLE["FIG_HEIGHT_BASE_IN"]
    )

    fig, ax = plt.subplots(figsize=(w, h), dpi=dpi)
    fig.patch.set_facecolor(STYLE["BG"])
    ax.set_facecolor(STYLE["BG"])
    ax.axis("off")

    fig.subplots_adjust(
        left=STYLE["MARGIN_LEFT"],
        right=1 - STYLE["MARGIN_RIGHT"],
        bottom=STYLE["MARGIN_BOTTOM"],
        top=1 - STYLE["MARGIN_TOP"],
    )

    s = float(STYLE["FONT_SCALE"])
    f = lambda k: float(STYLE[k]) * s

    ax.text(0.5, STYLE["TITLE_Y"], titulo, ha="center", va="top",
            fontsize=f("FONT_TITLE"), fontweight="bold", color=STYLE["TITLE_COLOR"], transform=ax.transAxes)

    ax.text(0.5, STYLE["SUBTITLE_Y"], subtitulo, ha="center", va="top",
            fontsize=f("FONT_SUBTITLE"), color=STYLE["SUBTITLE_COLOR"], transform=ax.transAxes)

    x_lab = STYLE["X_LABEL"]
    x_bar = STYLE["X_BAR"]
    bar_w = STYLE["BAR_W"]
    header_y = STYLE["HEADER_Y"]

    ax.text(x_lab, header_y, "Activo", fontsize=f("FONT_HEADER"), fontweight="bold",
            color=STYLE["HEADER_COLOR"], transform=ax.transAxes)

    ax.text(x_bar + bar_w / 2, header_y, "Cambio", fontsize=f("FONT_HEADER"), fontweight="bold",
            color=STYLE["HEADER_COLOR"], ha="center", transform=ax.transAxes)

    footer_y = STYLE["FOOTER_Y"]
    y_top = header_y - 0.02
    y_bottom = footer_y + 0.03
    table_h = max(0.1, y_top - y_bottom)

    row_h = table_h / (n * STYLE["ROW_GAP_FACTOR"] + 0.5) if n else 0.1
    gap = row_h * (STYLE["ROW_GAP_FACTOR"] - 1)

    for i, row in df.iterrows():
        lab = str(row["Activo"])
        v = float(row["Cambio_%"])
        y = y_top - (i + 0.5) * (row_h + gap)

        bg = valor_a_color(v, max_abs if max_abs > 0 else 1.0)
        txt_color = "white" if (max_abs > 0 and abs(v) > max_abs * 0.60) else STYLE["TEXT_DARK"]

        ax.text(x_lab, y, lab, fontsize=f("FONT_LABEL"), fontweight="semibold",
                color=STYLE["TEXT_DARK"], va="center", transform=ax.transAxes)

        bar_h = row_h * STYLE["BAR_HEIGHT_FACTOR"]
        rect = FancyBboxPatch(
            (x_bar, y - bar_h / 2),
            bar_w, bar_h,
            boxstyle=f"round,pad={STYLE['BAR_PAD']},rounding_size={STYLE['BAR_ROUNDING']}",
            transform=ax.transAxes,
            linewidth=0,
            facecolor=bg
        )
        ax.add_patch(rect)

        ax.text(x_bar + bar_w / 2, y, fmt.format(v), ha="center", va="center",
                fontsize=f("FONT_VALUE"), color=txt_color, transform=ax.transAxes)

    ax.text(x_lab, footer_y, STYLE["FOOTER_TEXT"], fontsize=f("FONT_FOOTER"),
            color=STYLE["FOOTER_COLOR"], transform=ax.transAxes)

    plt.savefig(salida, dpi=dpi, bbox_inches="tight")
    plt.close()


# =========================================================
# FX STRENGTH (G10) — tu lógica original (como función reutilizable)
# =========================================================
def pair_to_yf(pair: str) -> str:
    return pair + YF_FX_SUFFIX

def parse_base_quote(pair: str) -> Tuple[str, str]:
    return pair[:3], pair[3:]

def trimmed_mean(vals: List[float], trim=0.15) -> float:
    v = np.array([x for x in vals if x is not None and np.isfinite(x)], dtype=float)
    if v.size == 0:
        return 0.0
    v.sort()
    k = int(math.floor(v.size * trim))
    if v.size <= 2 * k:
        return float(np.median(v))
    v2 = v[k:v.size - k]
    return float(np.mean(v2))

def fx_strength_g10(modo: str) -> pd.DataFrame:
    yf_tickers = [pair_to_yf(p) for p in G10_PAIRS]

    df_intra = descargar_lote(yf_tickers, period="1d", interval="1m")
    if df_intra.empty:
        df_intra = descargar_lote(yf_tickers, period="5d", interval="5m")

    df_1d = descargar_lote(yf_tickers, period="15d", interval="1d")
    df_1wk = descargar_lote(yf_tickers, period="9mo", interval="1wk")

    contribs: Dict[str, List[float]] = {c: [] for c in G10_CCY}

    for p in G10_PAIRS:
        base, quote = parse_base_quote(p)
        tk = pair_to_yf(p)

        op = open_ultima_vela(df_1d, tk) if modo == "daily" else open_ultima_vela(df_1wk, tk)

        last = last_intradia(df_intra, tk)
        if last is None:
            last = close_diario(df_1d, tk)

        if op is None or last is None or op == 0:
            continue

        ret = (last - op) / op
        if not np.isfinite(ret):
            continue

        contribs[base].append(ret)
        contribs[quote].append(-ret)

    rows = []
    for c in G10_CCY:
        strength = trimmed_mean(contribs[c], trim=0.15)
        rows.append({"Activo": c, "Ticker": "", "Open": np.nan, "Last": np.nan, "Cambio_%": float(strength * 100.0)})

    df = pd.DataFrame(rows).sort_values("Cambio_%", ascending=False).reset_index(drop=True)
    return df


# =========================================================
# RUN (tu panel + TOP MOVERS extra)
# =========================================================
def run_mode(modo: str):
    out_root = OUT_DAILY if modo == "daily" else OUT_WEEKLY
    period_label = "Diario (Open vela diaria -> ahora)" if modo == "daily" else "Semanal (Open vela semanal -> ahora)"

    # --- Segmentos (guardamos para Top Movers)
    segmentos: Dict[str, pd.DataFrame] = {}

    # 1) FX Strength (G10)
    fx = fx_strength_g10(modo)
    graficar_snapshot(
        fx[["Activo", "Cambio_%"]],
        titulo="FX G10 — Currency Strength",
        subtitulo=period_label,
        salida=out_root / f"01_FX_G10_strength_{modo}_{STAMP}.png",
        fmt="{:+.2f}%"
    )
    segmentos["FX G10 Strength"] = fx

    # 2) LatAm FX
    lat = construir_snapshot(LATAM_FX, modo)
    graficar_snapshot(
        lat[["Activo", "Cambio_%"]],
        titulo="LatAm FX — Moves vs USD",
        subtitulo=period_label,
        salida=out_root / f"02_LatAm_FX_{modo}_{STAMP}.png",
        fmt="{:+.2f}%"
    )
    segmentos["LatAm FX vs USD"] = lat

    # 3) 7MAG
    eq = construir_snapshot(EQUITIES_7MAG, modo)
    graficar_snapshot(
        eq[["Activo", "Cambio_%"]],
        titulo="US Equities — 7 Magníficas",
        subtitulo=period_label,
        salida=out_root / f"03_7MAG_{modo}_{STAMP}.png",
        fmt="{:+.2f}%"
    )
    segmentos["US Equities (7MAG)"] = eq

    # 4) Global Indices
    idx = construir_snapshot(GLOBAL_INDICES, modo)
    graficar_snapshot(
        idx[["Activo", "Cambio_%"]],
        titulo="Global Indices — Performance",
        subtitulo=period_label,
        salida=out_root / f"04_Global_Indices_{modo}_{STAMP}.png",
        fmt="{:+.2f}%"
    )
    segmentos["Global Indices"] = idx

    # 5) Commodities & Metals
    cmd = construir_snapshot(COMMODITIES, modo)
    graficar_snapshot(
        cmd[["Activo", "Cambio_%"]],
        titulo="Commodities & Metals — Performance",
        subtitulo=period_label,
        salida=out_root / f"05_Commodities_Metals_{modo}_{STAMP}.png",
        fmt="{:+.2f}%"
    )
    segmentos["Commodities & Metals"] = cmd

    # 6) Rates (yields en %)
    rt = construir_snapshot(RATES, modo)
    graficar_snapshot(
        rt.assign(Activo=rt["Activo"] + "  (yield %)")[["Activo", "Cambio_%"]],
        titulo="Rates — U.S. Treasury Yields",
        subtitulo=period_label + " (nivel en %)",
        salida=out_root / f"06_Rates_{modo}_{STAMP}.png",
        fmt="{:+.2f}%"
    )
    segmentos["Rates (UST yields)"] = rt

    # 7) Crypto
    cr = construir_snapshot(CRYPTO, modo)
    graficar_snapshot(
        cr[["Activo", "Cambio_%"]],
        titulo="Crypto — Performance",
        subtitulo=period_label,
        salida=out_root / f"07_Crypto_{modo}_{STAMP}.png",
        fmt="{:+.2f}%"
    )
    segmentos["Crypto"] = cr

    # =====================================================
    # MATERIAL DE APOYO #1: TOP MOVERS CROSS-ASSET
    # =====================================================
    movers = top_movers_cross_asset(
        segmentos,
        top_n=int(CONFIG["TOP_GANADORES"]),
        bottom_n=int(CONFIG["TOP_PERDEDORES"]),
    )

    # Formato de etiqueta para que se entienda rápido en informe
    movers_plot = movers.copy()
    movers_plot["Activo"] = movers_plot["Activo"].astype(str) + "  —  " + movers_plot["Segmento"].astype(str)

    graficar_snapshot(
        movers_plot[["Activo", "Cambio_%"]],
        titulo="Top Movers — Cross-Asset (Global)",
        subtitulo=period_label + f" · Top {CONFIG['TOP_GANADORES']} / Bottom {CONFIG['TOP_PERDEDORES']}",
        salida=out_root / f"00_Top_Movers_Cross_Asset_{modo}_{STAMP}.png",
        fmt="{:+.2f}%"
    )

    print(f"✅ PNGs (incluye Top Movers) generados en: {out_root}")


def main():
    print("Generando DAILY...")
    run_mode("daily")
    print("Generando WEEKLY...")
    run_mode("weekly")
    print("✅ DONE")


if __name__ == "__main__":
    main()