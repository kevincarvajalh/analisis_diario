# -*- coding: utf-8 -*-
r"""
RESEARCH DESK — MT5 CLIENTE | EXCEL LIMPIO Y ELEGANTE
=====================================================
Qué hace:
- Se conecta directo a la terminal MT5 abierta
- Calcula cambios % diarios y semanales con 2 métodos:
    1) OPEN ACTUAL
    2) CLOSE PREVIO
- Genera hojas VISUALES limpias por mercado con solo:
    * Activo
    * Diario_%
    * Semanal_%
- Genera hojas técnicas aparte para auditoría si quieres revisar detalle
- Usa Yahoo para cruces FX que no están en MT5
- Agrega US10Y vía Yahoo (^TNX)
- Agrega emergentes desde MT5:
    * USDCLP
    * USDMXN
    * USDPEN
    * USDUYU
- Busca COBRE por coincidencia en nombre para encontrar futuros tipo Cobre_May26

Hojas visuales:
- Resumen_Visual
- Sentimiento_Visual
- DivisasMajors_Visual
- DivisasEmergentes_Visual
- Commodities_Visual
- Indices_Visual
- Cripto_Visual
- Acciones_Visual

Hojas técnicas:
- FX_Pairs_Tecnico
- FX_Emergentes_Tecnico
- Sentimiento_Tecnico
- Commodities_Tecnico
- Indices_Tecnico
- Cripto_Tecnico
- Acciones_Tecnico
- DivisasMajors_Tecnico
- Auditoria_Simbolos
- README

Instalar:
py -m pip install MetaTrader5 pandas numpy openpyxl yfinance
"""

from __future__ import annotations

import math
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
import pandas as pd

try:
    import MetaTrader5 as mt5
except ImportError:
    raise SystemExit("❌ Falta MetaTrader5. Instala con: py -m pip install MetaTrader5")

try:
    import yfinance as yf
except ImportError:
    raise SystemExit("❌ Falta yfinance. Instala con: py -m pip install yfinance")

from openpyxl import load_workbook
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# =========================================================
# CONFIG
# =========================================================
CONFIG = {
    "CARPETA_SALIDA": r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\excel_mt5",
    "NOMBRE_EXCEL": "ResearchDesk_MT5_Visual.xlsx",

    # Metodo visual principal:
    # "open"  -> usa open de vela actual
    # "close" -> usa close previo
    "METODO_VISUAL_PRINCIPAL": "open",

    # Precio actual usado
    "PRECIO_ACTUAL_MODO": "bid_first",  # bid_first | last_first | mid

    # Sentimiento desde MT5
    "ALIASES_SENTIMIENTO_MT5": {
        "USDX": ["USDX", "DXY", "USDX."],
        "WTI": ["WTI", "USOIL", "XTIUSD", "CL", "USOil", "WTI.", "USOIL."],
        "XAUUSD": ["XAUUSD", "GOLD", "XAUUSD.", "GOLD."],
        "XAGUSD": ["XAGUSD", "SILVER", "XAGUSD.", "SILVER."],
        "AUDJPY": ["AUDJPY"],
        "BTCUSD": ["BTCUSD", "BTCUSD.", "BTC"],
        "SP": ["SP", "SPX", "SP500", "US500", "SPX500", "US500Cash", "US500m", "US500."],
    },

    # Sentimiento desde Yahoo
    "SENTIMIENTO_YAHOO": {
        "US10Y": "^TNX",
        "AUDCHF": "AUDCHF=X",
        "NZDJPY": "NZDJPY=X",
        "NZDCHF": "NZDCHF=X",
    },

    # FX majors
    "FX_CCY": ["USD", "EUR", "AUD", "NZD", "CAD", "JPY", "GBP", "CHF"],

    # FX desde MT5
    "FX_PAIRS_MT5": [
        "EURUSD", "GBPUSD", "AUDUSD", "NZDUSD",
        "USDCAD", "USDJPY", "USDCHF",
        "EURGBP", "EURAUD", "EURCAD", "EURJPY", "EURCHF",
        "GBPNZD", "GBPJPY", "GBPCHF",
        "AUDNZD", "AUDCAD", "AUDJPY",
        "NZDCAD",
        "CADJPY",
    ],

    # FX emergentes desde MT5
    "FX_EMERGENTES_MT5": [
        "USDCLP", "USDMXN", "USDPEN", "USDUYU",
    ],

    # FX desde Yahoo
    "FX_PAIRS_YAHOO": {
        "EURNZD": "EURNZD=X",
        "GBPAUD": "GBPAUD=X",
        "GBPCAD": "GBPCAD=X",
        "AUDCHF": "AUDCHF=X",
        "NZDJPY": "NZDJPY=X",
        "NZDCHF": "NZDCHF=X",
        "CADCHF": "CADCHF=X",
        "CHFJPY": "CHFJPY=X",
    },

    # Commodities
    "ALIASES_COMMODITIES": {
        "XAUUSD": ["XAUUSD", "GOLD", "XAUUSD.", "GOLD."],
        "XAGUSD": ["XAGUSD", "SILVER", "XAGUSD.", "SILVER."],
        "WTI": ["WTI", "USOIL", "XTIUSD", "CL", "USOil", "WTI.", "USOIL."],
        "COBRE": ["COBRE", "COPPER", "HG", "Copper", "COPPER.", "Copper."],
    },

    # Índices
    "ALIASES_INDICES": {
        "DAX": ["DAX", "DE40", "GER40", "DAX40", "Germany40", "GERMANY40"],
        "UK100": ["UK100", "FTSE100", "UK100Cash", "UK100m", "FTSE", "UK100."],
        "SP": ["SP", "SPX", "SP500", "US500", "SPX500", "US500Cash", "US500m", "US500."],
        "NK": ["NK", "NK225", "JP225", "JPN225", "NIKKEI", "Nikkei225", "JAPAN225"],
    },

    # Cripto
    "CRIPTOS_PRIORIDAD": ["BTCUSD", "ETHUSD", "XRPUSD", "SOLUSD", "ADAUSD", "LTCUSD", "DOGEUSD"],

    # Acciones
    "ACCIONES_PRIORIDAD": ["AAPL", "MSFT", "NVDA", "GOOG", "AMZN", "META", "TSLA"],
}


# =========================================================
# HELPERS
# =========================================================
def pct_change(base: Optional[float], current: Optional[float]) -> Optional[float]:
    if base is None or current is None or base == 0:
        return None
    return ((current - base) / base) * 100.0


def normalize_token(s: str) -> str:
    return re.sub(r"[^A-Z0-9#]+", "", str(s).upper())


def safe_float(v) -> Optional[float]:
    try:
        if v is None:
            return None
        if isinstance(v, pd.Series):
            if v.empty:
                return None
            return safe_float(v.iloc[0])
        if isinstance(v, pd.DataFrame):
            if v.empty:
                return None
            return safe_float(v.iloc[0, 0])
        if isinstance(v, (list, tuple, np.ndarray)):
            if len(v) == 0:
                return None
            return safe_float(v[0])
        return float(v)
    except Exception:
        return None


def trimmed_mean(vals: List[float], trim: float = 0.15) -> float:
    arr = np.array([x for x in vals if x is not None and np.isfinite(x)], dtype=float)
    if arr.size == 0:
        return 0.0
    arr.sort()
    k = int(math.floor(arr.size * trim))
    if arr.size <= 2 * k:
        return float(np.median(arr))
    return float(np.mean(arr[k:arr.size - k]))


def flatten_yahoo_columns(df: pd.DataFrame) -> pd.DataFrame:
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

    rename_map = {}
    for col in out.columns:
        col_s = str(col).strip().lower()
        if col_s.startswith("open"):
            rename_map[col] = "Open"
        elif col_s.startswith("high"):
            rename_map[col] = "High"
        elif col_s.startswith("low"):
            rename_map[col] = "Low"
        elif col_s.startswith("close"):
            rename_map[col] = "Close"
        elif col_s.startswith("adj close"):
            rename_map[col] = "Adj Close"
        elif col_s.startswith("volume"):
            rename_map[col] = "Volume"

    if rename_map:
        out = out.rename(columns=rename_map)

    return out


# =========================================================
# MT5 INIT
# =========================================================
def mt5_init_direct() -> None:
    ok = mt5.initialize()
    if not ok:
        code, msg = mt5.last_error()
        raise RuntimeError(f"❌ No se pudo inicializar MT5. last_error={code} {msg}")

    info = mt5.terminal_info()
    print("✅ MT5 conectado directo con la terminal abierta.")
    if info is not None:
        print(f"Terminal: {getattr(info, 'name', 'N/A')}")
        print(f"Company : {getattr(info, 'company', 'N/A')}")


def mt5_shutdown() -> None:
    try:
        mt5.shutdown()
    except Exception:
        pass


# =========================================================
# SIMBOLOS
# =========================================================
def get_all_mt5_symbols() -> List[str]:
    syms = mt5.symbols_get()
    if syms is None:
        return []
    return [s.name for s in syms if getattr(s, "name", None)]


def ensure_symbol_selected(symbol: str) -> bool:
    info = mt5.symbol_info(symbol)
    if info is None:
        return False
    if info.visible:
        return True
    return bool(mt5.symbol_select(symbol, True))


def find_symbol_exact_or_alias(all_symbols: List[str], aliases: List[str]) -> Optional[str]:
    norm_map = {normalize_token(s): s for s in all_symbols}

    for a in aliases:
        na = normalize_token(a)
        if na in norm_map:
            return norm_map[na]

    for a in aliases:
        na = normalize_token(a)
        for s in all_symbols:
            ns = normalize_token(s)
            if na and (ns.startswith(na) or ns.endswith(na) or na in ns):
                return s
    return None


def find_symbol_by_name_contains(all_symbols: List[str], contains_words: List[str]) -> Optional[str]:
    contains_words_up = [str(x).upper() for x in contains_words if str(x).strip()]
    ranked = []

    for s in all_symbols:
        su = s.upper()
        score = 0
        for w in contains_words_up:
            if w in su:
                score += len(w)
        if score > 0:
            ranked.append((score, len(s), s))

    if not ranked:
        return None

    ranked.sort(key=lambda x: (-x[0], x[1], x[2]))
    return ranked[0][2]


def resolve_sentiment_symbols_mt5(all_symbols: List[str]) -> Dict[str, Optional[str]]:
    out = {}
    for desired, aliases in CONFIG["ALIASES_SENTIMIENTO_MT5"].items():
        if desired == "USDX":
            found = find_symbol_exact_or_alias(all_symbols, aliases)
            if found is None:
                found = find_symbol_by_name_contains(all_symbols, ["USDX"])
            out[desired] = found
        else:
            out[desired] = find_symbol_exact_or_alias(all_symbols, aliases)
    return out


def resolve_commodities_symbols(all_symbols: List[str]) -> Dict[str, Optional[str]]:
    out = {}
    for desired, aliases in CONFIG["ALIASES_COMMODITIES"].items():
        if desired == "COBRE":
            found = find_symbol_exact_or_alias(all_symbols, aliases)
            if found is None:
                found = find_symbol_by_name_contains(all_symbols, ["COBRE", "COPPER", "HG"])
            out[desired] = found
        else:
            out[desired] = find_symbol_exact_or_alias(all_symbols, aliases)
    return out


def resolve_index_symbols(all_symbols: List[str]) -> Dict[str, Optional[str]]:
    return {
        desired: find_symbol_exact_or_alias(all_symbols, aliases)
        for desired, aliases in CONFIG["ALIASES_INDICES"].items()
    }


def resolve_fx_pairs_mt5(all_symbols: List[str]) -> Dict[str, Optional[str]]:
    return {pair: find_symbol_exact_or_alias(all_symbols, [pair]) for pair in CONFIG["FX_PAIRS_MT5"]}


def resolve_fx_emergentes_mt5(all_symbols: List[str]) -> Dict[str, Optional[str]]:
    return {pair: find_symbol_exact_or_alias(all_symbols, [pair]) for pair in CONFIG["FX_EMERGENTES_MT5"]}


def resolve_crypto_symbols(all_symbols: List[str]) -> Dict[str, Optional[str]]:
    out = {}
    for desired in CONFIG["CRIPTOS_PRIORIDAD"]:
        found = find_symbol_exact_or_alias(all_symbols, [desired])
        if found:
            out[desired] = found

    if len(out) < len(CONFIG["CRIPTOS_PRIORIDAD"]):
        for s in all_symbols:
            su = s.upper()
            if any(k in su for k in ["BTC", "ETH", "XRP", "SOL", "ADA", "LTC", "DOGE"]):
                k = normalize_token(s)
                if k not in out and len(out) < len(CONFIG["CRIPTOS_PRIORIDAD"]):
                    out[s] = s
    return out


def resolve_stock_symbols(all_symbols: List[str]) -> Dict[str, Optional[str]]:
    out = {}
    stocks = [s for s in all_symbols if str(s).startswith("#")]

    for w in CONFIG["ACCIONES_PRIORIDAD"]:
        found = find_symbol_exact_or_alias(stocks, [f"#{w}", w])
        if found:
            out[w] = found

    if len(out) < len(CONFIG["ACCIONES_PRIORIDAD"]):
        for s in stocks:
            su = s.upper()
            if any(x in su for x in ["AAPL", "MSFT", "NVDA", "GOOG", "GOOGL", "AMZN", "META", "TSLA"]):
                k = s.lstrip("#")
                if k not in out and len(out) < len(CONFIG["ACCIONES_PRIORIDAD"]):
                    out[k] = s
    return out


# =========================================================
# DATOS MT5
# =========================================================
def get_rates_mt5(symbol: str, timeframe, count: int) -> pd.DataFrame:
    if not symbol:
        return pd.DataFrame()
    if not ensure_symbol_selected(symbol):
        return pd.DataFrame()

    rates = mt5.copy_rates_from_pos(symbol, timeframe, 0, count)
    if rates is None or len(rates) == 0:
        return pd.DataFrame()

    df = pd.DataFrame(rates)
    if "time" in df.columns:
        df["time"] = pd.to_datetime(df["time"], unit="s")
    return df.sort_values("time").reset_index(drop=True)


def get_tick_info(symbol: str) -> Dict[str, Optional[float]]:
    out = {"bid": None, "ask": None, "last": None, "mid": None}
    if not symbol:
        return out
    if not ensure_symbol_selected(symbol):
        return out

    tick = mt5.symbol_info_tick(symbol)
    if tick is None:
        return out

    bid = safe_float(getattr(tick, "bid", None))
    ask = safe_float(getattr(tick, "ask", None))
    last = safe_float(getattr(tick, "last", None))
    mid = None
    if bid is not None and ask is not None and bid > 0 and ask > 0:
        mid = (bid + ask) / 2.0

    out["bid"] = bid
    out["ask"] = ask
    out["last"] = last
    out["mid"] = mid
    return out


def choose_current_price_mt5(tick_info: Dict[str, Optional[float]]) -> Optional[float]:
    bid = tick_info.get("bid")
    ask = tick_info.get("ask")
    last = tick_info.get("last")
    mid = tick_info.get("mid")

    mode = CONFIG["PRECIO_ACTUAL_MODO"]

    if mode == "mid":
        for v in [mid, bid, last, ask]:
            if v is not None and np.isfinite(v) and v > 0:
                return float(v)

    if mode == "last_first":
        for v in [last, bid, ask, mid]:
            if v is not None and np.isfinite(v) and v > 0:
                return float(v)

    for v in [bid, last, ask, mid]:
        if v is not None and np.isfinite(v) and v > 0:
            return float(v)
    return None


def get_current_open_daily_mt5(symbol: str) -> Optional[float]:
    df = get_rates_mt5(symbol, mt5.TIMEFRAME_D1, 5)
    if df.empty:
        return None
    return safe_float(df.iloc[-1]["open"])


def get_current_open_weekly_mt5(symbol: str) -> Optional[float]:
    df = get_rates_mt5(symbol, mt5.TIMEFRAME_W1, 5)
    if df.empty:
        return None
    return safe_float(df.iloc[-1]["open"])


def get_previous_close_daily_mt5(symbol: str) -> Optional[float]:
    df = get_rates_mt5(symbol, mt5.TIMEFRAME_D1, 5)
    if df.empty or len(df) < 2:
        return None
    return safe_float(df.iloc[-2]["close"])


def get_previous_close_weekly_mt5(symbol: str) -> Optional[float]:
    df = get_rates_mt5(symbol, mt5.TIMEFRAME_W1, 5)
    if df.empty or len(df) < 2:
        return None
    return safe_float(df.iloc[-2]["close"])


# =========================================================
# DATOS YAHOO
# =========================================================
def yahoo_download_one(ticker: str, period: str, interval: str) -> pd.DataFrame:
    try:
        df = yf.download(
            tickers=ticker,
            period=period,
            interval=interval,
            progress=False,
            auto_adjust=False,
            threads=False,
            group_by="column",
        )
        if not isinstance(df, pd.DataFrame) or df.empty:
            return pd.DataFrame()
        return flatten_yahoo_columns(df.copy())
    except Exception:
        return pd.DataFrame()


def _extract_last_valid(series_or_df) -> Optional[float]:
    s = series_or_df
    if isinstance(s, pd.DataFrame):
        if s.empty:
            return None
        s = s.iloc[:, 0]
    s = pd.to_numeric(s, errors="coerce").dropna()
    if s.empty:
        return None
    return safe_float(s.iloc[-1])


def _extract_prev_valid(series_or_df) -> Optional[float]:
    s = series_or_df
    if isinstance(s, pd.DataFrame):
        if s.empty:
            return None
        s = s.iloc[:, 0]
    s = pd.to_numeric(s, errors="coerce").dropna()
    if len(s) < 2:
        return None
    return safe_float(s.iloc[-2])


def yahoo_last_price(ticker: str) -> Optional[float]:
    for period, interval in [("1d", "1m"), ("5d", "5m")]:
        df = yahoo_download_one(ticker, period, interval)
        if not df.empty and "Close" in df.columns:
            val = _extract_last_valid(df["Close"])
            if val is not None:
                return val

    df = yahoo_download_one(ticker, "5d", "1d")
    if df.empty or "Close" not in df.columns:
        return None
    return _extract_last_valid(df["Close"])


def yahoo_current_open_daily(ticker: str) -> Optional[float]:
    df = yahoo_download_one(ticker, "10d", "1d")
    if df.empty or "Open" not in df.columns:
        return None
    return _extract_last_valid(df["Open"])


def yahoo_current_open_weekly(ticker: str) -> Optional[float]:
    df = yahoo_download_one(ticker, "6mo", "1wk")
    if df.empty or "Open" not in df.columns:
        return None
    return _extract_last_valid(df["Open"])


def yahoo_previous_close_daily(ticker: str) -> Optional[float]:
    df = yahoo_download_one(ticker, "10d", "1d")
    if df.empty or "Close" not in df.columns:
        return None
    return _extract_prev_valid(df["Close"])


def yahoo_previous_close_weekly(ticker: str) -> Optional[float]:
    df = yahoo_download_one(ticker, "6mo", "1wk")
    if df.empty or "Close" not in df.columns:
        return None
    return _extract_prev_valid(df["Close"])


def yahoo_fetch_minimal_ohlc(ticker: str) -> Dict[str, Optional[float]]:
    return {
        "Current": yahoo_last_price(ticker),
        "Daily_Open": yahoo_current_open_daily(ticker),
        "Daily_Prev_Close": yahoo_previous_close_daily(ticker),
        "Weekly_Open": yahoo_current_open_weekly(ticker),
        "Weekly_Prev_Close": yahoo_previous_close_weekly(ticker),
    }


# =========================================================
# CALCULO UNIFICADO
# =========================================================
def calc_metrics_mt5(symbol: Optional[str]) -> Dict[str, object]:
    if not symbol:
        return {
            "Fuente": "MT5",
            "Simbolo": "",
            "Precio_Actual_Usado": np.nan,
            "Diario_Open_%": np.nan,
            "Diario_ClosePrev_%": np.nan,
            "Semanal_Open_%": np.nan,
            "Semanal_ClosePrev_%": np.nan,
        }

    tick_info = get_tick_info(symbol)
    current_price = choose_current_price_mt5(tick_info)
    open_d1 = get_current_open_daily_mt5(symbol)
    close_d1_prev = get_previous_close_daily_mt5(symbol)
    open_w1 = get_current_open_weekly_mt5(symbol)
    close_w1_prev = get_previous_close_weekly_mt5(symbol)

    return {
        "Fuente": "MT5",
        "Simbolo": symbol,
        "Precio_Actual_Usado": current_price,
        "Diario_Open_%": pct_change(open_d1, current_price),
        "Diario_ClosePrev_%": pct_change(close_d1_prev, current_price),
        "Semanal_Open_%": pct_change(open_w1, current_price),
        "Semanal_ClosePrev_%": pct_change(close_w1_prev, current_price),
    }


def calc_metrics_yahoo(ticker: str) -> Dict[str, object]:
    ohlc = yahoo_fetch_minimal_ohlc(ticker)
    current_price = ohlc["Current"]
    open_d1 = ohlc["Daily_Open"]
    close_d1_prev = ohlc["Daily_Prev_Close"]
    open_w1 = ohlc["Weekly_Open"]
    close_w1_prev = ohlc["Weekly_Prev_Close"]

    return {
        "Fuente": "Yahoo",
        "Simbolo": ticker,
        "Precio_Actual_Usado": current_price,
        "Daily_Open_Raw": open_d1,
        "Daily_Prev_Close_Raw": close_d1_prev,
        "Weekly_Open_Raw": open_w1,
        "Weekly_Prev_Close_Raw": close_w1_prev,
        "Diario_Open_%": pct_change(open_d1, current_price),
        "Diario_ClosePrev_%": pct_change(close_d1_prev, current_price),
        "Semanal_Open_%": pct_change(open_w1, current_price),
        "Semanal_ClosePrev_%": pct_change(close_w1_prev, current_price),
    }


# =========================================================
# TABLAS VISUALES
# =========================================================
def make_visual_df_from_named_sources(
    block_name: str,
    named_mt5: Dict[str, Optional[str]] | None = None,
    named_yahoo: Dict[str, str] | None = None,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    rows_tech = []

    named_mt5 = named_mt5 or {}
    named_yahoo = named_yahoo or {}

    for name, symbol in named_mt5.items():
        m = calc_metrics_mt5(symbol)
        rows_tech.append({
            "Bloque": block_name,
            "Activo": name,
            **m,
        })

    for name, ticker in named_yahoo.items():
        m = calc_metrics_yahoo(ticker)
        rows_tech.append({
            "Bloque": block_name,
            "Activo": name,
            **m,
        })

    tech = pd.DataFrame(rows_tech)

    if tech.empty:
        return pd.DataFrame(columns=["Activo", "Diario_%", "Semanal_%"]), tech

    if CONFIG["METODO_VISUAL_PRINCIPAL"] == "close":
        visual = tech[["Activo", "Diario_ClosePrev_%", "Semanal_ClosePrev_%"]].copy()
        visual.columns = ["Activo", "Diario_%", "Semanal_%"]
    else:
        visual = tech[["Activo", "Diario_Open_%", "Semanal_Open_%"]].copy()
        visual.columns = ["Activo", "Diario_%", "Semanal_%"]

    visual = visual.sort_values("Diario_%", ascending=False, na_position="last").reset_index(drop=True)
    return visual, tech


def build_fx_strength_visual_and_tech(
    pair_map_mt5: Dict[str, Optional[str]],
    pair_map_yahoo: Dict[str, str],
) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    ccy = CONFIG["FX_CCY"]

    contrib_d_open = {k: [] for k in ccy}
    contrib_d_close = {k: [] for k in ccy}
    contrib_w_open = {k: [] for k in ccy}
    contrib_w_close = {k: [] for k in ccy}

    tech_rows = []

    for pair, symbol in pair_map_mt5.items():
        m = calc_metrics_mt5(symbol)
        tech_rows.append({"Bloque": "FX_Pairs", "Activo": pair, **m})

        if not symbol:
            continue

        base, quote = pair[:3], pair[3:]

        d_open = m["Diario_Open_%"]
        d_close = m["Diario_ClosePrev_%"]
        w_open = m["Semanal_Open_%"]
        w_close = m["Semanal_ClosePrev_%"]

        if d_open is not None and np.isfinite(d_open):
            r = d_open / 100.0
            contrib_d_open[base].append(r)
            contrib_d_open[quote].append(-r)

        if d_close is not None and np.isfinite(d_close):
            r = d_close / 100.0
            contrib_d_close[base].append(r)
            contrib_d_close[quote].append(-r)

        if w_open is not None and np.isfinite(w_open):
            r = w_open / 100.0
            contrib_w_open[base].append(r)
            contrib_w_open[quote].append(-r)

        if w_close is not None and np.isfinite(w_close):
            r = w_close / 100.0
            contrib_w_close[base].append(r)
            contrib_w_close[quote].append(-r)

    for pair, ticker in pair_map_yahoo.items():
        m = calc_metrics_yahoo(ticker)
        tech_rows.append({"Bloque": "FX_Pairs", "Activo": pair, **m})

        base, quote = pair[:3], pair[3:]

        d_open = m["Diario_Open_%"]
        d_close = m["Diario_ClosePrev_%"]
        w_open = m["Semanal_Open_%"]
        w_close = m["Semanal_ClosePrev_%"]

        if d_open is not None and np.isfinite(d_open):
            r = d_open / 100.0
            contrib_d_open[base].append(r)
            contrib_d_open[quote].append(-r)

        if d_close is not None and np.isfinite(d_close):
            r = d_close / 100.0
            contrib_d_close[base].append(r)
            contrib_d_close[quote].append(-r)

        if w_open is not None and np.isfinite(w_open):
            r = w_open / 100.0
            contrib_w_open[base].append(r)
            contrib_w_open[quote].append(-r)

        if w_close is not None and np.isfinite(w_close):
            r = w_close / 100.0
            contrib_w_close[base].append(r)
            contrib_w_close[quote].append(-r)

    visual_rows = []
    tech_fx_strength_rows = []

    for cur in ccy:
        d_open = trimmed_mean(contrib_d_open[cur]) * 100.0
        d_close = trimmed_mean(contrib_d_close[cur]) * 100.0
        w_open = trimmed_mean(contrib_w_open[cur]) * 100.0
        w_close = trimmed_mean(contrib_w_close[cur]) * 100.0

        tech_fx_strength_rows.append({
            "Activo": cur,
            "Diario_Open_%": d_open,
            "Diario_ClosePrev_%": d_close,
            "Semanal_Open_%": w_open,
            "Semanal_ClosePrev_%": w_close,
        })

        if CONFIG["METODO_VISUAL_PRINCIPAL"] == "close":
            visual_rows.append({
                "Activo": cur,
                "Diario_%": d_close,
                "Semanal_%": w_close,
            })
        else:
            visual_rows.append({
                "Activo": cur,
                "Diario_%": d_open,
                "Semanal_%": w_open,
            })

    visual = pd.DataFrame(visual_rows).sort_values("Diario_%", ascending=False, na_position="last").reset_index(drop=True)
    tech_pairs = pd.DataFrame(tech_rows)
    tech_strength = pd.DataFrame(tech_fx_strength_rows)

    return visual, tech_pairs, tech_strength


def build_summary_visual(block_map: Dict[str, pd.DataFrame]) -> pd.DataFrame:
    rows = []
    for bloque, df in block_map.items():
        if df.empty:
            continue
        for _, r in df.iterrows():
            rows.append({
                "Mercado": bloque,
                "Activo": r["Activo"],
                "Diario_%": r["Diario_%"],
                "Semanal_%": r["Semanal_%"],
            })
    out = pd.DataFrame(rows)
    if not out.empty:
        out = out.sort_values(["Mercado", "Diario_%"], ascending=[True, False], na_position="last").reset_index(drop=True)
    return out


def build_symbol_audit_table(
    sentiment_mt5: Dict[str, Optional[str]],
    sentiment_yahoo: Dict[str, str],
    fx_mt5: Dict[str, Optional[str]],
    fx_emergentes_mt5: Dict[str, Optional[str]],
    fx_yahoo: Dict[str, str],
    commodities_map: Dict[str, Optional[str]],
    indices_map: Dict[str, Optional[str]],
    crypto_map: Dict[str, Optional[str]],
    stocks_map: Dict[str, Optional[str]],
) -> pd.DataFrame:
    rows = []

    for k, v in sentiment_mt5.items():
        rows.append({"Bloque": "Sentimiento_MT5", "Deseado": k, "Simbolo_Resuelto": v or ""})
    for k, v in sentiment_yahoo.items():
        rows.append({"Bloque": "Sentimiento_Yahoo", "Deseado": k, "Simbolo_Resuelto": v})
    for k, v in fx_mt5.items():
        rows.append({"Bloque": "FX_MT5", "Deseado": k, "Simbolo_Resuelto": v or ""})
    for k, v in fx_emergentes_mt5.items():
        rows.append({"Bloque": "FX_Emergentes_MT5", "Deseado": k, "Simbolo_Resuelto": v or ""})
    for k, v in fx_yahoo.items():
        rows.append({"Bloque": "FX_Yahoo", "Deseado": k, "Simbolo_Resuelto": v})
    for k, v in commodities_map.items():
        rows.append({"Bloque": "Commodities", "Deseado": k, "Simbolo_Resuelto": v or ""})
    for k, v in indices_map.items():
        rows.append({"Bloque": "Indices", "Deseado": k, "Simbolo_Resuelto": v or ""})
    for k, v in crypto_map.items():
        rows.append({"Bloque": "Cripto", "Deseado": k, "Simbolo_Resuelto": v or ""})
    for k, v in stocks_map.items():
        rows.append({"Bloque": "Acciones", "Deseado": k, "Simbolo_Resuelto": v or ""})

    return pd.DataFrame(rows)


# =========================================================
# EXCEL BONITO
# =========================================================
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
NORMAL_FONT = Font(color="1F1F1F", size=10)
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


def export_excel_raw(path_xlsx: Path, sheets: Dict[str, pd.DataFrame]):
    path_xlsx.parent.mkdir(parents=True, exist_ok=True)
    if path_xlsx.exists():
        try:
            path_xlsx.unlink()
        except Exception:
            pass

    with pd.ExcelWriter(path_xlsx, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            sn = sheet_name[:31]
            df.to_excel(writer, sheet_name=sn, index=False)


def beautify_workbook(path_xlsx: Path):
    wb = load_workbook(path_xlsx)

    visual_sheets = {
        "Resumen_Visual",
        "Sentimiento_Visual",
        "DivisasMajors_Visual",
        "DivisasEmergentes_Visual",
        "Commodities_Visual",
        "Indices_Visual",
        "Cripto_Visual",
        "Acciones_Visual",
    }

    for ws in wb.worksheets:
        max_row = ws.max_row
        max_col = ws.max_column

        ws.freeze_panes = "A2"

        for cell in ws[1]:
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = THIN_BORDER

        for row in ws.iter_rows(min_row=2, max_row=max_row, min_col=1, max_col=max_col):
            for cell in row:
                cell.border = THIN_BORDER
                cell.alignment = Alignment(vertical="center")
                cell.font = NORMAL_FONT

        for col_idx in range(1, max_col + 1):
            col_letter = get_column_letter(col_idx)
            header = ws.cell(1, col_idx).value

            if ws.title in visual_sheets:
                if header in {"Activo", "Mercado"}:
                    ws.column_dimensions[col_letter].width = 22
                else:
                    ws.column_dimensions[col_letter].width = 14
            else:
                max_len = 0
                for row_idx in range(1, max_row + 1):
                    val = ws.cell(row=row_idx, column=col_idx).value
                    max_len = max(max_len, len("" if val is None else str(val)))
                ws.column_dimensions[col_letter].width = min(max_len + 2, 24)

        ws.auto_filter.ref = ws.dimensions

        for r in range(2, max_row + 1):
            if r % 2 == 0:
                for c in range(1, max_col + 1):
                    ws.cell(r, c).fill = PatternFill("solid", fgColor="F9FBFD")

        headers = [ws.cell(1, c).value for c in range(1, max_col + 1)]
        for c, header in enumerate(headers, start=1):
            col_letter = get_column_letter(c)
            if str(header).endswith("_%"):
                for r in range(2, max_row + 1):
                    cell = ws.cell(r, c)
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = "0.00"
                if max_row >= 2:
                    ws.conditional_formatting.add(
                        f"{col_letter}2:{col_letter}{max_row}",
                        ColorScaleRule(
                            start_type="num", start_value=-3, start_color="F8696B",
                            mid_type="num", mid_value=0, mid_color="FFEB84",
                            end_type="num", end_value=3, end_color="63BE7B",
                        )
                    )

        for c, header in enumerate(headers, start=1):
            if header in {"Activo", "Mercado", "Deseado", "Simbolo_Resuelto"}:
                for r in range(2, max_row + 1):
                    ws.cell(r, c).alignment = Alignment(horizontal="center", vertical="center")

    wb.save(path_xlsx)


# =========================================================
# MAIN
# =========================================================
def main():
    mt5_init_direct()

    try:
        all_symbols = get_all_mt5_symbols()
        if not all_symbols:
            raise RuntimeError("❌ No se pudieron leer símbolos desde MT5.")

        print(f"Símbolos MT5 detectados: {len(all_symbols)}")

        sentiment_mt5 = resolve_sentiment_symbols_mt5(all_symbols)
        sentiment_yahoo = CONFIG["SENTIMIENTO_YAHOO"].copy()
        fx_mt5 = resolve_fx_pairs_mt5(all_symbols)
        fx_emergentes_mt5 = resolve_fx_emergentes_mt5(all_symbols)
        fx_yahoo = CONFIG["FX_PAIRS_YAHOO"].copy()
        commodities_map = resolve_commodities_symbols(all_symbols)
        indices_map = resolve_index_symbols(all_symbols)
        crypto_map = resolve_crypto_symbols(all_symbols)
        stocks_map = resolve_stock_symbols(all_symbols)

        sentimiento_visual, sentimiento_tech = make_visual_df_from_named_sources(
            "Sentimiento", sentiment_mt5, sentiment_yahoo
        )
        fx_emergentes_visual, fx_emergentes_tech = make_visual_df_from_named_sources(
            "FX_Emergentes", fx_emergentes_mt5, {}
        )
        commodities_visual, commodities_tech = make_visual_df_from_named_sources(
            "Commodities", commodities_map, {}
        )
        indices_visual, indices_tech = make_visual_df_from_named_sources(
            "Indices", indices_map, {}
        )
        cripto_visual, cripto_tech = make_visual_df_from_named_sources(
            "Cripto", crypto_map, {}
        )
        acciones_visual, acciones_tech = make_visual_df_from_named_sources(
            "Acciones", stocks_map, {}
        )

        divisas_visual, fx_pairs_tech, fx_strength_tech = build_fx_strength_visual_and_tech(fx_mt5, fx_yahoo)

        sentiment_order = ["USDX", "US10Y", "WTI", "XAUUSD", "XAGUSD", "AUDJPY", "AUDCHF", "NZDJPY", "NZDCHF", "BTCUSD", "SP"]
        emergentes_order = ["USDCLP", "USDMXN", "USDPEN", "USDUYU"]
        commodities_order = ["XAUUSD", "XAGUSD", "WTI", "COBRE"]
        indices_order = ["DAX", "UK100", "SP", "NK"]

        def order_visual(df: pd.DataFrame, order: List[str]) -> pd.DataFrame:
            if df.empty:
                return df
            out = df.copy()
            out["Activo"] = pd.Categorical(out["Activo"], categories=order, ordered=True)
            out = out.sort_values("Activo", na_position="last").reset_index(drop=True)
            out["Activo"] = out["Activo"].astype(str)
            return out

        sentimiento_visual = order_visual(sentimiento_visual, sentiment_order)
        fx_emergentes_visual = order_visual(fx_emergentes_visual, emergentes_order)
        commodities_visual = order_visual(commodities_visual, commodities_order)
        indices_visual = order_visual(indices_visual, indices_order)

        resumen_visual = build_summary_visual({
            "Sentimiento": sentimiento_visual,
            "DivisasMajors": divisas_visual,
            "DivisasEmergentes": fx_emergentes_visual,
            "Commodities": commodities_visual,
            "Indices": indices_visual,
            "Cripto": cripto_visual,
            "Acciones": acciones_visual,
        })

        auditoria = build_symbol_audit_table(
            sentiment_mt5,
            sentiment_yahoo,
            fx_mt5,
            fx_emergentes_mt5,
            fx_yahoo,
            commodities_map,
            indices_map,
            crypto_map,
            stocks_map,
        )

        readme = pd.DataFrame({
            "Campo": [
                "Metodo visual principal",
                "Diario_%",
                "Semanal_%",
                "FX Yahoo",
                "Sentimiento Yahoo",
                "US10Y",
                "FX Emergentes MT5",
                "COBRE",
            ],
            "Descripcion": [
                CONFIG["METODO_VISUAL_PRINCIPAL"],
                "Si metodo=open usa open actual; si metodo=close usa close previo",
                "Si metodo=open usa open semanal actual; si metodo=close usa close semanal previo",
                "Cruces Yahoo incluidos en FX majors y FX pairs",
                "AUDCHF, NZDJPY, NZDCHF y US10Y incluidos en Sentimiento",
                "US10Y se obtiene desde Yahoo con ticker ^TNX",
                "USDCLP, USDMXN, USDPEN y USDUYU se obtienen desde MT5",
                "Se busca por coincidencia para encontrar futuros tipo Cobre_May26",
            ]
        })

        sheets = {
            "Resumen_Visual": resumen_visual,
            "Sentimiento_Visual": sentimiento_visual,
            "DivisasMajors_Visual": divisas_visual,
            "DivisasEmergentes_Visual": fx_emergentes_visual,
            "Commodities_Visual": commodities_visual,
            "Indices_Visual": indices_visual,
            "Cripto_Visual": cripto_visual,
            "Acciones_Visual": acciones_visual,
            "FX_Pairs_Tecnico": fx_pairs_tech,
            "FX_Emergentes_Tecnico": fx_emergentes_tech,
            "Sentimiento_Tecnico": sentimiento_tech,
            "Commodities_Tecnico": commodities_tech,
            "Indices_Tecnico": indices_tech,
            "Cripto_Tecnico": cripto_tech,
            "Acciones_Tecnico": acciones_tech,
            "DivisasMajors_Tecnico": fx_strength_tech,
            "Auditoria_Simbolos": auditoria,
            "README": readme,
        }

        out_path = Path(CONFIG["CARPETA_SALIDA"]) / CONFIG["NOMBRE_EXCEL"]
        export_excel_raw(out_path, sheets)
        beautify_workbook(out_path)

        print()
        print("✅ Listo.")
        print(f"Excel generado en: {out_path}")
        print("US10Y agregado vía Yahoo (^TNX).")
        print("USDCLP, USDMXN, USDPEN y USDUYU agregados como emergentes MT5.")
        print("Hojas visuales limpias creadas con solo Activo, Diario_% y Semanal_%.")

    finally:
        mt5_shutdown()


if __name__ == "__main__":
    main()