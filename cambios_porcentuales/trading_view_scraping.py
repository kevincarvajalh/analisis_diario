# -*- coding: utf-8 -*-
"""
tv_us10y_ohlc.py
----------------
Extrae OHLCV diario y semanal de TVC:US10Y usando tradingview-scraper
y genera:
- us10y_daily.csv
- us10y_weekly.csv
- us10y_auditoria.xlsx

Requisitos:
    pip install tradingview-scraper pandas xlsxwriter openpyxl

Notas:
- Usa Streamer de tradingview-scraper
- No incluye indicator_id ni indicator_version porque queremos solo OHLCV
- El símbolo objetivo es TVC:US10Y
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional

import pandas as pd

from tradingview_scraper.symbols.stream import Streamer


CONFIG = {
    "exchange": "TVC",
    "symbol": "US10Y",

    # timeframes a exportar
    "daily_timeframe": "1d",
    "weekly_timeframe": "1w",

    # cantidad de velas
    "daily_candles": 500,
    "weekly_candles": 300,

    # exportación
    "output_dir": r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\tradingview_us10y",
    "daily_csv": "us10y_daily.csv",
    "weekly_csv": "us10y_weekly.csv",
    "audit_xlsx": "us10y_auditoria.xlsx",

    # si tu sesión de TradingView exige token JWT para websocket,
    # pégalo aquí. Para solo OHLC normalmente se deja None.
    "websocket_jwt_token": None,
}


def ensure_dir(path_str: str) -> Path:
    p = Path(path_str)
    p.mkdir(parents=True, exist_ok=True)
    return p


def _to_float(x: Any) -> Optional[float]:
    try:
        if x is None:
            return None
        return float(x)
    except Exception:
        return None


def parse_ohlcv_from_packet(packet: Dict[str, Any]) -> List[Dict[str, Any]]:
    """
    Busca estructuras tipo:
    {
      'm': 'du',
      'p': [
        'session_id',
        {
          'sds_1': {
            's': [
              {'i': 9, 'v': [timestamp, open, high, low, close, volume]}
            ]
          }
        }
      ]
    }
    """
    rows: List[Dict[str, Any]] = []

    if not isinstance(packet, dict):
        return rows

    payload = packet.get("p")
    if not isinstance(payload, list):
        return rows

    for item in payload:
        if not isinstance(item, dict):
            continue

        for _, block in item.items():
            if not isinstance(block, dict):
                continue

            series = block.get("s")
            if not isinstance(series, list):
                continue

            for candle in series:
                if not isinstance(candle, dict):
                    continue

                vals = candle.get("v")
                if not isinstance(vals, list) or len(vals) < 6:
                    continue

                ts, o, h, l, c, v = vals[:6]

                rows.append({
                    "timestamp": int(float(ts)),
                    "datetime_utc": pd.to_datetime(ts, unit="s", utc=True),
                    "open": _to_float(o),
                    "high": _to_float(h),
                    "low": _to_float(l),
                    "close": _to_float(c),
                    "volume": _to_float(v),
                })

    return rows


def normalize_stream_result(result: Any) -> List[Dict[str, Any]]:
    """
    Streamer con export_result=True suele devolver JSON/list/dict.
    Normalizamos eso a una lista de packets.
    """
    if isinstance(result, dict):
        return [result]
    if isinstance(result, list):
        return [x for x in result if isinstance(x, dict)]
    return []


def fetch_ohlcv_history(
    exchange: str,
    symbol: str,
    timeframe: str,
    numb_price_candles: int,
    websocket_jwt_token: Optional[str] = None,
) -> pd.DataFrame:
    streamer = Streamer(
        export_result=True,
        export_type="json",
        websocket_jwt_token=websocket_jwt_token,
    )

    result = streamer.stream(
        exchange=exchange,
        symbol=symbol,
        timeframe=timeframe,
        numb_price_candles=numb_price_candles,
        # Importante: no pasamos indicator_id ni indicator_version
        # porque solo queremos OHLCV
    )

    packets = normalize_stream_result(result)

    all_rows: List[Dict[str, Any]] = []
    for packet in packets:
        all_rows.extend(parse_ohlcv_from_packet(packet))

    if not all_rows:
        raw_preview = Path(CONFIG["output_dir"]) / f"debug_raw_{exchange}_{symbol}_{timeframe}.json"
        with raw_preview.open("w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2, default=str)
        raise RuntimeError(
            f"No se pudo parsear OHLCV para {exchange}:{symbol} {timeframe}. "
            f"Revisar: {raw_preview}"
        )

    df = pd.DataFrame(all_rows).drop_duplicates(subset=["timestamp"]).sort_values("timestamp").reset_index(drop=True)

    df["exchange"] = exchange
    df["symbol"] = symbol
    df["timeframe"] = timeframe

    ordered_cols = [
        "exchange", "symbol", "timeframe",
        "timestamp", "datetime_utc",
        "open", "high", "low", "close", "volume",
    ]
    return df[ordered_cols].copy()


def build_audit_sheet(df_daily: pd.DataFrame, df_weekly: pd.DataFrame) -> pd.DataFrame:
    rows: List[Dict[str, Any]] = []

    def summarize(df: pd.DataFrame, label: str) -> Dict[str, Any]:
        if df.empty:
            return {
                "dataset": label,
                "rows": 0,
                "first_datetime_utc": "",
                "last_datetime_utc": "",
                "min_low": None,
                "max_high": None,
                "null_open": 0,
                "null_high": 0,
                "null_low": 0,
                "null_close": 0,
                "null_volume": 0,
                "duplicate_timestamps": 0,
                "status": "empty",
            }

        duplicate_ts = int(df["timestamp"].duplicated().sum())

        return {
            "dataset": label,
            "rows": len(df),
            "first_datetime_utc": str(df["datetime_utc"].iloc[0]),
            "last_datetime_utc": str(df["datetime_utc"].iloc[-1]),
            "min_low": df["low"].min(),
            "max_high": df["high"].max(),
            "null_open": int(df["open"].isna().sum()),
            "null_high": int(df["high"].isna().sum()),
            "null_low": int(df["low"].isna().sum()),
            "null_close": int(df["close"].isna().sum()),
            "null_volume": int(df["volume"].isna().sum()),
            "duplicate_timestamps": duplicate_ts,
            "status": "ok" if duplicate_ts == 0 else "revisar",
        }

    rows.append(summarize(df_daily, "US10Y_DAILY"))
    rows.append(summarize(df_weekly, "US10Y_WEEKLY"))

    return pd.DataFrame(rows)


def export_outputs(df_daily: pd.DataFrame, df_weekly: pd.DataFrame, out_dir: Path) -> Dict[str, str]:
    daily_csv = out_dir / CONFIG["daily_csv"]
    weekly_csv = out_dir / CONFIG["weekly_csv"]
    audit_xlsx = out_dir / CONFIG["audit_xlsx"]

    df_daily.to_csv(daily_csv, index=False, encoding="utf-8-sig")
    df_weekly.to_csv(weekly_csv, index=False, encoding="utf-8-sig")

    df_audit = build_audit_sheet(df_daily, df_weekly)

    with pd.ExcelWriter(audit_xlsx, engine="xlsxwriter") as writer:
        df_daily.to_excel(writer, sheet_name="US10Y_Daily", index=False)
        df_weekly.to_excel(writer, sheet_name="US10Y_Weekly", index=False)
        df_audit.to_excel(writer, sheet_name="Auditoria", index=False)

        workbook = writer.book
        header_fmt = workbook.add_format({
            "bold": True,
            "font_color": "white",
            "bg_color": "#1F4E78",
            "border": 1,
            "align": "center",
            "valign": "vcenter",
        })
        text_fmt = workbook.add_format({"border": 1})
        num_fmt = workbook.add_format({"border": 1, "num_format": "0.0000"})

        for sheet_name, df in {
            "US10Y_Daily": df_daily,
            "US10Y_Weekly": df_weekly,
            "Auditoria": df_audit,
        }.items():
            ws = writer.sheets[sheet_name]
            for i, col in enumerate(df.columns):
                ws.write(0, i, col, header_fmt)
                width = max(len(str(col)) + 2, 14)
                ws.set_column(i, i, width, text_fmt)

            # columnas numéricas típicas
            for col_name in ["open", "high", "low", "close", "volume", "min_low", "max_high"]:
                if col_name in df.columns:
                    idx = df.columns.get_loc(col_name)
                    ws.set_column(idx, idx, 14, num_fmt)

            ws.freeze_panes(1, 0)
            ws.autofilter(0, 0, len(df), max(len(df.columns) - 1, 0))

    return {
        "daily_csv": str(daily_csv),
        "weekly_csv": str(weekly_csv),
        "audit_xlsx": str(audit_xlsx),
    }


def run_us10y_module() -> Dict[str, str]:
    out_dir = ensure_dir(CONFIG["output_dir"])

    df_daily = fetch_ohlcv_history(
        exchange=CONFIG["exchange"],
        symbol=CONFIG["symbol"],
        timeframe=CONFIG["daily_timeframe"],
        numb_price_candles=CONFIG["daily_candles"],
        websocket_jwt_token=CONFIG["websocket_jwt_token"],
    )

    df_weekly = fetch_ohlcv_history(
        exchange=CONFIG["exchange"],
        symbol=CONFIG["symbol"],
        timeframe=CONFIG["weekly_timeframe"],
        numb_price_candles=CONFIG["weekly_candles"],
        websocket_jwt_token=CONFIG["websocket_jwt_token"],
    )

    return export_outputs(df_daily, df_weekly, out_dir)


if __name__ == "__main__":
    result = run_us10y_module()
    print("Listo.")
    print("Daily CSV :", result["daily_csv"])
    print("Weekly CSV:", result["weekly_csv"])
    print("Audit XLSX:", result["audit_xlsx"])