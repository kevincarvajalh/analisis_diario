# -*- coding: utf-8 -*-
import pandas as pd
import re
from datetime import datetime, timedelta, date, time
from bs4 import BeautifulSoup
from cloudscraper import create_scraper
import requests
import locale
from pathlib import Path

# ----------------------------------------------------------------------------------------------------
# CONFIGURACION
# ----------------------------------------------------------------------------------------------------

# Speaks solo semana actual y/o proxima
SHOW_SPEAKS_CURRENT = False
SHOW_SPEAKS_NEXT = False

# Impact filter para calendarios ForexFactory:
# True  -> solo High
# False -> High + Medium
ONLY_HIGH_IMPACT = True

# ForexFactory: regex speaks
SPEAK_REGEX = r"(?:speak|speaks|speech|remarks|testif|testimony|hearing|press conf|press conference|statement|q&a|qa|interview)"

# TradingView: objetivo reportable (Chile/Mexico)
TV_ALLOWED_COUNTRY_CODES = {"CL", "MX"}
TV_ALLOWED_COUNTRY_NAMES = {"chile", "mexico", "méxico"}
TV_LATAM_CURRENCIES_RAW = {"CLP", "CLF", "MXN", "CL"}

# TradingView: SOLO estas categorias
TV_ALLOWED_CATEGORIES = {
    "Inflacion",
    "Bancos Centrales",
    "Crecimiento",
    "Empleo",
    "Consumidor",
    "Actividad Economica"
}

# TradingView: impactos forzados por categoria
TV_CATEGORY_IMPACT = {
    "Inflacion": "High",
    "Bancos Centrales": "High",
    "Crecimiento": "High",
    "Empleo": "Medium",
    "Consumidor": "Medium",
    "Actividad Economica": "Medium",
}

# TradingView: remover speeches/auctions
TV_REMOVE_SPEECHES_AUCTIONS = True

# Normalizacion final: Chile sale como CLP aunque venga CLF
TV_NORMALIZE_CHILE_TO_CLP = True

# ForexFactory: divisas a mantener
FF_G10_CURRENCIES = {"USD", "EUR", "GBP", "AUD", "NZD", "CAD", "JPY"}

# Debug opcional de TradingView
TV_DEBUG = False

# Ruta de salida
OUTPUT_DIR = Path(
    r"C:\Users\KevinCarvajal\OneDrive - CAPITARIA\Documentos\analisis diarios\multi_scraping\outputs\datos_de_la_semana"
)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# ----------------------------------------------------------------------------------------------------
# LOCALE + FECHAS BASE
# ----------------------------------------------------------------------------------------------------
try:
    locale.setlocale(locale.LC_TIME, "es_ES.UTF-8")
except locale.Error:
    try:
        locale.setlocale(locale.LC_TIME, "es_ES")
    except locale.Error:
        pass

HOY = datetime.now().date()
FECHA_INICIO_SEMANA = HOY - timedelta(days=HOY.weekday())  # lunes


# ----------------------------------------------------------------------------------------------------
# AUXILIARES
# ----------------------------------------------------------------------------------------------------
def get_page_html(url: str):
    scraper = create_scraper()
    try:
        r = scraper.get(url, timeout=20)
        r.raise_for_status()
        return r.text
    except requests.exceptions.RequestException:
        return None


def parse_number(value, event_name="", column=""):
    if value is None:
        return "–"

    value = str(value).replace(",", "").strip().upper()

    if value in ["UNKNOWN", "", "-", "NAN", "NONE"]:
        return "–"

    if value.endswith(("K", "M", "T", "B")):
        value = value[:-1]

    if value.endswith("%"):
        return value

    try:
        num = float(value)

        if column == "Actual" and "pmi" in str(event_name).lower() and num > 90 and num % 10 == 0:
            return f"{num / 10:.1f}"

        if any(x in str(event_name).lower() for x in ["cpi", "inflation", "price index", "core", "ipc", "inflaci"]):
            return f"{num:.2f}%"

        if num.is_integer():
            return f"{int(num)}"
        return f"{num}"

    except ValueError:
        return str(value).strip()


def get_week_date_range(week_type: str):
    if week_type == "current":
        start = FECHA_INICIO_SEMANA
    elif week_type == "next":
        start = FECHA_INICIO_SEMANA + timedelta(days=7)
    elif week_type == "last":
        start = FECHA_INICIO_SEMANA - timedelta(days=7)
    else:
        start = FECHA_INICIO_SEMANA

    end = start + timedelta(days=6)
    return start, end


def _first_existing_col(df: pd.DataFrame, candidates):
    for c in candidates:
        if c in df.columns:
            return c
    return None


# ----------------------------------------------------------------------------------------------------
# TRADINGVIEW ECONOMIC CALENDAR (CHILE + MEXICO)
# ----------------------------------------------------------------------------------------------------
TV_URL = "https://economic-calendar.tradingview.com/events"


def _iso(dt: datetime) -> str:
    return dt.strftime("%Y-%m-%dT%H:%M:%S.000Z")


def tv_session():
    s = requests.Session()
    s.headers.update({
        "Origin": "https://es.tradingview.com",
        "Referer": "https://es.tradingview.com/economic-calendar/",
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/json, text/plain, */*",
    })
    return s


CATEGORIAS_PATTERNS = {
    "Inflacion": [
        r"\bcpi\b", r"\bcore cpi\b", r"\binflation\b", r"\bpce\b",
        r"\bcore pce\b", r"\bppi\b", r"producer price", r"\bdeflator\b",
        r"price index", r"\bhicp\b", r"\bipc\b", r"inflaci"
    ],
    "Bancos Centrales": [
        r"rate decision", r"\binterest rate\b", r"\bpolicy rate\b", r"\bcash rate\b",
        r"monetary policy", r"policy statement", r"\bminutes\b", r"press conference",
        r"\btarget rate\b", r"tasa", r"tipos de inter", r"bank of mexico", r"banxico", r"bcch"
    ],
    "Crecimiento": [
        r"\bgdp\b", r"gross domestic product", r"\beconomic growth\b", r"\bpib\b"
    ],
    "Empleo": [
        r"\bemployment\b", r"\bunemployment\b", r"\bjolts\b",
        r"jobless claims", r"\bclaims\b",
        r"\bwage\b", r"\bearnings\b", r"\blabor\b", r"\blabour\b",
        r"desempleo", r"empleo"
    ],
    "Consumidor": [
        r"retail sales", r"consumer confidence", r"consumer sentiment",
        r"personal income", r"personal spending",
        r"ventas minoristas", r"confianza del consumidor", r"consumo"
    ],
    "Actividad Economica": [
        r"\bpmi\b", r"\bism\b", r"industrial production",
        r"\bmanufacturing\b", r"\bservices\b",
        r"trade balance", r"\bexports\b", r"\bimports\b",
        r"actividad", r"producci", r"imacec", r"igae",
        r"\bcopper\b", r"\bmining\b", r"\bminería\b", r"\bminer[íi]a\b",
        r"\bproduction\b", r"\bproducci[óo]n\b", r"\boutput\b"
    ],
}

CATEGORIAS_REGEX = {
    cat: [re.compile(p, re.IGNORECASE) for p in pats]
    for cat, pats in CATEGORIAS_PATTERNS.items()
}

PRIORIDAD_CATEGORIAS = [
    "Inflacion",
    "Bancos Centrales",
    "Empleo",
    "Crecimiento",
    "Consumidor",
    "Actividad Economica"
]


def clasificar_categoria_prioritaria(evento: str) -> str:
    if not isinstance(evento, str) or not evento.strip():
        return "Otros"

    texto = evento.strip()

    for cat in PRIORIDAD_CATEGORIAS:
        if any(rx.search(texto) for rx in CATEGORIAS_REGEX.get(cat, [])):
            return cat

    return "Otros"


def infer_country_and_currency_tv(raw: pd.DataFrame) -> pd.DataFrame:
    df = raw.copy()

    ccy_col = _first_existing_col(df, ["currency", "ccy"])
    if ccy_col:
        df["currency_norm"] = df[ccy_col].astype(str).str.upper().replace({"NAN": "", "NONE": ""})
    else:
        df["currency_norm"] = ""

    cc_col = _first_existing_col(df, ["countryCode", "country_code", "countrycode", "countryISO2", "iso2"])
    if cc_col:
        df["country_code_norm"] = df[cc_col].astype(str).str.upper()
    else:
        df["country_code_norm"] = ""

    cn_col = _first_existing_col(df, ["country", "countryName", "country_name", "nation", "location", "regionName"])
    if cn_col:
        df["country_name_norm"] = df[cn_col].astype(str).str.strip().str.lower()
    else:
        df["country_name_norm"] = ""

    code_to_ccy = {"CL": "CLP", "MX": "MXN"}
    df.loc[
        (df["currency_norm"] == "") & (df["country_code_norm"].isin(code_to_ccy)),
        "currency_norm"
    ] = df["country_code_norm"].map(code_to_ccy)

    name_to_ccy = {"chile": "CLP", "mexico": "MXN", "méxico": "MXN"}
    df.loc[
        (df["currency_norm"] == "") & (df["country_name_norm"].isin(name_to_ccy)),
        "currency_norm"
    ] = df["country_name_norm"].map(name_to_ccy)

    df.loc[df["currency_norm"] == "CL", "currency_norm"] = "CLP"

    return df


def fetch_tv_latam_calendar(start_date: date, end_date: date) -> pd.DataFrame:
    start_dt = datetime.combine(start_date, time(0, 0, 0))
    end_dt = datetime.combine(end_date + timedelta(days=1), time(0, 0, 0))

    print(f"🔄 [TradingView] Chile/México desde {start_date} hasta {end_date}")

    s = tv_session()
    params = {"from": _iso(start_dt), "to": _iso(end_dt)}

    r = s.get(TV_URL, params=params, timeout=30)
    r.raise_for_status()
    j = r.json()

    raw = pd.DataFrame(j.get("result", []))
    if raw.empty:
        return pd.DataFrame(columns=["Date", "Hour_FF", "Currency", "Event", "Actual", "Forecast", "Previous", "Impact"])

    if TV_DEBUG:
        print("🧾 [TV_DEBUG] columnas:", list(raw.columns))

    ts_col = _first_existing_col(raw, ["timestamp", "time", "datetime", "releaseTime", "date"])
    dt = pd.Series(pd.NaT, index=raw.index)

    if ts_col:
        s_num = pd.to_numeric(raw[ts_col], errors="coerce")
        sample = s_num.dropna()

        if not sample.empty:
            m = float(sample.mean())
            if m >= 1e17:
                dt = pd.to_datetime(s_num, unit="ns", utc=True, errors="coerce")
            elif m >= 1e11:
                dt = pd.to_datetime(s_num, unit="ms", utc=True, errors="coerce")
            elif m >= 1e9:
                dt = pd.to_datetime(s_num, unit="s", utc=True, errors="coerce")
            else:
                dt = pd.to_datetime(raw[ts_col].astype(str), utc=True, errors="coerce")
        else:
            dt = pd.to_datetime(raw[ts_col].astype(str), utc=True, errors="coerce")

    raw["TimeUTC"] = pd.to_datetime(dt, utc=True, errors="coerce").dt.tz_localize(None)

    raw2 = infer_country_and_currency_tv(raw)

    mask_ccy = raw2["currency_norm"].isin(TV_LATAM_CURRENCIES_RAW)
    mask_code = raw2["country_code_norm"].isin(TV_ALLOWED_COUNTRY_CODES)
    mask_name = raw2["country_name_norm"].isin(TV_ALLOWED_COUNTRY_NAMES)

    raw2 = raw2[mask_ccy | mask_code | mask_name].copy()

    if TV_DEBUG:
        print(f"🧾 [TV_DEBUG] post filtro país: {len(raw2)}")

    if raw2.empty:
        return pd.DataFrame(columns=["Date", "Hour_FF", "Currency", "Event", "Actual", "Forecast", "Previous", "Impact"])

    event_col = _first_existing_col(raw2, ["event", "title", "name"])
    raw2["event_norm"] = raw2[event_col].astype(str) if event_col else ""

    if TV_REMOVE_SPEECHES_AUCTIONS:
        raw2 = raw2[
            ~raw2["event_norm"].str.contains(
                r"speak|speech|remarks|auction|bond auction|t-bill|bill auction|debt auction",
                case=False,
                na=False
            )
        ].copy()

    if raw2.empty:
        return pd.DataFrame(columns=["Date", "Hour_FF", "Currency", "Event", "Actual", "Forecast", "Previous", "Impact"])

    raw2["categoria_macro"] = raw2["event_norm"].apply(clasificar_categoria_prioritaria)
    raw2 = raw2[raw2["categoria_macro"].isin(TV_ALLOWED_CATEGORIES)].copy()

    if raw2.empty:
        return pd.DataFrame(columns=["Date", "Hour_FF", "Currency", "Event", "Actual", "Forecast", "Previous", "Impact"])

    raw2["Impact"] = raw2["categoria_macro"].map(TV_CATEGORY_IMPACT).fillna("Medium")

    def _pick(df, dst, alts):
        if dst in df.columns:
            return
        for a in alts:
            if a in df.columns:
                df[dst] = df[a]
                return
        df[dst] = None

    _pick(raw2, "actual", ["act", "value", "actualValue", "actual_value"])
    _pick(raw2, "forecast", ["fcst", "consensus", "forecastValue", "forecast_value"])
    _pick(raw2, "previous", ["prev", "previousValue", "previous_value"])

    raw2["Date"] = pd.to_datetime(raw2["TimeUTC"], errors="coerce").dt.strftime("%d-%m-%Y")
    raw2["Hour_FF"] = pd.to_datetime(raw2["TimeUTC"], errors="coerce").dt.strftime("%H:%M")

    raw2["Currency"] = raw2["currency_norm"].astype(str)
    raw2["Event"] = raw2["event_norm"].astype(str)

    raw2["Actual"] = raw2.apply(lambda r: parse_number(r.get("actual", ""), r.get("Event", ""), "Actual"), axis=1)
    raw2["Forecast"] = raw2.apply(lambda r: parse_number(r.get("forecast", ""), r.get("Event", ""), "Forecast"), axis=1)
    raw2["Previous"] = raw2.apply(lambda r: parse_number(r.get("previous", ""), r.get("Event", ""), "Previous"), axis=1)

    cols_out = ["Date", "Hour_FF", "Currency", "Event", "Actual", "Forecast", "Previous", "Impact"]
    out = raw2[cols_out].copy().astype(str)

    if TV_NORMALIZE_CHILE_TO_CLP:
        out["Currency"] = out["Currency"].replace({"CLF": "CLP", "CL": "CLP"})

    if TV_NORMALIZE_CHILE_TO_CLP:
        out = out[out["Currency"].isin({"CLP", "MXN"})].copy()
    else:
        out = out[out["Currency"].isin({"CLP", "CLF", "MXN"})].copy()

    print(f"✅ TradingView Chile/México: {len(out)} eventos relevantes encontrados.")
    return out


# ----------------------------------------------------------------------------------------------------
# FOREXFACTORY (G10)
# ----------------------------------------------------------------------------------------------------
def get_forex_calendar(week_type="current", show_speaks=False):
    type_map = {
        "current": ("semana actual", ""),
        "next": ("próxima semana", "?week=next"),
        "last": ("semana pasada", "?week=last"),
    }

    display_name, url_suffix = type_map.get(week_type, ("semana actual", ""))
    print(f"🤖 [ForexFactory] Calendario ({display_name})... (speaks={'ON' if show_speaks else 'OFF'})")

    url = f"https://www.forexfactory.com/calendar{url_suffix}"

    cols_ff = ["Date", "Hour_FF", "Currency", "Event", "Actual", "Forecast", "Previous", "Impact", "Hour_sort"]

    html = get_page_html(url)
    if not html:
        print("⚠️ No se pudo obtener HTML de ForexFactory.")
        return pd.DataFrame(columns=cols_ff)

    soup = BeautifulSoup(html, "html.parser")
    table = soup.find("table", class_="calendar__table")

    if not table:
        print("⚠️ No se encontró tabla calendar__table.")
        return pd.DataFrame(columns=cols_ff)

    data = []
    current_date_str = None
    last_valid_time_raw = "–"

    month_map = {
        "Jan": "01", "Feb": "02", "Mar": "03", "Apr": "04", "May": "05",
        "Jun": "06", "Jul": "07", "Aug": "08", "Sep": "09", "Oct": "10",
        "Nov": "11", "Dec": "12",
    }

    rows = table.find_all("tr", class_="calendar__row")

    for row in rows:
        date_cell = row.find("td", class_="calendar__date")
        if date_cell and "calendar__row--new-day" in row.get("class", []):
            date_text = date_cell.text.strip()
            m = re.search(r"([a-zA-Z]{3}) (\d{1,2})", date_text or "")
            if m:
                current_date_str = f"{m.group(1)} {m.group(2)}"

        time_cell = row.find("td", class_="calendar__time")
        if not time_cell:
            continue

        raw_time = (time_cell.text or "").strip()
        raw_low = raw_time.lower()

        if raw_low in ["all day", "all-day"]:
            hour_ff = "All Day"
            hour_sort = "00:00"
        elif raw_time == "":
            hour_ff = last_valid_time_raw if last_valid_time_raw not in ["", "–"] else "–"
            hour_sort = hour_ff
        else:
            hour_ff = raw_time
            hour_sort = raw_time
            last_valid_time_raw = raw_time

        currency_cell = row.find("td", class_="calendar__currency")
        event_cell = row.find("td", class_="calendar__event")
        actual_cell = row.find("td", class_="calendar__actual")
        forecast_cell = row.find("td", class_="calendar__forecast")
        previous_cell = row.find("td", class_="calendar__previous")
        impact_cell = row.find("td", class_="calendar__impact")

        if not (currency_cell and event_cell and current_date_str):
            continue

        currency = currency_cell.text.strip().upper()
        if currency not in FF_G10_CURRENCIES:
            continue

        event_span = event_cell.find("span")
        event = event_span.text.strip() if event_span else event_cell.text.strip()

        impact_level = "-"
        if impact_cell:
            span_icon = impact_cell.find("span")
            if span_icon:
                title = (span_icon.get("title") or "").lower()
                classes = " ".join(span_icon.get("class", [])).lower()

                if "high impact" in title:
                    impact_level = "High"
                elif "medium impact" in title:
                    impact_level = "Medium"
                elif "low impact" in title:
                    impact_level = "Low"
                elif "holiday" in title or "non-economic" in title:
                    impact_level = "Holiday"
                else:
                    if "impact-red" in classes:
                        impact_level = "High"
                    elif "impact-ora" in classes:
                        impact_level = "Medium"
                    elif "impact-ylw" in classes:
                        impact_level = "Low"
                    elif "impact-gry" in classes or "impact-grn" in classes:
                        impact_level = "Holiday"

        actual = parse_number(actual_cell.text.strip() if actual_cell else "", event, "Actual")
        forecast = parse_number(forecast_cell.text.strip() if forecast_cell else "", event, "Forecast")
        previous = parse_number(previous_cell.text.strip() if previous_cell else "", event, "Previous")

        partes = current_date_str.split()
        mes = month_map.get(partes[0], "01")
        dia = partes[1].zfill(2)

        # Ajuste simple de año basado en la semana consultada
        today = datetime.now().date()
        current_year = today.year

        if week_type == "next" and today.month == 12 and mes == "01":
            year_to_use = current_year + 1
        elif week_type == "last" and today.month == 1 and mes == "12":
            year_to_use = current_year - 1
        else:
            year_to_use = current_year

        fecha_formato = f"{dia}-{mes}-{year_to_use}"

        data.append({
            "Date": fecha_formato,
            "Hour_FF": hour_ff,
            "Currency": currency,
            "Event": event,
            "Actual": actual,
            "Forecast": forecast,
            "Previous": previous,
            "Impact": impact_level,
            "Hour_sort": hour_sort,
        })

    df_ff = pd.DataFrame(data, columns=cols_ff) if data else pd.DataFrame(columns=cols_ff)
    df_ff = df_ff.astype(str)

    print(f"✅ [ForexFactory] {len(df_ff)} eventos brutos para {display_name} (G10 filtrado).")

    if not df_ff.empty:
        before = len(df_ff)

        mask_impact = df_ff["Impact"].isin(["High"]) if ONLY_HIGH_IMPACT else df_ff["Impact"].isin(["High", "Medium"])

        if show_speaks:
            mask_is_speak = df_ff["Event"].astype(str).str.contains(SPEAK_REGEX, case=False, na=False, regex=True)
            mask_speak_ok_impact = df_ff["Impact"].isin(["High", "Medium"])
            mask_speak = mask_is_speak & mask_speak_ok_impact
        else:
            mask_speak = pd.Series(False, index=df_ff.index)

        df_ff = df_ff[mask_impact | mask_speak].copy()

        print(
            f"🔎 [ForexFactory] filtro "
            f"{'High' if ONLY_HIGH_IMPACT else 'Medium/High'}"
            f"{' + speaks(M/H)' if show_speaks else ''}: "
            f"{before} → {len(df_ff)}"
        )

    return df_ff


# ----------------------------------------------------------------------------------------------------
# COMBINADO POR TIPO DE SEMANA
# ----------------------------------------------------------------------------------------------------
def get_calendar(week_type="current"):
    week_start, week_end = get_week_date_range(week_type)

    if week_type == "current":
        show_speaks = SHOW_SPEAKS_CURRENT
    elif week_type == "next":
        show_speaks = SHOW_SPEAKS_NEXT
    else:
        show_speaks = False

    df_ff = get_forex_calendar(week_type=week_type, show_speaks=show_speaks)
    df_tv = fetch_tv_latam_calendar(week_start, week_end)

    base_cols = ["Date", "Hour_FF", "Currency", "Event", "Actual", "Forecast", "Previous", "Impact"]

    if df_ff.empty and df_tv.empty:
        df = pd.DataFrame(columns=base_cols)
    elif df_ff.empty:
        df = df_tv.copy()
    elif df_tv.empty:
        df = df_ff.copy()
    else:
        df = pd.concat([df_ff, df_tv], ignore_index=True)

    if not df.empty:
        df["Date_dt"] = pd.to_datetime(df["Date"], format="%d-%m-%Y", errors="coerce")

        if "Hour_sort" in df.columns:
            df["Hour_sort"] = df["Hour_sort"].fillna("").astype(str)
            df = df.sort_values(by=["Date_dt", "Hour_sort"])
        else:
            df = df.sort_values(by=["Date_dt", "Hour_FF"])

        df.drop(columns=["Date_dt", "Hour_sort"], inplace=True, errors="ignore")
        df = df[base_cols].copy()

    return df


# ----------------------------------------------------------------------------------------------------
# EXPORTAR
# ----------------------------------------------------------------------------------------------------
def export_excel(df_current: pd.DataFrame, df_next: pd.DataFrame, out_path: Path):
    base_cols = ["Date", "Hour_FF", "Currency", "Event", "Actual", "Forecast", "Previous", "Impact"]

    with pd.ExcelWriter(out_path, engine="xlsxwriter") as writer:
        workbook = writer.book

        fmt_header = workbook.add_format({
            "bold": True,
            "align": "center",
            "valign": "vcenter",
            "bg_color": "#1F4E78",
            "font_color": "white",
            "border": 1
        })

        fmt_cell = workbook.add_format({
            "border": 1,
            "valign": "vcenter"
        })

        fmt_center = workbook.add_format({
            "border": 1,
            "align": "center",
            "valign": "vcenter"
        })

        fmt_high = workbook.add_format({
            "border": 1,
            "align": "center",
            "valign": "vcenter",
            "bg_color": "#FDE9D9",
            "font_color": "#9C0006",
            "bold": True
        })

        fmt_medium = workbook.add_format({
            "border": 1,
            "align": "center",
            "valign": "vcenter",
            "bg_color": "#FFF2CC",
            "font_color": "#7F6000",
            "bold": True
        })

        fmt_low = workbook.add_format({
            "border": 1,
            "align": "center",
            "valign": "vcenter",
            "bg_color": "#E2F0D9",
            "font_color": "#375623"
        })

        fmt_holiday = workbook.add_format({
            "border": 1,
            "align": "center",
            "valign": "vcenter",
            "bg_color": "#EDEDED",
            "font_color": "#666666"
        })

        sheets = [
            ("Semana Actual", df_current),
            ("Proxima Semana", df_next),
        ]

        for sheet_name, df in sheets:
            if df.empty:
                df = pd.DataFrame(columns=base_cols)
            else:
                df = df[base_cols].copy()

            df.to_excel(writer, sheet_name=sheet_name, index=False)
            ws = writer.sheets[sheet_name]

            for col_num, col_name in enumerate(df.columns):
                ws.write(0, col_num, col_name, fmt_header)

            ws.set_column("A:A", 12, fmt_center)  # Date
            ws.set_column("B:B", 10, fmt_center)  # Hour
            ws.set_column("C:C", 10, fmt_center)  # Currency
            ws.set_column("D:D", 55, fmt_cell)    # Event
            ws.set_column("E:G", 14, fmt_center)  # Actual, Forecast, Previous
            ws.set_column("H:H", 12, fmt_center)  # Impact

            for row in range(1, len(df) + 1):
                impact = str(df.iloc[row - 1]["Impact"]).strip()

                for col in range(len(df.columns)):
                    value = df.iloc[row - 1, col]

                    if col == 7:  # Impact column
                        if impact == "High":
                            ws.write(row, col, value, fmt_high)
                        elif impact == "Medium":
                            ws.write(row, col, value, fmt_medium)
                        elif impact == "Low":
                            ws.write(row, col, value, fmt_low)
                        elif impact == "Holiday":
                            ws.write(row, col, value, fmt_holiday)
                        else:
                            ws.write(row, col, value, fmt_center)
                    else:
                        if col in [0, 1, 2, 4, 5, 6]:
                            ws.write(row, col, value, fmt_center)
                        else:
                            ws.write(row, col, value, fmt_cell)

            ws.autofilter(0, 0, max(len(df), 1), len(base_cols) - 1)
            ws.freeze_panes(1, 0)

            if len(df) > 0:
                ws.conditional_format(1, 7, len(df), 7, {
                    "type": "text",
                    "criteria": "containing",
                    "value": "High",
                    "format": fmt_high
                })
                ws.conditional_format(1, 7, len(df), 7, {
                    "type": "text",
                    "criteria": "containing",
                    "value": "Medium",
                    "format": fmt_medium
                })
                ws.conditional_format(1, 7, len(df), 7, {
                    "type": "text",
                    "criteria": "containing",
                    "value": "Low",
                    "format": fmt_low
                })
                ws.conditional_format(1, 7, len(df), 7, {
                    "type": "text",
                    "criteria": "containing",
                    "value": "Holiday",
                    "format": fmt_holiday
                })


# ----------------------------------------------------------------------------------------------------
# MAIN
# ----------------------------------------------------------------------------------------------------
def main_consolidado():
    print("🚀 Calendario combinado: ForexFactory (G10) + TradingView (Chile/México)")
    print("=" * 100)

    print("\n📅 Procesando semana actual...")
    df_current = get_calendar("current")

    print("\n📅 Procesando próxima semana...")
    df_next = get_calendar("next")

    out_path = OUTPUT_DIR / "CALENDARIO_FF_TRADINGVIEW_ACTUAL_Y_PROXIMA.xlsx"
    export_excel(df_current, df_next, out_path)

    print("\n" + "=" * 100)
    print(f"🎉 Archivo generado: {out_path}")
    print(f"✅ Semana Actual: {len(df_current)} eventos")
    print(f"✅ Próxima Semana: {len(df_next)} eventos")


if __name__ == "__main__":
    main_consolidado()