# -*- coding: utf-8 -*-
"""
market_config.py
Motor central de segmentación de noticias financieras por reglas + scoring + exclusiones.

Expone dos contratos:

1) Contrato moderno:
   - get_default_classifier()
   - classify_news_item(...)
   - classify_news_dataframe(...)

2) Contrato legacy / runner:
   - classify_text(...)
   - dedupe_classified_items_with_similarity(...)

Salida base del clasificador:
{
    'original_text': ...,
    'clean_text': ...,
    'excluded': False,
    'exclusion_reason': '',
    'asset_class': 'fx',
    'asset': 'USD',
    'subcategory': 'Declaracion_BC',
    'importance_score': 91.0,
    'importance_label': 'ALTA',
    'asset_score': 14.5,
    'confidence': 0.91,
    'matched_rules': [...],
    'secondary_assets': [...]
}
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from typing import Any, Dict, List, Optional, Pattern, Tuple

import pandas as pd


# =========================================================
# HELPERS
# =========================================================
def _safe_str(x: Any) -> str:
    return str(x or "").strip()


def normalize_text(text: str) -> str:
    text = str(text or "").strip().lower()
    text = re.sub(r"\s+", " ", text)
    return text


def normalize_news_text(text: str) -> str:
    text = normalize_text(text)
    text = re.sub(r"[“”\"'`´]", "", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def compile_terms(terms: List[str]) -> List[Pattern]:
    patterns: List[Pattern] = []
    for term in terms:
        term = _safe_str(term).lower()
        if not term:
            continue

        escaped = re.escape(term)

        if any(ch in term for ch in [" ", "-", "/", ".", "+"]):
            escaped = escaped.replace(r"\ ", r"\s+")
            patterns.append(re.compile(escaped, re.IGNORECASE))
        else:
            patterns.append(re.compile(rf"\b{escaped}\b", re.IGNORECASE))

    return patterns


def find_matches(text: str, terms: List[str], patterns: List[Pattern]) -> List[str]:
    hits: List[str] = []
    for term, pat in zip(terms, patterns):
        if pat.search(text):
            hits.append(term)
    return hits


# =========================================================
# BLOQUEOS CONFIGURABLES
# =========================================================
BLOCKED_HEADLINE_PHRASES: List[str] = [
    "a puerta de la reserva federal",
    "a espera del dato",
    "esperando lo que dice",
]

NOISE_PHRASES: List[str] = [
    "a puerta de la reserva federal",
]


# =========================================================
# UNIVERSOS / DICCIONARIOS
# =========================================================
MIEMBROS: Dict[str, List[str]] = {
    "USD": [
        "powell", "jerome powell",
        "jefferson", "philip jefferson",
        "cook", "lisa cook",
        "kugler", "adriana kugler",
        "waller", "christopher waller",
        "miran", "stephen miran",
        "barr", "michael barr",
        "bostic", "raphael bostic",
        "daly", "mary daly",
        "mester", "loretta mester",
        "kashkari", "neel kashkari",
        "logan", "lori logan",
        "collins", "susan collins",
        "goolsbee", "austan goolsbee",
        "williams", "john williams",
        "schmid", "jeff schmid",
        "musalem", "alberto musalem",
        "hammack", "beth hammack",
    ],
    "EUR": [
        "lagarde", "christine lagarde",
        "wunsch", "pierre wunsch", "wunch",
        "nagel", "joachim nagel",
        "de guindos", "luis de guindos",
        "schnabel", "isabel schnabel",
        "panetta", "fabio panetta",
        "lane", "philip lane",
        "rehn", "olli rehn",
        "makhlouf", "gabriel makhlouf",
        "kazaks", "martins kazaks",
        "visco", "ignazio visco",
        "knot", "klaas knot",
        "holzmann", "robert holzmann",
        "villeroy", "francois villeroy", "françois villeroy",
        "stournaras", "yannis stournaras",
        "vujcic", "boris vujcic",
        "vasle", "bostjan vasle", "boštjan vasle",
        "kazimir", "peter kazimir", "peter ka\u017eim\u00edr",
        "simkus", "gediminas simkus", "šimkus",
        "mueller", "madis muller", "müller",
        "delgado",
        "cipollone", "piero cipollone",
        "elderson", "frank elderson",
        "fernandez-bollo", "fernandez bollo",
        "centeno", "mario centeno",
    ],
    "GBP": [
        "bailey", "andrew bailey",
        "pill", "huw pill",
        "mann", "catherine mann",
        "greene", "megan greene",
        "dhingra", "swati dhingra",
        "taylor", "alan taylor",
        "ramsden", "dave ramsden",
        "breeden", "sarah breeden",
        "haskel", "jonathan haskel",
        "broadbent", "ben broadbent",
    ],
    "JPY": [
        "ueda", "kazuo ueda",
        "nakamura", "toyoaki nakamura",
        "noguchi", "asahi noguchi",
        "kato",
        "adachi", "seiji adachi",
        "takata", "hajime takata",
        "tamura", "naoki tamura",
        "himino", "ryozo himino",
        "uchida", "shinichi uchida",
    ],
    "AUD": [
        "bullock", "michele bullock",
        "barnaba",
        "hauser", "andrew hauser",
        "hunter",
        "jones",
        "watkins",
        "wilkins",
    ],
    "NZD": [
        "orr", "adrian orr",
        "conway",
        "breman",
        "hawkesby", "christian hawkesby",
        "quigley",
        "silk",
    ],
    "CAD": [
        "macklem", "tiff macklem",
        "rogers",
        "kozicki",
        "vincent",
        "mendes",
        "beaudry",
    ],
    "CHF": [
        "jordan", "thomas jordan",
        "schlegel", "martin schlegel",
        "antoine martin",
    ],
    "CLP": [
        "rosanna costa", "costa",
        "alberto naudon", "naudon",
        "luis felipe cespedes", "luis felipe céspedes", "cespedes", "céspedes",
        "claudio soto", "soto",
        "kevin cowan", "cowan",
    ],
    "MXN": [
        "victoria rodriguez ceja", "victoria rodríguez ceja", "rodriguez ceja", "rodríguez ceja",
        "jonathan heath", "heath",
        "galia borja gomez", "galia borja gómez", "galia borja", "borja",
        "omar mejia castelazo", "omar mejía castelazo", "mejia castelazo", "mejía castelazo",
        "jose gabriel cuadra garcia", "josé gabriel cuadra garcía", "gabriel cuadra", "cuadra",
    ],
}

GEO_KEYWORDS_CB: Dict[str, List[str]] = {
    "Rusia_Ucrania": [
        "russia", "ukraine", "putin", "zelensky", "kremlin", "moscow", "kyiv", "invasion",
        "sanctions", "black sea", "nato", "gas pipeline", "grain deal", "crimea", "donbas", "kiev",
    ],
    "Medio_Oriente": [
        "iran", "israel", "gaza", "hamas", "hezbollah", "houthi", "red sea", "yemen", "oil supply",
        "opec", "saudi arabia", "gulf states", "netanyahu", "tehran", "jerusalem", "gaza strip",
        "west bank", "war",
    ],
    "China_EEUU_Asia": [
        "china", "xi", "beijing", "taiwan", "south china sea", "tariffs", "trade war",
        "semiconductor", "hong kong", "north korea", "kim jong un", "tech regulation", "biden",
        "trump", "asia pacific", "indo-pacific",
    ],
    "Aranceles_Comercio": [
        "tariff", "tariffs", "trade agreement", "trade deal", "wto", "commerce department", "export ban",
        "import tax", "duty", "supply chain", "supply shock", "trade balance", "export", "import",
    ],
}

CRYPTO_KEYWORDS: Dict[str, List[str]] = {
    "BTCUSD": ["bitcoin", "btc", "halving", "satoshi", "crypto", "cryptocurrency", "cboe", "grayscale", "fidelity", "blackrock"],
    "ETHUSD": ["ethereum", "eth", "ether", "merge", "pos", "coinbase", "binance", "token", "blockchain"],
    "ADAUSD": ["cardano", "adausd", "ada"],
    "DOTUSD": ["polkadot", "dotusd", "dot"],
    "XRPUSD": ["xrp", "ripple"],
    "LTCUSD": ["litecoin", "ltc"],
}

COMMODITY_KEYWORDS: Dict[str, List[str]] = {
    "WTI": ["oil", "crude", "brent", "wti", "natgas", "opec", "energy prices", "gasoline", "eia inventories", "api inventories"],
    "XAUUSD": ["gold", "xau", "spot gold", "bullion", "precious metal", "oro"],
    "XAGUSD": ["silver", "xag", "spot silver", "plata"],
    "XCUUSD": ["copper", "cobre"],
    "XPDUSD": ["palladium", "paladio"],
}

STOCK_KEYWORDS: Dict[str, List[str]] = {
    "NVDA": ["nvidia", "nvda", "ai chip", "h200", "h100", "a100", "gpu", "jensen huang", "blackwell"],
    "AAPL": ["apple", "aapl", "iphone", "tim cook", "ios", "vision pro"],
    "MSFT": ["microsoft", "msft", "satya nadella", "openai", "azure", "copilot"],
    "GOOGL": ["alphabet", "google", "googl", "sundar pichai", "gemini", "search"],
    "AMZN": ["amazon", "amzn", "aws", "jeff bezos", "prime day", "ecommerce"],
    "META": ["meta", "facebook", "metaverse", "mark zuckerberg", "instagram", "threads"],
    "TSLA": ["tesla", "tsla", "elon musk", "cybertruck", "fsd", "autopilot"],
    "PLTR": ["palantir", "pltr"],
    "SMCI": ["super micro", "smci"],
    "IONQ": ["ionq"],
    "SOUN": ["soundhound", "soun"],
    "RGTI": ["rigetti", "rgti"],
    "QBTS": ["d-wave", "qbts"],
    "RKLB": ["rocket lab", "rklb"],
}

INDICES_KEYWORDS: Dict[str, List[str]] = {
    "INDICES": [
        "s&p 500", "sp500", "nasdaq", "dow jones", "russell 2000",
        "ibex", "dax", "ftse", "nikkei", "hang seng", "euro stoxx",
        "index futures", "equity futures",
    ]
}


# =========================================================
# MODELOS
# =========================================================
@dataclass
class RuleSet:
    name: str
    weight: float
    terms: List[str]
    patterns: List[Pattern] = field(init=False)

    def __post_init__(self):
        self.patterns = compile_terms(self.terms)

    def match(self, text: str) -> Tuple[float, List[str]]:
        hits = find_matches(text, self.terms, self.patterns)
        if not hits:
            return 0.0, []
        return self.weight * len(hits), hits


@dataclass
class AssetRule:
    asset_class: str
    asset: str
    priority: int
    min_score: float
    rules: Dict[str, RuleSet]
    subcategories: Dict[str, RuleSet]


@dataclass
class ExclusionRule:
    name: str
    terms: List[str]
    mode: str = "contains"
    patterns: List[Pattern] = field(init=False)

    def __post_init__(self):
        self.patterns = compile_terms(self.terms)

    def match(self, text: str) -> Tuple[bool, str]:
        if self.mode == "exact":
            txt = normalize_text(text)
            for t in self.terms:
                if txt == normalize_text(t):
                    return True, t
            return False, ""

        for term, pat in zip(self.terms, self.patterns):
            if pat.search(text):
                return True, term
        return False, ""


# =========================================================
# CLASIFICADOR
# =========================================================
class NewsClassifier:
    def __init__(
        self,
        asset_rules: List[AssetRule],
        exclusion_rules: Optional[List[ExclusionRule]] = None,
        noise_phrases: Optional[List[str]] = None,
        importance_keywords: Optional[Dict[str, float]] = None,
        blocked_headline_phrases: Optional[List[str]] = None,
    ):
        self.asset_rules = asset_rules
        self.exclusion_rules = exclusion_rules or []
        self.noise_phrases = noise_phrases or []
        self.importance_keywords = importance_keywords or {}
        self.blocked_headline_phrases = blocked_headline_phrases or []

        self._noise_patterns = compile_terms(self.noise_phrases)
        self._importance_terms = list(self.importance_keywords.keys())
        self._importance_patterns = compile_terms(self._importance_terms)
        self._blocked_headline_patterns = compile_terms(self.blocked_headline_phrases)

    def clean_noise_phrases(self, text: str) -> str:
        out = str(text or "")
        for pat in self._noise_patterns:
            out = pat.sub(" ", out)
        out = re.sub(r"\s+", " ", out).strip()
        return out

    def should_exclude_title_or_news(self, title: str, body: str = "") -> Tuple[bool, str]:
        title_norm = normalize_news_text(title)
        body_norm = normalize_news_text(body)

        for term, pat in zip(self.blocked_headline_phrases, self._blocked_headline_patterns):
            if title_norm and pat.search(title_norm):
                return True, f"frase_bloqueada_titular: {term}"
            if body_norm and pat.search(body_norm):
                return True, f"frase_bloqueada_noticia: {term}"

        return False, ""

    def should_exclude_text(self, text: str) -> Tuple[bool, str]:
        txt = normalize_text(text)
        for rule in self.exclusion_rules:
            ok, matched = rule.match(txt)
            if ok:
                return True, f"{rule.name}: {matched}"
        return False, ""

    def score_importance(
        self,
        clean_text: str,
        asset: str,
        subcategory: str,
        asset_score: float,
        matched_rules: List[str],
    ) -> Tuple[float, str]:
        score = 0.0

        if asset != "N/A":
            score += 20.0

        score += min(asset_score * 4.0, 35.0)

        subcat_bonus = {
            "Declaracion_BC": 18.0,
            "Politica_Monetaria": 20.0,
            "Dato_Economico": 16.0,
            "Politica_Fiscal": 15.0,
            "Aranceles_Comercio": 17.0,
            "Geopolitica_Energia": 16.0,
            "OPEP": 17.0,
            "Inventarios": 12.0,
            "Flujo_Refugio": 14.0,
            "Earnings": 18.0,
            "Guidance": 17.0,
            "Regulacion": 15.0,
            "Extra": 4.0,
            "Sin_Subcategoria_Clara": 2.0,
            "Intervencion": 14.0,
            "Macro_Externa": 9.0,
            "Politica_Local": 10.0,
            "Empresa": 10.0,
            "Producto_Demanda": 10.0,
            "Cloud_IA": 10.0,
            "Demanda_Industrial": 9.0,
            "Demanda_Bancos_Centrales": 10.0,
            "Tasas_Reales": 10.0,
            "Rusia_Ucrania": 14.0,
            "Medio_Oriente": 14.0,
            "China_EEUU_Asia": 13.0,
        }
        score += subcat_bonus.get(subcategory, 5.0)

        hits = find_matches(clean_text, self._importance_terms, self._importance_patterns)
        for hit in hits:
            score += self.importance_keywords.get(hit, 0.0)

        score += min(len(matched_rules) * 1.5, 10.0)
        score = max(0.0, min(score, 100.0))

        if score >= 80:
            label = "ALTA"
        elif score >= 55:
            label = "MEDIA"
        else:
            label = "BAJA"

        return round(score, 2), label

    def classify_news(
        self,
        title: str,
        body: str = "",
        source: str = "",
    ) -> Dict[str, Any]:
        original_text = " ".join([str(title or ""), str(body or ""), str(source or "")]).strip()

        excluded_headline, headline_reason = self.should_exclude_title_or_news(title=title, body=body)
        if excluded_headline:
            return {
                "original_text": original_text,
                "clean_text": normalize_news_text(original_text),
                "excluded": True,
                "exclusion_reason": headline_reason,
                "asset_class": "N/A",
                "asset": "EXCLUDED",
                "subcategory": "Excluida",
                "importance_score": 0.0,
                "importance_label": "BAJA",
                "asset_score": 0.0,
                "confidence": 0.0,
                "matched_rules": [],
                "secondary_assets": [],
            }

        clean_text = self.clean_noise_phrases(original_text)
        clean_norm = normalize_text(clean_text)

        excluded, exclusion_reason = self.should_exclude_text(clean_norm)
        if excluded:
            return {
                "original_text": original_text,
                "clean_text": clean_text,
                "excluded": True,
                "exclusion_reason": exclusion_reason,
                "asset_class": "N/A",
                "asset": "EXCLUDED",
                "subcategory": "Excluida",
                "importance_score": 0.0,
                "importance_label": "BAJA",
                "asset_score": 0.0,
                "confidence": 0.0,
                "matched_rules": [],
                "secondary_assets": [],
            }

        scored_assets = []

        for asset_rule in self.asset_rules:
            total_score = 0.0
            hits_all: List[str] = []

            for _, ruleset in asset_rule.rules.items():
                partial_score, hits = ruleset.match(clean_norm)
                total_score += partial_score
                if hits:
                    hits_all.extend([f"{asset_rule.asset}:{ruleset.name}:{h}" for h in hits])

            if total_score >= asset_rule.min_score:
                scored_assets.append({
                    "asset_class": asset_rule.asset_class,
                    "asset": asset_rule.asset,
                    "priority": asset_rule.priority,
                    "asset_score": round(total_score, 3),
                    "matched_rules": hits_all,
                    "subcategories": asset_rule.subcategories,
                })

        if not scored_assets:
            importance_score, importance_label = self.score_importance(
                clean_text=clean_norm,
                asset="N/A",
                subcategory="Sin_Subcategoria_Clara",
                asset_score=0.0,
                matched_rules=[],
            )
            return {
                "original_text": original_text,
                "clean_text": clean_text,
                "excluded": False,
                "exclusion_reason": "",
                "asset_class": "N/A",
                "asset": "N/A",
                "subcategory": "Extra",
                "importance_score": importance_score,
                "importance_label": importance_label,
                "asset_score": 0.0,
                "confidence": 0.0,
                "matched_rules": [],
                "secondary_assets": [],
            }

        scored_assets = sorted(
            scored_assets,
            key=lambda x: (x["asset_score"], x["priority"]),
            reverse=True,
        )

        winner = scored_assets[0]
        secondary_assets = [x["asset"] for x in scored_assets[1:4]]

        best_subcat = "Sin_Subcategoria_Clara"
        best_subcat_score = 0.0
        subcat_hits_all: List[str] = []

        for subcat_name, ruleset in winner["subcategories"].items():
            s_score, s_hits = ruleset.match(clean_norm)
            if s_hits:
                subcat_hits_all.extend([f"{winner['asset']}:{subcat_name}:{h}" for h in s_hits])
            if s_score > best_subcat_score:
                best_subcat_score = s_score
                best_subcat = subcat_name

        matched_rules = winner["matched_rules"] + subcat_hits_all

        if len(scored_assets) == 1:
            confidence = min(0.99, 0.55 + winner["asset_score"] / 20.0)
        else:
            second_score = scored_assets[1]["asset_score"]
            gap = max(0.0, winner["asset_score"] - second_score)
            confidence = min(0.99, 0.45 + gap / 15.0 + winner["asset_score"] / 30.0)

        importance_score, importance_label = self.score_importance(
            clean_text=clean_norm,
            asset=winner["asset"],
            subcategory=best_subcat,
            asset_score=winner["asset_score"],
            matched_rules=matched_rules,
        )

        return {
            "original_text": original_text,
            "clean_text": clean_text,
            "excluded": False,
            "exclusion_reason": "",
            "asset_class": winner["asset_class"],
            "asset": winner["asset"],
            "subcategory": best_subcat,
            "importance_score": importance_score,
            "importance_label": importance_label,
            "asset_score": round(winner["asset_score"], 3),
            "confidence": round(confidence, 3),
            "matched_rules": matched_rules,
            "secondary_assets": secondary_assets,
        }

    def classify_batch(
        self,
        df: pd.DataFrame,
        title_col: str = "titulo",
        body_col: str = "descripcion_original",
        source_col: str = "feed_name",
    ) -> pd.DataFrame:
        out = df.copy()

        def _apply(row):
            return self.classify_news(
                title=row.get(title_col, ""),
                body=row.get(body_col, ""),
                source=row.get(source_col, ""),
            )

        results = out.apply(_apply, axis=1).tolist()
        res_df = pd.DataFrame(results)

        return pd.concat([out.reset_index(drop=True), res_df.reset_index(drop=True)], axis=1)


# =========================================================
# CONFIG BASE
# =========================================================
def build_default_classifier() -> NewsClassifier:
    exclusion_rules = [
        ExclusionRule(
            name="frase_bloqueada",
            terms=[
                "a puerta de la reserva federal",
            ],
            mode="contains",
        ),
    ]

    importance_keywords = {
        "rate hike": 8.0,
        "rate cut": 8.0,
        "fomc": 6.0,
        "fed minutes": 5.0,
        "ecb": 5.0,
        "boj": 5.0,
        "bank of england": 5.0,
        "banxico": 5.0,
        "bcch": 5.0,
        "nonfarm payrolls": 8.0,
        "nfp": 8.0,
        "core pce": 8.0,
        "us cpi": 8.0,
        "eurozone cpi": 7.0,
        "euro area cpi": 7.0,
        "opec": 7.0,
        "opec+": 7.0,
        "debt ceiling": 7.0,
        "tariff": 6.0,
        "tariffs": 6.0,
        "sanctions": 6.0,
        "missile": 6.0,
        "invasion": 7.0,
        "earnings": 7.0,
        "guidance": 7.0,
        "sec": 5.0,
        "antitrust": 5.0,
    }

    asset_rules: List[AssetRule] = [
        AssetRule(
            asset_class="fx",
            asset="USD",
            priority=100,
            min_score=2.5,
            rules={
                "miembros_fed": RuleSet("miembros_fed", 4.0, MIEMBROS["USD"]),
                "fed": RuleSet("fed", 3.2, [
                    "federal reserve", "fed", "fomc", "fed minutes"
                ]),
                "usd_macro": RuleSet("usd_macro", 2.8, [
                    "nonfarm payrolls", "nfp", "core pce", "us cpi", "us ppi",
                    "jobless claims", "retail sales", "ism", "u.s. treasury", "debt ceiling"
                ]),
                "usd_directo": RuleSet("usd_directo", 2.0, [
                    "us dollar", "dollar index", "dxy", "greenback"
                ]),
            },
            subcategories={
                "Declaracion_BC": RuleSet("Declaracion_BC", 10.0, MIEMBROS["USD"]),
                "Politica_Monetaria": RuleSet("Politica_Monetaria", 8.0, [
                    "fomc", "fed minutes", "rate cut", "rate hike", "federal funds rate"
                ]),
                "Dato_Economico": RuleSet("Dato_Economico", 7.0, [
                    "nonfarm payrolls", "nfp", "core pce", "us cpi", "us ppi", "jobless claims", "retail sales", "ism"
                ]),
                "Politica_Fiscal": RuleSet("Politica_Fiscal", 7.0, [
                    "debt ceiling", "u.s. treasury", "government shutdown", "fiscal deficit"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["fed", "dollar"]),
            }
        ),
        AssetRule(
            asset_class="fx",
            asset="EUR",
            priority=96,
            min_score=2.5,
            rules={
                "miembros_ecb": RuleSet("miembros_ecb", 4.0, MIEMBROS["EUR"]),
                "ecb": RuleSet("ecb", 3.2, [
                    "european central bank", "ecb"
                ]),
                "eur_macro": RuleSet("eur_macro", 2.8, [
                    "eurozone cpi", "euro area cpi", "euro area inflation",
                    "german cpi", "eurozone pmi", "euro area pmi"
                ]),
                "eur_directo": RuleSet("eur_directo", 2.0, [
                    "euro", "eurusd", "eur/usd", "single currency"
                ]),
            },
            subcategories={
                "Declaracion_BC": RuleSet("Declaracion_BC", 10.0, MIEMBROS["EUR"]),
                "Politica_Monetaria": RuleSet("Politica_Monetaria", 8.0, [
                    "ecb", "deposit facility", "refi rate", "ecb minutes"
                ]),
                "Dato_Economico": RuleSet("Dato_Economico", 7.0, [
                    "eurozone cpi", "euro area cpi", "german cpi", "eurozone pmi", "euro area pmi"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["euro", "eurozone"]),
            }
        ),
        AssetRule(
            asset_class="fx",
            asset="GBP",
            priority=94,
            min_score=2.5,
            rules={
                "miembros_boe": RuleSet("miembros_boe", 4.0, MIEMBROS["GBP"]),
                "boe": RuleSet("boe", 3.2, [
                    "bank of england", "boe", "monetary policy committee", "mpc"
                ]),
                "gbp_macro": RuleSet("gbp_macro", 2.8, [
                    "uk cpi", "uk inflation", "uk gdp", "uk pmi", "uk retail sales", "claimant count"
                ]),
                "gbp_directo": RuleSet("gbp_directo", 2.0, [
                    "sterling", "pound", "gbpusd", "gbp/usd", "cable"
                ]),
            },
            subcategories={
                "Declaracion_BC": RuleSet("Declaracion_BC", 10.0, MIEMBROS["GBP"]),
                "Politica_Monetaria": RuleSet("Politica_Monetaria", 8.0, [
                    "bank of england", "boe", "mpc", "rate cut", "rate hike"
                ]),
                "Dato_Economico": RuleSet("Dato_Economico", 7.0, [
                    "uk cpi", "uk inflation", "uk gdp", "uk pmi", "uk retail sales", "claimant count"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["pound", "sterling"]),
            }
        ),
        AssetRule(
            asset_class="fx",
            asset="JPY",
            priority=93,
            min_score=2.5,
            rules={
                "miembros_boj": RuleSet("miembros_boj", 4.0, MIEMBROS["JPY"]),
                "boj": RuleSet("boj", 3.2, [
                    "bank of japan", "boj", "yield curve control", "ycc"
                ]),
                "jpy_macro": RuleSet("jpy_macro", 2.8, [
                    "tokyo cpi", "japan cpi", "tankan", "japanese gdp", "ministry of finance japan"
                ]),
                "jpy_directo": RuleSet("jpy_directo", 2.0, [
                    "yen", "usdjpy", "usd/jpy"
                ]),
            },
            subcategories={
                "Declaracion_BC": RuleSet("Declaracion_BC", 10.0, MIEMBROS["JPY"]),
                "Politica_Monetaria": RuleSet("Politica_Monetaria", 8.0, [
                    "bank of japan", "boj", "yield curve control", "ycc"
                ]),
                "Dato_Economico": RuleSet("Dato_Economico", 7.0, [
                    "tokyo cpi", "japan cpi", "tankan", "japanese gdp"
                ]),
                "Intervencion": RuleSet("Intervencion", 7.0, [
                    "ministry of finance japan", "currency intervention"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["yen"]),
            }
        ),
        AssetRule(
            asset_class="fx",
            asset="AUD",
            priority=92,
            min_score=2.5,
            rules={
                "rba": RuleSet("rba", 3.5, [
                    "reserve bank of australia", "rba", "bullock"
                ] + MIEMBROS["AUD"]),
                "aud_macro": RuleSet("aud_macro", 2.8, [
                    "australia cpi", "australian inflation", "employment change", "australia gdp"
                ]),
                "aud_directo": RuleSet("aud_directo", 2.0, [
                    "aussie", "audusd", "aud/usd", "australian dollar"
                ]),
            },
            subcategories={
                "Declaracion_BC": RuleSet("Declaracion_BC", 9.0, MIEMBROS["AUD"]),
                "Politica_Monetaria": RuleSet("Politica_Monetaria", 8.0, [
                    "reserve bank of australia", "rba"
                ]),
                "Dato_Economico": RuleSet("Dato_Economico", 7.0, [
                    "australia cpi", "australian inflation", "employment change", "australia gdp"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["aussie"]),
            }
        ),
        AssetRule(
            asset_class="fx",
            asset="CAD",
            priority=92,
            min_score=2.5,
            rules={
                "boc": RuleSet("boc", 3.5, [
                    "bank of canada", "boc"
                ] + MIEMBROS["CAD"]),
                "cad_macro": RuleSet("cad_macro", 2.8, [
                    "canada cpi", "canadian inflation", "canada gdp", "canada retail sales"
                ]),
                "cad_directo": RuleSet("cad_directo", 2.0, [
                    "loonie", "usdcad", "usd/cad", "canadian dollar"
                ]),
                "cad_oil": RuleSet("cad_oil", 1.6, [
                    "oil", "crude", "wti", "brent"
                ]),
            },
            subcategories={
                "Declaracion_BC": RuleSet("Declaracion_BC", 9.0, MIEMBROS["CAD"]),
                "Politica_Monetaria": RuleSet("Politica_Monetaria", 8.0, [
                    "bank of canada", "boc"
                ]),
                "Dato_Economico": RuleSet("Dato_Economico", 7.0, [
                    "canada cpi", "canadian inflation", "canada gdp", "canada retail sales"
                ]),
                "Macro_Externa": RuleSet("Macro_Externa", 5.0, ["oil", "crude", "wti", "brent"]),
                "Extra": RuleSet("Extra", 1.0, ["loonie"]),
            }
        ),
        AssetRule(
            asset_class="fx",
            asset="NZD",
            priority=91,
            min_score=2.5,
            rules={
                "rbnz": RuleSet("rbnz", 3.5, [
                    "reserve bank of new zealand", "rbnz"
                ] + MIEMBROS["NZD"]),
                "nzd_macro": RuleSet("nzd_macro", 2.8, [
                    "new zealand cpi", "nz cpi", "new zealand gdp", "global dairy trade"
                ]),
                "nzd_directo": RuleSet("nzd_directo", 2.0, [
                    "kiwi", "nzdusd", "nzd/usd", "new zealand dollar"
                ]),
            },
            subcategories={
                "Declaracion_BC": RuleSet("Declaracion_BC", 9.0, MIEMBROS["NZD"]),
                "Politica_Monetaria": RuleSet("Politica_Monetaria", 8.0, [
                    "reserve bank of new zealand", "rbnz"
                ]),
                "Dato_Economico": RuleSet("Dato_Economico", 7.0, [
                    "new zealand cpi", "nz cpi", "new zealand gdp", "global dairy trade"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["kiwi"]),
            }
        ),
        AssetRule(
            asset_class="fx",
            asset="CHF",
            priority=90,
            min_score=2.5,
            rules={
                "snb": RuleSet("snb", 3.5, [
                    "swiss national bank", "snb"
                ] + MIEMBROS["CHF"]),
                "chf_macro": RuleSet("chf_macro", 2.8, [
                    "swiss inflation", "swiss gdp", "switzerland cpi"
                ]),
                "chf_directo": RuleSet("chf_directo", 2.0, [
                    "franc", "swissy", "usdchf", "usd/chf", "swiss franc"
                ]),
            },
            subcategories={
                "Declaracion_BC": RuleSet("Declaracion_BC", 9.0, MIEMBROS["CHF"]),
                "Politica_Monetaria": RuleSet("Politica_Monetaria", 8.0, [
                    "swiss national bank", "snb"
                ]),
                "Dato_Economico": RuleSet("Dato_Economico", 7.0, [
                    "swiss inflation", "swiss gdp", "switzerland cpi"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["franc", "swissy"]),
            }
        ),
        AssetRule(
            asset_class="fx",
            asset="CLP",
            priority=90,
            min_score=2.5,
            rules={
                "bcch": RuleSet("bcch", 4.0, [
                    "banco central de chile", "bcch", "ipom", "rpm", "reunion de politica monetaria"
                ] + MIEMBROS["CLP"]),
                "clp_macro": RuleSet("clp_macro", 3.0, [
                    "ipc chile", "inflacion chile", "inflación chile", "imacec", "pib chile", "desempleo chile"
                ]),
                "clp_politica": RuleSet("clp_politica", 2.6, [
                    "jose antonio kast", "josé antonio kast", "kast", "boric", "hacienda chile", "gobierno de chile", "mario marcel"
                ]),
                "clp_directo": RuleSet("clp_directo", 2.0, [
                    "peso chileno", "clp", "usdclp", "usd/clp"
                ]),
                "clp_cobre": RuleSet("clp_cobre", 1.8, [
                    "cobre", "copper", "china demand"
                ]),
            },
            subcategories={
                "Declaracion_BC": RuleSet("Declaracion_BC", 9.0, MIEMBROS["CLP"] + ["banco central de chile", "bcch", "ipom", "rpm"]),
                "Dato_Economico": RuleSet("Dato_Economico", 7.0, [
                    "ipc chile", "inflacion chile", "inflación chile", "imacec", "pib chile", "desempleo chile"
                ]),
                "Politica_Local": RuleSet("Politica_Local", 6.0, [
                    "jose antonio kast", "josé antonio kast", "kast", "boric", "hacienda chile", "gobierno de chile", "mario marcel"
                ]),
                "Macro_Externa": RuleSet("Macro_Externa", 5.0, [
                    "cobre", "copper", "china demand"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["clp", "peso chileno"]),
            }
        ),
        AssetRule(
            asset_class="fx",
            asset="MXN",
            priority=90,
            min_score=2.5,
            rules={
                "banxico": RuleSet("banxico", 4.0, [
                    "banxico", "banco de mexico", "banco de méxico", "junta de gobierno"
                ] + MIEMBROS["MXN"]),
                "mxn_macro": RuleSet("mxn_macro", 3.0, [
                    "mexico cpi", "inflacion mexico", "inflación méxico", "mexico gdp", "mexico retail sales"
                ]),
                "mxn_politica": RuleSet("mxn_politica", 2.6, [
                    "sheinbaum", "hacienda mexico", "hacienda méxico", "gobierno de mexico", "gobierno de méxico"
                ]),
                "mxn_tariffs": RuleSet("mxn_tariffs", 2.8, [
                    "mexico tariffs", "tariffs on mexico", "aranceles mexico", "aranceles méxico"
                ]),
                "mxn_directo": RuleSet("mxn_directo", 2.0, [
                    "peso mexicano", "mxn", "usdmxn", "usd/mxn"
                ]),
            },
            subcategories={
                "Declaracion_BC": RuleSet("Declaracion_BC", 9.0, MIEMBROS["MXN"] + ["banxico", "banco de mexico", "banco de méxico", "junta de gobierno"]),
                "Dato_Economico": RuleSet("Dato_Economico", 7.0, [
                    "mexico cpi", "inflacion mexico", "inflación méxico", "mexico gdp", "mexico retail sales"
                ]),
                "Politica_Local": RuleSet("Politica_Local", 6.0, [
                    "sheinbaum", "hacienda mexico", "hacienda méxico", "gobierno de mexico", "gobierno de méxico"
                ]),
                "Aranceles_Comercio": RuleSet("Aranceles_Comercio", 7.0, [
                    "mexico tariffs", "tariffs on mexico", "aranceles mexico", "aranceles méxico"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["mxn", "peso mexicano"]),
            }
        ),
        AssetRule(
            asset_class="commodity",
            asset="WTI",
            priority=87,
            min_score=2.5,
            rules={
                "oil": RuleSet("oil", 4.0, [
                    "oil", "crude", "wti", "brent", "west texas intermediate"
                ]),
                "opec": RuleSet("opec", 3.2, [
                    "opec", "opec+", "production cut", "output quota"
                ]),
                "inventories": RuleSet("inventories", 2.8, [
                    "eia inventories", "api inventories", "crude inventories", "rig count", "refinery"
                ]),
                "oil_geo": RuleSet("oil_geo", 2.8, [
                    "strait of hormuz", "red sea", "iran", "saudi arabia", "russia oil"
                ]),
            },
            subcategories={
                "OPEP": RuleSet("OPEP", 8.0, [
                    "opec", "opec+", "production cut", "output quota"
                ]),
                "Inventarios": RuleSet("Inventarios", 7.0, [
                    "eia inventories", "api inventories", "crude inventories", "rig count"
                ]),
                "Geopolitica_Energia": RuleSet("Geopolitica_Energia", 7.0, [
                    "strait of hormuz", "red sea", "iran", "saudi arabia", "russia oil"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["oil", "crude", "wti", "brent"]),
            }
        ),
        AssetRule(
            asset_class="commodity",
            asset="XAUUSD",
            priority=86,
            min_score=2.5,
            rules={
                "gold": RuleSet("gold", 4.0, [
                    "gold", "spot gold", "bullion", "xau", "xauusd", "oro"
                ]),
                "gold_drivers": RuleSet("gold_drivers", 2.5, [
                    "safe haven", "real yields", "treasury yields", "central bank buying"
                ]),
            },
            subcategories={
                "Flujo_Refugio": RuleSet("Flujo_Refugio", 8.0, [
                    "safe haven", "risk aversion", "flight to safety"
                ]),
                "Tasas_Reales": RuleSet("Tasas_Reales", 7.0, [
                    "real yields", "treasury yields"
                ]),
                "Demanda_Bancos_Centrales": RuleSet("Demanda_Bancos_Centrales", 7.0, [
                    "central bank buying"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["gold", "bullion", "oro"]),
            }
        ),
        AssetRule(
            asset_class="commodity",
            asset="XAGUSD",
            priority=85,
            min_score=2.5,
            rules={
                "silver": RuleSet("silver", 4.0, [
                    "silver", "spot silver", "xag", "xagusd", "plata"
                ]),
                "silver_drivers": RuleSet("silver_drivers", 2.2, [
                    "industrial demand", "solar demand"
                ]),
            },
            subcategories={
                "Demanda_Industrial": RuleSet("Demanda_Industrial", 7.0, [
                    "industrial demand", "solar demand"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["silver", "plata"]),
            }
        ),
        AssetRule(
            asset_class="commodity",
            asset="XCUUSD",
            priority=84,
            min_score=2.5,
            rules={
                "copper": RuleSet("copper", 4.0, [
                    "copper", "cobre"
                ]),
                "copper_drivers": RuleSet("copper_drivers", 2.2, [
                    "china demand", "mine disruption", "copper supply"
                ]),
            },
            subcategories={
                "Demanda_Industrial": RuleSet("Demanda_Industrial", 7.0, [
                    "china demand", "industrial demand", "mine disruption", "copper supply"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["copper", "cobre"]),
            }
        ),
        AssetRule(
            asset_class="commodity",
            asset="XPDUSD",
            priority=83,
            min_score=2.5,
            rules={
                "palladium": RuleSet("palladium", 4.0, [
                    "palladium", "paladio"
                ]),
            },
            subcategories={
                "Demanda_Industrial": RuleSet("Demanda_Industrial", 6.0, [
                    "auto demand", "industrial demand", "catalyst demand"
                ]),
                "Extra": RuleSet("Extra", 1.0, ["palladium", "paladio"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="NVDA",
            priority=82,
            min_score=2.5,
            rules={"nvda": RuleSet("nvda", 5.0, STOCK_KEYWORDS["NVDA"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["nvidia", "nvda", "jensen huang"]),
                "Producto_Demanda": RuleSet("Producto_Demanda", 6.0, ["blackwell", "h100", "h200", "ai chips", "gpu"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Extra": RuleSet("Extra", 1.0, ["nvidia"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="AAPL",
            priority=81,
            min_score=2.5,
            rules={"aapl": RuleSet("aapl", 5.0, STOCK_KEYWORDS["AAPL"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["apple", "aapl", "tim cook"]),
                "Producto_Demanda": RuleSet("Producto_Demanda", 6.0, ["iphone", "ios", "vision pro"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Extra": RuleSet("Extra", 1.0, ["apple"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="MSFT",
            priority=81,
            min_score=2.5,
            rules={"msft": RuleSet("msft", 5.0, STOCK_KEYWORDS["MSFT"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["microsoft", "msft", "satya nadella"]),
                "Cloud_IA": RuleSet("Cloud_IA", 6.0, ["azure", "copilot", "openai"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Extra": RuleSet("Extra", 1.0, ["microsoft"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="GOOGL",
            priority=80,
            min_score=2.5,
            rules={"googl": RuleSet("googl", 5.0, STOCK_KEYWORDS["GOOGL"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["alphabet", "google", "googl", "sundar pichai"]),
                "Producto_Demanda": RuleSet("Producto_Demanda", 6.0, ["gemini", "search"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Regulacion": RuleSet("Regulacion", 7.0, ["antitrust", "doj", "eu fine", "regulation"]),
                "Extra": RuleSet("Extra", 1.0, ["google"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="AMZN",
            priority=79,
            min_score=2.5,
            rules={"amzn": RuleSet("amzn", 5.0, STOCK_KEYWORDS["AMZN"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["amazon", "amzn"]),
                "Cloud_IA": RuleSet("Cloud_IA", 6.0, ["aws"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Extra": RuleSet("Extra", 1.0, ["amazon"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="META",
            priority=79,
            min_score=2.5,
            rules={"meta": RuleSet("meta", 5.0, STOCK_KEYWORDS["META"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["meta", "facebook", "mark zuckerberg"]),
                "Producto_Demanda": RuleSet("Producto_Demanda", 6.0, ["instagram", "threads", "metaverse"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Extra": RuleSet("Extra", 1.0, ["meta"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="TSLA",
            priority=79,
            min_score=2.5,
            rules={"tsla": RuleSet("tsla", 5.0, STOCK_KEYWORDS["TSLA"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["tesla", "tsla", "elon musk"]),
                "Producto_Demanda": RuleSet("Producto_Demanda", 6.0, ["cybertruck", "fsd", "autopilot"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Extra": RuleSet("Extra", 1.0, ["tesla"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="PLTR",
            priority=76,
            min_score=2.5,
            rules={"pltr": RuleSet("pltr", 5.0, STOCK_KEYWORDS["PLTR"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["palantir", "pltr"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Extra": RuleSet("Extra", 1.0, ["palantir"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="SMCI",
            priority=75,
            min_score=2.5,
            rules={"smci": RuleSet("smci", 5.0, STOCK_KEYWORDS["SMCI"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["super micro", "smci"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Extra": RuleSet("Extra", 1.0, ["smci"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="IONQ",
            priority=74,
            min_score=2.5,
            rules={"ionq": RuleSet("ionq", 5.0, STOCK_KEYWORDS["IONQ"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["ionq"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Extra": RuleSet("Extra", 1.0, ["ionq"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="SOUN",
            priority=74,
            min_score=2.5,
            rules={"soun": RuleSet("soun", 5.0, STOCK_KEYWORDS["SOUN"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["soundhound", "soun"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Extra": RuleSet("Extra", 1.0, ["soundhound"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="RGTI",
            priority=74,
            min_score=2.5,
            rules={"rgti": RuleSet("rgti", 5.0, STOCK_KEYWORDS["RGTI"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["rigetti", "rgti"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Extra": RuleSet("Extra", 1.0, ["rigetti"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="QBTS",
            priority=74,
            min_score=2.5,
            rules={"qbts": RuleSet("qbts", 5.0, STOCK_KEYWORDS["QBTS"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["d-wave", "qbts"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Extra": RuleSet("Extra", 1.0, ["d-wave"]),
            }
        ),
        AssetRule(
            asset_class="equity",
            asset="RKLB",
            priority=74,
            min_score=2.5,
            rules={"rklb": RuleSet("rklb", 5.0, STOCK_KEYWORDS["RKLB"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 7.0, ["rocket lab", "rklb"]),
                "Earnings": RuleSet("Earnings", 7.0, ["earnings", "revenue", "guidance"]),
                "Extra": RuleSet("Extra", 1.0, ["rocket lab"]),
            }
        ),
        AssetRule(
            asset_class="crypto",
            asset="BTCUSD",
            priority=73,
            min_score=2.5,
            rules={"btc": RuleSet("btc", 4.5, CRYPTO_KEYWORDS["BTCUSD"])},
            subcategories={
                "Empresa": RuleSet("Empresa", 5.0, ["blackrock", "grayscale", "fidelity"]),
                "Regulacion": RuleSet("Regulacion", 6.0, ["sec", "etf", "approval"]),
                "Extra": RuleSet("Extra", 1.0, ["bitcoin", "btc"]),
            }
        ),
        AssetRule(
            asset_class="crypto",
            asset="ETHUSD",
            priority=72,
            min_score=2.5,
            rules={"eth": RuleSet("eth", 4.5, CRYPTO_KEYWORDS["ETHUSD"])},
            subcategories={
                "Regulacion": RuleSet("Regulacion", 6.0, ["sec", "etf", "approval"]),
                "Extra": RuleSet("Extra", 1.0, ["ethereum", "eth", "ether"]),
            }
        ),
        AssetRule(
            asset_class="crypto",
            asset="ADAUSD",
            priority=71,
            min_score=2.5,
            rules={"ada": RuleSet("ada", 4.5, CRYPTO_KEYWORDS["ADAUSD"])},
            subcategories={
                "Extra": RuleSet("Extra", 1.0, ["cardano", "ada"]),
            }
        ),
        AssetRule(
            asset_class="crypto",
            asset="DOTUSD",
            priority=71,
            min_score=2.5,
            rules={"dot": RuleSet("dot", 4.5, CRYPTO_KEYWORDS["DOTUSD"])},
            subcategories={
                "Extra": RuleSet("Extra", 1.0, ["polkadot", "dot"]),
            }
        ),
        AssetRule(
            asset_class="crypto",
            asset="XRPUSD",
            priority=71,
            min_score=2.5,
            rules={"xrp": RuleSet("xrp", 4.5, CRYPTO_KEYWORDS["XRPUSD"])},
            subcategories={
                "Regulacion": RuleSet("Regulacion", 6.0, ["sec", "lawsuit"]),
                "Extra": RuleSet("Extra", 1.0, ["xrp", "ripple"]),
            }
        ),
        AssetRule(
            asset_class="crypto",
            asset="LTCUSD",
            priority=70,
            min_score=2.5,
            rules={"ltc": RuleSet("ltc", 4.5, CRYPTO_KEYWORDS["LTCUSD"])},
            subcategories={
                "Extra": RuleSet("Extra", 1.0, ["litecoin", "ltc"]),
            }
        ),
        AssetRule(
            asset_class="indices",
            asset="INDICES",
            priority=69,
            min_score=2.5,
            rules={"indices": RuleSet("indices", 3.8, INDICES_KEYWORDS["INDICES"])},
            subcategories={
                "Extra": RuleSet("Extra", 1.0, INDICES_KEYWORDS["INDICES"]),
            }
        ),
        AssetRule(
            asset_class="geopolitics",
            asset="GEOPOLITICA",
            priority=68,
            min_score=2.5,
            rules={
                "rusia_ucrania": RuleSet("rusia_ucrania", 3.0, GEO_KEYWORDS_CB["Rusia_Ucrania"]),
                "medio_oriente": RuleSet("medio_oriente", 3.0, GEO_KEYWORDS_CB["Medio_Oriente"]),
                "asia_trade": RuleSet("asia_trade", 3.0, GEO_KEYWORDS_CB["China_EEUU_Asia"]),
                "trade": RuleSet("trade", 3.0, GEO_KEYWORDS_CB["Aranceles_Comercio"]),
            },
            subcategories={
                "Rusia_Ucrania": RuleSet("Rusia_Ucrania", 7.0, GEO_KEYWORDS_CB["Rusia_Ucrania"]),
                "Medio_Oriente": RuleSet("Medio_Oriente", 7.0, GEO_KEYWORDS_CB["Medio_Oriente"]),
                "China_EEUU_Asia": RuleSet("China_EEUU_Asia", 7.0, GEO_KEYWORDS_CB["China_EEUU_Asia"]),
                "Aranceles_Comercio": RuleSet("Aranceles_Comercio", 7.0, GEO_KEYWORDS_CB["Aranceles_Comercio"]),
                "Extra": RuleSet("Extra", 1.0, ["china", "war", "geopolitics"]),
            }
        ),
    ]

    return NewsClassifier(
        asset_rules=asset_rules,
        exclusion_rules=exclusion_rules,
        noise_phrases=NOISE_PHRASES,
        importance_keywords=importance_keywords,
        blocked_headline_phrases=BLOCKED_HEADLINE_PHRASES,
    )


# =========================================================
# API MODERNA
# =========================================================
def get_default_classifier() -> NewsClassifier:
    return build_default_classifier()


def classify_news_item(
    title: str,
    body: str = "",
    source: str = "",
    classifier: Optional[NewsClassifier] = None,
) -> Dict[str, Any]:
    clf = classifier or build_default_classifier()
    return clf.classify_news(title=title, body=body, source=source)


def classify_news_dataframe(
    df: pd.DataFrame,
    title_col: str = "titulo",
    body_col: str = "descripcion_original",
    source_col: str = "feed_name",
    classifier: Optional[NewsClassifier] = None,
) -> pd.DataFrame:
    clf = classifier or build_default_classifier()
    return clf.classify_batch(
        df=df,
        title_col=title_col,
        body_col=body_col,
        source_col=source_col,
    )


# =========================================================
# API LEGACY PARA RUNNER
# =========================================================
_DEFAULT_CLASSIFIER: Optional[NewsClassifier] = None


def _get_cached_classifier() -> NewsClassifier:
    global _DEFAULT_CLASSIFIER
    if _DEFAULT_CLASSIFIER is None:
        _DEFAULT_CLASSIFIER = build_default_classifier()
    return _DEFAULT_CLASSIFIER


def classify_text(
    title: str,
    description: str = "",
    author: str = "",
    source_origin: str = "",
    link: str = "",
    fecha: str = "",
    hora: str = "",
) -> Dict[str, Any]:
    clf = _get_cached_classifier()
    source = " ".join([_safe_str(author), _safe_str(source_origin)]).strip()
    result = clf.classify_news(
        title=title,
        body=description,
        source=source,
    )

    asset = _safe_str(result.get("asset"))
    subcategory = _safe_str(result.get("subcategory"))
    excluded = bool(result.get("excluded", False))
    exclusion_reason = _safe_str(result.get("exclusion_reason"))
    importance_score = float(result.get("importance_score", 0) or 0)
    secondary_assets = result.get("secondary_assets", []) or []

    primary_asset = "" if asset in {"N/A", "EXCLUDED"} else asset
    category = subcategory or "Extra"
    discarded = excluded
    discard_reason = exclusion_reason if excluded else ""

    audit_bucket = ""
    if excluded:
        audit_bucket = "excluded"
    elif not primary_asset:
        audit_bucket = "unclassified"

    return {
        "category": category,
        "primary_asset": primary_asset,
        "secondary_assets": secondary_assets,
        "discarded": discarded,
        "discard_reason": discard_reason,
        "audit_bucket": audit_bucket,
        "importance_score": importance_score,
        "raw_result": result,
    }


# =========================================================
# DEDUPE POR LINK + HASHTAG M + SIMILITUD MISMO DIA
# =========================================================
def _row_text_for_similarity(row: Dict[str, Any]) -> str:
    """
    Prioriza noticia_espanol / descripcion_espanol para dedupe semántico.
    """
    for key in [
        "noticia_espanol",
        "descripcion_espanol",
        "clean_text",
        "original_text",
        "titulo_original",
        "title",
        "titulo",
    ]:
        value = _safe_str(row.get(key))
        if value:
            return normalize_news_text(value)
    return ""


def _row_link(row: Dict[str, Any]) -> str:
    return _safe_str(row.get("link"))


def _row_date(row: Dict[str, Any]) -> str:
    return _safe_str(row.get("fecha"))


def _row_importance(row: Dict[str, Any]) -> float:
    try:
        return float(row.get("importance_score", 0) or 0)
    except Exception:
        return 0.0


def _similar(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, a, b).ratio()


def _link_has_hash_m(link: str) -> bool:
    """
    Detecta links tipo ...#m o ...#M
    """
    return bool(re.search(r"#m$", _safe_str(link), flags=re.IGNORECASE))


def _extract_social_status_key(link: str) -> str:
    """
    Convierte links equivalentes de x.com / twitter.com / nitter.net
    a una clave canónica única por post.

    Ejemplos:
    https://x.com/ForexFactory/status/2031709360003403800
    https://nitter.net/ForexFactory/status/2031709360003403800#m

    => tweet:forexfactory:2031709360003403800
    """
    raw = _safe_str(link)
    if not raw:
        return ""

    txt = raw.strip()

    # quitar solo querystring, dejamos fragmento para revisar #m aparte
    txt_no_query = re.sub(r"\?.*$", "", txt)

    m = re.search(
        r"https?://(?:www\.)?(?:x\.com|twitter\.com|nitter\.net)/([^/]+)/status/(\d+)",
        txt_no_query,
        flags=re.IGNORECASE,
    )
    if m:
        username = _safe_str(m.group(1)).lower()
        status_id = _safe_str(m.group(2))
        return f"tweet:{username}:{status_id}"

    return ""


def _normalize_link_for_dedupe(link: str) -> str:
    """
    Si es un post de x/twitter/nitter, se normaliza al status canónico.
    Si no, usa el link limpio sin querystring ni fragment.
    """
    raw = _safe_str(link)
    if not raw:
        return ""

    social_key = _extract_social_status_key(raw)
    if social_key:
        return social_key

    txt = raw.strip()
    txt = re.sub(r"[?#].*$", "", txt)
    txt = txt.rstrip("/").strip().lower()
    return txt


def _choose_better_record_by_link(current: Dict[str, Any], challenger: Dict[str, Any]) -> Dict[str, Any]:
    """
    Regla para duplicados por link:
    1) si uno tiene #m y el otro no -> se queda el que tiene #m
    2) si empatan -> mayor importance_score
    3) si empatan -> texto más largo
    4) si empatan -> se mantiene current
    """
    current_link = _row_link(current)
    challenger_link = _row_link(challenger)

    current_has_m = _link_has_hash_m(current_link)
    challenger_has_m = _link_has_hash_m(challenger_link)

    if current_has_m != challenger_has_m:
        return challenger if challenger_has_m else current

    current_imp = _row_importance(current)
    challenger_imp = _row_importance(challenger)
    if challenger_imp > current_imp:
        return challenger
    if current_imp > challenger_imp:
        return current

    current_len = len(_row_text_for_similarity(current))
    challenger_len = len(_row_text_for_similarity(challenger))
    if challenger_len > current_len:
        return challenger

    return current


def _choose_better_record_by_similarity(current: Dict[str, Any], challenger: Dict[str, Any]) -> Dict[str, Any]:
    """
    Regla para duplicados por similitud textual:
    1) mayor importance_score
    2) si empatan, texto más largo
    3) si empatan, si uno tiene #m se queda ese
    4) si empatan, se mantiene current
    """
    current_imp = _row_importance(current)
    challenger_imp = _row_importance(challenger)

    if challenger_imp > current_imp:
        return challenger
    if current_imp > challenger_imp:
        return current

    current_len = len(_row_text_for_similarity(current))
    challenger_len = len(_row_text_for_similarity(challenger))
    if challenger_len > current_len:
        return challenger
    if current_len > challenger_len:
        return current

    current_has_m = _link_has_hash_m(_row_link(current))
    challenger_has_m = _link_has_hash_m(_row_link(challenger))
    if challenger_has_m and not current_has_m:
        return challenger
    if current_has_m and not challenger_has_m:
        return current

    return current


def _dedupe_by_link_prefer_hash_m(records: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Primer dedupe:
    - mismo post canónico => duplicado
    - si uno tiene #m y el otro no => se queda #m
    """
    if not records:
        return []

    kept_by_link: Dict[str, Dict[str, Any]] = {}
    passthrough: List[Dict[str, Any]] = []

    for row in records:
        link = _row_link(row)
        norm_link = _normalize_link_for_dedupe(link)

        if not norm_link:
            passthrough.append(row)
            continue

        if norm_link not in kept_by_link:
            kept_by_link[norm_link] = row
        else:
            kept_by_link[norm_link] = _choose_better_record_by_link(
                kept_by_link[norm_link],
                row,
            )

    return list(kept_by_link.values()) + passthrough


def _dedupe_by_similarity_same_day(
    records: List[Dict[str, Any]],
    threshold: float = 0.60,
) -> List[Dict[str, Any]]:
    """
    Segundo dedupe:
    - solo compara dentro del mismo día
    - si similitud textual >= 60% => duplicado
    - se queda el de mayor importance_score
    """
    if not records:
        return []

    kept: List[Dict[str, Any]] = []

    for row in records:
        row_date = _row_date(row)
        row_text = _row_text_for_similarity(row)

        duplicate_index: Optional[int] = None

        for idx, existing in enumerate(kept):
            existing_date = _row_date(existing)

            if row_date != existing_date:
                continue

            existing_text = _row_text_for_similarity(existing)
            if not row_text or not existing_text:
                continue

            if _similar(row_text, existing_text) >= threshold:
                duplicate_index = idx
                break

        if duplicate_index is None:
            kept.append(row)
        else:
            kept[duplicate_index] = _choose_better_record_by_similarity(
                kept[duplicate_index],
                row,
            )

    return kept


def dedupe_classified_items_with_similarity(
    records: List[Dict[str, Any]],
    threshold: float = 0.60,
) -> List[Dict[str, Any]]:
    """
    Flujo final de deduplicación:

    1) Dedupe por link:
       - mismo status/post
       - se queda el que tiene #m

    2) Dedupe por similitud:
       - solo mismo día
       - similitud >= 60%
       - se queda el de mayor importance_score
    """
    if not records:
        return []

    step_1 = _dedupe_by_link_prefer_hash_m(records)
    step_2 = _dedupe_by_similarity_same_day(step_1, threshold=threshold)
    return step_2