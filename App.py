import io
import re
import time
from datetime import datetime
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd
import pymupdf
import streamlit as st

CODE_VERSION = "v8-all-amc-mcap-inds-sector"  # bump to force re-extraction of an already uploaded file

st.set_page_config(
    page_title="Factometer • Mutual Fund & PDF Intelligence",
    page_icon="🐰",
    layout="wide",
)

# ===================== EXTRACTION ENGINE =====================
QI_COLUMNS = [
    "BasicSchemeName", "IndexPE", "IndexPB", "IndexDividendYield", "AveragePE", "AveragePBV",
    "AverageDividendYield", "AnnualPortfolioTurnoverRatio", "CombinedAnnualPortfolioTurnoverRatio",
    "AnnualisedStdDev", "SharpeRatio", "PortfolioBeta", "Rsquared", "AnnualisedBenchmarkStdDev",
    "JensenAlpha", "TrackingError", "TrackingError_Regular", "TrackingError_Direct",
    "AverageMaturity", "AvgMaturityTenureType", "MacaulayDurationa", "MacaulayDurationaTenureType",
    "ModifiedDuration", "ModifiedDurationTenureType", "YieldToMaturity", "EntryLoad", "ExitLoad",
    "EntryLoadDetails", "ExitLoadDetails", "Dated",
]
MCAP_COLUMNS = ["BasicSchemeName", "MCapCategoryName", "MCapCatValue", "Dated"]
INDS_COLUMNS = ["BasicSchemeName", "IndustryName", "IndustryVal", "Dated"]
SECTOR_COLUMNS = ["BasicSchemeName", "SectorName", "SectorVal", "Dated"]
REVIEW_COLUMNS = ["Page", "Scheme", "Sheet", "CandidateText", "Reason"]

TENURE_COL = {
    "AverageMaturity": "AvgMaturityTenureType",
    "MacaulayDurationa": "MacaulayDurationaTenureType",
    "ModifiedDuration": "ModifiedDurationTenureType",
}
NUMERIC_QI_FIELDS = {
    "IndexPE", "IndexPB", "IndexDividendYield", "AveragePE", "AveragePBV", "AverageDividendYield",
    "AnnualPortfolioTurnoverRatio", "CombinedAnnualPortfolioTurnoverRatio", "AnnualisedStdDev",
    "SharpeRatio", "PortfolioBeta", "Rsquared", "AnnualisedBenchmarkStdDev", "JensenAlpha",
    "TrackingError", "TrackingError_Regular", "TrackingError_Direct", "YieldToMaturity",
}

SCHEME_NAME_PATTERN = re.compile(
    r"([A-Za-z][A-Za-z0-9&\-\/\.\(\)\s]{4,95}?\b(?:FUND|ETF|FOF|YOJANA|Fund|ETF|FoF|Yojana)(?:\s*-\s*(?:GROWTH|Growth))?)\b"
)
KNOWN_AMC_PREFIXES = [
    "abakkus", "bajaj finserv", "trustmf", "trust mutual fund", "taurus", "kotak", "hdfc", "icici prudential",
    "sbi", "axis", "nippon india", "uti", "aditya birla sun life", "dsp", "franklin templeton",
    "invesco", "mirae asset", "edelweiss", "motilal oswal", "pgim india", "tata", "bandhan",
    "canara robeco", "hsbc", "jm financial", "mahindra manulife", "ppfas", "parag parikh", "quant",
    "samco", "sundaram", "union", "whiteoak", "360 one", "helios", "iti", "navi", "groww", "zerodha",
]
KNOWN_SECTORS = {
    "financial services": "Financial Services",
    "financials": "Financial Services",
    "consumer discretionary": "Consumer Discretionary",
    "consumer cyclical": "Consumer Discretionary",
    "industrials": "Industrials",
    "capital goods": "Capital Goods",
    "healthcare": "Healthcare",
    "health care": "Healthcare",
    "energy": "Energy",
    "oil, gas & consumable fuels": "Oil, Gas & Consumable Fuels",
    "commodities": "Commodities",
    "materials": "Commodities",
    "information technology": "Information Technology",
    "it": "Information Technology",
    "telecommunication": "Telecommunication",
    "telecom": "Telecommunication",
    "fast moving consumer goods": "Fast Moving Consumer Goods",
    "fmcg": "Fast Moving Consumer Goods",
    "consumer staples": "Fast Moving Consumer Goods",
    "utilities": "Utilities",
    "power": "Power",
    "services": "Services",
    "automobile and auto components": "Automobile and Auto Components",
    "automobile & auto components": "Automobile and Auto Components",
    "automobiles": "Automobile and Auto Components",
    "chemicals": "Chemicals",
    "metals & mining": "Metals & Mining",
    "construction": "Construction",
    "construction materials": "Construction Materials",
    "realty": "Realty",
    "real estate": "Realty",
    "media, entertainment & publication": "Media, Entertainment & Publication",
    "textiles": "Textiles",
    "forest materials": "Forest Materials",
    "diversified": "Diversified",
    "other sectors": "Other Sectors",
    "others": "Other Sectors",
}

INDUSTRY_TO_SECTOR = {
    "banks": "Financial Services",
    "finance": "Financial Services",
    "capital markets": "Financial Services",
    "insurance": "Financial Services",
    "financial technology (fintech)": "Financial Services",
    "pharmaceuticals & biotechnology": "Healthcare",
    "healthcare services": "Healthcare",
    "healthcare equipment & supplies": "Healthcare",
    "automobiles": "Automobile and Auto Components",
    "auto components": "Automobile and Auto Components",
    "agricultural, commercial & construction vehicles": "Automobile and Auto Components",
    "industrial products": "Capital Goods",
    "electrical equipment": "Capital Goods",
    "industrial manufacturing": "Capital Goods",
    "aerospace & defense": "Capital Goods",
    "construction": "Construction",
    "cement & cement products": "Construction Materials",
    "other construction materials": "Construction Materials",
    "retailing": "Consumer Discretionary",
    "consumer durables": "Consumer Discretionary",
    "leisure services": "Consumer Discretionary",
    "textiles & apparels": "Textiles",
    "beverages": "Fast Moving Consumer Goods",
    "food products": "Fast Moving Consumer Goods",
    "personal products": "Fast Moving Consumer Goods",
    "household products": "Fast Moving Consumer Goods",
    "agricultural food & other products": "Fast Moving Consumer Goods",
    "cigarettes & tobacco products": "Fast Moving Consumer Goods",
    "diversified fmcg": "Fast Moving Consumer Goods",
    "it - software": "Information Technology",
    "it - services": "Information Technology",
    "it - hardware": "Information Technology",
    "telecom - services": "Telecommunication",
    "telecom - equipment & accessories": "Telecommunication",
    "chemicals & petrochemicals": "Chemicals",
    "fertilizers & agrochemicals": "Chemicals",
    "petroleum products": "Oil, Gas & Consumable Fuels",
    "oil": "Oil, Gas & Consumable Fuels",
    "gas": "Oil, Gas & Consumable Fuels",
    "consumable fuels": "Oil, Gas & Consumable Fuels",
    "power": "Power",
    "ferrous metals": "Metals & Mining",
    "non - ferrous metals": "Metals & Mining",
    "diversified metals": "Metals & Mining",
    "minerals & mining": "Metals & Mining",
    "realty": "Realty",
    "transport services": "Services",
    "transport infrastructure": "Services",
    "commercial services & supplies": "Services",
    "entertainment": "Media, Entertainment & Publication",
    "media": "Media, Entertainment & Publication",
    "paper, forest & jute products": "Forest Materials",
}

INDUSTRY_ALIASES = {
    "it-software": "IT - Software",
    "it - software": "IT - Software",
    "it-services": "IT - Services",
    "telecom services": "Telecom - Services",
    "telecom - services": "Telecom - Services",
    "non-ferrous metals": "Non - Ferrous Metals",
    "pharmaceuticals": "Pharmaceuticals & Biotechnology",
    "pharma & healthcare": "Pharmaceuticals & Biotechnology",
}

NON_INDUSTRY_STOPWORDS = {
    "total", "grand total", "sub total", "subtotal", "net receivables", "net current assets",
    "treps", "tri-party repo", "reverse repo", "others", "other", "cash & equivalents",
    "cash and cash equivalents", "cash & cash equivalents", "cash & other receivables",
    "net receivables / (payables)", "equity & equity related", "total equity",
    "debt instruments", "money market instruments", "mutual fund units", "gold", "silver",
    "sovereign", "g-sec", "treasury bills", "t-bills", "cblo", "margin", "derivatives",
    "unlisted", "awaiting listing", "listed / awaiting listing on stock exchanges",
    "large cap", "mid cap", "small cap",
}

QI_LABELS: List[Tuple[str, str]] = [
    (r"(?:grossexposureturnover|combinedportfolioturnover|combinedturnover|grossturnover)", "CombinedAnnualPortfolioTurnoverRatio"),
    (r"(?:annualised|annualized)?(?:equity|portfolio)?turnover(?:ratio)?|turnover", "AnnualPortfolioTurnoverRatio"),
    (r"benchmark.*(?:standarddeviation|std)", "AnnualisedBenchmarkStdDev"),
    (r"(?:annualised|annualized)?(?:standarddeviation|stddev|std\.?dev\.?)", "AnnualisedStdDev"),
    (r"sharpe(?:\s*ratio)?", "SharpeRatio"),
    (r"(?:portfolio)?beta", "PortfolioBeta"),
    (r"r-?squared", "Rsquared"),
    (r"jensen|alpha(?![a-z])", "JensenAlpha"),
    (r"(?:index|benchmark)p/?e(?![a-z])", "IndexPE"),
    (r"(?:index|benchmark)p/?b", "IndexPB"),
    (r"(?:index|benchmark)dividendyield", "IndexDividendYield"),
    (r"(?:average|portfolio)p/?e(?![a-z])", "AveragePE"),
    (r"(?:average|portfolio)p/?b", "AveragePBV"),
    (r"(?:average|portfolio)dividendyield", "AverageDividendYield"),
    (r"averagematurity|avg\.?maturity|residualmaturity", "AverageMaturity"),
    (r"macaulay", "MacaulayDurationa"),
    (r"modifiedduration", "ModifiedDuration"),
    (r"yieldtomaturity|ytm", "YieldToMaturity"),
]
QI_LABELS_C = [(re.compile(p, re.I), c) for p, c in QI_LABELS]

VAL_ONLY = re.compile(r"^(NA|N\.A\.?|-|[-+]?\d[\d,]*\.?\d*\s*(?:%|years?|yrs?|days?|months?)?)$", re.I)
PCT_ONLY = re.compile(r"^[-+]?\d{1,3}(?:\.\d+)?\s*%?$")
INLINE_VAL = re.compile(
    r"(NA|N\.A\.?|[-+]?\d[\d,]*\.?\d*\s*(?:%|years?|yrs?|days?|months?)?)\s*$", re.I
)


def clean_number(raw) -> Optional[float]:
    s = str(raw).strip()
    if s.lower() in ("", "nil", "na", "n.a.", "n.a", "-", "--"):
        return None
    cleaned = re.sub(r"\s*(?:%|years?|yrs?|days?|months?|mos?)\s*$", "", s, flags=re.I)
    cleaned = cleaned.replace(",", "").strip()
    if re.match(r"^[-+]?\d+(?:\.\d+)?$", cleaned):
        return round(float(cleaned), 4)
    return None


def parse_tenure(raw_val: str) -> Tuple[Optional[float], str]:
    m = re.search(r"([-+]?\d*\.?\d+)\s*(years?|yrs?|months?|mos?|days?)", raw_val, re.I)
    if m:
        unit_raw = m.group(2).lower()
        unit = "Years" if unit_raw.startswith("y") else "Months" if unit_raw.startswith("mo") else "Days"
        return clean_number(m.group(1)), unit
    return clean_number(raw_val), ""


def is_valid_scheme_name(candidate: str, primary_amc: str = "") -> bool:
    s = re.sub(r"\s+", " ", candidate).strip(" :-•*")
    low = s.lower()
    if len(s) < 10 or len(s) > 100:
        return False
    bad_words = [
        "name of fund", "fund name", "scheme name", "simplified explanation", "click for",
        "directly with", "an open ended", "an open-ended", "factsheet", "turnover",
        "investment objective", "riskometer", "benchmark", "table of contents", "disclaimer",
        "page ", "peer", "comparison", "mutual fund", "systematic investment", "regular plan",
        "direct plan", "growth option", "idcw", "expense ratio", "exit load", "entry load",
    ]
    if any(b in low for b in bad_words):
        return False
    if len(s.split()) < 3 or len(s.split()) > 15:
        return False
    return True


def normalize_scheme_key(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", name.lower().replace("&", "and"))


def clean_scheme_name(name: str) -> str:
    return re.sub(r"\s+", " ", name.replace("\u2013", "-").replace("\u2014", "-")).strip(" :-")


def normalize_industry_name(raw: str) -> str:
    cleaned = re.sub(r"\s+", " ", raw).strip(" :-•*#@")
    cleaned = re.sub(r"\s*\(\s*%\s*(?:to\s+net\s+assets|of\s+nav)?\s*\)\s*$", "", cleaned, flags=re.I).strip()
    return INDUSTRY_ALIASES.get(cleaned.lower(), cleaned)


def normalize_sector_name(raw: str) -> str:
    cleaned = re.sub(r"\s+", " ", raw).strip(" :-•*#@")
    cleaned = re.sub(r"\s*\(\s*%\s*(?:to\s+net\s+assets|of\s+nav)?\s*\)\s*$", "", cleaned, flags=re.I).strip()
    return KNOWN_SECTORS.get(cleaned.lower(), cleaned)


def detect_primary_amc(pages_text: List[str]) -> str:
    sample = "\n".join(pages_text[:6]).lower()
    counts = []
    for amc in KNOWN_AMC_PREFIXES:
        c = len(re.findall(r"\b" + re.escape(amc) + r"\b", sample))
        if c:
            counts.append((c, amc))
    if counts:
        return sorted(counts, reverse=True)[0][1]

    m = re.search(
        r"\b([A-Za-z][A-Za-z0-9&\-\s]{1,30}?)\s+Mutual\s+Fund\b",
        "\n".join(pages_text[:4]),
        re.I,
    )
    if m:
        brand = re.sub(r"\s+", " ", m.group(1)).strip().lower()
        if 2 <= len(brand) <= 28 and brand not in ("the", "a", "an", "indian", "this"):
            return brand
    return ""


MONTH_ONLY_FORMATS = ("%B %Y", "%b %Y", "%B, %Y", "%b, %Y", "%B'%y", "%b'%y")


def normalize_date_str(raw: str) -> str:
    s = re.sub(r"\s+", " ", raw.strip())
    s = re.sub(r"(\d)(st|nd|rd|th)\b", r"\1", s, flags=re.I)
    if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
        return s
    formats = [
        "%d-%m-%Y", "%d/%m/%Y", "%d-%m-%y", "%d/%m/%y", "%Y/%m/%d", "%d %B %Y", "%d %b %Y",
        "%d %B, %Y", "%d %b, %Y", "%d-%b-%Y", "%d-%B-%Y", "%B %d, %Y", "%b %d, %Y", "%B %d %Y",
        "%b %d %Y", "%B %Y", "%b %Y", "%B, %Y", "%b, %Y", "%B'%y", "%b'%y",
    ]
    for fmt in formats:
        try:
            dt = datetime.strptime(s, fmt)
            if fmt in MONTH_ONLY_FORMATS:
                nxt = dt.replace(day=28) + pd.Timedelta(days=4)
                return (nxt - pd.Timedelta(days=nxt.day)).strftime("%Y-%m-%d")
            return dt.strftime("%Y-%m-%d")
        except ValueError:
            continue
    return ""


DATE_DATA_AS_ON = re.compile(
    r"(?:Data\s+)?as\s+on\s+([A-Za-z]{3,9}[\s,]+\d{4}|\d{1,2}[\s\-/][A-Za-z]{3,9}[\s\-/,]*\d{2,4})",
    re.I,
)
DATE_KEYWORD = re.compile(
    r"(?:as\s+on|as\s+of|dated|month\s+ended|for\s+the\s+month\s+of)[:\s\-]*"
    r"(\d{1,2}(?:st|nd|rd|th)?[\s\-/][A-Za-z]{3,9}[\s\-/,]*\d{2,4}"
    r"|[A-Za-z]{3,9}\s+\d{1,2}(?:st|nd|rd|th)?,?\s+\d{4}"
    r"|\d{1,2}[-/]\d{1,2}[-/]\d{2,4}|[A-Za-z]{3,9}[\s\-',]*\d{2,4})",
    re.I,
)


def detect_factsheet_date(pages_text: List[str]) -> str:
    counts: Dict[str, int] = {}
    for t in pages_text:
        for m in DATE_DATA_AS_ON.finditer(t):
            iso = normalize_date_str(m.group(1))
            if iso:
                counts[iso] = counts.get(iso, 0) + 1
    if counts:
        return max(counts.items(), key=lambda kv: kv[1])[0]
    for t in pages_text:
        for m in DATE_KEYWORD.finditer(t):
            iso = normalize_date_str(m.group(1))
            if iso:
                return iso
    for t in pages_text:
        for m in re.finditer(r"\b(\d{4}-\d{2}-\d{2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4})\b", t):
            iso = normalize_date_str(m.group(1))
            if iso:
                return iso
    return ""


def build_segments(words, gap: float = 10.0, ytol: float = 2.8) -> List[dict]:
    items = sorted(words, key=lambda w: ((w[1] + w[3]) / 2.0, w[0]))
    rows: List[dict] = []
    for w in items:
        yc = (w[1] + w[3]) / 2.0
        if rows and abs(yc - rows[-1]["yc"]) <= ytol:
            r = rows[-1]
            r["w"].append(w)
            r["yc"] = (r["yc"] * (len(r["w"]) - 1) + yc) / len(r["w"])
        else:
            rows.append({"yc": yc, "w": [w]})

    def mk(ws):
        return {
            "text": re.sub(r"\s+", " ", " ".join(x[4] for x in ws)).strip(),
            "x0": min(x[0] for x in ws), "x1": max(x[2] for x in ws),
            "y0": min(x[1] for x in ws), "y1": max(x[3] for x in ws),
            "yc": sum((x[1] + x[3]) / 2.0 for x in ws) / len(ws),
        }

    segs = []
    for r in rows:
        ws = sorted(r["w"], key=lambda x: x[0])
        cur = [ws[0]]
        for w in ws[1:]:
            if w[0] - cur[-1][2] > gap:
                segs.append(mk(cur))
                cur = [w]
            else:
                cur.append(w)
        segs.append(mk(cur))
    return [s for s in segs if s["text"]]


def find_value(label: dict, segs: List[dict], label_end_text: str, max_x: Optional[float]) -> Optional[str]:
    m = INLINE_VAL.search(label_end_text)
    if m and re.search(r"\d|NA|N\.A", m.group(1), re.I):
        return m.group(1).strip()
    best = None
    for s in segs:
        if s is label or not VAL_ONLY.match(s["text"]):
            continue
        if s["x0"] < label["x1"] - 2 or s["x0"] - label["x1"] > 320:
            continue
        if max_x is not None and s["x1"] > max_x:
            continue
        dy = s["yc"] - label["yc"]
        if abs(dy) <= 4.5:
            score = (0, s["x0"])
        elif 4.5 < dy <= 14.0:
            score = (1, s["x0"])
        else:
            continue
        if best is None or score < best[0]:
            best = (score, s["text"])
    return best[1] if best else None


def _tidy_exit(text: str) -> str:
    t = text.replace("•", " ").replace("·", " ")
    t = re.sub(r"[#@\*\^]+", " ", t)
    t = re.sub(r"\s+", " ", t).strip(" :-;,")
    t = re.sub(r"^Exit\s*Load\s*[:\-]?\s*", "", t, flags=re.I).strip(" :-;,")
    t = re.split(
        r"\b(?:Portfolio\s+Holdings|Top\s+\d+\s+Holdings|Equity\s+Holdings|NAV|Benchmark|Fund\s+Manager|AUM|Expense\s+Ratio)\b",
        t,
        flags=re.I,
    )[0].strip(" :-;,")
    return t


def extract_exit_load_details(segs: List[dict], col_limit: float) -> str:
    ls = [s for s in segs if re.match(r"^(?:LOAD\s*STRUCTURE|EXIT\s*LOAD|LOADS)\b", s["text"], re.I) and s["x0"] < 380]
    if not ls:
        return ""

    anchor = ls[0]
    x_min = max(0.0, anchor["x0"] - 15)
    x_max = min(col_limit + 25, anchor["x0"] + 250)

    er = [
        s for s in segs
        if re.match(
            r"^(?:TOTAL\s+)?EXPENSE\s*RATIO|^TER\b|^MINIMUM\s+APPLICATION|^MINIMUM\s+INVESTMENT|^FUND\s*MANAGER|^PLANS|^OPTIONS|^PORTFOLIO\s+HOLDINGS|^TOP\s+\d+",
            s["text"],
            re.I,
        )
        and s["y0"] > anchor["y0"]
    ]
    y_start = anchor["y0"] - 1
    y_end = min((s["y0"] for s in er), default=y_start + 130) - 1

    region = [s for s in segs if y_start <= s["y0"] < y_end and x_min <= s["x0"] < x_max]
    region = [s for s in region if not re.match(r"^LOAD\s*STRUCTURE\b", s["text"], re.I)]
    exit_lbl = [s for s in region if re.match(r"^Exit\s*Load", s["text"], re.I)]
    if exit_lbl:
        top = min(s["y0"] for s in exit_lbl) - 1
        region = [s for s in region if s["y0"] >= top]
    if not region:
        return ""
    region.sort(key=lambda s: (round(s["yc"] / 2.5), s["x0"]))

    rows: Dict[int, List[dict]] = {}
    for s in region:
        rows.setdefault(round(s["yc"] / 3), []).append(s)
    ladder = []
    for k in sorted(rows):
        txt = " ".join(x["text"] for x in sorted(rows[k], key=lambda x: x["x0"]))
        m = re.match(r"^Day\s*(\d+)\s*(onwards)?\s*([\d.]+)\s*%", txt, re.I)
        if m:
            val = float(m.group(3))
            shown = "Nil" if val == 0 else f"{m.group(3)}%"
            ladder.append((m.group(1), bool(m.group(2)), shown))
    if len(ladder) >= 2:
        parts = [f"Day {n}- onwards {shown}" if onwards else f"Day {n}- {shown}" for n, onwards, shown in ladder]
        return "Exit day from subscription Exit Load as a % of redemption proceeds: " + "; ".join(parts)

    raw_text = " ".join(s["text"] for s in region)
    text = _tidy_exit(raw_text)
    if not text:
        return ""
    if text.lower() in ("nil", "nil."):
        return "NIL"
    return text[:300]


def derive_exit_load_pct(details) -> Optional[float]:
    if not details:
        return None
    d = str(details).strip()
    low = d.lower()
    if low in ("nil", "nil."):
        return 0
    if re.search(r"\bday\s*1\s*-", low):
        return 0
    rates = []
    for m in re.finditer(r"(\d+(?:\.\d+)?)\s*%", d):
        tail = low[m.end():m.end() + 25]
        if re.match(r"\s*of\s*(?:the\s*)?units", tail):
            continue
        rates.append(float(m.group(1)))
    if rates:
        v = max(rates)
        return int(v) if v == int(v) else v
    return 0 if "nil" in low else None


# ===================== MULTI-AMC MCAP, INDUSTRY & SECTOR HELPERS =====================
MCAP_BUCKET_RX = re.compile(
    r"^(Large\s*Cap|Mid\s*Cap|Small\s*Cap|Large\s*&\s*Mid\s*Cap|Debt\s*(?:&|and)?\s*Money\s*Market|Cash\s*(?:&|and)?\s*(?:Equivalents|Others|Debt)|Others)\b(.*)$",
    re.I,
)

INDUSTRY_HEADER_RX = re.compile(
    r"^(?:COMPOSITION\s+BY\s+INDUSTRY|INDUSTRY\s*(?:ALLOCATION|CLASSIFICATION|BREAKUP|EXPOSURE|WEIGHTS?|DISTRIBUTION)|TOP\s+\d+\s+INDUSTRIES)\b",
    re.I,
)
SECTOR_HEADER_RX = re.compile(
    r"^(?:COMPOSITION\s+BY\s+SECTOR|SECTOR(?:AL)?\s*(?:ALLOCATION|CLASSIFICATION|BREAKUP|EXPOSURE|WEIGHTS?|DISTRIBUTION)|ASSET\s+ALLOCATION\s+BY\s+SECTOR|TOP\s+\d+\s+SECTORS)\b",
    re.I,
)
ANY_SECTION_STOP_RX = re.compile(
    r"^(?:COMPOSITION\s+BY|INDUSTRY\s*(?:ALLOCATION|CLASSIFICATION|BREAKUP|EXPOSURE)|SECTOR(?:AL)?\s*(?:ALLOCATION|CLASSIFICATION|BREAKUP|EXPOSURE)|"
    r"MARKET\s*CAP|PORTFOLIO\s+HOLDINGS|EQUITY\s+HOLDINGS|TOP\s+\d+\s+HOLDINGS|QUANTITATIVE|RISK\s+RATIOS|LOAD\s+STRUCTURE|SCHEME\s+DETAILS|SIP\s+PERFORMANCE|DISCLAIMER)\b",
    re.I,
)


def canonical_mcap_label(raw_label: str) -> Optional[str]:
    low = re.sub(r"\s+", " ", raw_label.strip().lower())
    if low.startswith("large & mid"):
        return "Large & Mid Cap"
    if low.startswith("large"):
        return "Large Cap"
    if low.startswith("mid"):
        return "Mid Cap"
    if low.startswith("small"):
        return "Small Cap"
    if low.startswith("cash") or low.startswith("debt") or low == "others":
        return "Cash & Debt"
    return None


def extract_mcap_from_segs(
    segs: List[dict],
    scheme: str,
    dated: str,
    seen_m: set,
    mcap_out: List[dict],
    x_min: float = 0.0,
    x_max: float = 10_000.0,
):
    for s in segs:
        if not (x_min <= s["x0"] <= x_max):
            continue
        m = MCAP_BUCKET_RX.match(s["text"])
        if not m:
            continue
        cat = canonical_mcap_label(m.group(1))
        if not cat:
            continue

        tail = m.group(2).strip(" :-%")
        num = clean_number(tail) if tail else None

        if num is None:
            raw = find_value(s, segs, "", x_max if x_max < 10_000 else None)
            if raw is None:
                below = [
                    x for x in segs
                    if x is not s
                    and PCT_ONLY.match(x["text"])
                    and 2.0 <= (x["yc"] - s["yc"]) <= 22.0
                    and abs(((x["x0"] + x["x1"]) / 2) - ((s["x0"] + s["x1"]) / 2)) <= 28.0
                ]
                if below:
                    raw = min(below, key=lambda x: x["yc"])["text"]
            num = clean_number(raw) if raw else None

        if num is not None and 0 <= num <= 100:
            key = (normalize_scheme_key(scheme), cat)
            if key not in seen_m:
                seen_m.add(key)
                mcap_out.append(
                    {
                        "BasicSchemeName": scheme,
                        "MCapCategoryName": cat,
                        "MCapCatValue": num,
                        "Dated": dated,
                    }
                )


def extract_allocation_table(
    segs: List[dict],
    header_rx: re.Pattern,
    kind: str,
    scheme: str,
    dated: str,
    seen_set: set,
    out_list: List[dict],
):
    heads = [s for s in segs if header_rx.match(s["text"])]
    for h in heads:
        same_band_heads = [
            s for s in segs
            if s is not h
            and abs(s["yc"] - h["yc"]) <= 18.0
            and s["x0"] > h["x0"] + 60
        ]
        col_x_min = max(0.0, h["x0"] - 14.0)
        col_x_max = (min(s["x0"] for s in same_band_heads) - 6.0) if same_band_heads else (h["x0"] + 290.0)

        below_stops = [
            s for s in segs
            if s is not h
            and s["y0"] > h["y1"] + 2.0
            and col_x_min <= s["x0"] <= col_x_max
            and ANY_SECTION_STOP_RX.match(s["text"])
        ]
        y_end = min((s["y0"] for s in below_stops), default=h["y1"] + 360.0)

        region = [
            s for s in segs
            if h["y1"] - 1.0 < s["y0"] < y_end
            and col_x_min <= s["x0"] <= col_x_max
        ]
        if not region:
            continue

        for s in region:
            m_in = re.match(r"^([A-Za-z][A-Za-z0-9&\-\/\(\),\.\s]{2,65}?)\s*[:\-]?\s*(\d{1,3}(?:\.\d+)?)\s*%$", s["text"])
            if not m_in:
                continue
            num = clean_number(m_in.group(2))
            if num is None or not (0 < num <= 100):
                continue
            _record_alloc_item(m_in.group(1), num, kind, scheme, dated, seen_set, out_list)

        vals = [s for s in region if PCT_ONLY.match(s["text"])]
        for v in vals:
            cand = [
                s for s in region
                if s is not v
                and abs(s["yc"] - v["yc"]) <= 3.5
                and s["x1"] <= v["x0"] + 2.0
                and not VAL_ONLY.match(s["text"])
                and (v["x0"] - s["x1"]) < 210.0
            ]
            if not cand:
                continue
            raw_lbl = max(cand, key=lambda s: s["x1"])["text"]
            num = clean_number(v["text"])
            if num is None or not (0 < num <= 100):
                continue
            _record_alloc_item(raw_lbl, num, kind, scheme, dated, seen_set, out_list)


def _record_alloc_item(
    raw_lbl: str,
    num: float,
    kind: str,
    scheme: str,
    dated: str,
    seen_set: set,
    out_list: List[dict],
):
    if kind == "INDUSTRY":
        nm = normalize_industry_name(raw_lbl)
        if not nm or len(nm) < 3 or nm.lower() in NON_INDUSTRY_STOPWORDS:
            return
        k = (normalize_scheme_key(scheme), nm.lower())
        if k not in seen_set:
            seen_set.add(k)
            out_list.append(
                {
                    "BasicSchemeName": scheme,
                    "IndustryName": nm,
                    "IndustryVal": num,
                    "Dated": dated,
                }
            )
    else:
        nm = normalize_sector_name(raw_lbl)
        if not nm or len(nm) < 2 or nm.lower() in NON_INDUSTRY_STOPWORDS:
            return
        k = (normalize_scheme_key(scheme), nm.lower())
        if k not in seen_set:
            seen_set.add(k)
            out_list.append(
                {
                    "BasicSchemeName": scheme,
                    "SectorName": nm,
                    "SectorVal": num,
                    "Dated": dated,
                }
            )


def derive_missing_sectors_from_industries(
    inds: List[dict],
    sector: List[dict],
    seen_s: set,
    dated: str,
):
    schemes_with_sector = {normalize_scheme_key(r["BasicSchemeName"]) for r in sector}
    by_scheme: Dict[str, List[dict]] = {}
    for r in inds:
        skey = normalize_scheme_key(r["BasicSchemeName"])
        if skey not in schemes_with_sector:
            by_scheme.setdefault(skey, []).append(r)

    for skey, rows in by_scheme.items():
        scheme_name = rows[0]["BasicSchemeName"]
        sec_totals: Dict[str, float] = {}
        for r in rows:
            ind_low = r["IndustryName"].lower()
            mapped_sec = INDUSTRY_TO_SECTOR.get(ind_low)
            if not mapped_sec:
                for k_ind, v_sec in INDUSTRY_TO_SECTOR.items():
                    if k_ind in ind_low or ind_low in k_ind:
                        mapped_sec = v_sec
                        break
            if mapped_sec:
                sec_totals[mapped_sec] = round(sec_totals.get(mapped_sec, 0.0) + float(r["IndustryVal"]), 4)

        for sec_name, val in sorted(sec_totals.items(), key=lambda kv: kv[1], reverse=True):
            k = (skey, sec_name.lower())
            if k not in seen_s and val > 0:
                seen_s.add(k)
                sector.append(
                    {
                        "BasicSchemeName": scheme_name,
                        "SectorName": sec_name,
                        "SectorVal": val,
                        "Dated": rows[0].get("Dated") or dated,
                    }
                )


def extract_from_pages(pages_words: List[list], pages_text: List[str]) -> dict:
    primary_amc = detect_primary_amc(pages_text)
    dated = detect_factsheet_date(pages_text)
    n_pages = len(pages_words)
    all_segs = [build_segments(w) for w in pages_words]

    page_scheme: Dict[int, str] = {}
    canonical: Dict[str, str] = {}
    last_scheme = ""

    for i, segs in enumerate(all_segs):
        found_on_page = ""
        for s in segs:
            if s["y0"] > 155:
                break
            m = SCHEME_NAME_PATTERN.search(clean_scheme_name(s["text"]))
            if m:
                nm = clean_scheme_name(m.group(1))
                if is_valid_scheme_name(nm, primary_amc):
                    key = normalize_scheme_key(nm)
                    canonical.setdefault(key, nm)
                    found_on_page = canonical[key]
                    break

        if found_on_page:
            page_scheme[i] = found_on_page
            last_scheme = found_on_page
        elif last_scheme and any(
            kw in pages_text[i].lower()
            for kw in [
                "composition by", "sector allocation", "industry allocation",
                "sectoral allocation", "portfolio", "quantitative", "market cap",
            ]
        ):
            page_scheme[i] = last_scheme

    qi: Dict[str, dict] = {}
    mcap, inds, sector, review = [], [], [], []
    seen_m, seen_i, seen_s = set(), set(), set()

    def ensure_row(name: str) -> dict:
        key = normalize_scheme_key(name)
        if key not in qi:
            row = {c: None for c in QI_COLUMNS}
            row["BasicSchemeName"] = name
            row["EntryLoad"] = 0
            row["EntryLoadDetails"] = "NIL"
            row["Dated"] = dated
            qi[key] = row
        else:
            if not qi[key].get("Dated"):
                qi[key]["Dated"] = dated
        return qi[key]

    def set_metric(row: dict, col: str, raw: str, label_text: str):
        if row.get(col) is not None or raw is None:
            return
        val = raw.strip()
        if col in TENURE_COL:
            num, ten = parse_tenure(val)
            if num is None:
                return
            if not ten:
                mt = re.search(r"\((years?|yrs?|days?|months?)\)", re.sub(r"\s+", "", label_text), re.I)
                if mt:
                    u = mt.group(1).lower()
                    ten = "Years" if u.startswith("y") else "Months" if u.startswith("mo") else "Days"
            row[col] = num
            if ten:
                row[TENURE_COL[col]] = ten
            return
        num = clean_number(val)
        if num is None:
            return
        if col == "YieldToMaturity" and not (0 <= num <= 25):
            return
        if col in ("AnnualPortfolioTurnoverRatio", "CombinedAnnualPortfolioTurnoverRatio") and not (0 <= num <= 100):
            return
        row[col] = num

    for i, segs in enumerate(all_segs):
        scheme = page_scheme.get(i)
        if not scheme:
            continue
        text_l = pages_text[i].lower()
        pg = i + 1

        has_qi_signals = any(
            kw in text_l
            for kw in [
                "quantitative measures", "quantitative indicators", "risk ratios", "key ratios",
                "load structure", "exit load", "sharpe", "standard deviation", "std. dev",
                "modified duration", "average maturity", "yield to maturity", "ytm",
                "portfolio turnover", "turnover",
            ]
        )

        if has_qi_signals:
            row = ensure_row(scheme)
            holdings = [
                s for s in segs
                if re.match(r"^(?:top\s*10|equity\s*holdings|portfolio\s*holdings)", s["text"], re.I)
                and s["x0"] > 220
            ]
            col_limit = (holdings[0]["x0"] - 4) if holdings else 420.0

            for s in segs:
                t = s["text"]
                if len(t) > 90:
                    continue
                tl = t.lower()
                tn = re.sub(r"\s+", "", tl)
                if "trackingerror" in tn:
                    sharpe_y = min(
                        (x["y0"] for x in segs if "sharpe" in x["text"].lower() and x["y0"] > s["y0"] and x["x0"] < col_limit),
                        default=s["y0"] + 45,
                    )
                    sub = {}
                    for x in segs:
                        if s["y0"] < x["y0"] < sharpe_y and x["x0"] < col_limit:
                            mm = re.match(r"^([13])\s*years?\b", x["text"], re.I)
                            if mm and mm.group(1) not in sub:
                                sub[mm.group(1)] = find_value(x, segs, x["text"][mm.end():], col_limit)
                    for k in ("1", "3"):
                        if sub.get(k) and clean_number(sub[k]) is not None:
                            set_metric(row, "TrackingError", sub[k], t)
                            break
                    inline = find_value(s, segs, tn[tn.find("trackingerror") + 13:], col_limit)
                    if inline:
                        if "regular" in tn:
                            set_metric(row, "TrackingError_Regular", inline, t)
                        elif "direct" in tn:
                            set_metric(row, "TrackingError_Direct", inline, t)
                        else:
                            set_metric(row, "TrackingError", inline, t)
                    continue
                if "trackingdifference" in tn or "informationratio" in tn:
                    continue
                for rx, col in QI_LABELS_C:
                    mm = rx.search(tn)
                    if not mm:
                        continue
                    if row.get(col) is not None:
                        break
                    end_text = tn[mm.end():]
                    max_x = (col_limit + 25) if s["x0"] < col_limit else None
                    raw = find_value(s, segs, end_text, max_x)
                    if raw is not None:
                        set_metric(row, col, raw, tn)
                    break

            det = extract_exit_load_details(segs, col_limit)
            if det and not row["ExitLoadDetails"]:
                row["ExitLoadDetails"] = det
            elif not det and "exit load" in text_l:
                review.append({
                    "Page": pg, "Scheme": scheme, "Sheet": "QI",
                    "CandidateText": "Exit load",
                    "Reason": "Exit load text not found in LOAD STRUCTURE / Exit Load block",
                })

        extract_mcap_from_segs(segs, scheme, dated, seen_m, mcap)
        extract_allocation_table(segs, INDUSTRY_HEADER_RX, "INDUSTRY", scheme, dated, seen_i, inds)
        extract_allocation_table(segs, SECTOR_HEADER_RX, "SECTOR", scheme, dated, seen_s, sector)

    scheme_order = []
    for i in sorted(page_scheme):
        if page_scheme[i] not in scheme_order:
            scheme_order.append(page_scheme[i])
    blocks = []
    for i, segs in enumerate(all_segs):
        heads = {re.sub(r"\s+", " ", x["text"]).upper() for x in segs if x["y0"] < 140}
        if not (("SCHEME NAME" in heads or "NAME OF THE SCHEME" in heads) and "MARKET CAP" in heads):
            continue
        cats = sorted(
            [x for x in segs if x["text"].lower().startswith("category") and 110 < x["x0"] < 210],
            key=lambda x: x["y0"],
        )
        for k, c in enumerate(cats):
            y_a = c["y0"] - 9
            y_b = (cats[k + 1]["y0"] - 9) if k + 1 < len(cats) else 10_000
            blocks.append((i, [x for x in segs if y_a <= x["y0"] < y_b]))
    if blocks and len(blocks) <= len(scheme_order):
        for (pi, block), canon in zip(blocks, scheme_order):
            extract_mcap_from_segs(block, canon, dated, seen_m, mcap, x_min=240.0, x_max=460.0)
            for s_ in block:
                if re.search(r"jens", re.sub(r"\s+", "", s_["text"]), re.I):
                    cand = [x for x in block if x is not s_ and abs(x["yc"] - s_["yc"]) <= 3.2 and x["x0"] >= s_["x1"] - 1]
                    for x in sorted(cand, key=lambda x: x["x0"]):
                        mm = re.match(r"^([-+]?\d+(?:\.\d+)?)\s*%", x["text"])
                        if mm:
                            set_metric(ensure_row(canon), "JensenAlpha", mm.group(1), s_["text"])
                            break

    for i, segs in enumerate(all_segs):
        col_headers: List[Tuple[float, str]] = []
        for s in segs:
            tn = re.sub(r"\s+", "", s["text"].lower())
            if len(tn) > 40:
                continue
            for rx, col in QI_LABELS_C:
                if rx.search(tn):
                    col_headers.append((s["x0"], col))
                    break
            if "trackingerror" in tn:
                if "regular" in tn:
                    col_headers.append((s["x0"], "TrackingError_Regular"))
                elif "direct" in tn:
                    col_headers.append((s["x0"], "TrackingError_Direct"))
                else:
                    col_headers.append((s["x0"], "TrackingError"))

        scheme_rows = []
        for s in segs:
            if s["x0"] < 260:
                m = SCHEME_NAME_PATTERN.search(clean_scheme_name(s["text"]))
                if m:
                    nm = clean_scheme_name(m.group(1))
                    if is_valid_scheme_name(nm, primary_amc):
                        scheme_rows.append((s["yc"], nm))

        if len(scheme_rows) >= 3 and len(col_headers) >= 3:
            for row_yc, nm in scheme_rows:
                row = ensure_row(nm)
                row_vals = [
                    x for x in segs
                    if abs(x["yc"] - row_yc) <= 4.5 and x["x0"] >= 160 and VAL_ONLY.match(x["text"])
                ]
                for v in row_vals:
                    best_col = None
                    best_dx = 38.0
                    for hx, col in col_headers:
                        dx = abs(v["x0"] - hx)
                        if dx < best_dx:
                            best_dx = dx
                            best_col = col
                    if best_col:
                        set_metric(row, best_col, v["text"], best_col)

    derive_missing_sectors_from_industries(inds, sector, seen_s, dated)

    for row in qi.values():
        row["EntryLoad"] = 0
        row["EntryLoadDetails"] = "NIL"
        row["ExitLoad"] = derive_exit_load_pct(row["ExitLoadDetails"])
        if not row.get("Dated") and dated:
            row["Dated"] = dated

    def df(rows, cols):
        return pd.DataFrame(rows, columns=cols) if rows else pd.DataFrame(columns=cols)

    return {
        "primary_amc": primary_amc.title() if primary_amc else "Auto-Detected",
        "dated": dated,
        "page_count": n_pages,
        "QI": df(list(qi.values()), QI_COLUMNS),
        "MCap": df(mcap, MCAP_COLUMNS),
        "Inds": df(inds, INDS_COLUMNS),
        "Sector": df(sector, SECTOR_COLUMNS),
        "Review": df(review, REVIEW_COLUMNS),
    }


# ===================== PYMUPDF GLUE + DOCUMENT OUTLINE =====================
def extract_lines_with_coords(page: pymupdf.Page) -> List[dict]:
    results = []
    for b in page.get_text("dict")["blocks"]:
        if "lines" not in b:
            continue
        for line in b["lines"]:
            spans = line["spans"]
            text = re.sub(r"\s+", " ", "".join(s["text"] for s in spans)).strip()
            if not text:
                continue
            results.append(
                {
                    "text": text,
                    "size": max(s["size"] for s in spans),
                    "bold": any(s["flags"] & 16 for s in spans),
                    "y0": line["bbox"][1],
                    "x0": line["bbox"][0],
                }
            )
    return sorted(results, key=lambda r: (round(r["y0"] / 4), r["x0"]))


def build_sections(outline_lines: List[dict]) -> Dict[str, List[str]]:
    sections: Dict[str, List[str]] = {"General Information": []}
    if not outline_lines:
        return sections
    sizes = sorted(item["size"] for item in outline_lines)
    median_size = sizes[len(sizes) // 2]
    curr_head = "General Information"
    for item in outline_lines:
        txt = item["text"]
        numbered = bool(re.match(r"^(\d+(\.\d+)*\.?\s+|Chapter\s+\d+|Section\s+\d+)", txt, re.IGNORECASE))
        is_head = len(txt) <= 120 and (
            item["size"] > median_size * 1.18
            or (item["bold"] and item["size"] >= median_size * 1.05)
            or numbered
        )
        if is_head:
            curr_head = txt
            sections.setdefault(curr_head, [])
        else:
            sections[curr_head].append(f"Page {item['page']}: {txt}")
    return sections


@st.cache_data(show_spinner=False)
def cached_extract_factsheet(file_bytes: bytes, code_version: str = CODE_VERSION) -> dict:
    doc = pymupdf.open(stream=file_bytes, filetype="pdf")
    pages_words, pages_text, outline = [], [], []
    for page_idx, page in enumerate(doc):
        pages_words.append([(w[0], w[1], w[2], w[3], w[4]) for w in page.get_text("words")])
        pages_text.append(page.get_text("text"))
        for ln in extract_lines_with_coords(page):
            outline.append({"text": ln["text"], "size": ln["size"], "bold": ln["bold"], "page": page_idx + 1})
    res = extract_from_pages(pages_words, pages_text)
    res["sections"] = build_sections(outline)
    return res


# ===================== STYLING & 4-SHEET EXCEL EXPORTER =====================
st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Nunito:wght@500;700;800&display=swap');

html, body, [class*="css"], .stApp, .stMarkdown, p, label, span, div {
    font-family: 'Nunito', sans-serif;
    color: #102438;
}

.stApp {
    background: linear-gradient(135deg, #fdf5fa 0%, #eff7fd 52%, #f3fbf5 100%);
}

h1, h2, h3, h4, .stCaption, [data-testid="stCaptionContainer"] {
    color: #102438 !important;
    opacity: 1 !important;
}

.main-title {
    background: linear-gradient(120deg, #142d45 0%, #236477 65%, #3a8599 100%);
    padding: 26px 30px;
    border-radius: 22px;
    color: #ffffff !important;
    text-align: center;
    box-shadow: 0 10px 25px rgba(20, 45, 69, 0.16);
    border: 3px solid #ffd6e7;
}

.main-title h1, .main-title p, .main-title div, .main-title span {
    color: #ffffff !important;
}

.main-title h1 {
    font-size: 40px;
    font-weight: 800;
    margin-bottom: 6px;
}

.main-title p {
    font-size: 16px;
    margin: 2px 0;
}

.mascot-strip {
    display: inline-block;
    background: rgba(16, 36, 56, 0.45);
    padding: 6px 18px;
    border-radius: 999px;
    margin-top: 10px;
    font-size: 15px;
    color: #fffbe6 !important;
    border: 1px dashed #ffd6e7;
}

[data-testid="stFileUploader"] {
    background: #ffffff;
    border: 3px dashed #e58aa8;
    border-radius: 18px;
    padding: 18px;
    box-shadow: 0 6px 18px rgba(20, 45, 69, 0.08);
}

[data-testid="stFileUploader"] label,
[data-testid="stFileUploader"] span,
[data-testid="stFileUploader"] small,
[data-testid="stFileUploader"] section,
[data-testid="stFileUploader"] [data-testid="stFileUploaderDropzoneInstructions"] * {
    color: #102438 !important;
    opacity: 1 !important;
}

[data-testid="stFileUploader"] section {
    background-color: #fff6fa !important;
    border-radius: 12px;
    border: 1px solid #f3c2d4;
}

[data-testid="stFileUploader"] button,
[data-testid="stFileUploader"] [data-testid="stBaseButton-secondary"] {
    background: linear-gradient(135deg, #d8eeff 0%, #ffe0ec 100%) !important;
    color: #102438 !important;
    border: 1.5px solid #8fbce6 !important;
    border-radius: 10px !important;
    font-weight: 800 !important;
    opacity: 1 !important;
}

[data-testid="stFileUploader"] button *,
[data-testid="stFileUploader"] [data-testid="stBaseButton-secondary"] * {
    color: #102438 !important;
    opacity: 1 !important;
}

.ready-banner {
    background: linear-gradient(135deg, #e7faee 0%, #dcf1ff 100%);
    color: #102438 !important;
    border: 2px solid #8fd1b0;
    border-radius: 14px;
    padding: 12px 18px;
    font-weight: 800;
    margin: 8px 0;
}

.sheet-card {
    border-radius: 18px;
    padding: 15px 17px;
    box-shadow: 0 6px 16px rgba(0, 0, 0, 0.06);
    border: 2px solid #ffffff;
    margin-bottom: 10px;
}
.card-qi { background: linear-gradient(135deg, #ffe3ee 0%, #ffc9de 100%); }
.card-mcap { background: linear-gradient(135deg, #dcf1ff 0%, #bfe4ff 100%); }
.card-inds { background: linear-gradient(135deg, #dff9e9 0%, #bff0d2 100%); }
.card-sector { background: linear-gradient(135deg, #fff1cf 0%, #ffe09e 100%); }

.sheet-card h4, .sheet-card p {
    color: #102438 !important;
    margin: 0 0 4px 0;
}
.sheet-card h4 { font-weight: 800; font-size: 17px; }
.sheet-card p { font-size: 13px; font-weight: 600; }

div.stButton > button, div.stDownloadButton > button {
    background: linear-gradient(90deg, #d6336c 0%, #1d5f7a 100%) !important;
    color: #ffffff !important;
    border: none !important;
    border-radius: 14px !important;
    font-weight: 800 !important;
    padding: 0.65rem 1.2rem !important;
    box-shadow: 0 4px 14px rgba(20, 45, 69, 0.2) !important;
}

div.stButton > button *, div.stDownloadButton > button * {
    color: #ffffff !important;
}
</style>
""",
    unsafe_allow_html=True,
)

st.markdown(
    """
<div class="main-title">
    <h1>🐰 FACTOMETER 🦋</h1>
    <p>🌸 Mutual Fund Factsheet & PDF Intelligence 🌸</p>
    <p>Upload • Precision QI & Exit Load Extraction • Validate • Export 4-Sheet Excel</p>
    <div class="mascot-strip">
        🐰 Bunny Fact-Checker &nbsp;|&nbsp; 🦋 Butterfly Page Tracker &nbsp;|&nbsp; 🌸 Taurus & Multi-AMC QI Guard
    </div>
</div>
""",
    unsafe_allow_html=True,
)

st.write("")

c1, c2, c3, c4 = st.columns(4)
with c1:
    st.markdown(
        '<div class="sheet-card card-qi"><h4>🌷 Sheet 1: QI</h4>'
        "<p>30 Quantitative, Risk, Duration, Load & Valuation metrics</p></div>",
        unsafe_allow_html=True,
    )
with c2:
    st.markdown(
        '<div class="sheet-card card-mcap"><h4>🦋 Sheet 2: MCap</h4>'
        "<p>BasicSchemeName • MCapCategoryName • MCapCatValue • Dated</p></div>",
        unsafe_allow_html=True,
    )
with c3:
    st.markdown(
        '<div class="sheet-card card-inds"><h4>🌿 Sheet 3: Inds</h4>'
        "<p>BasicSchemeName • IndustryName • IndustryVal • Dated</p></div>",
        unsafe_allow_html=True,
    )
with c4:
    st.markdown(
        '<div class="sheet-card card-sector"><h4>🌼 Sheet 4: Sector</h4>'
        "<p>BasicSchemeName • SectorName • SectorVal • Dated</p></div>",
        unsafe_allow_html=True,
    )


def build_four_sheet_excel(
    df_qi: pd.DataFrame,
    df_mcap: pd.DataFrame,
    df_inds: pd.DataFrame,
    df_sector: pd.DataFrame,
) -> bytes:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    sheets_payload = [
        ("QI", df_qi.reindex(columns=QI_COLUMNS), "FFD6E5"),
        ("MCap", df_mcap.reindex(columns=MCAP_COLUMNS), "CBE9FF"),
        ("Inds", df_inds.reindex(columns=INDS_COLUMNS), "CCF3DA"),
        ("Sector", df_sector.reindex(columns=SECTOR_COLUMNS), "FFE8B3"),
    ]

    header_font = Font(name="Calibri", size=11, bold=True, color="142D45")

    for sheet_name, df, fill_hex in sheets_payload:
        ws = wb.create_sheet(title=sheet_name)
        fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
        for col_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.font = header_font
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for row_idx, row in enumerate(df.itertuples(index=False), start=2):
            for col_idx, val in enumerate(row, start=1):
                ws.cell(row=row_idx, column=col_idx, value=None if pd.isna(val) else val)

        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 4, 15), 42)

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


st.subheader("☁️ Step 1: Upload PDF & Step 2: Download 4-Sheet Excel")

up_col, dl_col = st.columns([2, 1])

with up_col:
    uploaded_file = st.file_uploader(
        "Click 'Browse files' or drag & drop your Mutual Fund Factsheet PDF here 🐰🦋",
        type=["pdf"],
        key="factsheet_pdf_uploader",
    )

if uploaded_file is not None:
    file_bytes = uploaded_file.getvalue()
    file_sig = f"{CODE_VERSION}_{uploaded_file.name}_{len(file_bytes)}"

    if st.session_state.get("last_file_sig") != file_sig:
        t0 = time.perf_counter()
        with st.status("🐰 Bunny & 🦋 Butterfly are extracting your PDF...", expanded=True) as status:
            st.write("🔍 Detecting primary AMC & factsheet date...")
            res = cached_extract_factsheet(file_bytes, CODE_VERSION)
            elapsed = time.perf_counter() - t0
            st.write(f"📄 Scanned {res['page_count']} pages in {elapsed:.1f}s • AMC: {res['primary_amc']}")
            status.update(label=f"🌸 Done in {elapsed:.1f}s! Ready to review & download.", state="complete", expanded=False)

        st.session_state["factometer_result"] = res
        st.session_state["filename"] = uploaded_file.name
        st.session_state["last_file_sig"] = file_sig

    st.markdown(
        f'<div class="ready-banner">🌸 Ready: {uploaded_file.name}</div>',
        unsafe_allow_html=True,
    )

if "factometer_result" in st.session_state:
    res = st.session_state["factometer_result"]
    current_qi = res["QI"]
    current_mcap = res["MCap"]
    current_inds = res["Inds"]
    current_sector = res["Sector"]
    export_filename = f"{st.session_state.get('filename', 'Factometer').rsplit('.', 1)[0]}_Factometer_4Sheets.xlsx"
    dl_label = "📥 Download Extracted 4-Sheet Excel 🐰✨"
else:
    current_qi = pd.DataFrame(columns=QI_COLUMNS)
    current_mcap = pd.DataFrame(columns=MCAP_COLUMNS)
    current_inds = pd.DataFrame(columns=INDS_COLUMNS)
    current_sector = pd.DataFrame(columns=SECTOR_COLUMNS)
    export_filename = "Factometer_4Sheet_Template.xlsx"
    dl_label = "📥 Download 4-Sheet Excel Template 🐰"

with dl_col:
    st.write("")
    st.write("")
    top_excel_bytes = build_four_sheet_excel(current_qi, current_mcap, current_inds, current_sector)
    st.download_button(
        label=dl_label,
        data=top_excel_bytes,
        file_name=export_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
        key="top_excel_download",
    )
    if "factometer_result" not in st.session_state:
        st.caption("Upload a PDF on the left to populate all 4 sheets automatically.")

if "factometer_result" in st.session_state:
    res = st.session_state["factometer_result"]

    st.divider()
    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("📄 Pages Scanned", res["page_count"])
    m2.metric("🌷 QI Schemes", len(res["QI"]))
    m3.metric("🦋 MCap Rows", len(res["MCap"]))
    m4.metric("🌿 Inds Rows", len(res["Inds"]))
    m5.metric("🌼 Sector Rows", len(res["Sector"]))

    info_bits = []
    if res.get("primary_amc"):
        info_bits.append(f"🏢 AMC: **{res['primary_amc']}**")
    if res.get("dated"):
        info_bits.append(f"📅 Date: **{res['dated']}**")
    if info_bits:
        st.markdown(
            f'<div class="ready-banner">{" &nbsp;|&nbsp; ".join(info_bits)}</div>',
            unsafe_allow_html=True,
        )

    st.subheader("🌈 Review & Edit Extracted Sheets")

    tab_qi, tab_mcap, tab_inds, tab_sector, tab_review, tab_doc = st.tabs(
        [
            "🌷 QI (30 Cols)",
            "🦋 MCap (4 Cols)",
            "🌿 Inds (4 Cols)",
            "🌼 Sector (4 Cols)",
            f"🕵️ Review Queue ({len(res['Review'])})",
            "📚 Explore Document & MD Report",
        ]
    )

    with tab_qi:
        edited_qi = st.data_editor(res["QI"], num_rows="dynamic", width="stretch", key="editor_qi")
    with tab_mcap:
        edited_mcap = st.data_editor(res["MCap"], num_rows="dynamic", width="stretch", key="editor_mcap")
    with tab_inds:
        edited_inds = st.data_editor(res["Inds"], num_rows="dynamic", width="stretch", key="editor_inds")
    with tab_sector:
        edited_sector = st.data_editor(res["Sector"], num_rows="dynamic", width="stretch", key="editor_sector")

    with tab_review:
        if len(res["Review"]) > 0:
            st.dataframe(res["Review"], width="stretch")
        else:
            st.markdown(
                '<div class="ready-banner">🎉 No ambiguous items flagged on this run!</div>',
                unsafe_allow_html=True,
            )

    with tab_doc:
        sections = res["sections"]
        selected = st.selectbox("Select a heading", list(sections.keys()))
        st.subheader(selected)
        for paragraph in sections[selected]:
            st.write(paragraph)

        report = "# FACTOMETER REPORT\n\n"
        for heading, sec_content in sections.items():
            report += f"## {heading}\n\n"
            for paragraph in sec_content:
                report += paragraph + "\n\n"

        st.download_button(
            "⬇️ Download Markdown Report",
            report,
            file_name="Factometer_Report.md",
            mime="text/markdown",
            key="md_report_download",
        )

    st.divider()
    edited_excel_bytes = build_four_sheet_excel(edited_qi, edited_mcap, edited_inds, edited_sector)
    st.download_button(
        label="📥 Download Final Edited 4-Sheet Excel Workbook (QI • MCap • Inds • Sector) 🐰✨",
        data=edited_excel_bytes,
        file_name=export_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
        key="bottom_excel_download",
    )

st.divider()
st.caption("🐰 FACTOMETER 🦋 | Taurus & Multi-AMC QI Guard • QI • MCap • Inds • Sector 🌸")
