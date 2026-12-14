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

CODE_VERSION = "v6-jm-factsheet-fix"  # bump to force re-extraction of an already uploaded file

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
    "bajaj finserv", "trustmf", "trust mutual fund", "taurus", "kotak", "hdfc", "icici prudential",
    "sbi", "axis", "nippon india", "uti", "aditya birla sun life", "dsp", "franklin templeton",
    "invesco", "mirae asset", "edelweiss", "motilal oswal", "pgim india", "tata", "bandhan",
    "canara robeco", "hsbc", "jm financial", "mahindra manulife", "ppfas", "parag parikh", "quant",
    "samco", "sundaram", "union", "whiteoak", "360 one", "helios", "iti", "navi", "groww", "zerodha",
]
KNOWN_SECTORS = {
    "financial services": "Financial Services", "consumer discretionary": "Consumer Discretionary",
    "industrials": "Industrials", "healthcare": "Healthcare", "health care": "Healthcare",
    "energy": "Energy", "commodities": "Commodities", "information technology": "Information Technology",
    "it": "Information Technology", "telecommunication": "Telecommunication",
    "telecom": "Telecommunication", "fast moving consumer goods": "Fast Moving Consumer Goods",
    "fmcg": "Fast Moving Consumer Goods", "utilities": "Utilities", "services": "Services",
    "other sectors": "Other Sectors", "others": "Other Sectors",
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
    if primary_amc:
        # JM Financial is the AMC/brand; its scheme names are published with the
        # short prefix "JM", not "JM Financial".
        amc_aliases = {
            "jm financial": ("jm ", "jm-", "jm&", "jm financial"),
            "aditya birla sun life": ("aditya birla", "birla sun life"),
            "franklin templeton": ("franklin",),
            "nippon india": ("nippon",),
            "canara robeco": ("canara", "robeco"),
            "icici prudential": ("icici",),
            "mahindra manulife": ("mahindra",),
            "parag parikh": ("ppfas", "parag parikh"),
        }
        prefixes = amc_aliases.get(primary_amc, (primary_amc,))
        if not any(low.startswith(prefix) for prefix in prefixes):
            return False
    return True


def normalize_scheme_key(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", name.lower().replace("&", "and"))


def clean_scheme_name(name: str) -> str:
    return re.sub(r"\s+", " ", name.replace("\u2013", "-").replace("\u2014", "-")).strip(" :-")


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
        elif 4.5 < dy <= 12.0:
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
    # Cut off if portfolio/holdings or unrelated table text leaked into the region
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
            for kw in ["composition by sector", "composition by industry", "portfolio classification by sector", "portfolio classification by industry", "market capitalization", "quantitative measures/risk measures", "quantitative measures"]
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
            if not (row_dated := qi[key].get("Dated")):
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

            for s_ in segs:
                m_mc = re.match(r"^(Large|Mid|Small)\s*Cap\b(.*)$", s_["text"], re.I)
                if m_mc:
                    raw = m_mc.group(2).strip() or find_value(s_, segs, "", None)
                    num = clean_number(raw) if raw else None
                    if num is not None and 0 <= num <= 100:
                        cat = f"{m_mc.group(1).title()} Cap"
                        k = (normalize_scheme_key(scheme), cat)
                        if k not in seen_m:
                            seen_m.add(k)
                            mcap.append({"BasicSchemeName": scheme, "MCapCategoryName": cat, "MCapCatValue": num, "Dated": dated})

        for kind, rx_head in (
            ("INDUSTRY", r"^(?:COMPOSITION\s+BY\s+INDUSTRY|INDUSTRY\s+(?:ALLOCATION|CLASSIFICATION|BREAKUP)|PORTFOLIO\s+CLASSIFICATION\s+BY\s+INDUSTRY)"),
            ("SECTOR", r"^(?:COMPOSITION\s+BY\s+SECTOR|SECTOR\s+(?:ALLOCATION|CLASSIFICATION|BREAKUP|WEIGHTS?)|PORTFOLIO\s+CLASSIFICATION\s+BY\s+SECTOR\s+ALLOCATION)"),
        ):
            heads = [s for s in segs if re.match(rx_head, s["text"], re.I)]
            if not heads:
                continue
            h = heads[0]
            region = [s for s in segs if s["y0"] > h["y1"] - 1 and s["x0"] >= h["x0"] - 8]
            others = [
                s for s in segs
                if re.match(r"^(?:COMPOSITION\s+BY|INDUSTRY\s+ALLOCATION|SECTOR\s+ALLOCATION)", s["text"], re.I)
                and s is not h and s["y0"] > h["y1"] and s["x0"] >= h["x0"] - 8
            ]
            if others:
                ylim = min(o["y0"] for o in others)
                region = [s for s in region if s["y0"] < ylim]
            vals = [s for s in region if re.match(r"^\d{1,3}(?:\.\d+)?\s*%?$", s["text"])]
            for v in vals:
                cand = [
                    s for s in region
                    if s is not v and abs(s["yc"] - v["yc"]) <= 3.2 and s["x1"] <= v["x0"] + 1
                    and not VAL_ONLY.match(s["text"]) and v["x0"] - s["x1"] < 160
                ]
                if not cand:
                    continue
                name = max(cand, key=lambda s: s["x1"])["text"].strip(" :-•*")
                if name.lower() in ("total", "grand total", "net receivables", "treps", "others", "cash & equivalents"):
                    continue
                num = clean_number(v["text"])
                if num is None or not (0 < num <= 100):
                    continue
                if kind == "INDUSTRY":
                    k = (normalize_scheme_key(scheme), name.lower())
                    if k not in seen_i:
                        seen_i.add(k)
                        inds.append({"BasicSchemeName": scheme, "IndustryName": name, "IndustryVal": num, "Dated": dated})
                else:
                    nm = KNOWN_SECTORS.get(name.lower(), name)
                    k = (normalize_scheme_key(scheme), nm.lower())
                    if k not in seen_s:
                        seen_s.add(k)
                        sector.append({"BasicSchemeName": scheme, "SectorName": nm, "SectorVal": num, "Dated": dated})

    # JM and several other AMCs render sector allocations as treemap charts.
    # In these charts labels and percentages are separate text lines, so the
    # row-alignment parser above cannot reliably pair them. Pair each percentage
    # with the closest nearby label using the original word coordinates.
    for i, words in enumerate(pages_words):
        scheme = page_scheme.get(i)
        if not scheme:
            continue
        segs = all_segs[i]
        head = next((x for x in segs if re.search(r"portfolio\s+classification\s+by\s+sector\s+allocation", x["text"], re.I)), None)
        if not head:
            continue
        chart_words = [w for w in words if w[0] >= 285 and w[1] > head["y1"] and w[1] < 615]
        pct_words = [w for w in chart_words if re.fullmatch(r"\d{1,3}(?:\.\d+)?%", w[4].strip())]
        # Exclude market-cap labels/values on the left; this is the right-hand sector treemap.
        label_words = [w for w in chart_words if not re.fullmatch(r"\d{1,3}(?:\.\d+)?%", w[4].strip())
                       and not re.fullmatch(r"[\d.]+", w[4].strip())
                       and w[4].strip().lower() not in {"portfolio", "classification", "by", "sector", "allocation", "amfi"}]
        for pw in pct_words:
            px = (pw[0] + pw[2]) / 2
            py = (pw[1] + pw[3]) / 2
            # Score candidate words by proximity, favouring words above the percentage.
            nearby = []
            for lw in label_words:
                lx = (lw[0] + lw[2]) / 2
                ly = (lw[1] + lw[3]) / 2
                dx, dy = abs(lx - px), py - ly
                if dx <= 58 and -7 <= dy <= 42:
                    nearby.append((dx / 55 + abs(dy) / 42, lw))
            if not nearby:
                continue
            best_score, anchor_word = min(nearby, key=lambda x: x[0])
            anchor_x = (anchor_word[0] + anchor_word[2]) / 2
            anchor_y = (anchor_word[1] + anchor_word[3]) / 2
            # Include words on adjacent wrapped lines belonging to the same
            # treemap tile (e.g. "Automobile & Auto" + "Components").
            chosen = [w for w in label_words
                      if abs(((w[0] + w[2]) / 2) - anchor_x) <= 60
                      and anchor_y - 25 <= (w[1] + w[3]) / 2 <= py + 2
                      and py - ((w[1] + w[3]) / 2) <= 55]
            chosen.sort(key=lambda w: (round(((w[1]+w[3])/2)/4), w[0]))
            label = " ".join(w[4] for w in chosen).strip(" :-•*")
            label = re.sub(r"\s+", " ", label)
            if not label or len(label) > 55:
                continue
            low_label = label.lower()
            if any(x in low_label for x in ("market capitalization", "treps", "cash", "others", "portfolio classification")):
                continue
            num = clean_number(pw[4].replace("%", ""))
            if num is None or not (0 < num <= 100):
                continue
            # Normalize common split/abbreviated chart labels without inventing values.
            label = re.sub(r"\s+", " ", label).strip()
            key = (normalize_scheme_key(scheme), label.lower())
            if key not in seen_s:
                seen_s.add(key)
                sector.append({"BasicSchemeName": scheme, "SectorName": label, "SectorVal": num, "Dated": dated})

    # Read each summary-table scheme name from its own first-column block.
    # Do not zip blocks to page order: the summary table order differs from
    # the detailed scheme-page order in this JM factsheet.
    blocks = []
    for i, segs in enumerate(all_segs):
        heads = {re.sub(r"\s+", " ", x["text"]).upper() for x in segs if x["y0"] < 120}
        if not ("SCHEME NAME" in heads and "SCHEME DETAILS" in heads and "MARKET CAP" in heads):
            continue
        cats = sorted(
            [x for x in segs if x["text"].lower().startswith("category") and 120 < x["x0"] < 200],
            key=lambda x: x["y0"],
        )
        for k, c in enumerate(cats):
            y_a = c["y0"] - 9
            y_b = (cats[k + 1]["y0"] - 9) if k + 1 < len(cats) else 10_000
            blocks.append((i, [x for x in segs if y_a <= x["y0"] < y_b]))

    for pi, block in blocks:
        name_candidates = [x for x in block if x["x0"] < 140]
        canon = ""
        for candidate in sorted(name_candidates, key=lambda x: x["y0"]):
            m_name = SCHEME_NAME_PATTERN.search(clean_scheme_name(candidate["text"]))
            if m_name:
                nm = clean_scheme_name(m_name.group(1))
                if is_valid_scheme_name(nm, primary_amc):
                    canon = nm
                    break
        if not canon:
            continue
        for s_ in block:
            m = re.match(r"^(Large|Mid|Small)\s*Cap\b(.*)$", s_["text"], re.I)
            if m and 255 < s_["x0"] < 430:
                raw = m.group(2).strip() or find_value(s_, block, "", None)
                num = clean_number(raw) if raw else None
                if num is not None and 0 <= num <= 100:
                    cat = f"{m.group(1).title()} Cap"
                    key = (normalize_scheme_key(canon), cat)
                    if key not in seen_m:
                        seen_m.add(key)
                        mcap.append({"BasicSchemeName": canon, "MCapCategoryName": cat, "MCapCatValue": num, "Dated": dated})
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

    for row in qi.values():
        row["EntryLoad"] = 0
        row["EntryLoadDetails"] = "NIL"
        row["ExitLoad"] = derive_exit_load_pct(row["ExitLoadDetails"])
        if not row.get("Dated") and dated:
            row["Dated"] = dated

    # Keep only complete, recognizable AMFI sector labels from the treemap.
    # The PDF sometimes splits a label across several text lines (e.g. "Fast Moving
    # Consumer Goods"), so normalize noisy fragments to the longest known label.
    sector_names = [
        "Financial Services", "Capital Goods", "Healthcare", "Automobile & Auto Components",
        "Consumer Services", "Consumer Durables", "Fast Moving Consumer Goods", "Services",
        "Oil, Gas & Consumable Fuels", "Telecommunication", "Information Technology", "IT",
        "Chemicals", "Textiles", "Construction Materials", "Metals & Mining", "Realty",
        "Power", "Energy", "Media, Entertainment & Publication", "Utilities",
    ]
    cleaned_sector, sector_seen = [], set()
    for item in sector:
        raw_name = re.sub(r"\s+", " ", str(item.get("SectorName", ""))).strip(" :-•*")
        low_name = raw_name.lower()
        matches = [name for name in sector_names if name.lower() in low_name]
        if not matches:
            continue
        canonical_name = max(matches, key=len)
        key = (normalize_scheme_key(item["BasicSchemeName"]), canonical_name.lower())
        if key in sector_seen:
            continue
        sector_seen.add(key)
        item["SectorName"] = canonical_name
        cleaned_sector.append(item)
    sector = cleaned_sector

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
