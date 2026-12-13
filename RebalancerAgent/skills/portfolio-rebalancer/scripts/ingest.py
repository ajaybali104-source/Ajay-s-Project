#!/usr/bin/env python3
"""
Broker-export ingest adapter for the Portfolio Rebalancer.

Real brokers (Groww / Coin / MF Central) export plain spreadsheets that have
NO AMFI scheme codes -- only fund names -- and split the data across two files:

  1. A HOLDINGS / portfolio file  (units, cost, value, category, XIRR, rating)
  2. A SIP ORDER BOOK file        (scheme name + monthly SIP amount)

This module turns those two files into the structures the engine consumes:
  * resolves each fund NAME (+ its sub-category) to an AMFI scheme code via the
    free public search at api.mfapi.in, disambiguating Regular/Direct,
    Growth/IDCW and the Mid-Cap vs Large-&-Mid-Cap style traps;
  * parses whatever header layout the broker used;
  * exposes a curated peer universe + theme map so the engine can rank
    alternative funds per sub-category, and a Direct-plan "twin" resolver so a
    Regular holding can be compared against its cheaper Direct-Growth version.

Nothing here needs a brokerage login. See SKILL.md.
"""
import re
import time

import pandas as pd
import requests

SEARCH = "https://api.mfapi.in/mf/search"
_SEARCH_CACHE = {}

# words that are noise for matching / search
_STOP = {
    "fund", "plan", "option", "mutual", "scheme", "the", "of", "growth",
    "idcw", "regular", "direct", "payout", "reinvestment", "dividend",
    "regulargrowth", "directgrowth", "fof", "cap",
}


# --------------------------------------------------------------- text helpers
def clean_tokens(s):
    """Lowercase, split glued hyphens/suffixes, drop noise words."""
    s = str(s).lower()
    s = re.sub(r"regulargrowth|directgrowth", " ", s)
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return [t for t in s.split() if t and t not in _STOP]


def cap_segment(text):
    """Classify a fund's market-cap / style segment so we don't confuse e.g.
    'Mid Cap' with 'Large & Mid Cap'. Compound checks come first."""
    t = " " + re.sub(r"[^a-z0-9 ]", " ", str(text).lower()) + " "
    if ("large" in t and "mid" in t) or "large and mid" in t:
        return "largemid"
    if "multi cap" in t or "multicap" in t:
        return "multi"
    if "flexi" in t:
        return "flexi"
    if "small" in t:
        return "small"
    if "mid" in t:
        return "mid"
    if "large" in t or "blue chip" in t or "bluechip" in t:
        return "large"
    if "value" in t:
        return "value"
    if "contra" in t:
        return "contra"
    if "focus" in t:
        return "focused"
    if "elss" in t or "tax saver" in t or "long term equity" in t:
        return "elss"
    return None


def want_plan(name):
    return "direct" if "direct" in str(name).lower() else "regular"


def want_option(name):
    n = str(name).lower()
    return "idcw" if ("idcw" in n or "dividend" in n) else "growth"


# --------------------------------------------------------------- resolver
def search_amfi(query, retries=3):
    if query in _SEARCH_CACHE:
        return _SEARCH_CACHE[query]
    hits = []
    for _ in range(retries):
        try:
            r = requests.get(SEARCH, params={"q": query}, timeout=15)
            r.raise_for_status()
            hits = r.json() or []
            break
        except Exception:  # noqa
            time.sleep(1.2)
    _SEARCH_CACHE[query] = hits
    return hits


# tokens that signal a different (usually international / structured) product;
# penalised when the matched name has them but the query did not ask for them.
_SURPRISE = {
    "us", "global", "overseas", "international", "world", "nasdaq", "china",
    "europe", "japan", "taiwan", "emerging", "fmp", "institutional", "interval",
    "etf", "retirement", "children", "arbitrage", "hybrid", "nifty", "sensex",
    "allocation", "balanced", "advantage", "dynamic", "savings",
}


def resolve_candidates(name, subcat=None, force_plan=None, force_option=None,
                       top=8):
    """Return up to `top` AMFI candidates ranked by match quality:
    [{code, matched_name, score}]. Empty list if the search found nothing."""
    toks = clean_tokens(name)
    if not toks:
        return []
    hits = search_amfi(" ".join(toks))
    if not hits:                       # retry with a shorter core query
        hits = search_amfi(" ".join(toks[:4]))
    if not hits:
        return []

    wp = force_plan or want_plan(name)
    wo = force_option or want_option(name)
    seg = cap_segment(subcat) if subcat else cap_segment(name)
    qt = set(toks)

    scored = []
    for h in hits:
        hn = h["schemeName"].lower()
        ht = set(clean_tokens(h["schemeName"]))
        inter, union = len(qt & ht), (len(qt | ht) or 1)
        sc = 2.0 * inter / union                       # token Jaccard, weighted
        sc += 0.5 if (("direct" if "direct" in hn else "regular") == wp) else 0
        ho = "idcw" if ("idcw" in hn or "dividend" in hn) else "growth"
        sc += 0.5 if ho == wo else -0.5                # strongly avoid wrong option
        hseg = cap_segment(h["schemeName"])
        if seg and hseg:
            sc += 1.0 if seg == hseg else -1.5         # the Mid vs Large&Mid guard
        sc -= 1.5 * len((ht & _SURPRISE) - qt)         # kill US/FMP/ETF look-alikes
        scored.append((sc, h))
    scored.sort(key=lambda x: x[0], reverse=True)
    return [{"code": int(h["schemeCode"]), "matched_name": h["schemeName"],
             "score": round(sc, 2)} for sc, h in scored[:top]]


def resolve_code(name, subcat=None, force_plan=None, force_option=None,
                 min_score=None):
    """Best AMFI code for a fund name (+ optional sub-category hint).
    Returns dict{code, matched_name, score} or None. `min_score` rejects weak
    matches (used for the peer universe so a bad guess is dropped, not shown)."""
    c = resolve_candidates(name, subcat, force_plan, force_option)
    if not c:
        return None
    if min_score is not None and c[0]["score"] < min_score:
        return None
    return c[0]


def resolve_direct_twin(name, subcat=None, min_score=None):
    """The Direct-Growth sibling of a (usually Regular) holding."""
    return resolve_code(name, subcat, force_plan="direct",
                        force_option="growth", min_score=min_score)


# --------------------------------------------------------------- workbook parse
def _pick(cols, *needles, exclude=()):
    """First column whose lowercased name contains all needles and no excludes."""
    for c in cols:
        lc = str(c).lower()
        if all(n in lc for n in needles) and not any(x in lc for x in exclude):
            return c
    return None


def _find_header(raw, must_have):
    """Locate the header row in a sheet read with header=None.
    `must_have` is a list of substrings at least two of which must appear."""
    for i in range(min(15, len(raw))):
        cells = [str(v).lower() for v in raw.iloc[i].tolist()]
        line = " | ".join(cells)
        if sum(1 for m in must_have if m in line) >= 2:
            return i
    return 0


def _sheet_df(path, sheet, must_have):
    raw = pd.read_excel(path, sheet_name=sheet, header=None)
    hdr = _find_header(raw, must_have)
    df = pd.read_excel(path, sheet_name=sheet, header=hdr)
    df = df.dropna(how="all")
    df.columns = [str(c).strip() for c in df.columns]
    return df


def load_holdings(path, sheet=None):
    """Parse the broker portfolio/holdings file into a normalised DataFrame:
    Scheme Name, Sub Category, Units, Invested Amount, Broker Value,
    Broker XIRR, Rating."""
    xls = pd.ExcelFile(path)
    sheet = sheet or xls.sheet_names[0]
    df = _sheet_df(path, sheet, ["scheme", "units", "nav", "category", "cost"])
    cols = df.columns
    c_name = _pick(cols, "scheme", exclude=["code"]) or _pick(cols, "fund name") \
        or _pick(cols, "name", exclude=["amc", "fund house"])
    c_sub = _pick(cols, "sub", "categ") or _pick(cols, "category")
    c_units = _pick(cols, "unit")
    c_cost = _pick(cols, "value", "cost") or _pick(cols, "invested") \
        or _pick(cols, "cost")
    c_val = _pick(cols, "value", "nav") or _pick(cols, "current", "value") \
        or _pick(cols, "market", "value")
    c_xirr = _pick(cols, "xirr")
    c_rating = _pick(cols, "rating")
    if not c_name or not c_units:
        raise ValueError(f"Could not find Scheme/Units columns in {path} "
                         f"(saw: {list(cols)})")

    out = pd.DataFrame({
        "Scheme Name": df[c_name].astype(str).str.strip(),
        "Sub Category": df[c_sub].astype(str).str.strip() if c_sub else "Uncategorised",
        "Units": pd.to_numeric(df[c_units], errors="coerce"),
        "Invested Amount": pd.to_numeric(df[c_cost], errors="coerce") if c_cost else pd.NA,
        "Broker Value": pd.to_numeric(df[c_val], errors="coerce") if c_val else pd.NA,
        "Broker XIRR": pd.to_numeric(df[c_xirr], errors="coerce") if c_xirr else pd.NA,
        "Rating": pd.to_numeric(df[c_rating], errors="coerce") if c_rating else pd.NA,
    })
    out = out[out["Scheme Name"].str.len() > 2].dropna(subset=["Units"])
    return out.reset_index(drop=True)


def load_sip(path):
    """Parse the SIP order-book file (all sheets) into: Scheme Name,
    Monthly Amount. Skips empty sheets (e.g. an unused one-click book)."""
    xls = pd.ExcelFile(path)
    frames = []
    for sheet in xls.sheet_names:
        df = _sheet_df(path, sheet, ["scheme", "sip amount", "amount", "start date"])
        c_name = _pick(df.columns, "scheme", exclude=["code"]) or _pick(df.columns, "fund")
        c_amt = _pick(df.columns, "sip", "amount") or _pick(df.columns, "amount") \
            or _pick(df.columns, "installment")
        if not c_name or not c_amt:
            continue
        sub = pd.DataFrame({
            "Scheme Name": df[c_name].astype(str).str.strip(),
            "Monthly Amount": pd.to_numeric(df[c_amt], errors="coerce"),
        })
        sub = sub[sub["Scheme Name"].str.len() > 2].dropna(subset=["Monthly Amount"])
        if not sub.empty:
            frames.append(sub)
    if not frames:
        return pd.DataFrame(columns=["Scheme Name", "Monthly Amount"])
    return pd.concat(frames, ignore_index=True)


# --------------------------------------------------------------- peer universe
# Candidate funds per sub-category, named as Direct-Growth; resolved to AMFI
# codes at runtime so there are no stale hard-coded numbers. Keyed by the
# cap_segment() of the sub-category.
PEER_UNIVERSE = {
    "flexi": ["Parag Parikh Flexi Cap", "HDFC Flexi Cap", "Quant Flexi Cap",
              "PGIM India Flexi Cap", "JM Flexicap", "Franklin India Flexi Cap"],
    "multi": ["Quant Multi Cap", "Nippon India Multi Cap",
              "Mahindra Manulife Multi Cap", "Kotak Multicap",
              "ICICI Prudential Multicap"],
    "large": ["ICICI Prudential Bluechip", "Nippon India Large Cap",
              "HDFC Large Cap", "Canara Robeco Large Cap", "Axis Bluechip",
              "Mirae Asset Large Cap", "Edelweiss Large Cap"],
    "largemid": ["Mirae Asset Large and Midcap", "Motilal Oswal Large and Midcap",
                 "Kotak Equity Opportunities", "HDFC Large and Mid Cap",
                 "SBI Large and Midcap", "ICICI Prudential Large & Mid Cap",
                 "Quant Large and Mid Cap"],
    "mid": ["Motilal Oswal Midcap", "HDFC Mid Cap Opportunities",
            "Edelweiss Mid Cap", "Quant Mid Cap", "Invesco India Mid Cap",
            "PGIM India Midcap Opportunities", "Mahindra Manulife Mid Cap"],
    "small": ["Nippon India Small Cap", "Quant Small Cap", "HDFC Small Cap",
              "DSP Small Cap", "Kotak Small Cap", "Axis Small Cap",
              "SBI Small Cap", "Bandhan Small Cap", "Tata Small Cap"],
    "value": ["ICICI Prudential Value Discovery", "HSBC Value",
              "Nippon India Value", "Tata Equity PE", "Bandhan Sterling Value",
              "JM Value"],
    "contra": ["SBI Contra", "Invesco India Contra", "Kotak India EQ Contra"],
    "focused": ["ICICI Prudential Focused Equity", "Axis Focused",
                "SBI Focused Equity", "HDFC Focused 30", "Quant Focused"],
    "elss": ["Quant ELSS Tax Saver", "Parag Parikh ELSS Tax Saver",
             "Mirae Asset ELSS Tax Saver", "Canara Robeco ELSS Tax Saver",
             "DSP ELSS Tax Saver"],
}

# Thematic funds have no cap segment; peer them by detected theme instead.
THEME_PEERS = {
    "technology": ["ICICI Prudential Technology", "Tata Digital India",
                   "Aditya Birla Sun Life Digital India",
                   "SBI Technology Opportunities", "Franklin India Technology"],
    "infrastructure": ["Nippon India Power and Infra",
                       "ICICI Prudential Infrastructure",
                       "Franklin Build India", "Kotak Infrastructure & Economic Reform",
                       "Invesco India Infrastructure"],
    "pharma": ["Nippon India Pharma", "ICICI Prudential Pharma Healthcare & Diagnostics",
               "SBI Healthcare Opportunities", "DSP Healthcare"],
    "consumption": ["ICICI Prudential FMCG", "Nippon India Consumption",
                    "SBI Consumption Opportunities", "Mirae Asset Great Consumer"],
    "banking": ["ICICI Prudential Banking and Financial Services",
                "Nippon India Banking & Financial Services",
                "SBI Banking & Financial Services"],
    "energy": ["DSP Natural Resources and New Energy",
               "Nippon India Power and Infra", "Tata Resources & Energy"],
}

_THEME_KEYWORDS = {
    "technology": ["digital", "technolog", "tech", " it ", "infotech"],
    "infrastructure": ["infra", "build india", "power", "econom reform"],
    "pharma": ["pharma", "health", "medical"],
    "consumption": ["consumption", "consumer", "fmcg"],
    "banking": ["bank", "financial serv", "bfsi", "finance"],
    "energy": ["energy", "resource", "natural resource", "commodit"],
}


def detect_theme(name):
    n = str(name).lower()
    for theme, kws in _THEME_KEYWORDS.items():
        if any(k in n for k in kws):
            return theme
    return None


def peers_for(subcat, name):
    """Return a list of peer fund names (Direct-Growth) to rank against a
    holding, based on its cap segment, or its theme if it is sectoral."""
    seg = cap_segment(subcat) or cap_segment(name)
    if seg and seg in PEER_UNIVERSE:
        return list(PEER_UNIVERSE[seg])
    theme = detect_theme(name) or detect_theme(subcat)
    if theme:
        return list(THEME_PEERS.get(theme, []))
    return []
