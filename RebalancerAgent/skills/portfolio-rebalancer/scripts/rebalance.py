#!/usr/bin/env python3
"""
Portfolio Rebalancer engine.

Reads a portfolio workbook (Holdings / Transactions / Targets / SIP Plan /
Candidates), pulls NAV history from the free public AMFI feed via mfapi.in,
and computes:
  - Current value per holding and portfolio total
  - XIRR per holding and portfolio-level (money-weighted return)
  - Trailing 3Y / 5Y CAGR
  - Risk metrics: annualised return & volatility, Sharpe, Sortino, beta
  - Current vs target allocation + concrete rebalance buy/sell amounts
  - Forward SIP redirection to drift toward target
  - Alternative funds per category, ranked and risk-filtered

No brokerage login required. NAV data is public. All analytics are computed
locally. See SKILL.md for the input schema and the note on Zerodha/Groww.

Usage:
  python3 rebalance.py --input portfolio.xlsx [--output report.xlsx]
                       [--benchmark 120716] [--rf 0.065]
  python3 rebalance.py --make-template portfolio.xlsx
"""
import argparse
import datetime as dt
import sys
import time

import numpy as np
import pandas as pd
import requests

import ingest  # broker-file adapter (same directory)

MFAPI = "https://api.mfapi.in/mf/{}"
DEFAULT_BENCHMARK = 120716  # UTI Nifty 50 Index Fund - Direct - Growth
DEFAULT_RF = 0.065          # annual risk-free (India ~ T-bill); override with --rf
_NAV_CACHE = {}


# ---------------------------------------------------------------- data fetch
def fetch_nav(scheme_code, retries=3):
    """Return DataFrame(index=date, col 'nav') ascending, plus meta dict."""
    code = int(scheme_code)
    if code in _NAV_CACHE:
        return _NAV_CACHE[code]
    last_err = None
    for _ in range(retries):
        try:
            r = requests.get(MFAPI.format(code), timeout=12)
            r.raise_for_status()
            j = r.json()
            data = j.get("data") or []
            if not data:
                raise ValueError("no NAV data")
            df = pd.DataFrame(data)
            df["date"] = pd.to_datetime(df["date"], format="%d-%m-%Y")
            df["nav"] = pd.to_numeric(df["nav"], errors="coerce")
            df = df.dropna().sort_values("date").set_index("date")[["nav"]]
            out = (df, j.get("meta", {}))
            _NAV_CACHE[code] = out
            return out
        except Exception as e:  # noqa
            last_err = e
            time.sleep(1)
    raise RuntimeError(f"failed to fetch scheme {code}: {last_err}")


def latest_nav(nav_df):
    return float(nav_df["nav"].iloc[-1]), nav_df.index[-1]


def monthly_series(nav_df):
    """Month-end NAV series."""
    return nav_df["nav"].resample("ME").last().dropna()


# --------------------------------------------------------------- financial math
def xirr(dates, amounts, guess=0.12):
    """Money-weighted annualised return for irregular cashflows."""
    dates = list(dates)
    amounts = np.array(amounts, dtype=float)
    d0 = min(dates)
    yrs = np.array([(d - d0).days / 365.0 for d in dates])

    def npv(r):
        return np.sum(amounts / (1.0 + r) ** yrs)

    def dnpv(r):
        return np.sum(-yrs * amounts / (1.0 + r) ** (yrs + 1.0))

    # Newton
    r = guess
    for _ in range(100):
        f, df_ = npv(r), dnpv(r)
        if df_ == 0:
            break
        step = f / df_
        r_new = r - step
        if r_new <= -0.9999:
            r_new = (r - 0.9999) / 2
        if abs(r_new - r) < 1e-8:
            return r_new
        r = r_new
    # Bisection fallback on a wide bracket
    lo, hi = -0.9999, 10.0
    flo, fhi = npv(lo), npv(hi)
    if flo * fhi > 0:
        return float("nan")
    for _ in range(300):
        mid = (lo + hi) / 2
        fm = npv(mid)
        if abs(fm) < 1e-7:
            return mid
        if flo * fm < 0:
            hi, fhi = mid, fm
        else:
            lo, flo = mid, fm
    return (lo + hi) / 2


def cagr(nav_df, years):
    """Point-to-point trailing CAGR over `years`, or NaN if history too short."""
    end_date = nav_df.index[-1]
    start_target = end_date - pd.DateOffset(years=years)
    if nav_df.index[0] > start_target + pd.Timedelta(days=20):
        return float("nan")
    start_nav = nav_df["nav"].asof(start_target)
    end_nav = nav_df["nav"].iloc[-1]
    if not start_nav or start_nav <= 0:
        return float("nan")
    return (end_nav / start_nav) ** (1.0 / years) - 1.0


def risk_metrics(nav_df, bench_monthly, rf_annual, years=3):
    """Annualised return/vol, Sharpe, Sortino, beta over trailing `years`."""
    m = monthly_series(nav_df)
    cutoff = m.index[-1] - pd.DateOffset(years=years)
    m = m[m.index >= cutoff]
    out = {"ann_return": np.nan, "ann_vol": np.nan, "sharpe": np.nan,
           "sortino": np.nan, "beta": np.nan, "months": len(m)}
    if len(m) < 13:
        return out
    ret = m.pct_change().dropna()
    rf_m = (1 + rf_annual) ** (1 / 12) - 1
    ann_ret = (1 + ret.mean()) ** 12 - 1
    ann_vol = ret.std(ddof=1) * np.sqrt(12)
    downside = ret[ret < rf_m] - rf_m
    dd = np.sqrt((downside ** 2).sum() / len(ret)) * np.sqrt(12) if len(downside) else np.nan
    out["ann_return"] = ann_ret
    out["ann_vol"] = ann_vol
    out["sharpe"] = (ann_ret - rf_annual) / ann_vol if ann_vol else np.nan
    out["sortino"] = (ann_ret - rf_annual) / dd if dd and dd > 0 else np.nan
    if bench_monthly is not None and len(bench_monthly) > 2:
        b = bench_monthly.pct_change().dropna()
        j = pd.concat([ret, b], axis=1, join="inner").dropna()
        if len(j) >= 12:
            cov = np.cov(j.iloc[:, 0], j.iloc[:, 1])
            out["beta"] = cov[0, 1] / cov[1, 1] if cov[1, 1] else np.nan
    return out


# --------------------------------------------------------------- workbook io
def read_sheet(xls, name):
    try:
        return pd.read_excel(xls, sheet_name=name)
    except Exception:
        return pd.DataFrame()


def load_workbook(path):
    xls = pd.ExcelFile(path)
    return {
        "holdings": read_sheet(xls, "Holdings"),
        "transactions": read_sheet(xls, "Transactions"),
        "targets": read_sheet(xls, "Targets"),
        "sip": read_sheet(xls, "SIP Plan"),
        "candidates": read_sheet(xls, "Candidates"),
    }


# --------------------------------------------------------------- core analysis
def analyse(path, benchmark, rf, output):
    wb = load_workbook(path)
    holdings = wb["holdings"]
    if holdings.empty:
        sys.exit("ERROR: 'Holdings' sheet is empty or missing.")
    holdings.columns = [c.strip() for c in holdings.columns]

    print("Fetching benchmark NAV ...")
    try:
        bench_df, bench_meta = fetch_nav(benchmark)
        bench_monthly = monthly_series(bench_df)
        print(f"  benchmark: {bench_meta.get('scheme_name', benchmark)}")
    except Exception as e:  # noqa
        print(f"  WARNING: benchmark fetch failed ({e}); beta will be blank.")
        bench_monthly = None

    rows = []
    today = dt.date.today()
    for _, h in holdings.iterrows():
        code = h.get("Scheme Code")
        if pd.isna(code):
            continue
        name = str(h.get("Scheme Name", "")).strip()
        cat = str(h.get("Category", "Uncategorised")).strip()
        units = float(h.get("Units") or 0)
        invested = h.get("Invested Amount")
        print(f"Fetching {name or code} ...")
        try:
            nav_df, meta = fetch_nav(code)
        except Exception as e:  # noqa
            print(f"  skip: {e}")
            continue
        nav, nav_date = latest_nav(nav_df)
        cur_val = units * nav
        rm3 = risk_metrics(nav_df, bench_monthly, rf, years=3)
        rows.append({
            "Scheme": name or meta.get("scheme_name", str(code)),
            "Code": int(code),
            "Category": cat,
            "Units": units,
            "NAV": round(nav, 4),
            "Current Value": round(cur_val, 2),
            "Invested": None if pd.isna(invested) else float(invested),
            "3Y CAGR": cagr(nav_df, 3),
            "5Y CAGR": cagr(nav_df, 5),
            "Ann Vol (3Y)": rm3["ann_vol"],
            "Sharpe (3Y)": rm3["sharpe"],
            "Sortino (3Y)": rm3["sortino"],
            "Beta (3Y)": rm3["beta"],
        })
    port = pd.DataFrame(rows)
    if port.empty:
        sys.exit("ERROR: no holdings could be priced.")
    total_value = port["Current Value"].sum()
    port["Weight %"] = 100 * port["Current Value"] / total_value

    # ----- XIRR from transactions -----
    xirr_by_code, port_xirr = {}, float("nan")
    tx = wb["transactions"]
    if not tx.empty:
        tx.columns = [c.strip() for c in tx.columns]
        tx["Date"] = pd.to_datetime(tx["Date"]).dt.date
        tx["Cashflow"] = pd.to_numeric(tx["Cashflow"], errors="coerce")
        tx = tx.dropna(subset=["Cashflow"])
        # per-scheme XIRR: its cashflows + today's current value as terminal inflow
        for code, grp in tx.groupby("Scheme Code"):
            cur = port.loc[port["Code"] == int(code), "Current Value"]
            if cur.empty:
                continue
            dates = list(grp["Date"]) + [today]
            amts = list(grp["Cashflow"]) + [float(cur.iloc[0])]
            xirr_by_code[int(code)] = xirr(dates, amts)
        # portfolio XIRR: all cashflows + total current value
        all_dates = list(tx["Date"]) + [today]
        all_amts = list(tx["Cashflow"]) + [float(total_value)]
        port_xirr = xirr(all_dates, all_amts)
    port["XIRR"] = port["Code"].map(xirr_by_code)

    # ----- allocation vs targets + rebalance -----
    alloc = port.groupby("Category")["Current Value"].sum().reset_index()
    alloc["Current %"] = 100 * alloc["Current Value"] / total_value
    targets = wb["targets"]
    reb = None
    if not targets.empty:
        targets.columns = [c.strip() for c in targets.columns]
        targets = targets.rename(columns={targets.columns[0]: "Category"})
        tcol = [c for c in targets.columns if "target" in c.lower()][0]
        alloc = alloc.merge(targets[["Category", tcol]], on="Category", how="outer")
        alloc = alloc.rename(columns={tcol: "Target %"})
        alloc["Current Value"] = alloc["Current Value"].fillna(0)
        alloc["Current %"] = 100 * alloc["Current Value"] / total_value
        alloc["Target Value"] = alloc["Target %"].fillna(0) / 100 * total_value
        alloc["Delta (₹)"] = alloc["Target Value"] - alloc["Current Value"]
        alloc["Action"] = alloc["Delta (₹)"].apply(
            lambda d: "BUY" if d > total_value * 0.005 else
                      ("SELL/TRIM" if d < -total_value * 0.005 else "HOLD"))
        reb = alloc.copy()

    # ----- forward SIP redirection -----
    sip = wb["sip"]
    sip_plan = None
    if not sip.empty and reb is not None:
        sip.columns = [c.strip() for c in sip.columns]
        monthly_total = pd.to_numeric(sip["Monthly Amount"], errors="coerce").sum()
        under = reb[reb["Delta (₹)"] > 0].copy()
        if monthly_total > 0 and not under.empty:
            under["SIP Share %"] = 100 * under["Delta (₹)"] / under["Delta (₹)"].sum()
            under["Suggested Monthly SIP (₹)"] = (
                under["SIP Share %"] / 100 * monthly_total).round(0)
            sip_plan = under[["Category", "Delta (₹)", "SIP Share %",
                              "Suggested Monthly SIP (₹)"]]
            sip_plan.attrs["monthly_total"] = monthly_total

    # ----- alternatives per category -----
    alt = build_alternatives(wb["candidates"], port, bench_monthly, rf)

    render(port, total_value, port_xirr, alloc, reb, sip_plan, alt, rf)
    if output:
        write_report(output, port, alloc, reb, sip_plan, alt,
                     total_value, port_xirr)
        print(f"\nSaved detailed report -> {output}")


def build_alternatives(cand, port, bench_monthly, rf):
    if cand.empty:
        return None
    cand.columns = [c.strip() for c in cand.columns]
    out = []
    for _, c in cand.iterrows():
        code = c.get("Scheme Code")
        if pd.isna(code):
            continue
        cat = str(c.get("Category", "Uncategorised")).strip()
        try:
            nav_df, meta = fetch_nav(code)
        except Exception:  # noqa
            continue
        rm = risk_metrics(nav_df, bench_monthly, rf, years=3)
        held = int(code) in set(port["Code"])
        out.append({
            "Category": cat,
            "Scheme": str(c.get("Scheme Name", meta.get("scheme_name", code))).strip(),
            "Code": int(code),
            "Held?": "yes" if held else "",
            "3Y CAGR": cagr(nav_df, 3),
            "5Y CAGR": cagr(nav_df, 5),
            "Sharpe (3Y)": rm["sharpe"],
            "Sortino (3Y)": rm["sortino"],
            "Beta (3Y)": rm["beta"],
        })
    if not out:
        return None
    df = pd.DataFrame(out)
    # composite score: reward risk-adjusted return & CAGR, penalise high beta
    df["Score"] = (
        df["Sharpe (3Y)"].rank(pct=True).fillna(0) * 0.35 +
        df["Sortino (3Y)"].rank(pct=True).fillna(0) * 0.25 +
        df["3Y CAGR"].rank(pct=True).fillna(0) * 0.20 +
        df["5Y CAGR"].rank(pct=True).fillna(0) * 0.20
    )
    df = df.sort_values(["Category", "Score"], ascending=[True, False])
    return df


# --------------------------------------------------------------- broker mode
def composite_score(df):
    """Weighted percentile score: risk-adjusted return first, then CAGR.
    Operates on whatever rows it's given (a category pool or the whole book)."""
    return (
        df["Sharpe (3Y)"].rank(pct=True).fillna(0) * 0.35 +
        df["Sortino (3Y)"].rank(pct=True).fillna(0) * 0.25 +
        df["3Y CAGR"].rank(pct=True).fillna(0) * 0.20 +
        df["5Y CAGR"].rank(pct=True).fillna(0) * 0.20
    )


def metrics_for_code(code, bench_monthly, rf):
    """Fetch NAV and compute the standard metric bundle for one AMFI code."""
    nav_df, meta = fetch_nav(code)
    nav, nav_date = latest_nav(nav_df)
    if not nav or nav <= 0:
        raise ValueError(f"scheme {code} has a dead NAV (0); skipping")
    rm = risk_metrics(nav_df, bench_monthly, rf, years=3)
    return {
        "nav": nav, "nav_date": nav_date, "meta": meta,
        "3Y CAGR": cagr(nav_df, 3), "5Y CAGR": cagr(nav_df, 5),
        "Ann Vol (3Y)": rm["ann_vol"], "Sharpe (3Y)": rm["sharpe"],
        "Sortino (3Y)": rm["sortino"], "Beta (3Y)": rm["beta"],
    }


# over-concentration thresholds (fraction of total portfolio value)
MAX_FUND_WEIGHT = 0.10        # any single fund above this is flagged
MAX_CATEGORY_WEIGHT = 0.25    # any sub-category above this is flagged

# ------------------------------------------------------------ risk-aware tilt
# How hard the revised SIP leans on risk (vs pure weight / return). All tilts
# are soft multiplicative factors bounded to [RISK_TILT_FLOOR, RISK_TILT_CAP]
# so no single risk metric can zero out or balloon an allocation on its own.
RISK_TILT_STRENGTH = 0.50     # 0 = ignore risk, 1 = full tilt within bounds
RISK_TILT_FLOOR = 0.60        # most a risky fund/bucket can be scaled DOWN
RISK_TILT_CAP = 1.40          # most a calm fund/bucket can be scaled UP
TARGET_BETA = 1.00            # beta at/below this is "not penalised"


def _isnan(x):
    try:
        return x is None or (isinstance(x, float) and np.isnan(x))
    except TypeError:
        return x is None


def risk_tilt(beta, vol_pctile):
    """Return a multiplicative risk factor in [FLOOR, CAP].

    Two public, already-computed risk factors drive it:
      - 3Y beta vs the benchmark   (market / systematic risk), and
      - trailing volatility, expressed as a percentile within the relevant pool
        (total risk; percentile keeps it unit-free and robust to outliers).
    A fund (or bucket) that is both low-beta and low-vol is scaled up (more
    SIP); a high-beta, high-vol one is scaled down. Missing inputs => neutral
    (1.0), so a fund with no history is never advantaged or punished for it.
    """
    beta_term = 1.0 if _isnan(beta) else (
        1.0 - RISK_TILT_STRENGTH * (float(beta) - TARGET_BETA))
    vol_term = 1.0 if _isnan(vol_pctile) else (
        1.0 + RISK_TILT_STRENGTH * (0.5 - float(vol_pctile)))
    factor = beta_term * vol_term
    return max(RISK_TILT_FLOOR, min(RISK_TILT_CAP, factor))



def pick_priced_code(candidates, units, broker_value, bench_monthly, rf,
                     max_try=6):
    """Choose the best candidate code for a holding. When the broker gave us a
    value we trust it as ground truth: the implied NAV (value/units) must match
    the AMFI NAV, which disambiguates defunct/duplicate codes by name alone.
    Falls back to the first code that prices. Returns (code, metrics) or None."""
    implied = None
    if units and broker_value and units > 0 and broker_value > 0:
        implied = broker_value / units
    best_fallback = None       # (dev, code, metrics) smallest deviation seen
    for c in candidates[:max_try]:
        try:
            m = metrics_for_code(c["code"], bench_monthly, rf)
        except Exception:      # noqa  (dead NAV / fetch fail -> try next)
            continue
        if implied is None:
            return c["code"], m          # no anchor: first that prices wins
        dev = abs(m["nav"] - implied) / implied
        if dev <= 0.10:
            return c["code"], m          # name-ranked order, first good price
        if best_fallback is None or dev < best_fallback[0]:
            best_fallback = (dev, c["code"], m)
    if best_fallback is not None:
        return best_fallback[1], best_fallback[2]
    return None


def analyse_broker(holdings_path, sip_path, benchmark, rf, output,
                   simulate_since=None):
    """Two-file broker workflow: resolve AMFI codes from names + sub-category,
    then rank & trim (no fixed targets) + Direct-switch/peer alternatives."""
    print("Loading broker files ...")
    hold = ingest.load_holdings(holdings_path)
    sip = ingest.load_sip(sip_path) if sip_path else pd.DataFrame()

    print("Fetching benchmark NAV ...")
    bench_cagr3 = bench_cagr5 = float("nan")
    try:
        bench_df, bench_meta = fetch_nav(benchmark)
        bench_monthly = monthly_series(bench_df)
        bench_cagr3, bench_cagr5 = cagr(bench_df, 3), cagr(bench_df, 5)
        print(f"  benchmark: {bench_meta.get('scheme_name', benchmark)} "
              f"(3Y {pct(bench_cagr3)}, 5Y {pct(bench_cagr5)})")
    except Exception as e:  # noqa
        print(f"  WARNING: benchmark fetch failed ({e}); beta/alpha will be blank.")
        bench_monthly = None

    rows, unresolved = [], []
    for _, h in hold.iterrows():
        name, sub = h["Scheme Name"], h["Sub Category"]
        cands = ingest.resolve_candidates(name, sub)
        if not cands:
            unresolved.append(name)
            print(f"  ! could not resolve: {name}")
            continue
        units = float(h["Units"])
        bval = None if pd.isna(h["Broker Value"]) else float(h["Broker Value"])
        picked = pick_priced_code(cands, units, bval, bench_monthly, rf)
        if not picked:
            unresolved.append(f"{name} (no priceable code)")
            print(f"  ! no live NAV for: {name}")
            continue
        code, m = picked
        print(f"  resolved {name[:44]:44} -> {code} {m['meta'].get('scheme_name','')[:40]}")
        cur_val = units * m["nav"]
        rows.append({
            "Scheme": name,
            "Code": code,
            "Category": sub,
            "Plan": ingest.want_plan(name).title(),
            "Rating": None if pd.isna(h["Rating"]) else h["Rating"],
            "Units": units,
            "NAV": round(m["nav"], 4),
            "Current Value": round(cur_val, 2),
            "Invested": None if pd.isna(h["Invested Amount"]) else float(h["Invested Amount"]),
            "XIRR": (float(h["Broker XIRR"]) / 100.0) if pd.notna(h["Broker XIRR"]) else np.nan,
            "3Y CAGR": m["3Y CAGR"], "5Y CAGR": m["5Y CAGR"],
            "Ann Vol (3Y)": m["Ann Vol (3Y)"], "Sharpe (3Y)": m["Sharpe (3Y)"],
            "Sortino (3Y)": m["Sortino (3Y)"], "Beta (3Y)": m["Beta (3Y)"],
        })
    port = pd.DataFrame(rows)
    if port.empty:
        sys.exit("ERROR: no holdings could be resolved/priced.")
    total = port["Current Value"].sum()
    port["Weight %"] = 100 * port["Current Value"] / total
    port["Score"] = composite_score(port)
    # portfolio XIRR here is the value-weighted mean of broker per-fund XIRRs
    w = port["Current Value"]
    port_xirr = float((port["XIRR"] * w).sum() / w[port["XIRR"].notna()].sum()) \
        if port["XIRR"].notna().any() else float("nan")

    # ---- concentration ----
    cat = port.groupby("Category").agg(
        **{"Value": ("Current Value", "sum"), "Funds": ("Scheme", "count")}
    ).reset_index()
    cat["Weight %"] = 100 * cat["Value"] / total
    cat["Flag"] = cat["Weight %"].apply(
        lambda v: "OVER-WEIGHT" if v > MAX_CATEGORY_WEIGHT * 100 else "")
    cat = cat.sort_values("Weight %", ascending=False)

    port["Rank in Cat"] = port.groupby("Category")["Score"].rank(
        ascending=False, method="min").astype(int)
    port["Cat Count"] = port.groupby("Category")["Scheme"].transform("count")

    # ---- alternatives (built early: its category pools give peer medians) ----
    alt = build_broker_alternatives(port, bench_monthly, rf)

    # ---- per-holding 3Y-5Y performance evaluation (absolute, vs bench + peers)
    port = evaluate_performance(port, bench_cagr3, bench_cagr5, alt)

    def _verdict(r):
        rel = None
        if r["Weight %"] > MAX_FUND_WEIGHT * 100 and r["Cat Count"] == 1:
            rel = "TRIM (single-fund over-weight)"
        elif r["Cat Count"] > 1 and r["Rank in Cat"] == r["Cat Count"]:
            rel = "TRIM (weakest in category)"
        elif r["Cat Count"] > 1 and r["Rank in Cat"] == 1:
            rel = "KEEP (category leader)"
        g = r.get("Grade", "")
        if g == "D":   # absolute 3-5Y laggard -> flag even if alone in its bucket
            return (rel + " + 3-5Y laggard") if rel and rel.startswith("TRIM") \
                else "REVIEW (3-5Y underperformer)"
        if g == "A" and rel is None:
            return "KEEP (strong 3-5Y)"
        return rel or "HOLD"
    port["Verdict"] = port.apply(_verdict, axis=1)

    # ---- SIP review ----  (map each SIP to its holding by name, so the code,
    # category, rank and verdict all line up with the analysis above)
    sip_rows = []
    if not sip.empty:
        cat_w = dict(zip(cat["Category"], cat["Weight %"]))
        for _, s in sip.iterrows():
            held = match_holding(s["Scheme Name"], port)
            sub = held["Category"] if held is not None else "?"
            rank = int(held["Rank in Cat"]) if held is not None else None
            ccount = int(held["Cat Count"]) if held is not None else None
            cw = cat_w.get(sub, np.nan)
            note = []
            if pd.notna(cw) and cw > MAX_CATEGORY_WEIGHT * 100:
                note.append("feeds over-weight category")
            if rank and ccount and ccount > 1 and rank == ccount:
                note.append("feeds weakest fund in category")
            sip_rows.append({
                "Scheme": s["Scheme Name"],
                "Code": int(held["Code"]) if held is not None else None,
                "Monthly (₹)": float(s["Monthly Amount"]),
                "Category": sub,
                "Cat Weight %": cw,
                "Fund Rank": f"{rank}/{ccount}" if rank else "n/a",
                "Note": "; ".join(note) or "ok",
            })
    sip_df = pd.DataFrame(sip_rows)

    # ---- revised SIP allocation (reallocate the same pool per the analysis) ----
    revised_sip = build_revised_sip(port, total, sip_df) if not sip_df.empty else None

    # ---- optional SIP backtest: current vs suggested plan since a start month ----
    sim = None
    if simulate_since is not None and revised_sip is not None:
        sim = simulate_sip(port, revised_sip, simulate_since)

    render_broker(port, total, port_xirr, cat, sip_df, revised_sip, alt, rf,
                  unresolved, bench_cagr3, bench_cagr5, sim)
    if output:
        write_report_broker(output, port, cat, sip_df, revised_sip, alt, total,
                            port_xirr, unresolved, sim)
        print(f"\nSaved detailed report -> {output}")


def evaluate_performance(port, bench_cagr3, bench_cagr5, alt):
    """Grade each existing holding on its own 3Y & 5Y record — absolute, not
    just relative to the other funds the user happens to hold. Two references:
      * the benchmark's 3Y/5Y CAGR  -> alpha (α3Y, α5Y)
      * the median 3Y CAGR of its category's peer pool (from `alt`)
    Produces a letter Grade (A/B/C/D, or NR if history is too short) and a plain
    one-line Evaluation. Grade D feeds the trim/switch logic as a laggard flag.
    """
    BAND = 0.01   # ±1% dead-band so a marginal beat/lag counts as "in line"
    med = {}
    if alt is not None and not alt.empty:
        for c, sub in alt.groupby("Category"):
            med[c] = (sub["3Y CAGR"].median(skipna=True),
                      sub["5Y CAGR"].median(skipna=True))

    def side(x):
        if pd.isna(x):
            return 0
        return 1 if x > BAND else (-1 if x < -BAND else 0)

    def _row(r):
        c3, c5 = r["3Y CAGR"], r["5Y CAGR"]
        a3 = c3 - bench_cagr3 if pd.notna(c3) and pd.notna(bench_cagr3) else np.nan
        a5 = c5 - bench_cagr5 if pd.notna(c5) and pd.notna(bench_cagr5) else np.nan
        m3, m5 = med.get(r["Category"], (np.nan, np.nan))
        vc3 = c3 - m3 if pd.notna(c3) and pd.notna(m3) else np.nan
        s3, s5, sc = side(a3), side(a5), side(vc3)
        pos = sum(s > 0 for s in (s3, s5, sc))
        neg = sum(s < 0 for s in (s3, s5, sc))
        if pd.isna(c3) and pd.isna(c5):
            grade, bench_txt = "NR", "insufficient 3-5Y history"
        else:
            if pos >= 3 or (pos >= 2 and neg == 0):
                grade = "A"
            elif pos - neg >= 1:
                grade = "B"
            elif neg - pos >= 2:
                grade = "D"
            else:
                grade = "C"
            if s3 > 0 and s5 > 0:
                bench_txt = "beat benchmark on 3Y & 5Y"
            elif s3 < 0 and s5 < 0:
                bench_txt = "lagged benchmark on 3Y & 5Y"
            elif s3 == 0 and s5 == 0:
                bench_txt = "tracked the benchmark"
            else:
                bench_txt = "mixed vs benchmark (3Y/5Y)"
            if sc > 0:
                bench_txt += "; above category median"
            elif sc < 0:
                bench_txt += "; below category median"
        return pd.Series({"α3Y": a3, "α5Y": a5, "vsCatMed3Y": vc3,
                          "Grade": grade, "Evaluation": bench_txt})

    ev = port.apply(_row, axis=1)
    for col in ev.columns:
        port[col] = ev[col]
    return port


def match_holding(name, port):
    """Return the port row whose (cleaned) scheme name best matches `name`,
    or None if nothing is a confident match."""
    qt = set(ingest.clean_tokens(name))
    best, best_j = None, 0.0
    for _, r in port.iterrows():
        ht = set(ingest.clean_tokens(r["Scheme"]))
        j = len(qt & ht) / (len(qt | ht) or 1)
        if j > best_j:
            best_j, best = j, r
    return best if best_j >= 0.5 else None


def build_revised_sip(port, total, sip_df):
    """Reallocate the current monthly SIP pool based on the analysis (risk-aware).

    Implied target per category = current weight capped at MAX_CATEGORY_WEIGHT,
    with the freed weight redistributed to under-weight categories (filling the
    room up to the cap). The resulting rupee gaps are then RISK-TILTED: each
    under-target bucket is scaled by a factor from its holdings' aggregate
    3Y beta and volatility (risk_tilt), so fresh money leans toward calmer,
    lower-beta buckets and away from the most volatile ones. The pool is
    directed to those risk-adjusted gaps and, within each category, split
    across the eligible funds by a risk-adjusted weight = composite score x
    per-fund risk_tilt. Grade-D laggards (and TRIM funds) are excluded from new
    money even when they are the only fund in a category; if that empties a
    category, the category's money is redistributed to the rest. Net effect:
    SIPs into over-weight buckets, weak funds and high-risk exposures are cut,
    quality lower-risk leaders in thin buckets are topped up, and the total
    monthly outflow is unchanged.
    """
    pool = float(sip_df["Monthly (₹)"].sum())
    if pool <= 0:
        return None
    cur_by_code = {int(c): float(a) for c, a in
                   zip(sip_df["Code"].fillna(-1), sip_df["Monthly (₹)"]) if c == c and c >= 0}

    cw = port.groupby("Category")["Current Value"].sum()
    curpct = 100 * cw / total
    cap = MAX_CATEGORY_WEIGHT * 100
    capped = curpct.clip(upper=cap)
    freed = float((curpct - capped).sum())
    room = (cap - curpct).clip(lower=0)
    tgtpct = capped + (freed * room / room.sum() if room.sum() > 0 else 0)
    tgtpct = 100 * tgtpct / tgtpct.sum()
    gap = (tgtpct / 100 * total) - cw          # >0 = under target (needs money)
    pos = gap.clip(lower=0)
    if pos.sum() <= 0:
        return None

    # --- risk tilt at the CATEGORY level ---------------------------------
    # Rank each category's holdings by volatility across the whole book, then
    # summarise per bucket (value-weighted mean beta & mean vol-percentile) so
    # a calmer, lower-beta bucket attracts proportionally more of the pool.
    vol_rank = port["Ann Vol (3Y)"].rank(pct=True)  # 0 = calmest in book
    port_r = port.assign(_volp=vol_rank)
    cat_beta, cat_volp = {}, {}
    for c_name, grp in port_r.groupby("Category"):
        w = grp["Current Value"].clip(lower=0)
        wsum = float(w.sum()) or 1.0
        cat_beta[c_name] = float((grp["Beta (3Y)"] * w).sum() / wsum) \
            if grp["Beta (3Y)"].notna().any() else float("nan")
        cat_volp[c_name] = float((grp["_volp"] * w).sum() / wsum) \
            if grp["_volp"].notna().any() else float("nan")
    cat_tilt = {c: risk_tilt(cat_beta.get(c), cat_volp.get(c)) for c in pos.index}
    pos_tilted = pos * pd.Series(cat_tilt).reindex(pos.index).fillna(1.0)
    if pos_tilted.sum() <= 0:
        pos_tilted = pos
    cat_money = pool * pos_tilted / pos_tilted.sum()

    # within each funded category, split across eligible funds by a
    # RISK-ADJUSTED weight = composite score x per-fund risk_tilt. Exclude both
    # TRIM funds and Grade-D laggards from NEW money -- even a lone Grade-D fund
    # (which within-category rank alone would call a "leader") gets no top-up.
    # vol percentile is taken WITHIN the category so the tilt is like-for-like.
    orphan_money = 0.0
    new_by_code = {}
    for c_name, amt in cat_money.items():
        if amt <= 0:
            continue
        grp = port[port["Category"] == c_name].copy()
        bad = grp["Verdict"].str.startswith("TRIM") | (grp.get("Grade", "") == "D")
        elig = grp[~bad]
        if elig.empty:
            # whole bucket is TRIM/Grade-D: don't force-feed it; recycle later
            orphan_money += float(amt)
            continue
        elig = elig.copy()
        elig["_volp"] = elig["Ann Vol (3Y)"].rank(pct=True)
        base = elig["Score"].clip(lower=0.01)
        tilt = elig.apply(lambda r: risk_tilt(r["Beta (3Y)"], r["_volp"]), axis=1)
        wts = (base * tilt).clip(lower=0.001)
        for _, r in elig.iterrows():
            share = amt * float(wts.loc[r.name]) / float(wts.sum())
            new_by_code[int(r["Code"])] = new_by_code.get(int(r["Code"]), 0.0) + share

    # recycle money freed from all-TRIM/Grade-D buckets across funds that DID
    # receive an allocation, proportional to what they already got (keeps the
    # pool invariant without resurrecting an excluded laggard).
    if orphan_money > 0 and new_by_code:
        tot = sum(new_by_code.values()) or 1.0
        for c in list(new_by_code):
            new_by_code[c] += orphan_money * new_by_code[c] / tot

    # round to nearest 500 and reconcile the residual so the total == pool
    codes = sorted(set(new_by_code) | set(cur_by_code))
    new_r = {c: int(round(new_by_code.get(c, 0.0) / 500.0) * 500) for c in codes}
    resid = int(round(pool)) - sum(new_r.values())
    if new_r:
        k = max(new_r, key=lambda c: new_r[c])
        new_r[k] += resid

    name_by_code = dict(zip(port["Code"], port["Scheme"]))
    catn_by_code = dict(zip(port["Code"], port["Category"]))
    verd_by_code = dict(zip(port["Code"], port["Verdict"]))
    grade_by_code = dict(zip(port["Code"], port.get("Grade", pd.Series(dtype=object))))
    beta_by_code = dict(zip(port["Code"], port["Beta (3Y)"]))
    rows = []
    for c in codes:
        cur, new = cur_by_code.get(c, 0), new_r.get(c, 0)
        if cur == 0 and new == 0:
            continue
        if new > cur:
            act = "START" if cur == 0 else "INCREASE"
        elif new < cur:
            act = "STOP" if new == 0 else "REDUCE"
        else:
            act = "UNCHANGED"
        cname = catn_by_code.get(c, "?")
        cpct = float(curpct.get(cname, float("nan")))
        verd = verd_by_code.get(c, "")
        grade = grade_by_code.get(c, "")
        beta = beta_by_code.get(c, float("nan"))
        # SIP-specific rationale (distinct from the hold/sell verdict)
        reasons = []
        if act in ("STOP", "REDUCE"):
            if cpct > cap:
                reasons.append(f"{cname.split()[0]} bucket over-weight ({cpct:.0f}%)")
            if verd.startswith("TRIM"):
                reasons.append("weak fund")
            if grade == "D":
                reasons.append("Grade-D laggard (no new money)")
            if not _isnan(beta) and float(beta) > 1.05:
                reasons.append(f"high beta {float(beta):.2f}")
            basis = "; ".join(reasons) or "rebalancing flow"
        elif act in ("START", "INCREASE"):
            if verd.startswith("KEEP"):
                reasons.append("category leader")
            if not _isnan(beta) and float(beta) < 0.90:
                reasons.append(f"lower-risk (beta {float(beta):.2f})")
            reasons.append("build under-weight bucket")
            basis = "; ".join(reasons)
        else:
            basis = "on target"
        rows.append({
            "Scheme": name_by_code.get(c, str(c)),
            "Category": cname,
            "Current SIP (₹)": cur,
            "Revised SIP (₹)": new,
            "Change (₹)": new - cur,
            "Action": act,
            "Basis": basis,
        })
    out = pd.DataFrame(rows).sort_values(
        ["Action", "Revised SIP (₹)"], ascending=[True, False])
    out.attrs["pool"] = pool
    out.attrs["revised_total"] = sum(new_r.values())
    return out


def _month_firsts(since_date, until_date):
    """1st-of-month dates from `since_date` through `until_date` inclusive."""
    dates, y, m = [], since_date.year, since_date.month
    while (y, m) <= (until_date.year, until_date.month):
        dates.append(dt.date(y, m, 1))
        m += 1
        if m > 12:
            y, m = y + 1, 1
    return dates


def _simulate_plan(amounts_by_code, name_by_code, cat_by_code, dates):
    """Backtest one monthly-SIP plan: buy `amount` of each fund at the NAV on
    (or just before) each date, value units at the latest NAV. Installments
    before a fund's inception are skipped (partial history is reported).
    Returns (per_fund_df, total_invested, current_value, xirr)."""
    rows, cf_d, cf_a, tot_inv, tot_val = [], [], [], 0.0, 0.0
    for code, amt in amounts_by_code.items():
        if amt <= 0:
            continue
        try:
            nav_df, _ = fetch_nav(code)
        except Exception:  # noqa
            continue
        s = nav_df["nav"]
        latest = float(s.iloc[-1])
        first = s.index[0]
        units = inv = 0.0
        nmo = 0
        for d in dates:
            if pd.Timestamp(d) < first:
                continue
            nav = s.asof(pd.Timestamp(d))
            if pd.isna(nav) or nav <= 0:
                continue
            units += amt / float(nav)
            inv += amt
            nmo += 1
            cf_d.append(d)
            cf_a.append(-amt)
        if inv <= 0:
            continue
        val = units * latest
        tot_inv += inv
        tot_val += val
        rows.append({
            "Scheme": name_by_code.get(code, str(code)),
            "Category": cat_by_code.get(code, "?"),
            "Monthly (₹)": amt,
            "Installments": nmo,
            "Invested (₹)": round(inv),
            "Value (₹)": round(val),
            "Gain (₹)": round(val - inv),
            "Gain %": 100 * (val - inv) / inv,
            "Since": str(first.date()) if nmo < len(dates) else "",
        })
    if not rows:
        return pd.DataFrame(), 0.0, 0.0, float("nan")
    cf_d.append(dt.date.today())
    cf_a.append(tot_val)
    px = xirr(cf_d, cf_a) if tot_val > 0 else float("nan")
    df = pd.DataFrame(rows).sort_values("Gain %", ascending=False)
    return df, tot_inv, tot_val, px


def simulate_sip(port, revised_sip, since_date):
    """Backtest the CURRENT vs the SUGGESTED (revised) SIP plan from
    `since_date` to today, investing each plan's monthly amounts at real AMFI
    NAVs. Reuses the codes/NAVs already resolved for the analysis. Returns a
    dict of per-plan results, or None if there is nothing to simulate.
    """
    code_by_name = dict(zip(port["Scheme"], port["Code"]))
    name_by_code = dict(zip(port["Code"], port["Scheme"]))
    cat_by_code = dict(zip(port["Code"], port["Category"]))
    cur_amt, rev_amt = {}, {}
    for _, r in revised_sip.iterrows():
        code = code_by_name.get(r["Scheme"])
        if code is None:
            continue
        if r["Current SIP (₹)"] > 0:
            cur_amt[code] = float(r["Current SIP (₹)"])
        if r["Revised SIP (₹)"] > 0:
            rev_amt[code] = float(r["Revised SIP (₹)"])
    if not cur_amt and not rev_amt:
        return None
    dates = _month_firsts(since_date, dt.date.today())
    if not dates:
        return None
    cur_df, cur_inv, cur_val, cur_px = _simulate_plan(
        cur_amt, name_by_code, cat_by_code, dates)
    rev_df, rev_inv, rev_val, rev_px = _simulate_plan(
        rev_amt, name_by_code, cat_by_code, dates)
    return {
        "since": since_date, "installments": len(dates),
        "current": {"df": cur_df, "invested": cur_inv, "value": cur_val, "xirr": cur_px},
        "suggested": {"df": rev_df, "invested": rev_inv, "value": rev_val, "xirr": rev_px},
    }


def build_broker_alternatives(port, bench_monthly, rf):
    """For each sub-category held, build a candidate pool = each holding's
    Direct-Growth twin + curated peers, compute metrics and rank."""
    out, seen = [], set()
    held_codes = set(port["Code"])
    for sub, grp in port.groupby("Category"):
        names = list(grp["Scheme"])
        # Direct twins of the held funds in this category
        cand = []  # (display_name, code, tag)
        for nm in names:
            twin = ingest.resolve_direct_twin(nm, sub)
            if twin:
                cand.append((twin["matched_name"], twin["code"], "Direct twin"))
        # curated peers (resolved to Direct-Growth; weak matches dropped)
        for peer in ingest.peers_for(sub, names[0]):
            pr = ingest.resolve_direct_twin(peer, sub, min_score=1.3)
            if pr:
                cand.append((pr["matched_name"], pr["code"], "peer"))
        pool = []
        for disp, code, tag in cand:
            if (sub, code) in seen:
                continue
            seen.add((sub, code))
            try:
                m = metrics_for_code(code, bench_monthly, rf)
            except Exception:  # noqa
                continue
            pool.append({
                "Category": sub, "Scheme": disp, "Code": code,
                "Held?": "yes" if code in held_codes else "",
                "Type": tag,
                "3Y CAGR": m["3Y CAGR"], "5Y CAGR": m["5Y CAGR"],
                "Sharpe (3Y)": m["Sharpe (3Y)"], "Sortino (3Y)": m["Sortino (3Y)"],
                "Beta (3Y)": m["Beta (3Y)"],
            })
        if not pool:
            continue
        pdf = pd.DataFrame(pool)
        pdf["Score"] = composite_score(pdf)   # ranked within this category pool
        out.append(pdf.sort_values("Score", ascending=False))
    if not out:
        return None
    return pd.concat(out, ignore_index=True)


# --------------------------------------------------------------- rendering
def pct(x):
    return "n/a" if pd.isna(x) else f"{x*100:.1f}%"


def num(x, d=2):
    return "n/a" if pd.isna(x) else f"{x:.{d}f}"


def render(port, total, port_xirr, alloc, reb, sip_plan, alt, rf):
    print("\n" + "=" * 74)
    print(f"PORTFOLIO SUMMARY   (risk-free = {rf*100:.1f}%,  as of {dt.date.today()})")
    print("=" * 74)
    print(f"Total current value : ₹{total:,.0f}")
    inv = port["Invested"].dropna().sum()
    if inv:
        print(f"Total invested      : ₹{inv:,.0f}   (abs gain ₹{total-inv:,.0f})")
    print(f"Portfolio XIRR      : {pct(port_xirr)}")
    print("\nHOLDINGS")
    show = port[["Scheme", "Category", "Current Value", "Weight %",
                 "XIRR", "3Y CAGR", "5Y CAGR", "Sharpe (3Y)",
                 "Sortino (3Y)", "Beta (3Y)"]].copy()
    for c in ["XIRR", "3Y CAGR", "5Y CAGR"]:
        show[c] = show[c].map(pct)
    for c in ["Sharpe (3Y)", "Sortino (3Y)", "Beta (3Y)"]:
        show[c] = show[c].map(lambda v: num(v, 2))
    show["Weight %"] = show["Weight %"].map(lambda v: f"{v:.1f}%")
    show["Current Value"] = show["Current Value"].map(lambda v: f"{v:,.0f}")
    with pd.option_context("display.max_columns", None, "display.width", 200):
        print(show.to_string(index=False))

    if reb is not None:
        print("\nREBALANCE (current vs target)")
        r = reb.copy()
        r["Current %"] = r["Current %"].map(lambda v: f"{v:.1f}%")
        r["Target %"] = r["Target %"].map(lambda v: "n/a" if pd.isna(v) else f"{v:.1f}%")
        r["Delta (₹)"] = r["Delta (₹)"].map(lambda v: f"{v:,.0f}")
        print(r[["Category", "Current %", "Target %", "Delta (₹)", "Action"]]
              .to_string(index=False))

    if sip_plan is not None:
        print(f"\nFORWARD SIP REDIRECTION  (monthly pool ₹{sip_plan.attrs['monthly_total']:,.0f})")
        s = sip_plan.copy()
        s["Delta (₹)"] = s["Delta (₹)"].map(lambda v: f"{v:,.0f}")
        s["SIP Share %"] = s["SIP Share %"].map(lambda v: f"{v:.0f}%")
        s["Suggested Monthly SIP (₹)"] = s["Suggested Monthly SIP (₹)"].map(lambda v: f"{v:,.0f}")
        print(s.to_string(index=False))

    if alt is not None:
        print("\nALTERNATIVES (per category, best-ranked first)")
        a = alt.copy()
        for c in ["3Y CAGR", "5Y CAGR"]:
            a[c] = a[c].map(pct)
        for c in ["Sharpe (3Y)", "Sortino (3Y)", "Beta (3Y)"]:
            a[c] = a[c].map(lambda v: num(v, 2))
        a["Score"] = a["Score"].map(lambda v: f"{v:.2f}")
        print(a[["Category", "Scheme", "Held?", "3Y CAGR", "5Y CAGR",
                 "Sharpe (3Y)", "Sortino (3Y)", "Beta (3Y)", "Score"]]
              .to_string(index=False))
    print("\nNote: NAV/analytics are point-in-time estimates from public AMFI data,")
    print("not investment advice. Verify before transacting.")


def write_report(path, port, alloc, reb, sip_plan, alt, total, port_xirr):
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        summary = pd.DataFrame({
            "Metric": ["Total current value", "Portfolio XIRR", "As of"],
            "Value": [round(total, 2),
                      "n/a" if pd.isna(port_xirr) else f"{port_xirr*100:.2f}%",
                      str(dt.date.today())]})
        summary.to_excel(w, sheet_name="Summary", index=False)
        port.to_excel(w, sheet_name="Holdings Analysis", index=False)
        if reb is not None:
            reb.to_excel(w, sheet_name="Rebalance", index=False)
        if sip_plan is not None:
            sip_plan.to_excel(w, sheet_name="SIP Redirection", index=False)
        if alt is not None:
            alt.to_excel(w, sheet_name="Alternatives", index=False)


# --------------------------------------------------------------- broker render
def render_sip_simulation(sim):
    """Print the current-vs-suggested SIP backtest (fund level + portfolio)."""
    print("\n" + "=" * 78)
    print(f"SIP SIMULATION  (monthly SIPs from {sim['since']} to {dt.date.today()}, "
          f"{sim['installments']} installments, bought at real AMFI NAVs)")
    print("=" * 78)
    for label, key in [("CURRENT plan", "current"), ("SUGGESTED plan", "suggested")]:
        r = sim[key]
        df = r["df"]
        if df.empty:
            print(f"\n{label}: nothing to simulate.")
            continue
        print(f"\n{label}")
        d = df.copy()
        for c in ["Monthly (₹)", "Invested (₹)", "Value (₹)", "Gain (₹)"]:
            d[c] = d[c].map(lambda x: f"{x:,.0f}")
        d["Gain %"] = d["Gain %"].map(lambda x: f"{x:+.1f}%")
        d["Scheme"] = d["Scheme"].str.slice(0, 40)
        with pd.option_context("display.max_columns", None, "display.width", 240,
                               "display.max_colwidth", 42):
            print(d[["Scheme", "Category", "Monthly (₹)", "Installments",
                     "Invested (₹)", "Value (₹)", "Gain (₹)", "Gain %",
                     "Since"]].to_string(index=False))
        part = df[df["Since"] != ""]
        if not part.empty:
            print("  [partial history: " + ", ".join(
                f"{p['Scheme'][:34].strip()} from {p['Since']}"
                for _, p in part.iterrows()) + "]")
        gainpct = 100 * (r["value"] - r["invested"]) / r["invested"] if r["invested"] else float("nan")
        print(f"  Invested ₹{r['invested']:,.0f}  ->  Value ₹{r['value']:,.0f}  "
              f"(gain ₹{r['value']-r['invested']:,.0f}, {gainpct:+.2f}%)   "
              f"XIRR {pct(r['xirr'])}")
    c, s = sim["current"], sim["suggested"]
    if pd.notna(c["xirr"]) and pd.notna(s["xirr"]):
        dx = (s["xirr"] - c["xirr"]) * 100
        who = "SUGGESTED" if dx > 0 else "CURRENT"
        print(f"\n  Verdict over this window: {who} plan is ahead by "
              f"{abs(dx):.2f}pp XIRR ({pct(s['xirr'])} vs {pct(c['xirr'])}).")
        if c["invested"] != s["invested"]:
            print("  (Invested totals differ because some funds post-date the "
                  "start month; XIRR is the apples-to-apples measure.)")
    print("  SIP (cost-averaged) returns on a single historical path — "
          "past performance is not predictive; not investment advice.")


def render_broker(port, total, port_xirr, cat, sip_df, revised_sip, alt, rf,
                  unresolved, bench_cagr3=float("nan"), bench_cagr5=float("nan"),
                  sim=None):
    print("\n" + "=" * 78)
    print(f"PORTFOLIO (rank & trim)   risk-free={rf*100:.1f}%   as of {dt.date.today()}")
    print("=" * 78)
    inv = port["Invested"].dropna().sum()
    print(f"Total current value : ₹{total:,.0f}")
    if inv:
        print(f"Total invested      : ₹{inv:,.0f}   (abs gain ₹{total-inv:,.0f})")
    print(f"Portfolio XIRR      : {pct(port_xirr)}   "
          f"(value-weighted from broker per-fund XIRR)")
    print(f"Benchmark CAGR      : 3Y {pct(bench_cagr3)}   5Y {pct(bench_cagr5)}")
    print(f"Holdings            : {len(port)} funds across {port['Category'].nunique()} categories")

    print("\nHOLDINGS  (3Y risk metrics; Grade = absolute 3-5Y evaluation; "
          "Verdict = action)")
    show = port.sort_values(["Category", "Rank in Cat"]).copy()
    v = show[["Scheme", "Category", "Current Value", "Weight %", "XIRR",
              "3Y CAGR", "5Y CAGR", "Sharpe (3Y)", "Sortino (3Y)", "Beta (3Y)",
              "Grade", "Rank in Cat", "Verdict"]].copy()
    for c in ["XIRR", "3Y CAGR", "5Y CAGR"]:
        v[c] = v[c].map(pct)
    for c in ["Sharpe (3Y)", "Sortino (3Y)", "Beta (3Y)"]:
        v[c] = v[c].map(lambda x: num(x, 2))
    v["Weight %"] = v["Weight %"].map(lambda x: f"{x:.1f}%")
    v["Current Value"] = v["Current Value"].map(lambda x: f"{x:,.0f}")
    v["Scheme"] = v["Scheme"].str.slice(0, 44)
    with pd.option_context("display.max_columns", None, "display.width", 250,
                           "display.max_colwidth", 46):
        print(v.to_string(index=False))

    # ---- 3Y-5Y performance evaluation ----
    print("\nPERFORMANCE EVALUATION  (last 3-5 years; α = CAGR vs benchmark)")
    grade_label = {"A": "A  strong", "B": "B  above avg", "C": "C  in line",
                   "D": "D  laggard", "NR": "NR too new"}
    dist = port["Grade"].value_counts()
    print("  Grade mix: " + ", ".join(
        f"{grade_label.get(g, g)} ×{int(dist[g])}"
        for g in ["A", "B", "C", "D", "NR"] if g in dist))
    pe = port.sort_values(["Grade", "Weight %"], ascending=[True, False]).copy()
    pe["3Y"] = pe["3Y CAGR"].map(pct)
    pe["5Y"] = pe["5Y CAGR"].map(pct)
    pe["α3Y"] = pe["α3Y"].map(lambda x: pct(x) if pd.notna(x) else "n/a")
    pe["α5Y"] = pe["α5Y"].map(lambda x: pct(x) if pd.notna(x) else "n/a")
    pe["Scheme"] = pe["Scheme"].str.slice(0, 44)
    with pd.option_context("display.max_columns", None, "display.width", 250,
                           "display.max_colwidth", 46):
        print(pe[["Scheme", "Category", "Grade", "3Y", "5Y", "α3Y", "α5Y",
                  "Evaluation"]].to_string(index=False))
    laggards = port[port["Grade"] == "D"]
    if not laggards.empty:
        print(f"  Underperformers (Grade D, {len(laggards)}): "
              + ", ".join(f"{r['Scheme'][:38]} ({pct(r['3Y CAGR'])} 3Y)"
                          for _, r in laggards.sort_values("Weight %",
                                                           ascending=False).iterrows()))

    print("\nCONCENTRATION  (category weights; >%d%% single fund / >%d%% category = flagged)"
          % (int(MAX_FUND_WEIGHT * 100), int(MAX_CATEGORY_WEIGHT * 100)))
    c = cat.copy()
    c["Weight %"] = c["Weight %"].map(lambda x: f"{x:.1f}%")
    c["Value"] = c["Value"].map(lambda x: f"{x:,.0f}")
    print(c[["Category", "Value", "Funds", "Weight %", "Flag"]].to_string(index=False))
    over_funds = port[(port["Weight %"] > MAX_FUND_WEIGHT * 100)]
    if not over_funds.empty:
        print(f"  Single funds over {int(MAX_FUND_WEIGHT*100)}% of the book:")
        for _, r in over_funds.sort_values("Weight %", ascending=False).iterrows():
            print(f"    - {r['Scheme'][:50]:50} {r['Weight %']:.1f}%")

    trims = port[port["Verdict"].str.startswith(("TRIM", "REVIEW"))]
    if not trims.empty:
        print("\nTRIM / SWITCH / REVIEW CANDIDATES  (weak relative rank or weak 3-5Y record)")
        for _, r in trims.sort_values("Weight %", ascending=False).iterrows():
            print(f"  - {r['Scheme'][:48]:48}  {r['Weight %']:4.1f}%  "
                  f"(rank {r['Rank in Cat']}/{r['Cat Count']}, grade {r['Grade']}) "
                  f"-> {r['Verdict']}")

    if sip_df is not None and not sip_df.empty:
        print(f"\nSIP REVIEW  (monthly pool ₹{sip_df['Monthly (₹)'].sum():,.0f})")
        s = sip_df.copy()
        s["Monthly (₹)"] = s["Monthly (₹)"].map(lambda x: f"{x:,.0f}")
        s["Cat Weight %"] = s["Cat Weight %"].map(
            lambda x: "n/a" if pd.isna(x) else f"{x:.1f}%")
        s["Scheme"] = s["Scheme"].str.slice(0, 44)
        print(s.to_string(index=False))

    if revised_sip is not None and not revised_sip.empty:
        print(f"\nREVISED SIP PLAN  (same ₹{revised_sip.attrs['pool']:,.0f}/month pool, "
              f"reallocated per analysis -> ₹{revised_sip.attrs['revised_total']:,.0f})")
        r = revised_sip.copy()
        for cc in ["Current SIP (₹)", "Revised SIP (₹)", "Change (₹)"]:
            r[cc] = r[cc].map(lambda x: f"{x:+,.0f}" if cc == "Change (₹)" else f"{x:,.0f}")
        r["Scheme"] = r["Scheme"].str.slice(0, 44)
        print(r[["Scheme", "Category", "Current SIP (₹)", "Revised SIP (₹)",
                 "Change (₹)", "Action", "Basis"]].to_string(index=False))
        print("  New SIP money should go into the Direct-Growth plan of each fund "
              "(lower expense).")

    if sim is not None:
        render_sip_simulation(sim)

    if alt is not None:
        print("\nALTERNATIVES  (Direct-Growth twins + peers, best-ranked first per category)")
        a = alt.copy()
        for cc in ["3Y CAGR", "5Y CAGR"]:
            a[cc] = a[cc].map(pct)
        for cc in ["Sharpe (3Y)", "Sortino (3Y)", "Beta (3Y)"]:
            a[cc] = a[cc].map(lambda x: num(x, 2))
        a["Score"] = a["Score"].map(lambda x: f"{x:.2f}")
        a["Scheme"] = a["Scheme"].str.slice(0, 48)
        print(a[["Category", "Scheme", "Held?", "Type", "3Y CAGR", "5Y CAGR",
                 "Sharpe (3Y)", "Sortino (3Y)", "Beta (3Y)", "Score"]]
              .to_string(index=False))

    if unresolved:
        print("\nUNRESOLVED (fill AMFI code by hand or check the name):")
        for u in unresolved:
            print(f"  - {u}")

    print("\nNote: all plans you hold are REGULAR; the Direct twins above carry a")
    print("lower expense ratio, so their NAV-based CAGR is the switching gain.")
    print("Analysis only, from public AMFI data -- not investment advice. Verify before acting.")


def write_report_broker(path, port, cat, sip_df, revised_sip, alt, total,
                        port_xirr, unresolved, sim=None):
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        pd.DataFrame({
            "Metric": ["Total current value", "Portfolio XIRR (val-wtd)",
                       "Holdings", "Categories", "As of"],
            "Value": [round(total, 2),
                      "n/a" if pd.isna(port_xirr) else f"{port_xirr*100:.2f}%",
                      len(port), port["Category"].nunique(), str(dt.date.today())],
        }).to_excel(w, sheet_name="Summary", index=False)
        port.sort_values(["Category", "Rank in Cat"]).to_excel(
            w, sheet_name="Holdings Analysis", index=False)
        perf_cols = ["Scheme", "Category", "Grade", "3Y CAGR", "5Y CAGR",
                     "α3Y", "α5Y", "vsCatMed3Y", "Sharpe (3Y)", "Sortino (3Y)",
                     "Evaluation", "Verdict"]
        perf_cols = [c for c in perf_cols if c in port.columns]
        port.sort_values(["Grade", "Weight %"], ascending=[True, False])[
            perf_cols].to_excel(w, sheet_name="Performance 3Y-5Y", index=False)
        cat.to_excel(w, sheet_name="Concentration", index=False)
        if sip_df is not None and not sip_df.empty:
            sip_df.to_excel(w, sheet_name="SIP Review", index=False)
        if revised_sip is not None and not revised_sip.empty:
            revised_sip.to_excel(w, sheet_name="Revised SIP", index=False)
        if sim is not None:
            _write_sim_sheet(w, sim)
        if alt is not None:
            alt.to_excel(w, sheet_name="Alternatives", index=False)
        if unresolved:
            pd.DataFrame({"Unresolved": unresolved}).to_excel(
                w, sheet_name="Unresolved", index=False)


def _write_sim_sheet(writer, sim):
    """One 'SIP Simulation' sheet: both plans' fund rows (tagged) + a totals
    block for comparison."""
    frames = []
    for label, key in [("Current", "current"), ("Suggested", "suggested")]:
        df = sim[key]["df"]
        if df.empty:
            continue
        d = df.copy()
        d.insert(0, "Plan", label)
        frames.append(d)
    totals = []
    for label, key in [("Current", "current"), ("Suggested", "suggested")]:
        r = sim[key]
        gp = 100 * (r["value"] - r["invested"]) / r["invested"] if r["invested"] else float("nan")
        totals.append({
            "Plan": label, "Scheme": "— TOTAL —",
            "Category": f"{sim['installments']} SIPs from {sim['since']}",
            "Invested (₹)": round(r["invested"]), "Value (₹)": round(r["value"]),
            "Gain (₹)": round(r["value"] - r["invested"]),
            "Gain %": round(gp, 2),
            "XIRR %": None if pd.isna(r["xirr"]) else round(r["xirr"] * 100, 2),
        })
    out = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    out = pd.concat([out, pd.DataFrame(totals)], ignore_index=True)
    out.to_excel(writer, sheet_name="SIP Simulation", index=False)


# --------------------------------------------------------------- template
def make_template(path):
    holdings = pd.DataFrame([
        {"Scheme Name": "Parag Parikh Flexi Cap - Direct - Growth",
         "Scheme Code": 122639, "Category": "Flexi Cap", "Units": 500,
         "Invested Amount": 250000},
        {"Scheme Name": "UTI Nifty 50 Index - Direct - Growth",
         "Scheme Code": 120716, "Category": "Large Cap", "Units": 800,
         "Invested Amount": 120000},
    ])
    transactions = pd.DataFrame([
        {"Date": "2023-01-01", "Scheme Code": 122639, "Cashflow": -10000},
        {"Date": "2023-02-01", "Scheme Code": 122639, "Cashflow": -10000},
        {"Date": "2023-01-01", "Scheme Code": 120716, "Cashflow": -5000},
    ])
    targets = pd.DataFrame([
        {"Category": "Flexi Cap", "Target %": 40},
        {"Category": "Large Cap", "Target %": 30},
        {"Category": "Mid Cap", "Target %": 20},
        {"Category": "Debt", "Target %": 10},
    ])
    sip = pd.DataFrame([
        {"Scheme Code": 122639, "Scheme Name": "Parag Parikh Flexi Cap",
         "Monthly Amount": 10000},
        {"Scheme Code": 120716, "Scheme Name": "UTI Nifty 50 Index",
         "Monthly Amount": 5000},
    ])
    candidates = pd.DataFrame([
        {"Category": "Flexi Cap", "Scheme Code": 122639,
         "Scheme Name": "Parag Parikh Flexi Cap"},
        {"Category": "Flexi Cap", "Scheme Code": 118955,
         "Scheme Name": "HDFC Flexi Cap - Direct - Growth"},
        {"Category": "Mid Cap", "Scheme Code": 127042,
         "Scheme Name": "Motilal Oswal Midcap - Direct - Growth"},
    ])
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        holdings.to_excel(w, sheet_name="Holdings", index=False)
        transactions.to_excel(w, sheet_name="Transactions", index=False)
        targets.to_excel(w, sheet_name="Targets", index=False)
        sip.to_excel(w, sheet_name="SIP Plan", index=False)
        candidates.to_excel(w, sheet_name="Candidates", index=False)
    print(f"Template written -> {path}")
    print("Scheme Codes are AMFI codes (find via https://api.mfapi.in/mf/search?q=NAME).")


# --------------------------------------------------------------- cli
def main():
    ap = argparse.ArgumentParser(description="Mutual-fund portfolio rebalancer")
    ap.add_argument("--input", help="single portfolio workbook (.xlsx)")
    ap.add_argument("--holdings", help="broker portfolio/holdings export "
                    "(.xls/.xlsx); enables two-file rank-&-trim mode")
    ap.add_argument("--sip", help="broker SIP order-book export (optional)")
    ap.add_argument("--output", help="write detailed report to this .xlsx")
    ap.add_argument("--make-template", help="write a starter workbook here")
    ap.add_argument("--benchmark", type=int, default=DEFAULT_BENCHMARK,
                    help="AMFI scheme code used as beta benchmark")
    ap.add_argument("--rf", type=float, default=DEFAULT_RF,
                    help="annual risk-free rate (decimal, e.g. 0.065)")
    ap.add_argument("--simulate-sip", action="store_true",
                    help="backtest the current vs suggested SIP plan from "
                    "--since to today (broker mode only)")
    ap.add_argument("--since", default=None,
                    help="start month for --simulate-sip as YYYY-MM "
                    "(default: 24 months before today)")
    a = ap.parse_args()
    if a.make_template:
        make_template(a.make_template)
        return
    if a.holdings:
        sim_since = None
        if a.simulate_sip:
            if a.since:
                try:
                    y, m = (int(x) for x in a.since.split("-")[:2])
                    sim_since = dt.date(y, m, 1)
                except Exception:
                    ap.error("--since must be YYYY-MM, e.g. 2023-12")
            else:
                t = dt.date.today()
                yr, mo = t.year - 2, t.month
                sim_since = dt.date(yr, mo, 1)
        analyse_broker(a.holdings, a.sip, a.benchmark, a.rf, a.output, sim_since)
        return
    if not a.input:
        ap.error("provide --holdings BROKER.xls [--sip SIP.xls], "
                 "or --input PORTFOLIO.xlsx (or --make-template PATH)")
    analyse(a.input, a.benchmark, a.rf, a.output)


if __name__ == "__main__":
    main()
