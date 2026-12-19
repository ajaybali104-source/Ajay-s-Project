---
name: portfolio-rebalancer
description: Analyse an Indian mutual-fund portfolio and rebalance it from returns + current allocation. Accepts either TWO broker Excel exports (a holdings/portfolio file + a SIP order-book file, as downloaded from Groww / Coin / MF Central — no AMFI codes needed) or a single hand-filled template workbook. Resolves fund names to AMFI codes automatically, computes trailing 3Y/5Y CAGR and risk metrics (Sharpe, Sortino, beta) from public AMFI NAV data, grades each existing fund on its absolute 3-5 year performance versus the benchmark and category peers, flags over-concentration, ranks funds within each sub-category to suggest trim/switch, reviews forward SIPs and produces a revised SIP allocation (same monthly pool, reallocated per the analysis), and ranks alternative funds (Direct-plan switches + peers). Use when the user wants to review, score, rebalance, or find alternatives for a fund portfolio, or supplies a portfolio/SIP spreadsheet.
---

# Portfolio Rebalancer

Analyses a mutual-fund portfolio and produces a rebalancing plan with
risk-adjusted metrics. Runs entirely on **free, public AMFI NAV data** (via
`mfapi.in`) — no brokerage login is required for the analytics.

There are **two input modes**. Pick based on what the user gives you:

1. **Two broker Excel exports** (the common case — what a real user downloads):
   a **holdings/portfolio** file *and* a **SIP order-book** file. These have
   **no AMFI scheme codes**, only fund names, and the engine resolves the codes
   itself. → `--holdings` (+ optional `--sip`).
2. **One hand-filled template workbook** with explicit AMFI codes and a target
   allocation. → `--input`. Use when the user has no broker export and wants
   precise target-based rebalancing.

## Data-source reality (state this to the user; do not silently assume a broker API)

- **Zerodha Kite Connect** and **Groww** are *not* the analytics engine.
  Kite is paid, needs a **daily interactive login** to mint an access token,
  and only returns the user's *own* holdings/orders — never NAV history or
  risk metrics. Groww has no properly documented public portfolio API. What a
  user *can* do is **export their holdings and SIPs to Excel** from the app —
  that export is exactly what Mode 1 ingests.
- Sharpe, Sortino, beta and 3Y/5Y CAGR are **not** served by any API. They are
  **computed here** from NAV history + a benchmark + a risk-free rate.
- Never fabricate or store brokerage credentials. If a user wants live Kite
  holdings, tell them to create a Kite Connect app and authenticate in their
  own session; otherwise the Excel export is all that's needed.

## Mode 1 — two broker Excel files (recommended)

```bash
python3 scripts/rebalance.py \
  --holdings PORTFOLIO.xls \
  --sip SIP_ORDERBOOK.xls \
  --output REPORT.xlsx
# --sip is optional; omit it to skip the SIP review.
# --benchmark <AMFI code> (default 120716 UTI Nifty 50) and --rf 0.065 also apply.
# --simulate-sip [--since YYYY-MM]  backtests current vs suggested SIP (see below).
```

The adapter (`scripts/ingest.py`) handles the messy reality of broker exports:

- **Flexible parsing** — sheets may carry `.xls` extensions but be real XLSX;
  header rows and column names vary. It auto-detects the header row and maps
  columns fuzzily (Scheme/Fund, Sub Category, Units Held, Value At Cost,
  Value at NAV, XIRR %, Rating; SIP sheet: Scheme + SIP Amount). Empty sheets
  (e.g. an unused one-click SIP book) are skipped.
- **Name → AMFI code resolution** — searches `api.mfapi.in`, then scores
  candidates on token overlap, Regular/Direct plan, Growth/IDCW option, and a
  **cap-segment guard** (so "Mid Cap" is never matched to "Large & Mid Cap")
  derived from the file's own *Sub Category* column.
- **NAV-anchored disambiguation** — because the broker file gives a value and
  units, the engine knows the *implied* NAV (value ÷ units) and picks the
  candidate code whose live AMFI NAV matches it. This defeats defunct/duplicate
  codes (a dead code with NAV 0 is rejected). Every priced holding should land
  within ~1% of the broker's own value; large deviations surface as unresolved.
- **Broker XIRR is reused** — these exports already carry a per-fund XIRR %
  (there are no transaction-level cashflows to recompute from), so the engine
  uses it and reports a value-weighted portfolio XIRR.

### What Mode 1 outputs ("rank & trim", no fixed targets)

1. **Portfolio summary** — total value, invested, absolute gain, value-weighted
   XIRR, fund & category counts.
2. **Per-holding table** — value, weight %, XIRR, 3Y/5Y CAGR, Sharpe, Sortino,
   beta (3Y, monthly, vs benchmark), a **Grade**, rank within its sub-category,
   and a **Verdict** (KEEP strong / KEEP category leader / HOLD / TRIM
   weakest-in-category / TRIM single-fund over-weight / REVIEW 3-5Y underperformer).
3. **Performance evaluation (3-5Y)** — each existing fund graded on its *own*
   3Y & 5Y record (not just relative to the other funds held): **α3Y/α5Y** =
   fund CAGR minus the benchmark's 3Y/5Y CAGR, plus the fund vs its category
   peer-pool median. A ±1% dead-band avoids calling a marginal beat/lag
   significant. Grades: **A** strong (beats benchmark & peers), **B** above
   average, **C** in line, **D** laggard (lags benchmark/peers over 3-5Y), **NR**
   too little history. A Grade-D fund is flagged for trim/switch **even if it is
   the only fund in its sub-category** — closing the gap where relative ranking
   alone would miss a lone underperformer.
4. **Concentration** — value, fund count and weight per sub-category, flagging
   any sub-category > 25% or single fund > 10% of the book.
5. **Trim/switch/review candidates** — funds pruned either for weak relative
   rank or a weak absolute 3-5Y record (Grade D).
6. **SIP review** — each live SIP, the sub-category it feeds, that category's
   weight, the fund's rank in category, and a flag when a SIP is pouring money
   into an already over-weight bucket or the weakest fund in a category.
7. **Revised SIP plan (risk-aware)** — the actual updated allocation of the
   SIPs. It keeps the **same total monthly pool** and reallocates it per the
   analysis: it derives an implied target (each category's current weight capped
   at 25%, the freed weight redistributed to fill under-weight categories), then
   **risk-tilts** the resulting bucket gaps and the within-bucket fund split so
   fresh money leans toward **lower-beta, lower-volatility** exposures (see
   "Risk-aware rebalancing" below). It STOPs/REDUCEs SIPs feeding over-weight
   buckets, weak funds, Grade-D laggards and high-risk exposures, and
   STARTs/INCREASEs SIPs into the quality **lower-risk** leaders of under-weight
   buckets — split within a category across its eligible funds by
   score × risk-tilt. **Grade-D laggards get no new money even when they are the
   only fund in a sub-category** (their within-category "rank 1/1" no longer
   earns a top-up); money freed that way is recycled across the funds that did
   receive an allocation. Output is a per-fund Current→Revised→Change table with
   an Action (START/INCREASE/REDUCE/STOP) and a risk-aware SIP Basis. New SIP
   money is flagged to go into the Direct-Growth plan.
8. **Alternatives** — per sub-category: each holding's **Direct-Growth twin**
   (lower expense ratio → its higher NAV-based CAGR *is* the switching gain)
   **plus curated peers**, all ranked by a composite of Sharpe/Sortino/3Y/5Y
   with beta shown for risk-filtering. Held funds are flagged.

### SIP backtest (optional) — `--simulate-sip [--since YYYY-MM]`

Adds a historical simulation that answers "would the **suggested** SIP plan
have done better than the **current** one?". It invests *both* plans' monthly
amounts on the 1st of each month from `--since` (default: 24 months ago) to
today, buying units at the **real AMFI NAV** on each date, and values them at
the latest NAV. For each plan it reports a **fund-level** table (monthly amount,
installments, invested, value, gain, gain %) and portfolio totals with **XIRR**,
then a verdict on which plan led over the window. Installments before a fund's
inception are skipped and that fund is flagged as **partial history**; because
plans hold different funds with different inception dates, invested totals can
differ slightly — **XIRR is the apples-to-apples measure**. Results are printed
and written to a **SIP Simulation** sheet.

Reuses the codes/NAVs already resolved in the run, so it is cheap. These are
**SIP (cost-averaged) returns on a single historical path** — they understate
point-to-point CAGR and are not predictive. Longer windows that span a drawdown
(e.g. `--since 2021-12`) give the risk-aware plan a fairer test than a recent
bull-market year, where the higher-beta current mix tends to win a short sprint.

## Mode 2 — single template workbook (explicit targets)

For precise target-based rebalancing, generate and fill a template:

```bash
python3 scripts/rebalance.py --make-template portfolio.xlsx   # then fill it
python3 scripts/rebalance.py --input portfolio.xlsx --output report.xlsx
```

Sheets (only **Holdings** required): `Holdings` (Scheme Name, Scheme Code,
Category, Units, Invested Amount), `Transactions` (Date, Scheme Code, Cashflow
— negative = invested; drives XIRR), `Targets` (Category, Target %), `SIP Plan`
(Scheme Code, Scheme Name, Monthly Amount), `Candidates` (Category, Scheme Code,
Scheme Name). `Scheme Code` is the **AMFI code** (find via
`https://api.mfapi.in/mf/search?q=<name>`). This mode adds a target-vs-current
rebalance with ₹ deltas and forward SIP redirection toward under-weight
categories.

## Dependencies

Requires `numpy pandas openpyxl requests` (scipy optional). `pip install` if
missing. A full run makes many NAV fetches (holdings + Direct twins + peers);
results are cached per run, expect ~30–90s.

## Method notes (be able to explain these)

- **Risk metrics**: month-end NAV → monthly returns over the trailing 3Y.
  Sharpe = (annualised return − rf) / annualised vol. Sortino uses downside
  deviation below the monthly rf. Beta = cov(fund, benchmark)/var(benchmark) on
  aligned monthly returns.
- **CAGR**: point-to-point over trailing 3Y and 5Y; blank if history is short.
- **Grade (3-5Y evaluation)**: counts how many of {α3Y, α5Y, fund-vs-category-
  median-3Y} clear a ±1% band. A = 3 positives (or 2 with no negatives),
  B = net positive, D = net ≥2 negative, else C; NR when 3Y and 5Y are both
  missing. It evaluates a fund in absolute terms, so a lone fund in a category
  can still be graded a laggard — unlike within-category rank.
- **Risk-aware rebalancing** (revised SIP): on top of the weight-cap target and
  the composite score, the engine applies a soft multiplicative **risk tilt** in
  [0.60, 1.40] built from two already-computed, public risk factors — 3Y **beta**
  vs the benchmark (systematic risk) and trailing **volatility** as a percentile
  within the relevant pool (total risk). The tilt is applied twice: at the
  **category** level (value-weighted mean beta & vol-percentile per bucket →
  calmer buckets attract more of the pool) and at the **fund** level (per-fund
  beta & vol-percentile within its category → allocation weight = score × tilt).
  Missing metrics → neutral (1.0). **Grade-D** funds and TRIM funds are excluded
  from new money (a lone Grade-D fund included); freed money is recycled across
  funded funds so the monthly pool stays exactly invariant. Strength/bounds are
  the `RISK_TILT_*`/`TARGET_BETA` constants in `rebalance.py`.
- **Composite score** (for ranking funds & alternatives): percentile-weighted
  0.35·Sharpe + 0.25·Sortino + 0.20·(3Y CAGR) + 0.20·(5Y CAGR), ranked within
  the relevant pool (a sub-category, or the whole book).
- **XIRR** (Mode 2 / template with cashflows): Newton's method with a bisection
  fallback; terminal cashflow is today's value. Mode 1 reuses the broker's XIRR.

## Guardrails

- This is analysis, **not investment advice**. Say so. NAV/metrics are
  point-in-time estimates from public data; the user must verify before acting.
- Do not invent scheme codes, NAVs, or returns — always fetch/resolve. Report
  anything **unresolved** rather than guessing; a wrong code silently mis-prices
  a holding, so the NAV-vs-broker-value check is the safety net.
- All of the user's holdings may be **Regular** plans; the Direct twins carry a
  lower expense ratio. Surface the Regular→Direct switch — it's usually the
  easiest risk-free improvement — but note exit load / capital-gains tax on
  switching is outside this tool's scope.
