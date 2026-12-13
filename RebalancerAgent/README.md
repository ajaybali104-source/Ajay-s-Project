# RebalancerAgent

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](../LICENSE)
[![Python](https://img.shields.io/badge/python-3.9%2B-blue.svg)](https://www.python.org/)

A Claude Code **agent** + **skill** that analyses and rebalances an Indian
mutual-fund portfolio from two broker Excel exports — using only free, public
AMFI NAV data (via `mfapi.in`). No brokerage login or API key required.

## What's here

```
RebalancerAgent/
├── agents/
│   └── portfolio-rebalancer.md          # the agent (run-only: drives the skill)
└── skills/
    └── portfolio-rebalancer/
        ├── SKILL.md                      # skill guidance + input schema
        └── scripts/
            ├── rebalance.py              # analysis engine
            └── ingest.py                 # broker-file adapter + AMFI resolver
```

## What it does

Given a **holdings export** and a **SIP order-book export** (as downloaded from
Groww / Coin / MF Central — no AMFI codes needed), it:

- resolves every fund name to its AMFI scheme code (cap-segment + NAV-anchored
  disambiguation, so it won't confuse e.g. *Mid Cap* with *Large & Mid Cap*);
- computes trailing **3Y/5Y CAGR** and risk metrics (**Sharpe, Sortino, beta**);
- **grades each holding A–D** on its absolute 3–5 year record vs the benchmark
  (alpha) and its category-peer median — flagging laggards even when a fund is
  the only one in its sub-category;
- flags **over-concentration** (sub-category > 25%, single fund > 10%);
- produces a **risk-aware revised SIP plan** that keeps the same monthly pool,
  tilts new money toward lower-beta/lower-vol funds, and cuts Grade-D laggards
  off from fresh money;
- ranks **alternatives** — Regular→Direct switches + curated peers.

## Install (Claude Code)

Copy the two folders into your Claude config directory so Claude Code discovers
them:

```bash
cp -r RebalancerAgent/agents/portfolio-rebalancer.md   ~/.claude/agents/
cp -r RebalancerAgent/skills/portfolio-rebalancer      ~/.claude/skills/
```

Python deps for the engine: `numpy pandas openpyxl requests` (`scipy` optional).

## Run it directly

```bash
python3 ~/.claude/skills/portfolio-rebalancer/scripts/rebalance.py \
  --holdings HOLDINGS.xls \
  --sip SIP_ORDERBOOK.xls \
  --output RebalanceReport.xlsx
```

Or ask Claude Code to use the **portfolio-rebalancer** agent; it will request
the two Excel files if you don't supply them.

## License

Released under the [MIT License](../LICENSE).

## Disclaimer

Analysis from public AMFI NAV data — **not investment advice**. NAVs and risk
metrics are point-in-time estimates; verify before acting. Regular→Direct
switches and fund exits can trigger exit load and capital-gains tax, which is
outside this tool's scope.
