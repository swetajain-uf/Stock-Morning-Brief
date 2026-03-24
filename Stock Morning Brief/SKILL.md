---
name: stock-morning-brief
description: >
  Scheduled daily workflow skill. Run every morning to: read stock symbols
  from data/watchlist.csv, fetch closing price and volume from yfinance,
  summarise recent market-moving news via Claude API (buy/sell/hold bias),
  and append all results to a running Excel log at data/stock_morning_brief.xlsx.
  Triggers on: 'run morning brief', 'update stock log', 'fetch watchlist prices',
  'daily stock report', 'stock morning brief'.
---

# Stock Morning Brief Skill

## Purpose
Automates a daily stock monitoring workflow:
1. Read ticker symbols from `data/watchlist.csv`
2. Fetch closing price, volume, and headlines via **yfinance** (no API key needed)
3. Summarise news with a buy/sell/hold bias via **Claude API**
4. Append a formatted row per stock to `data/stock_morning_brief.xlsx`

## File Layout
```
stock-morning-brief/
├── SKILL.md                       ← this file
├── README.md                      ← setup & deploy instructions
├── requirements.txt               ← pip dependencies
├── run_morning_brief.sh           ← cron/launchd wrapper (Mac/Linux)
├── run_morning_brief.bat          ← Task Scheduler wrapper (Windows)
├── scripts/
│   └── stock_morning_brief.py    ← main runner
├── data/
│   ├── watchlist.csv             ← YOUR stock symbols go here
│   └── stock_morning_brief.xlsx  ← auto-created / appended each run
└── logs/
    └── run.log                   ← auto-created run log
```

## Watchlist Format (`data/watchlist.csv`)
```csv
symbol,name,sector
AAPL,Apple Inc,Technology
MSFT,Microsoft Corp,Technology
```
- `symbol` (required): Yahoo Finance ticker, e.g. `AAPL`, `RELIANCE.NS`, `VOD.L`
- `name` (optional): company display name
- `sector` (optional): sector label

## Excel Output Columns
| Column | Description |
|---|---|
| Date | ISO date of the run |
| Symbol | Ticker |
| Name | Company name from watchlist |
| Sector | Sector from watchlist |
| Close ($) | Previous closing price |
| Volume | Daily trading volume |
| Chg % | % change (green = positive, red = negative) |
| News Summary | ≤30-word AI summary with Bullish/Bearish/Neutral bias |

## Environment Variables
| Variable | Required | Description |
|---|---|---|
| `ANTHROPIC_API_KEY` | Yes | Your Anthropic API key for news summaries |

## Invocation
```bash
python scripts/stock_morning_brief.py
```

## Scheduling
See `README.md` for cron (Mac/Linux) and Task Scheduler (Windows) setup.
