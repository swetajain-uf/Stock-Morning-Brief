# Stock Morning Brief

A self-contained daily workflow that runs every morning, fetches stock data,
summarises news with AI, and appends results to a running Excel log.

---

## Prerequisites

| Requirement | Version |
|---|---|
| Python | 3.10 or later |
| pip | any recent version |
| Anthropic API key | https://console.anthropic.com |

---

## Step 1 — Unzip & Locate the Folder

```
stock-morning-brief/
├── SKILL.md
├── README.md
├── requirements.txt
├── run_morning_brief.sh    (Mac / Linux)
├── run_morning_brief.bat   (Windows)
├── scripts/
│   └── stock_morning_brief.py
├── data/
│   └── watchlist.csv
└── logs/
```

---

## Step 2 — Create a Python Virtual Environment

### Mac / Linux
```bash
cd stock-morning-brief
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

### Windows (PowerShell)
```powershell
cd stock-morning-brief
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

---

## Step 3 — Set Your Anthropic API Key

### Mac / Linux — add to ~/.zshrc or ~/.bashrc
```bash
export ANTHROPIC_API_KEY="sk-ant-..."
```
Then reload: `source ~/.zshrc`

### Windows — set as a system environment variable
```
Control Panel → System → Advanced System Settings
→ Environment Variables → New (User variables)
  Name:  ANTHROPIC_API_KEY
  Value: sk-ant-...
```

Alternatively, edit `run_morning_brief.sh` (or `.bat`) and paste your key
directly into the `ANTHROPIC_API_KEY=` line.

---

## Step 4 — Customise Your Watchlist

Edit `data/watchlist.csv`:

```csv
symbol,name,sector
AAPL,Apple Inc,Technology
MSFT,Microsoft Corp,Technology
NVDA,NVIDIA Corp,Technology
AMZN,Amazon.com Inc,Consumer Discretionary
```

**Tips:**
- International stocks: add exchange suffix — `RELIANCE.NS` (NSE India), `VOD.L` (London)
- ETFs are supported: `SPY`, `QQQ`, `GLD`
- Indices: `^GSPC` (S&P 500), `^DJI` (Dow)

---

## Step 5 — Test Run

```bash
# Mac/Linux (with venv active)
python scripts/stock_morning_brief.py

# Windows
.\venv\Scripts\python.exe scripts\stock_morning_brief.py
```

Check the output:
- Console should show each ticker being fetched
- `data/stock_morning_brief.xlsx` should be created
- `logs/run.log` should show a clean run

---

## Step 6 — Schedule to Run Every Morning

### Mac / Linux — cron

Open crontab:
```bash
crontab -e
```

Add a line to run at 7:30 AM every weekday:
```
30 7 * * 1-5 /full/path/to/stock-morning-brief/run_morning_brief.sh
```

**Important:** Edit `run_morning_brief.sh` first — set the correct `PYTHON` path:
```bash
# Find your venv python path
which python   # (with venv active)
# → /Users/you/stock-morning-brief/venv/bin/python
```

### Mac — launchd (alternative, more reliable than cron)

Create `~/Library/LaunchAgents/com.stockbrief.daily.plist`:

```xml
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN"
  "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key>
  <string>com.stockbrief.daily</string>
  <key>ProgramArguments</key>
  <array>
    <string>/full/path/to/stock-morning-brief/run_morning_brief.sh</string>
  </array>
  <key>StartCalendarInterval</key>
  <dict>
    <key>Hour</key>   <integer>7</integer>
    <key>Minute</key> <integer>30</integer>
    <key>Weekday</key><integer>1</integer>
  </dict>
  <!-- repeat the StartCalendarInterval block for days 2-5 -->
  <key>StandardOutPath</key>
  <string>/full/path/to/stock-morning-brief/logs/launchd.log</string>
  <key>StandardErrorPath</key>
  <string>/full/path/to/stock-morning-brief/logs/launchd_err.log</string>
</dict>
</plist>
```

Load it:
```bash
launchctl load ~/Library/LaunchAgents/com.stockbrief.daily.plist
```

### Windows — Task Scheduler

1. Open **Task Scheduler** (search in Start menu)
2. Click **Create Basic Task**
3. Name: `Stock Morning Brief`
4. Trigger: **Daily**, set time to `7:30 AM`, recur every `1` day
5. Action: **Start a program**
   - Program: `C:\full\path\to\stock-morning-brief\run_morning_brief.bat`
   - Start in: `C:\full\path\to\stock-morning-brief\`
6. Finish → then open the task properties:
   - Under **Settings**: check "Run task as soon as possible after a scheduled start is missed"
   - Under **Conditions**: uncheck "Start the task only if the computer is on AC power" (for laptops)
7. Edit `run_morning_brief.bat` — set `ANTHROPIC_API_KEY=sk-ant-...`

To run only on weekdays, after creating the task:
- Open the task → Triggers tab → Edit trigger
- Check **"On a schedule"** → Daily → then in Advanced, set the days manually
  (Task Scheduler doesn't have a native Mon–Fri option; you can instead create
  5 separate triggers, one per weekday)

---

## Excel Output

The file `data/stock_morning_brief.xlsx` grows one row per stock per day.

| Column | Example |
|---|---|
| Date | 2026-03-24 |
| Symbol | AAPL |
| Name | Apple Inc |
| Sector | Technology |
| Close ($) | $172.45 |
| Volume | 58,234,100 |
| Chg % | +0.82% (green) / -1.2% (red) |
| News Summary | Bullish — strong iPhone upgrade cycle and AI chip demand lift outlook |

- The header row is frozen (row 1 always visible)
- Alternating row shading for readability
- New data is always appended; historical data is never overwritten

---

## Troubleshooting

| Problem | Fix |
|---|---|
| `yfinance` returns 0 for a ticker | Check the symbol — international tickers need suffix, e.g. `RELIANCE.NS` |
| `ANTHROPIC_API_KEY not set` in logs | Set the env var or paste key into the wrapper script |
| Excel file locked / won't save | Close `stock_morning_brief.xlsx` in Excel before the script runs |
| Cron not running | Check `logs/run.log`; ensure `run_morning_brief.sh` is executable: `chmod +x run_morning_brief.sh` |
| Module not found | Make sure venv is active or `PYTHON` in the wrapper points to the venv python |

---

## Updating the Watchlist

Simply edit `data/watchlist.csv` — add or remove rows at any time.
Changes take effect on the next run. Historical Excel rows are unaffected.

---

## Cost Estimate (Anthropic API)

Each run calls Claude once per symbol (~120 tokens in, ~50 tokens out).
For 10 symbols: ~1,700 tokens ≈ **< $0.01 per day** on Sonnet.
