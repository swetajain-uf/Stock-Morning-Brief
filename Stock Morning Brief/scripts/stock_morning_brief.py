#!/usr/bin/env python3
"""
stock_morning_brief.py
----------------------
Daily morning brief: reads watchlist.csv, fetches price/volume from yfinance,
summarizes news via Claude API, and appends to a running Excel log.

Run manually:  python scripts/stock_morning_brief.py
Scheduled:     see cron / Task Scheduler instructions in README.md
"""

import os
import sys
import csv
import json
import logging
import requests
from datetime import datetime, date
from pathlib import Path

import yfinance as yf
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Paths ──────────────────────────────────────────────────────────────────────
BASE_DIR    = Path(__file__).resolve().parent.parent
DATA_DIR    = BASE_DIR / "data"
LOG_DIR     = BASE_DIR / "logs"
WATCHLIST   = DATA_DIR / "watchlist.csv"
EXCEL_LOG   = DATA_DIR / "stock_morning_brief.xlsx"
RUN_LOG     = LOG_DIR  / "run.log"

# ── Logging ────────────────────────────────────────────────────────────────────
LOG_DIR.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    handlers=[
        logging.FileHandler(RUN_LOG),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)

# ── Config ─────────────────────────────────────────────────────────────────────
ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "")
CLAUDE_MODEL      = "claude-sonnet-4-20250514"
MAX_NEWS_ITEMS    = 6          # headlines passed to Claude
TODAY             = date.today().isoformat()


# ══════════════════════════════════════════════════════════════════════════════
# 1. READ WATCHLIST
# ══════════════════════════════════════════════════════════════════════════════
def read_watchlist() -> list[dict]:
    if not WATCHLIST.exists():
        log.error(f"Watchlist not found: {WATCHLIST}")
        sys.exit(1)
    rows = []
    with open(WATCHLIST, newline="") as f:
        for r in csv.DictReader(f):
            sym = r.get("symbol", "").strip().upper()
            if sym:
                rows.append({"symbol": sym, "name": r.get("name",""), "sector": r.get("sector","")})
    log.info(f"Loaded {len(rows)} symbols from watchlist")
    return rows


# ══════════════════════════════════════════════════════════════════════════════
# 2. FETCH PRICE, VOLUME & NEWS via yfinance
# ══════════════════════════════════════════════════════════════════════════════
def fetch_stock_data(symbol: str) -> dict:
    try:
        t = yf.Ticker(symbol)
        info = t.info or {}

        # Price / volume
        close  = info.get("previousClose") or info.get("regularMarketPreviousClose") or 0
        volume = info.get("volume") or info.get("regularMarketVolume") or 0
        prev   = info.get("previousClose") or close
        chg_pct = ((close - prev) / prev * 100) if prev else 0

        # Fallback: pull from history if info is sparse
        if not close:
            hist = t.history(period="2d")
            if not hist.empty:
                close  = round(float(hist["Close"].iloc[-1]), 2)
                volume = int(hist["Volume"].iloc[-1])

        # News headlines
        raw_news = t.news or []
        headlines = []
        for n in raw_news[:MAX_NEWS_ITEMS]:
            title = (n.get("content", {}).get("title") or
                     n.get("title") or "")
            if title:
                headlines.append(title)

        return {
            "symbol":    symbol,
            "close":     round(float(close), 2),
            "volume":    int(volume),
            "chg_pct":   round(chg_pct, 2),
            "headlines": headlines,
        }
    except Exception as e:
        log.warning(f"  {symbol}: yfinance error — {e}")
        return {"symbol": symbol, "close": 0, "volume": 0, "chg_pct": 0, "headlines": []}


# ══════════════════════════════════════════════════════════════════════════════
# 3. SUMMARISE NEWS via Claude API
# ══════════════════════════════════════════════════════════════════════════════
def summarise_news(symbol: str, name: str, headlines: list[str]) -> str:
    if not ANTHROPIC_API_KEY:
        log.warning("ANTHROPIC_API_KEY not set — skipping AI summary")
        return "; ".join(headlines[:3]) if headlines else "No news available"

    if not headlines:
        return "No recent news"

    prompt = (
        f"Stock: {symbol} ({name})\n"
        f"Recent headlines:\n" +
        "\n".join(f"- {h}" for h in headlines) +
        "\n\nWrite a single concise sentence (≤30 words) summarising the market-moving "
        "implications of these headlines. Include a bias: Bullish / Bearish / Neutral."
    )

    try:
        resp = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={
                "x-api-key": ANTHROPIC_API_KEY,
                "anthropic-version": "2023-06-01",
                "content-type": "application/json",
            },
            json={
                "model": CLAUDE_MODEL,
                "max_tokens": 120,
                "messages": [{"role": "user", "content": prompt}],
            },
            timeout=30,
        )
        resp.raise_for_status()
        data = resp.json()
        return data["content"][0]["text"].strip()
    except Exception as e:
        log.warning(f"  {symbol}: Claude API error — {e}")
        return "; ".join(headlines[:2]) if headlines else "No news"


# ══════════════════════════════════════════════════════════════════════════════
# 4. WRITE / APPEND TO EXCEL
# ══════════════════════════════════════════════════════════════════════════════
HEADER = ["Date", "Symbol", "Name", "Sector", "Close ($)", "Volume", "Chg %", "News Summary"]

# Styles
HDR_FILL   = PatternFill("solid", start_color="1F3864")   # dark navy
HDR_FONT   = Font(bold=True, color="FFFFFF", name="Arial", size=10)
ALT_FILL   = PatternFill("solid", start_color="EAF0FB")   # light blue
REG_FONT   = Font(name="Arial", size=10)
CENTER     = Alignment(horizontal="center", vertical="center")
LEFT       = Alignment(horizontal="left",   vertical="center", wrap_text=True)
THIN       = Border(
    left=Side(style="thin", color="D0D0D0"),
    right=Side(style="thin", color="D0D0D0"),
    top=Side(style="thin", color="D0D0D0"),
    bottom=Side(style="thin", color="D0D0D0"),
)
COL_WIDTHS = [12, 10, 22, 24, 12, 16, 10, 70]


def _ensure_workbook() -> openpyxl.Workbook:
    if EXCEL_LOG.exists():
        wb = openpyxl.load_workbook(EXCEL_LOG)
        if "Daily Log" not in wb.sheetnames:
            ws = wb.create_sheet("Daily Log", 0)
            _write_header(ws)
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Daily Log"
        _write_header(ws)
    return wb


def _write_header(ws):
    ws.append(HEADER)
    ws.row_dimensions[1].height = 20
    for c, (val, w) in enumerate(zip(HEADER, COL_WIDTHS), start=1):
        cell = ws.cell(row=1, column=c)
        cell.font      = HDR_FONT
        cell.fill      = HDR_FILL
        cell.alignment = CENTER
        cell.border    = THIN
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "A2"


def append_rows(records: list[dict], watchlist_map: dict):
    wb = _ensure_workbook()
    ws = wb["Daily Log"]
    next_row = ws.max_row + 1

    for i, r in enumerate(records):
        meta = watchlist_map.get(r["symbol"], {})
        row_data = [
            TODAY,
            r["symbol"],
            meta.get("name", ""),
            meta.get("sector", ""),
            r["close"],
            r["volume"],
            r["chg_pct"] / 100,   # stored as decimal, formatted as %
            r.get("summary", ""),
        ]
        ws.append(row_data)
        row_idx = next_row + i
        use_alt = (i % 2 == 0)

        for c, val in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=c)
            cell.border = THIN
            cell.font   = REG_FONT
            if use_alt:
                cell.fill = ALT_FILL

            # Column-specific formatting
            if c == 1:   # Date
                cell.alignment = CENTER
            elif c in (5,):  # Close price
                cell.number_format = '$#,##0.00'
                cell.alignment = CENTER
            elif c == 6:  # Volume
                cell.number_format = '#,##0'
                cell.alignment = CENTER
            elif c == 7:  # Chg %
                cell.number_format = '0.00%'
                cell.alignment = CENTER
                if isinstance(val, (int, float)):
                    cell.font = Font(
                        name="Arial", size=10,
                        color="006400" if val >= 0 else "8B0000"
                    )
            else:
                cell.alignment = LEFT

        ws.row_dimensions[row_idx].height = 30

    wb.save(EXCEL_LOG)
    log.info(f"Saved {len(records)} rows → {EXCEL_LOG}")


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════
def main():
    log.info(f"{'='*60}")
    log.info(f"Stock Morning Brief  —  {TODAY}")
    log.info(f"{'='*60}")

    watchlist = read_watchlist()
    watchlist_map = {r["symbol"]: r for r in watchlist}

    results = []
    for entry in watchlist:
        sym = entry["symbol"]
        log.info(f"  Fetching {sym} …")
        data = fetch_stock_data(sym)
        log.info(f"    Close=${data['close']}  Vol={data['volume']:,}  Headlines={len(data['headlines'])}")

        log.info(f"    Summarising news …")
        data["summary"] = summarise_news(sym, entry["name"], data["headlines"])
        log.info(f"    → {data['summary'][:80]}")

        results.append(data)

    append_rows(results, watchlist_map)
    log.info("Done ✓")


if __name__ == "__main__":
    main()
