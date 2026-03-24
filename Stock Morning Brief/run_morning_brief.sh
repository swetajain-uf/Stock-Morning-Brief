#!/usr/bin/env bash
# run_morning_brief.sh
# Wrapper used by cron / launchd / Task Scheduler to run the morning brief.
# Edit VENV_PATH and ANTHROPIC_API_KEY before first use.

# ── Configuration ──────────────────────────────────────────────────────────────
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_DIR="$(dirname "$SCRIPT_DIR")"
PYTHON="${SCRIPT_DIR}/venv/bin/python"          # adjust if using system python
MAIN="${SCRIPT_DIR}/scripts/stock_morning_brief.py"

# Set your Anthropic key here OR export it in your shell profile
export ANTHROPIC_API_KEY="${ANTHROPIC_API_KEY:-YOUR_KEY_HERE}"

# ── Run ────────────────────────────────────────────────────────────────────────
cd "$PROJECT_DIR"
"$PYTHON" "$MAIN" >> "${PROJECT_DIR}/logs/run.log" 2>&1
