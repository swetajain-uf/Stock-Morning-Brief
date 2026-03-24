@echo off
REM run_morning_brief.bat
REM Used by Windows Task Scheduler to run the morning brief.
REM Edit ANTHROPIC_API_KEY before first use.

SET SCRIPT_DIR=%~dp0
SET PYTHON=%SCRIPT_DIR%venv\Scripts\python.exe
SET MAIN=%SCRIPT_DIR%scripts\stock_morning_brief.py

REM Set your Anthropic API key
SET ANTHROPIC_API_KEY=YOUR_KEY_HERE

cd /d "%SCRIPT_DIR%"
"%PYTHON%" "%MAIN%" >> "%SCRIPT_DIR%logs\run.log" 2>&1
