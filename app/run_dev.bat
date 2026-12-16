@echo off
cd /d "%~dp0"
uv run --with asyncua --with aiohttp --with openpyxl python ct_monitor.py %*
pause
