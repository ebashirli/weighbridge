@echo off
cd /d "%~dp0"
uv run merge %*
if errorlevel 1 pause
