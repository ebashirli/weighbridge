@echo off
cd /d "%~dp0"
uv run read %*
echo.
pause
