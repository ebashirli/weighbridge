@echo off
cd /d "%~dp0"
uv run split %*
echo.
pause
