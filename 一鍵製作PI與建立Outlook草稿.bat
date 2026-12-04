@echo off
chcp 65001 >nul
set PYTHONUTF8=1
cd /d "%~dp0"
uv run python pi_auto_generator.py --interactive
echo.
pause
