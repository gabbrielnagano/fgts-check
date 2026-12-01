@echo off
chcp 65001 >nul
cd /d "%~dp0"
python fgts_automacao.py
echo.
pause
