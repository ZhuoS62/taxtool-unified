@echo off
chcp 65001 >nul
cd /d "%~dp0"
python report_tax.py
echo.
pause
