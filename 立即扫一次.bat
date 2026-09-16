@echo off
chcp 65001 1>nul
cd /d "%~dp0"
echo 只掃一輪，跑完就結束（不會常駐）。
echo.
if exist "袋鼠报税-监听.exe" (
    "袋鼠报税-监听.exe" --once
) else (
    python watch_folder.py --once
)
pause
