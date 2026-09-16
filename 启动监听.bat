@echo off
chcp 65001 1>nul
cd /d "%~dp0"
echo 監聽器會持續跑：財務把截圖丟進「收件」，出表就在「出表」夾。
echo 關掉這個視窗就等於停止監聽。
echo.
if exist "袋鼠报税-监听.exe" (
    "袋鼠报税-监听.exe"
) else (
    python watch_folder.py
)
pause
