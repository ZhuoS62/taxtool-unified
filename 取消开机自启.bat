@echo off
chcp 65001 1>nul
schtasks /Delete /TN "袋鼠报税监听" /F
if errorlevel 1 (echo [提示] 没有找到已注册的任务，可能本来就没注册过。) else (echo 已取消开机自启。)
pause
