@echo off
chcp 65001 1>nul
cd /d "%~dp0"
set TASK=袋鼠报税监听
set EXE=%~dp0袋鼠报税-监听.exe
if not exist "%EXE%" (echo [ERROR] 找不到 袋鼠报税-监听.exe，请把它和本文件放同一个文件夹 & pause & exit /b 1)
echo 正在注册登录时自动启动...
schtasks /Create /TN "%TASK%" /TR "\"%EXE%\"" /SC ONLOGON /RL LIMITED /F
if errorlevel 1 (
    echo.
    echo [失败] 注册没成功。请右键本文件 -^> 以管理员身份运行 再试一次。
    echo 也可以改用「启动监听.bat」手动启动（每次开机点一次）。
) else (
    echo.
    echo 已注册：下次登录 Windows 时会自动开始监听。
    echo 想立刻开始，双击一次「启动监听.bat」；想取消自启，双击「取消开机自启.bat」。
)
pause
