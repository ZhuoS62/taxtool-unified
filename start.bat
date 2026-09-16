@echo off
rem ============================================================
rem  Card-Audit Sync - one-click launcher (local only: 127.0.0.1)
rem  Double-click: starts the server if needed, then opens browser.
rem  To stop: close the minimized "CardSync Server" window.
rem ============================================================
cd /d %~dp0
set PYTHONIOENCODING=utf-8
set URL=http://127.0.0.1:4173/

rem Prefer official launcher (avoids the fake Microsoft Store python alias)
set PYCMD=
where py >nul 2>nul && set PYCMD=py
if not defined PYCMD where python >nul 2>nul && set PYCMD=python
if defined PYCMD goto pyok
echo [ERROR] Python not found.
echo         Install Python 3 from python.org and CHECK "Add python.exe to PATH".
pause
exit /b 1

:pyok
netstat -ano | findstr "127.0.0.1:4173" | findstr LISTENING >nul
if not errorlevel 1 goto alive

echo Starting local server...
start "CardSync Server" /min %PYCMD% app_server.py

set n=0
:wait
timeout /t 1 /nobreak >nul
set /a n+=1
netstat -ano | findstr "127.0.0.1:4173" | findstr LISTENING >nul && goto ready
if %n% lss 15 goto wait
echo [ERROR] Server did not start within 15s.
echo         Open the minimized "CardSync Server" window and check the error text.
pause
exit /b 1

:ready
echo Server is up: %URL%
start "" %URL%
exit /b 0

:alive
echo Server already running. Opening browser...
start "" %URL%
exit /b 0
