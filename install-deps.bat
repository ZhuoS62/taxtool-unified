@echo off
rem ============================================================
rem  Install Python dependencies for Card-Audit Sync
rem  (openpyxl + requests). Safe to re-run: already-installed
rem  dependencies are detected and skipped.
rem ============================================================
cd /d %~dp0

set PYCMD=
where py >nul 2>nul && set PYCMD=py
if not defined PYCMD where python >nul 2>nul && set PYCMD=python
if defined PYCMD goto found

echo [ERROR] Python not found.
echo         Install Python 3 from python.org and CHECK "Add python.exe to PATH".
pause
exit /b 1

:found
echo Checking dependencies...
%PYCMD% -c "import openpyxl, requests" >nul 2>nul
if not errorlevel 1 goto ready

echo Installing openpyxl and requests (needs internet)...
%PYCMD% -m pip install openpyxl requests
%PYCMD% -c "import openpyxl, requests" >nul 2>nul
if not errorlevel 1 goto ready

echo [ERROR] Install failed. Check the pip messages above
echo         (network or proxy issue?), then re-run this file.
pause
exit /b 1

:ready
echo Dependencies are OK. Now double-click start.bat
pause
exit /b 0
