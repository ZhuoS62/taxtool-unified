@echo off
set PYCMD=python
python --version 2>nul || set PYCMD=py
chcp 65001 1>nul
cd /d "%~dp0"

echo [1/3] Creating virtual env...
if exist build_env rmdir /s /q build_env
%PYCMD% -m venv build_env
call build_env\Scripts\activate.bat

echo [2/3] Installing dependencies...
pip install pytesseract pillow openpyxl pyinstaller -q
if errorlevel 1 (
    echo [FAIL] pip install error
    pause
    exit /b 1
)

echo [3/3] Building exe...
%PYCMD% generate_spec.py
if errorlevel 1 (
    echo [FAIL] spec generation error
    pause
    exit /b 1
)
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
pyinstaller --clean --noconfirm "袋鼠报税.spec"
if errorlevel 1 (
    echo [FAIL] PyInstaller error (GUI)
    pause
    exit /b 1
)

echo [3/4] Building watcher exe...
pyinstaller --clean --noconfirm "袋鼠报税-监听.spec"
if errorlevel 1 (
    echo [FAIL] PyInstaller error (watcher)
    pause
    exit /b 1
)

echo [4/4] Copying watcher into the app folder...
xcopy "dist\袋鼠报税-监听\*" "dist\袋鼠报税-小卓版\" /E /I /Y /Q
rmdir /s /q "dist\袋鼠报税-监听"

echo.
echo ============================================
echo   DONE! dist\袋鼠报税-小卓版\  (内含 袋鼠报税-小卓版.exe 与 袋鼠报税-监听.exe)
echo   Copy the entire dist\袋鼠报税-小卓版 folder
echo ============================================
pause
