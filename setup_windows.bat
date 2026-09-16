@echo off
chcp 65001 1>nul
cd /d "%~dp0"
echo ============================================
echo   袋鼠报税-小卓版 - 环境配置向导
echo ============================================
echo.

:: ---- Python ----
echo [1/2] 检查 Python...
python --version 1>nul 2>nul
if errorlevel 1 (
    echo   Python 未安装，正在下载...
    curl -o "%TEMP%\python-installer.exe" "https://www.python.org/ftp/python/3.12.8/python-3.12.8-amd64.exe"
    echo   请在弹出的安装窗口中勾选 "Add Python to PATH"，然后点击 Install
    start /wait "" "%TEMP%\python-installer.exe"
    del "%TEMP%\python-installer.exe"
    echo   安装完成，请重新打开此脚本
    pause
    exit /b 0
)
echo   Python 已就绪

:: ---- Tesseract (可选,打包不再需要) ----
echo [2/2] 本机 OCR 不再需要打包：识别走腾讯云，包里只留程序本体。
echo       只有旧版式截图(日期行没有餘額栏)才需要本机 tesseract，
echo       那类图交给装了 tesseract 的开发机处理即可。

:done
)

:: Check if installer exists
if exist "tesseract-ocr-w64-setup.exe" (
    echo   正在安装 Tesseract...
    echo   请勾选 Chinese Simplified 和 Chinese Traditional 语言包
    start /wait "" "tesseract-ocr-w64-setup.exe"
    if exist "C:\Program Files\Tesseract-OCR\tesseract.exe" (
        xcopy "C:\Program Files\Tesseract-OCR" "Tesseract-OCR" /E /I /Q
        echo   Tesseract 安装完成
    )
    goto :done
)

echo   未找到 Tesseract，请手动安装:
echo   https://github.com/UB-Mannheim/tesseract/releases
echo   安装后执行:
echo   xcopy "C:\Program Files\Tesseract-OCR" "Tesseract-OCR" /E /I

:done
echo.
echo ============================================
echo   环境就绪！双击 build_windows.bat 开始打包
echo ============================================
pause
