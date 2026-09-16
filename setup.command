#!/bin/bash
# 一鍵安裝依賴 (新 Mac 第一次使用前雙擊執行)
# 會自動: 1) 裝 Homebrew  2) 裝 tesseract+語言包  3) 裝 Python 庫  4) 給 run.command 加執行權限
set -e
cd "$(dirname "$0")"

echo "=========================================="
echo "  袋鼠報稅 - 環境安裝腳本"
echo "=========================================="

# ---------- 1) Homebrew ----------
if ! command -v brew >/dev/null 2>&1; then
    echo ""
    echo "[1/4] 未檢測到 Homebrew,開始安裝 (需要輸入開機密碼)..."
    /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
else
    echo ""
    echo "[1/4] Homebrew 已安裝,跳過。"
fi

# 把 brew 加進當前 shell 的 PATH (Apple Silicon 裝在 /opt/homebrew, Intel 在 /usr/local)
if [ -x /opt/homebrew/bin/brew ]; then
    eval "$(/opt/homebrew/bin/brew shellenv)"
elif [ -x /usr/local/bin/brew ]; then
    eval "$(/usr/local/bin/brew shellenv)"
fi

# ---------- 2) Tesseract + 語言包 ----------
echo ""
echo "[2/4] 安裝 OCR 引擎與中文語言包 (tesseract / tesseract-lang)..."
brew install tesseract tesseract-lang

# ---------- 3) Python 庫 ----------
echo ""
echo "[3/4] 安裝 Python 庫 (pytesseract / pillow / openpyxl)..."
pip3 install --break-system-packages pytesseract pillow openpyxl 2>/dev/null \
    || pip3 install pytesseract pillow openpyxl

# ---------- 4) 給 run.command 加執行權限 ----------
echo ""
echo "[4/4] 給 run.command 加執行權限..."
if [ -f run.command ]; then
    chmod +x run.command
    echo "  完成: run.command 現在可雙擊執行。"
else
    echo "  [警告] 同目錄找不到 run.command,請確認檔案是否複製過來。"
fi

echo ""
echo "=========================================="
echo "  全部完成! 之後雙擊 run.command 即可使用。"
echo "=========================================="
echo ""
read -n 1 -s -r -p "按任意鍵關閉..."
