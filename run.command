#!/bin/bash
# 雙擊執行: 切到本資料夾後執行 Python 腳本
cd "$(dirname "$0")"
python3 report_tax.py
echo ""
read -n 1 -s -r -p "按任意鍵關閉..."
