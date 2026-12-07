#!/bin/bash
# 中文註解：使用 Bash 啟動新生兒死亡率管理系統。
set -e
# 中文註解：取得此啟動檔所在資料夾，確保從任何位置執行都能找到專案。
cd "$(dirname "$0")"
# 中文註解：確認 Mac 已安裝 Python 3。
if ! command -v python3 >/dev/null 2>&1; then
  echo "找不到 Python 3，請先從 https://www.python.org/downloads/macos/ 安裝。"
  read -r -p "按 Enter 結束..."
  exit 1
fi
# 中文註解：第一次執行時建立專案專用的 Python 虛擬環境。
if [ ! -d ".venv" ]; then
  echo "正在建立 Python 虛擬環境..."
  python3 -m venv .venv
fi
# 中文註解：啟用專案專用的虛擬環境。
source .venv/bin/activate
# 中文註解：安裝或更新專案所需套件。
echo "正在檢查並安裝必要套件..."
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
# 中文註解：顯示網站網址並嘗試自動開啟預設瀏覽器。
echo "系統啟動中，網址：http://127.0.0.1:5000"
open "http://127.0.0.1:5000" >/dev/null 2>&1 || true
# 中文註解：啟動 Flask 網站；關閉此終端機或按 Control+C 可停止網站。
python app.py
