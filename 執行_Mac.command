#!/bin/bash
# 通用執行腳本（macOS）：打開資料夾裡的 main.py
# 只負責打開程式，不會安裝或下載任何東西。
# 新專案用法：和「安裝_Mac.command」一起放進專案資料夾，不需要改本檔任何內容。
cd "$(dirname "$0")"

deps_hash() {
    cat pyproject.toml uv.lock 2>/dev/null | shasum -a 256 | cut -d' ' -f1
}

if [ ! -x .venv/bin/python ] || [ "$(cat .venv/.deps_hash 2>/dev/null)" != "$(deps_hash)" ]; then
    echo "還沒有安裝（或套件清單有更新），請先雙擊「安裝_Mac.command」。"
    echo
    read -n 1 -s -r -p "按任意鍵關閉"
    echo
    exit 1
fi

if [ ! -f main.py ]; then
    echo "這個資料夾裡找不到 main.py。"
    echo
    read -n 1 -s -r -p "按任意鍵關閉"
    echo
    exit 1
fi

echo "正在打開程式，使用期間請不要關閉這個視窗。"
exec .venv/bin/python main.py
