#!/bin/bash

echo ""
echo "========================================"
echo "  wrod - 学术论文智能排版工具"
echo "  正在启动图形界面..."
echo "========================================"
echo ""

# 检查 Python
if ! command -v python3 &> /dev/null; then
    echo "[错误] 未检测到 Python3，请先安装"
    echo "macOS: brew install python3"
    echo "Linux: sudo apt install python3"
    exit 1
fi

# 检查 Tkinter
echo "[检查] 验证 Tkinter..."
python3 -c "import tkinter" &> /dev/null
if [ $? -ne 0 ]; then
    echo "[提示] 未安装 Tkinter"
    echo ""
    if [[ "$OSTYPE" == "darwin"* ]]; then
        echo "macOS 用户：Tkinter 通常已预装，如未安装请运行:"
        echo "  brew install python-tk"
    else
        echo "Linux 用户请运行:"
        echo "  sudo apt install python3-tk"
    fi
    echo ""
    exit 1
fi

# 检查依赖
echo "[检查] 验证依赖包..."
python3 -c "import docx" &> /dev/null
if [ $? -ne 0 ]; then
    echo "[安装] 正在安装依赖包..."
    pip3 install -r requirements.txt
fi

echo "[启动] 打开图形界面..."
echo ""

# 启动 GUI
python3 gui.py
