@echo off
chcp 65001 >nul
title wrod - 学术论文智能排版工具

echo.
echo ========================================
echo   wrod - 学术论文智能排版工具
echo   正在启动图形界面...
echo ========================================
echo.

REM 检查 Python 是否安装
python --version >nul 2>&1
if errorlevel 1 (
    echo [错误] 未检测到 Python，请先安装 Python 3.8+
    echo.
    echo 下载地址：https://www.python.org/downloads/
    echo 安装时请勾选 "Add Python to PATH"
    echo.
    pause
    exit /b 1
)

REM 检查依赖是否安装
echo [检查] 验证依赖包...
python -c "import docx" >nul 2>&1
if errorlevel 1 (
    echo [安装] 正在安装依赖包...
    pip install -r requirements.txt
    if errorlevel 1 (
        echo [错误] 依赖安装失败
        pause
        exit /b 1
    )
)

echo [启动] 打开图形界面...
echo.

REM 启动 GUI
python gui.py

if errorlevel 1 (
    echo.
    echo [错误] 程序运行出错
    pause
)
