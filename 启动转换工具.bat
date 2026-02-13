@echo off
chcp 65001 >nul
title PDF/Word 文件转换工具
echo.
echo ========================================
echo     PDF/Word 文件转换工具
echo ========================================
echo.
echo 正在启动应用程用...
echo.

REM 切换到脚本所在目录
cd /d "%~dp0"

REM 检查Python是否安装
python --version >nul 2>&1
if errorlevel 1 (
    echo [错误] 未检测到Python，请先安装Python 3.8+
    echo 下载地址: https://www.python.org/downloads/
    echo.
    pause
    exit /b 1
)

REM 检查依赖是否安装
pip show PyQt6 >nul 2>&1
if errorlevel 1 (
    echo [提示] 正在安装依赖包...
    pip install -r requirements.txt
    if errorlevel 1 (
        echo [错误] 依赖安装失败，请手动运行: pip install -r requirements.txt
        pause
        exit /b 1
    )
)

REM 启动主程序
python main.py

if errorlevel 1 (
    echo.
    echo [错误] 程序运行出错
    pause
)
