@echo off
chcp 65001 >nul
title Excel数据批量复制工具

echo ========================================
echo Excel数据批量复制工具 - 启动脚本
echo ========================================
echo.

:: 检查虚拟环境是否存在
if not exist ".venv" (
    echo 错误：虚拟环境不存在！
    echo.
    echo 解决方案：
    echo 1. 运行 install.bat 进行安装
    echo 2. 或者手动创建虚拟环境：python -m venv .venv
    echo.
    pause
    exit /b 1
)

:: 检查主程序文件是否存在
if not exist "excel_copy_tool.py" (
    echo 错误：主程序文件不存在！
    echo.
    echo 请确保在正确的目录中运行此脚本
    echo 当前目录：%CD%
    echo.
    pause
    exit /b 1
)

:: 检查依赖包是否已安装
echo 正在检查依赖包...
call .venv\Scripts\activate.bat
python -c "import openpyxl, tkinter" >nul 2>&1
if %errorlevel% neq 0 (
    echo 警告：部分依赖包未安装，正在尝试安装...
    pip install -r requirements.txt
    if %errorlevel% neq 0 (
        echo 错误：依赖包安装失败！
        echo 请手动运行：pip install -r requirements.txt
        echo.
        pause
        exit /b 1
    )
)

:: 激活虚拟环境
echo 正在激活虚拟环境...
call .venv\Scripts\activate.bat
if %errorlevel% neq 0 (
    echo 错误：激活虚拟环境失败！
    echo.
    pause
    exit /b 1
)

echo 环境检查完成！
echo.

:: 启动程序
echo 正在启动Excel数据批量复制工具...
echo 如果程序启动失败，请检查：
echo 1. Python版本是否为3.7+
echo 2. 所有依赖包是否正确安装
echo 3. 文件权限是否足够
echo.

python excel_copy_tool.py

:: 程序结束后处理
echo.
if %errorlevel% equ 0 (
    echo 程序正常退出
) else (
    echo 程序异常退出，错误代码：%errorlevel%
    echo 请查看错误信息或联系技术支持
)
echo.
pause
