@echo off
chcp 65001 >nul
title Excel数据批量复制工具 - 一键安装

echo ========================================
echo Excel数据批量复制工具 - 一键安装
echo ========================================
echo.
echo 本脚本将自动完成以下操作：
echo 1. 检查系统环境
echo 2. 安装Python依赖
echo 3. 创建虚拟环境
echo 4. 安装必要组件
echo 5. 创建桌面快捷方式
echo 6. 启动程序
echo.

:: 检查是否以管理员身份运行
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo 警告：建议以管理员身份运行此脚本以获得最佳安装体验
    echo 请右键点击此脚本，选择"以管理员身份运行"
    echo.
    pause
)

:: 检查Python环境
echo [步骤1/6] 检查Python环境...
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo 错误：未检测到Python环境！
    echo.
    echo 解决方案：
    echo 1. 下载并安装Python 3.7+：https://www.python.org/downloads/
    echo 2. 安装时勾选"Add Python to PATH"
    echo 3. 重新运行此脚本
    echo.
    pause
    exit /b 1
)

for /f "tokens=2" %%i in ('python --version 2^>^&1') do set "PYTHON_VERSION=%%i"
echo Python版本：%PYTHON_VERSION%
echo Python环境检查通过！
echo.

:: 检查pip
echo [步骤2/6] 检查pip包管理器...
pip --version >nul 2>&1
if %errorlevel% neq 0 (
    echo 错误：pip包管理器不可用！
    echo 请重新安装Python或修复pip
    echo.
    pause
    exit /b 1
)

echo pip包管理器检查通过！
echo.

:: 创建虚拟环境
echo [步骤3/6] 创建虚拟环境...
if exist ".venv" (
    echo 检测到已存在的虚拟环境，正在清理...
    rmdir /s /q ".venv"
)

python -m venv .venv
if %errorlevel% neq 0 (
    echo 错误：创建虚拟环境失败！
    echo.
    pause
    exit /b 1
)

echo 虚拟环境创建成功！
echo.

:: 激活虚拟环境并安装依赖
echo [步骤4/6] 安装依赖包...
call .venv\Scripts\activate.bat
if %errorlevel% neq 0 (
    echo 错误：激活虚拟环境失败！
    echo.
    pause
    exit /b 1
)

echo 正在升级pip...
python -m pip install --upgrade pip

echo 正在安装依赖包...
pip install -r requirements.txt
if %errorlevel% neq 0 (
    echo 警告：部分依赖包安装失败，但程序可能仍可运行
    echo.
)

echo 依赖包安装完成！
echo.

:: 创建桌面快捷方式
echo [步骤5/6] 创建桌面快捷方式...
call scripts\create_shortcut.bat
if %errorlevel% neq 0 (
    echo 警告：创建桌面快捷方式失败，但不影响程序运行
    echo.
)

echo 桌面快捷方式创建完成！
echo.

:: 安装完成
echo [步骤6/6] 安装完成！
echo.
echo ========================================
echo 恭喜！安装已完成
echo ========================================
echo.
echo 现在您可以：
echo 1. 双击桌面快捷方式启动程序
echo 2. 运行 scripts\run.bat 启动程序
echo 3. 查看 docs\ 目录下的使用文档
echo 4. 使用 sample_files\ 目录下的示例文件练习
echo.

:: 询问是否立即启动程序
set /p "START_NOW=是否立即启动程序？(y/n): "
if /i "%START_NOW%"=="y" (
    echo.
    echo 正在启动程序...
    call scripts\run.bat
) else (
    echo.
    echo 您可以稍后通过以下方式启动程序：
    echo - 双击桌面快捷方式
    echo - 运行 scripts\run.bat
    echo.
)

echo.
echo 感谢使用Excel数据批量复制工具！
echo 如有问题，请查看文档或联系技术支持
echo.
pause
