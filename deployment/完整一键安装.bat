@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

echo ========================================
echo Excel数据批量复制工具 - 一键安装程序
echo 版本: 2.0.0
echo ========================================
echo.

:: 检查管理员权限
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo 🔐 正在请求管理员权限...
    powershell -Command "Start-Process '%~f0' -Verb RunAs"
    exit /b
)

echo 🔍 正在检查系统环境...
echo.

:: 检查操作系统版本
for /f "tokens=4-5 delims=. " %%i in ('ver') do set VERSION=%%i.%%j
echo 操作系统版本: Windows %VERSION%

:: 检查Python环境
echo.
echo [1/7] 检查Python环境...
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo ❌ Python未安装或未添加到PATH
    echo.
    echo 📥 正在尝试自动安装Python...
    
    :: 检查是否有winget
    winget --version >nul 2>&1
    if %errorlevel% equ 0 (
        echo 使用winget安装Python...
        winget install Python.Python.3.11
        if %errorlevel% equ 0 (
            echo ✅ Python安装成功，请重新运行此脚本
            pause
            exit /b 0
        )
    )
    
    echo ⚠️ 自动安装失败，请手动安装Python 3.7+
    echo 下载地址: https://www.python.org/downloads/
    echo 安装后请重新运行此脚本
    pause
    exit /b 1
) else (
    for /f "tokens=2" %%i in ('python --version') do set PYTHON_VERSION=%%i
    echo ✅ Python环境检查通过 (版本: !PYTHON_VERSION!)
)

:: 检查pip
echo.
echo [2/7] 检查pip包管理器...
pip --version >nul 2>&1
if %errorlevel% neq 0 (
    echo ❌ pip未安装，正在安装...
    python -m ensurepip --upgrade
    if %errorlevel% neq 0 (
        echo ❌ pip安装失败
        pause
        exit /b 1
    )
)
echo ✅ pip检查通过

:: 升级pip
echo.
echo [3/7] 升级pip到最新版本...
python -m pip install --upgrade pip >nul 2>&1
echo ✅ pip升级完成

:: 创建虚拟环境
echo.
echo [4/7] 创建Python虚拟环境...
if exist ".venv" (
    echo 🗑️ 删除旧的虚拟环境...
    rmdir /s /q ".venv"
)
echo 📦 创建新的虚拟环境...
python -m venv .venv
if %errorlevel% neq 0 (
    echo ❌ 虚拟环境创建失败
    pause
    exit /b 1
)
echo ✅ 虚拟环境创建成功

:: 激活虚拟环境
echo.
echo [5/7] 激活虚拟环境...
call .venv\Scripts\activate.bat
if %errorlevel% neq 0 (
    echo ❌ 虚拟环境激活失败
    pause
    exit /b 1
)
echo ✅ 虚拟环境激活成功

:: 安装依赖包
echo.
echo [6/7] 安装依赖包...
echo 这可能需要几分钟时间，请耐心等待...
pip install -r requirements.txt
if %errorlevel% neq 0 (
    echo ❌ 依赖包安装失败
    echo 请检查网络连接和requirements.txt文件
    pause
    exit /b 1
)
echo ✅ 依赖包安装成功

:: 创建启动脚本和快捷方式
echo.
echo [7/7] 创建启动脚本和快捷方式...

:: 创建启动脚本
echo @echo off > 启动工具.bat
echo cd /d "%%~dp0" >> 启动工具.bat
echo call .venv\Scripts\activate.bat >> 启动工具.bat
echo python excel_copy_tool.py >> 启动工具.bat
echo pause >> 启动工具.bat

:: 创建桌面快捷方式
set /p "CREATE_SHORTCUT=是否创建桌面快捷方式？(y/n): "
if /i "!CREATE_SHORTCUT!"=="y" (
    echo 🔗 正在创建桌面快捷方式...
    
    :: 使用PowerShell创建快捷方式
    powershell -Command "& {$WshShell = New-Object -comObject WScript.Shell; $Shortcut = $WshShell.CreateShortcut('%USERPROFILE%\Desktop\Excel数据复制工具.lnk'); $Shortcut.TargetPath = '%CD%\启动工具.bat'; $Shortcut.WorkingDirectory = '%CD%'; $Shortcut.Description = 'Excel数据批量复制工具'; $Shortcut.Save()}"
    
    if exist "%USERPROFILE%\Desktop\Excel数据复制工具.lnk" (
        echo ✅ 桌面快捷方式创建成功
    ) else (
        echo ⚠️ 桌面快捷方式创建失败，您可以手动创建
    )
)

:: 创建示例文件夹
if not exist "sample_files" (
    mkdir "sample_files"
    echo 📁 创建示例文件夹
)

:: 创建文档文件夹
if not exist "docs" (
    mkdir "docs"
    echo 📁 创建文档文件夹
)

echo ✅ 安装配置完成

echo.
echo ========================================
echo 🎉 安装成功完成！
echo ========================================
echo.
echo 📋 安装信息:
echo   - Python版本: !PYTHON_VERSION!
echo   - 安装路径: %CD%
echo   - 虚拟环境: .venv
echo.
echo 🚀 现在您可以：
echo   1. 双击桌面快捷方式启动程序
echo   2. 运行 启动工具.bat 启动程序
echo   3. 查看 docs 文件夹中的使用手册
echo   4. 使用 sample_files 文件夹中的示例文件练习
echo.
echo 📚 获取帮助：
echo   - 快速开始: docs\快速开始指南.md
echo   - 完整手册: docs\完整用户手册.md
echo   - 示例文件: sample_files\
echo.

:: 询问是否立即启动
set /p "START_NOW=是否立即启动程序？(y/n): "
if /i "!START_NOW!"=="y" (
    echo 🚀 正在启动程序...
    start "" "启动工具.bat"
)

echo.
echo 感谢使用Excel数据批量复制工具！
pause
