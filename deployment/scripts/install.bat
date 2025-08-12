@echo off
chcp 65001 >nul
echo ========================================
echo Excel数据批量复制工具 - 安装脚本
echo ========================================
echo.

:: 检查Python是否已安装
echo 正在检查Python环境...
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo 错误：未检测到Python环境！
    echo 请先安装Python 3.7或更高版本
    echo 下载地址：https://www.python.org/downloads/
    echo.
    pause
    exit /b 1
)

echo Python环境检查通过！
echo.

:: 检查pip是否可用
echo 正在检查pip包管理器...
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
echo 正在创建虚拟环境...
python -m venv .venv
if %errorlevel% neq 0 (
    echo 错误：创建虚拟环境失败！
    echo.
    pause
    exit /b 1
)

echo 虚拟环境创建成功！
echo.

:: 激活虚拟环境
echo 正在激活虚拟环境...
call .venv\Scripts\activate.bat
if %errorlevel% neq 0 (
    echo 错误：激活虚拟环境失败！
    echo.
    pause
    exit /b 1
)

echo 虚拟环境激活成功！
echo.

:: 升级pip
echo 正在升级pip...
python -m pip install --upgrade pip
echo.

:: 安装依赖包
echo 正在安装依赖包...
pip install -r requirements.txt
if %errorlevel% neq 0 (
    echo 警告：部分依赖包安装失败，但程序可能仍可运行
    echo.
)

echo.
echo ========================================
echo 安装完成！
echo ========================================
echo.
echo 现在您可以：
echo 1. 运行 "python excel_copy_tool.py" 启动程序
echo 2. 双击桌面快捷方式（如果已创建）
echo 3. 查看用户手册了解详细使用方法
echo.
echo 如果遇到问题，请查看故障排除文档或联系技术支持
echo.
pause
