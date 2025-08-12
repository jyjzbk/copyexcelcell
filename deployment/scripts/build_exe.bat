@echo off
chcp 65001 >nul
echo ========================================
echo 构建可执行文件
echo ========================================
echo.

:: 检查PyInstaller是否已安装
echo 正在检查PyInstaller...
python -c "import PyInstaller" >nul 2>&1
if %errorlevel% neq 0 (
    echo PyInstaller未安装，正在安装...
    pip install pyinstaller
    if %errorlevel% neq 0 (
        echo 错误：PyInstaller安装失败！
        echo.
        pause
        exit /b 1
    )
)

echo PyInstaller检查通过！
echo.

:: 检查虚拟环境
if not exist ".venv" (
    echo 错误：虚拟环境不存在！
    echo 请先运行 install.bat 进行安装
    echo.
    pause
    exit /b 1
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

:: 检查依赖包
echo 正在检查依赖包...
pip install -r requirements.txt
if %errorlevel% neq 0 (
    echo 警告：部分依赖包安装失败，但可能仍可构建
    echo.
)

:: 创建构建目录
if not exist "dist" mkdir dist
if not exist "build" mkdir build

echo 开始构建可执行文件...
echo 这可能需要几分钟时间，请耐心等待...
echo.

:: 使用PyInstaller构建
pyinstaller --clean build_exe.spec

if %errorlevel% equ 0 (
    echo.
    echo ========================================
    echo 构建成功！
    echo ========================================
    echo.
    echo 可执行文件位置：dist\Excel数据批量复制工具\
    echo 主程序：dist\Excel数据批量复制工具\Excel数据批量复制工具.exe
    echo.
    echo 现在您可以：
    echo 1. 将整个 dist\Excel数据批量复制工具\ 文件夹复制到其他电脑
    echo 2. 双击 Excel数据批量复制工具.exe 运行程序
    echo 3. 创建桌面快捷方式
    echo.
    
    :: 询问是否创建桌面快捷方式
    set /p "CREATE_SHORTCUT=是否创建桌面快捷方式？(y/n): "
    if /i "%CREATE_SHORTCUT%"=="y" (
        echo 正在创建桌面快捷方式...
        cd dist\Excel数据批量复制工具
        call create_shortcut.bat
        cd ..\..
    )
    
) else (
    echo.
    echo ========================================
    echo 构建失败！
    echo ========================================
    echo.
    echo 请检查：
    echo 1. 所有依赖包是否正确安装
    echo 2. Python版本是否兼容
    echo 3. 磁盘空间是否充足
    echo 4. 查看上面的错误信息
    echo.
)

echo.
pause
