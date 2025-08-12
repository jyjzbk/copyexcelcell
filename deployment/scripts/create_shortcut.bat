@echo off
chcp 65001 >nul
echo ========================================
echo 创建桌面快捷方式
echo ========================================
echo.

:: 获取当前目录
set "CURRENT_DIR=%~dp0"
set "CURRENT_DIR=%CURRENT_DIR:~0,-1%"

:: 获取桌面路径
for /f "tokens=3*" %%a in ('reg query "HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders" /v Desktop 2^>nul') do set "DESKTOP=%%a %%b"

if "%DESKTOP%"=="" (
    echo 错误：无法获取桌面路径！
    echo.
    pause
    exit /b 1
)

echo 当前目录：%CURRENT_DIR%
echo 桌面路径：%DESKTOP%
echo.

:: 创建VBS脚本来生成快捷方式
echo 正在创建快捷方式...
set "VBS_FILE=%TEMP%\create_shortcut.vbs"

(
echo Set WshShell = CreateObject^("WScript.Shell"^)
echo Set shortcut = WshShell.CreateShortcut^("%DESKTOP%\Excel数据批量复制工具.lnk"^)
echo shortcut.TargetPath = "%CURRENT_DIR%\scripts\run.bat"
echo shortcut.WorkingDirectory = "%CURRENT_DIR%"
echo shortcut.Description = "Excel数据批量复制工具 - 快速启动"
echo shortcut.IconLocation = "%CURRENT_DIR%\excel_copy_tool.py,0"
echo shortcut.Save
echo WScript.Echo "快捷方式创建成功！"
) > "%VBS_FILE%"

:: 执行VBS脚本
cscript //nologo "%VBS_FILE%"

:: 清理临时文件
del "%VBS_FILE%" >nul 2>&1

echo.
echo 快捷方式已创建在桌面上！
echo 文件名：Excel数据批量复制工具.lnk
echo.
echo 现在您可以：
echo 1. 双击桌面快捷方式启动程序
echo 2. 右键快捷方式选择"属性"进行自定义设置
echo 3. 将快捷方式拖拽到任务栏或开始菜单
echo.
pause
