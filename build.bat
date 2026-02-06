@echo off
chcp 65001 >nul
echo 正在打包 Excel 汇总工具...
pyinstaller --onefile --windowed --name "Excel汇总工具" --clean main.py
if %ERRORLEVEL% equ 0 (
    echo.
    echo 打包完成。可执行文件在 dist\Excel汇总工具.exe
) else (
    echo 打包失败。
    exit /b 1
)
