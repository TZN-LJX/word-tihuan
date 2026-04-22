@echo off
echo ========================================
echo 批量退件函生成工具 - 打包脚本
echo ========================================
echo.

REM 检查是否安装了PyInstaller
python -c "import PyInstaller" 2>nul
if errorlevel 1 (
    echo [1/3] 正在安装 PyInstaller...
    pip install pyinstaller -q
) else (
    echo [1/3] PyInstaller 已安装
)

echo.
echo [2/3] 开始打包...
echo.

REM 打包命令
pyinstaller --onefile ^
    --windowed ^
    --name="批量退件函生成工具" ^
    --icon=NONE ^
    --add-data="batch_doc_generator.py;." ^
    --hidden-import=openpyxl ^
    --hidden-import=docx ^
    batch_doc_generator.py

if errorlevel 1 (
    echo.
    echo 打包失败！
    pause
    exit /b 1
)

echo.
echo [3/3] 清理临时文件...
rmdir /s /q build 2>nul
del *.spec 2>nul

echo.
echo ========================================
echo 打包完成！
echo ========================================
echo.
echo 可执行文件位置: dist\批量退件函生成工具.exe
echo.
pause
