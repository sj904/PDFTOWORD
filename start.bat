@echo off
chcp 65001 >nul
echo ==================================================
echo           PDF转Word工具 Web版
echo ==================================================
echo.
echo 正在启动服务器...
echo.

REM 检查Python是否安装
python --version >nul 2>&1
if errorlevel 1 (
    echo [错误] 未检测到Python，请先安装Python
    echo.
    pause
    exit /b 1
)

REM 检查依赖是否安装
python -c "import flask; import pdf2docx" >nul 2>&1
if errorlevel 1 (
    echo 正在安装依赖包...
    pip install -r requirements.txt
    if errorlevel 1 (
        echo [错误] 依赖安装失败，请手动运行: pip install -r requirements.txt
        echo.
        pause
        exit /b 1
    )
    echo.
)

REM 启动服务器并打开浏览器
echo 服务器地址: http://localhost:5000
echo.
echo 提示: 按 Ctrl+C 停止服务器
echo.
echo ==================================================

REM 使用Python启动脚本（会自动打开浏览器）
python start.py

pause
