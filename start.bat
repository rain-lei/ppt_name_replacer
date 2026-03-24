@echo off
REM PPT奖状批量生成工具快速启动脚本

echo PPT奖状批量生成工具
echo ========================
echo.

REM 检查Python是否已安装
python --version >nul 2>&1
if errorlevel 1 (
    echo 错误: 未找到Python，请先安装Python 3.6+
    pause
    exit /b 1
)

REM 检查依赖是否已安装
echo 正在检查依赖...
python -c "import pptx, openpyxl" >nul 2>&1
if errorlevel 1 (
    echo 未安装所需依赖，正在安装...
    pip install -r requirements.txt
)

REM 运行主程序
echo.
echo 启动PPT奖状批量生成工具...
python optimized_ppt_certificates.py

pause