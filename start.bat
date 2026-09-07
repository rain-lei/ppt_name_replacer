@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
echo PPT 奖状批量生成工具
python -c "import sys; sys.exit(sys.version_info < (3, 10))" >nul 2>&1
if errorlevel 1 (
    echo 请先安装 Python 3.10 或更高版本，并将 Python 加入 PATH。
    pause
    exit /b 1
)
if not exist ".venv\Scripts\python.exe" (
    python -m venv .venv
    if errorlevel 1 (
        echo 创建虚拟环境失败。
        pause
        exit /b 1
    )
)
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
    echo 依赖安装失败，请检查网络连接后重试。
    pause
    exit /b 1
)
".venv\Scripts\python.exe" run.py
pause
