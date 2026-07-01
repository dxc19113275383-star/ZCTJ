@echo off
chcp 65001 >nul
cd /d "%~dp0"

where python >nul 2>nul
if %errorlevel% neq 0 (
  echo 未找到 Python。请先安装 Python 3.10 或更高版本，并勾选 Add Python to PATH。
  pause
  exit /b 1
)

echo 正在安装依赖...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

echo.
echo 依赖安装完成。
pause
