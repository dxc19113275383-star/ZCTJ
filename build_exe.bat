@echo off
chcp 65001 >nul
cd /d "%~dp0"

where python >nul 2>nul
if %errorlevel% neq 0 (
  echo 未找到 Python。请先安装 Python 3.10 或更高版本，并勾选 Add Python to PATH。
  pause
  exit /b 1
)

echo 正在安装打包工具和依赖...
python -m pip install -r requirements.txt
python -m pip install pyinstaller

echo.
echo 正在打包 exe...
python -m PyInstaller --noconfirm --windowed --onefile --paths "%~dp0vendor" --hidden-import openpyxl --hidden-import et_xmlfile --name "企业微信添加统计工具" gui.py

echo.
echo 打包完成。exe 位置：
echo %~dp0dist\企业微信添加统计工具.exe
pause
