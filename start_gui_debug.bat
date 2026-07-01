@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "PYEXE="
where py >nul 2>nul && set "PYEXE=py"
if not defined PYEXE (
  where python >nul 2>nul && set "PYEXE=python"
)
if not defined PYEXE (
  echo 未找到 Python。请先安装 Python 3.10+，安装时勾选 Add Python to PATH。
  pause
  exit /b 1
)

echo 使用的 Python：
%PYEXE% -c "import sys; print(sys.executable)"
echo 正在启动界面...
%PYEXE% "%~dp0gui.py"

echo.
echo 界面已关闭。如上方出现红色错误，请把内容发给开发者。
pause
