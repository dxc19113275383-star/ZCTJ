@echo off
chcp 65001 >nul
cd /d "%~dp0"

rem 无黑窗口启动：优先 pyw（py 启动器的无窗口版），其次 pythonw。
rem 启动崩溃会由 gui.py 写入 gui_error.log 并弹窗，不会再"双击没反应"。
where pyw >nul 2>nul
if %errorlevel% equ 0 (
  start "" pyw "%~dp0gui.py"
  goto :eof
)

where pythonw >nul 2>nul
if %errorlevel% equ 0 (
  start "" pythonw "%~dp0gui.py"
  goto :eof
)

rem 兜底：没有无窗口解释器时前台启动，出错时留住窗口显示原因。
where py >nul 2>nul
if %errorlevel% equ 0 (
  py "%~dp0gui.py"
) else (
  python "%~dp0gui.py"
)
if %errorlevel% neq 0 pause
