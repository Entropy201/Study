@echo off
chcp 65001 >nul
title Excel 姓名合并工具
cd /d "%~dp0"

if "%~1"=="" goto run_empty
goto run

:run_empty
rem No file dropped: run in interactive mode
python "%~dp0merge_excel.py"
goto end

:run
python "%~dp0merge_excel.py" %*

:end
echo.
echo Press any key to close this window...
pause >nul
