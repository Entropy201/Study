@echo off
chcp 936 >nul
setlocal
cd /d "%~dp0"
title 重新打包 exe
set "BIN=%SystemRoot%\System32"

rem ============================================================
rem  改完 gui_app.py / merge_excel.py 后，双击本文件即可重新生成 exe
rem  想改程序名：只改下面这一行的 APPNAME
rem ============================================================
set "APPNAME=合并工具"
set "PYEXE=E://python//install//python.exe"

echo.
echo [1/4] 检查环境
if not exist "%PYEXE%" (
    echo   [x] 找不到 Python：%PYEXE%
    echo       请用记事本打开本文件，把 PYEXE 改成你电脑上的 python.exe 路径
    goto end
)
"%PYEXE%" -c "import PyInstaller" >nul 2>&1
if errorlevel 1 (
    echo   [!] 没装 PyInstaller，正在自动安装...
    "%PYEXE%" -m pip install --quiet pyinstaller
    if errorlevel 1 (
        echo   [x] 安装失败，请检查网络
        goto end
    )
)
echo   [v] Python 和 PyInstaller 就绪

echo.
echo [2/4] 检查 exe 是否正在运行
"%BIN%\tasklist.exe" /FI "IMAGENAME eq %APPNAME%.exe" /NH 2>nul | "%BIN%\find.exe" /I "%APPNAME%.exe" >nul
if not errorlevel 1 (
    echo   [!] %APPNAME%.exe 正在运行，正在帮你关闭...
    "%BIN%\taskkill.exe" /IM "%APPNAME%.exe" /F >nul 2>&1
    "%BIN%\ping.exe" -n 3 127.0.0.1 >nul
)
echo   [v] 可以安全覆盖

echo.
echo [3/4] 开始打包（约 20-60 秒，请勿关闭本窗口）
"%PYEXE%" -m PyInstaller --noconfirm --clean --onefile --windowed --log-level WARN --name "%APPNAME%" --icon "%~dp0app.ico" --add-data "%~dp0app.ico;." --distpath "%~dp0dist" --workpath "%~dp0build" --specpath "%~dp0build" "%~dp0gui_app.py"
if errorlevel 1 (
    echo.
    echo   [x] 打包失败。常见原因：
    echo       1. 代码有语法错误 —— 先用 python gui_app.py 跑一下看报错
    echo       2. 缺少依赖库
    goto end
)

echo.
echo [4/4] 把新 exe 覆盖到当前目录
"%BIN%\xcopy.exe" /Y "%~dp0dist\%APPNAME%.exe" "%~dp0" >nul
if errorlevel 1 (
    echo   [x] 复制失败：目标 exe 可能还被占用，请手动关掉后再试
    goto end
)
echo   [v] 已更新：%~dp0%APPNAME%.exe

echo.
echo ============================================================
echo   打包完成，双击 %APPNAME%.exe 就能看到新界面了
echo ============================================================

:end
echo.
echo 按任意键关闭本窗口...
pause >nul
