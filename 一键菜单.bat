@echo off
chcp 936 >nul
setlocal enabledelayedexpansion
cd /d "%~dp0"
title 步骤记录器 工具菜单

set "PY="
for /f "delims=" %%i in ('py -3 -c "import sys;print(sys.executable)" 2^>nul') do set "PY=%%i"
if not defined PY for /f "delims=" %%i in ('python -c "import sys;print(sys.executable)" 2^>nul') do set "PY=%%i"

:menu
cls
echo ============================================
echo            步骤记录器 工具菜单
echo ============================================
echo.
echo  当前 Python: %PY%
echo.
echo   1. 安装/修复全部依赖
echo   2. 启动程序
echo   3. 打包成单文件 EXE
echo   4. 打开输出目录
echo   0. 退出
echo.
echo ============================================
set /p opt=请输入序号后回车：

if "%opt%"=="1" goto install
if "%opt%"=="2" goto run
if "%opt%"=="3" goto build
if "%opt%"=="4" goto opendir
if "%opt%"=="0" exit /b 0
echo 输入无效，请重新选择
timeout /t 2 >nul
goto menu

:install
echo.
if not defined PY (
    echo [错误] 没找到 Python，请先安装 Python 3.12
    pause
    goto menu
)
"%PY%" -m pip install -r requirements.txt
echo.
echo 依赖处理完成，按任意键返回
pause >nul
goto menu

:run
echo.
if not defined PY (
    echo [错误] 没找到 Python，请先安装 Python 3.12
    pause
    goto menu
)
start "" "%~dp0启动.bat"
goto menu

:build
echo.
if not defined PY (
    echo [错误] 没找到 Python，请先安装 Python 3.12
    pause
    goto menu
)
"%PY%" -m pip install pyinstaller
"%PY%" -m PyInstaller -F -w --name 步骤记录器 "步骤记录器.py"
echo.
echo 打包完成，exe 在 dist 文件夹里
pause >nul
goto menu

:opendir
if exist "步骤截图" (start "" "步骤截图") else (echo 还没有截图目录，先录一次吧 & timeout /t 2 >nul)
if exist "步骤录像" start "" "步骤录像"
goto menu