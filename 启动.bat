@echo off
chcp 936 >nul
setlocal
cd /d "%~dp0"
title 步骤记录器

set "PY="
for /f "delims=" %%i in ('py -3 -c "import sys;print(sys.executable)" 2^>nul') do set "PY=%%i"
if not defined PY for /f "delims=" %%i in ('python -c "import sys;print(sys.executable)" 2^>nul') do set "PY=%%i"

if not defined PY (
    echo.
    echo [错误] 没有找到可用的 Python。
    echo 请安装 Python 3.12，安装时务必勾选 Add Python to PATH
    echo.
    pause
    exit /b 1
)

echo 使用 Python: %PY%
echo 正在检查运行依赖，请稍候...
"%PY%" -c "import docx,pynput,PIL,win32gui,cv2,sounddevice,numpy,imageio_ffmpeg" 2>dependency_error.txt
if errorlevel 1 (
    echo.
    echo [提示] 依赖不完整，正在自动安装...
    "%PY%" -m pip install -r requirements.txt
    "%PY%" -c "import docx,pynput,PIL,win32gui,cv2,sounddevice,numpy,imageio_ffmpeg" 2>>dependency_error.txt
    if errorlevel 1 (
        echo.
        echo [错误] 依赖安装失败，错误详情已写入 dependency_error.txt
        type dependency_error.txt
        echo.
        pause
        exit /b 1
    )
)

if exist dependency_error.txt del dependency_error.txt
set "PYW=%PY:python.exe=pythonw.exe%"
if not exist "%PYW%" set "PYW=%PY%"
start "" "%PYW%" "步骤记录器.py"
exit /b 0