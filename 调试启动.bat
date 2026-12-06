@echo off
chcp 936 >nul
setlocal
cd /d "%~dp0"
title 步骤记录器 - 调试模式
echo ============================================
echo   调试模式：窗口会保留，报错会显示在这里
echo ============================================
echo.

set "PY="
for /f "delims=" %%i in ('py -3 -c "import sys;print(sys.executable)" 2^>nul') do set "PY=%%i"
if not defined PY for /f "delims=" %%i in ('python -c "import sys;print(sys.executable)" 2^>nul') do set "PY=%%i"
if not defined PY (
    echo [错误] 没有找到可用的 Python。
    pause
    exit /b 1
)

echo 使用 Python: %PY%
"%PY%" -X utf8 "步骤记录器.py"
echo.
echo ============================================
echo   程序已退出。如果上面有红色报错，请截图发给我
echo ============================================
pause