@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (
    where python >nul 2>nul && set "PY=python"
)
if not defined PY (
    echo [错误] 没有找到 Python。请先安装 Python 3（安装时勾选 Add python.exe to PATH），再双击本文件。
    echo        下载地址：https://www.python.org/downloads/
    pause
    exit /b 1
)

%PY% export_stats.py %*
if errorlevel 1 (
    echo.
    pause
    exit /b 1
)

if "%~1"=="" if exist "v3_stats_export.xlsx" (
    echo.
    echo 正在打开 v3_stats_export.xlsx ...
    start "" "v3_stats_export.xlsx"
)
pause
