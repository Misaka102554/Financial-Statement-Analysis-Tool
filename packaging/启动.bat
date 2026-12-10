@echo off
title Misaka 财务分析

rem 定位脚本所在目录 = 项目根
set "PROJECT_ROOT=%~dp0.."
cd /d "%PROJECT_ROOT%"

rem 优先使用已有 conda 环境 finance_env
rem （此环境已安装 PySide6 / pandas / akshare 等全部依赖）
set "PY_HOME=C:\Users\Nagisa\.conda\envs\finance_env"
set "PY_EXE="
set "PYW_EXE="

if exist "%PY_HOME%\python.exe"  set "PY_EXE=%PY_HOME%\python.exe"
if exist "%PY_HOME%\pythonw.exe" set "PYW_EXE=%PY_HOME%\pythonw.exe"

if not defined PY_EXE (
    echo.
    echo  [ERROR] 找不到 conda 环境 finance_env:
    echo          %PY_HOME%\python.exe
    echo.
    echo  请确认该环境存在，或用 conda activate finance_env 检查
    echo.
    pause
    exit /b 1
)

rem 基础自检：能否导入 PySide6（缺依赖时给明确提示）
"%PY_EXE%" -c "import PySide6" >nul 2>&1
if errorlevel 1 (
    echo.
    echo  [ERROR] finance_env 缺少依赖 PySide6
    echo  请在该环境中执行: pip install -r requirements.txt
    echo.
    pause
    exit /b 1
)

"%PY_EXE%" gui\app.py
if not %errorlevel%==0 (
    echo.
    echo  程序异常退出，退出码: %errorlevel%
    echo.
    pause
)
