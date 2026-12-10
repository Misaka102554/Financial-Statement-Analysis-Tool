@echo off
title Misaka 财务分析 - 启动

rem =====================================================================
rem  Misaka 财务分析 · 启动脚本（Windows）
rem  Python 探测优先级：
rem    1. %USERPROFILE%\.conda\envs\finance_env\python.exe  （用户已有）
rem    2. .venv\Scripts\python.exe                         （安装环境.bat 建）
rem    3. py -3 → python 命令                              （系统 PATH）
rem =====================================================================

set "PROJECT_ROOT=%~dp0.."
cd /d "%PROJECT_ROOT%"

rem --- Step 1: 候选解释器列表 ---
set "PY_EXE="
set "ENV_HOME=%USERPROFILE%\.conda\envs\finance_env"

if exist "%ENV_HOME%\python.exe" (
    "%ENV_HOME%\python.exe" -c "import PySide6" >nul 2>&1
    if not errorlevel 1 set "PY_EXE=%ENV_HOME%\python.exe"
)

if not defined PY_EXE if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" -c "import PySide6" >nul 2>&1
    if not errorlevel 1 set "PY_EXE=.venv\Scripts\python.exe"
)

if not defined PY_EXE (
    where py >nul 2>&1
    if not errorlevel 1 (
        py -3 -c "import PySide6" >nul 2>&1
        if not errorlevel 1 set "PY_EXE=py -3"
    )
)

if not defined PY_EXE (
    where python >nul 2>&1
    if not errorlevel 1 (
        python -c "import PySide6" >nul 2>&1
        if not errorlevel 1 set "PY_EXE=python"
    )
)

rem --- Step 2: 没找到就提示 ---
if not defined PY_EXE (
    echo.
    echo  [ERROR] 找不到可用的 Python 环境（需要 PySide6）
    echo.
    echo  你可以任选一种：
    echo   A. 双击 packaging\安装环境.bat 创建 .venv 并安装依赖
    echo   B. 在现有 conda 环境安装:
    echo        pip install -r requirements.txt
    echo.
    pause
    exit /b 1
)

rem --- Step 3: 启动 ---
"%PY_EXE%" gui\app.py
if not %errorlevel%==0 (
    echo.
    echo  程序异常退出，退出码: %errorlevel%
    echo.
    pause
)
