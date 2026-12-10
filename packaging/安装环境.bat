@echo off
title Misaka 财务分析 - 环境安装

rem =====================================================================
rem  Misaka 财务分析 · 环境安装（Windows）
rem  优先使用现有 conda env；没有再创建 .venv 并安装依赖
rem =====================================================================

set "PROJECT_ROOT=%~dp0.."
cd /d "%PROJECT_ROOT%"

echo.
echo  ============================================================
echo      Misaka 财务分析 - 环境安装
echo  ============================================================
echo.
echo  项目目录: %PROJECT_ROOT%
echo.

rem ---------------------------------------------------------------------
rem 1) 优先检查 conda env finance_env
rem ---------------------------------------------------------------------
echo  [1/3] 检查 conda 环境 finance_env ...
set "ENV_HOME=%USERPROFILE%\.conda\envs\finance_env"
set "PY_CMD="

if exist "%ENV_HOME%\python.exe" (
    for /f "tokens=*" %%v in ('"%ENV_HOME%\python.exe" -c "import sys; sys.exit(0 if (3,9)<=(sys.version_info[0],sys.version_info[1])<(3,13) else 1)" 2^>nul') do set "DUMMY=%%v"
    if not errorlevel 1 (
        set "PY_CMD=%ENV_HOME%\python.exe"
        echo        发现 %ENV_HOME%
        for /f "tokens=*" %%v in ('"%PY_CMD%" -c "import sys; print(sys.version.split()[0])" 2^>nul') do set "PY_VER=%%v"
        echo        Python %PY_VER%  [OK]
        echo        直接使用该环境，跳过创建 .venv
        goto :CHECK_DEPS
    )
)
echo        未发现 conda finance_env，将创建 .venv

rem ---------------------------------------------------------------------
rem 2) 探测可用 Python（.venv 创建用）
rem ---------------------------------------------------------------------
echo.
echo  [2/3] 探测系统 Python ...

if exist ".venv\Scripts\python.exe" (
    set "PY_CMD=.venv\Scripts\python.exe"
    echo        .venv 已存在，跳过创建
    goto :CHECK_DEPS
)

set "SYS_PY="
where py >nul 2>&1
if not errorlevel 1 set "SYS_PY=py -3"

if not defined SYS_PY (
    where python >nul 2>&1
    if not errorlevel 1 set "SYS_PY=python"
)

if not defined SYS_PY (
    echo.
    echo  [ERROR] 找不到可用的 Python 3.9~3.12
    echo    请安装 Python 3.12（勾选 Add Python to PATH）:
    echo    https://www.python.org/downloads/release/python-3129/
    echo    或用 conda: conda create -n finance_env python=3.9
    echo.
    pause
    exit /b 1
)

echo        检测到: %SYS_PY%
echo        创建 .venv ...
%SYS_PY% -m venv .venv
if not %errorlevel%==0 (
    echo  [ERROR] 创建 .venv 失败
    pause
    exit /b 1
)
set "PY_CMD=%PROJECT_ROOT%\.venv\Scripts\python.exe"
echo        .venv 创建完成 [OK]

rem ---------------------------------------------------------------------
rem 3) 安装依赖 + 自检
rem ---------------------------------------------------------------------
:CHECK_DEPS
echo.
echo  [3/3] 安装 / 校验依赖 ...
if not exist "requirements.txt" (
    echo  [ERROR] 找不到 requirements.txt
    pause
    exit /b 1
)

"%PY_CMD%" -c "import PySide6, pandas, akshare, openpyxl" >nul 2>&1
if errorlevel 1 (
    echo        依赖缺失，开始安装（清华镜像源）...
    "%PY_CMD%" -m pip install --upgrade pip -i https://pypi.tuna.tsinghua.edu.cn/simple >nul 2>&1
    "%PY_CMD%" -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
    if not %errorlevel%==0 (
        echo  [ERROR] 依赖安装失败
        echo    可改用默认源: pip install -r requirements.txt
        pause
        exit /b 1
    )
    echo        安装完成 [OK]
) else (
    echo        依赖已就绪，跳过安装
)

echo.
echo  自检导入 ...
"%PY_CMD%" -c "import PySide6, pandas, akshare, openpyxl; print('  PySide6  ', PySide6.__version__); print('  pandas   ', pandas.__version__); print('  akshare  ', akshare.__version__); print('  openpyxl ', openpyxl.__version__); print('  [OK] 全部就绪')"
if not %errorlevel%==0 (
    echo  [ERROR] 自检失败，请重新运行 安装环境.bat
    pause
    exit /b 1
)

echo.
echo  ============================================================
echo  环境就绪！双击「启动.bat」或「启动（无黑框）.vbs」运行
echo  ============================================================
echo.
pause
