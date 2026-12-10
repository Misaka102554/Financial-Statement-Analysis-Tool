@echo off
title Misaka 财务分析 - 环境检查

rem =====================================================================
rem  ����������� �� һ����װ�ű���Windows��
rem  ���̣���� Python -> ���� .venv -> �廪Դװ���� -> �Լ�
rem =====================================================================

set "PROJECT_ROOT=%~dp0.."
cd /d "%PROJECT_ROOT%"

echo.
echo  ============================================================
echo      Misaka 财务分析 - 环境自检
echo  ============================================================
echo.
echo  ��ĿĿ¼: %PROJECT_ROOT%
echo.

rem ---------------------------------------------------------------------
rem 1) Ѱ�� Python 3.9 ~ 3.12
rem ---------------------------------------------------------------------
echo  [1/4] ��� Python ���� ...
set "PY_CMD="

if exist ".venv\Scripts\python.exe" (
    echo        .venv �Ѵ��ڣ����� Python ���
    goto :CREATE_VENV
)

where py >nul 2>&1
if not errorlevel 1 (
    set "PY_CMD=py -3"
)

if not defined PY_CMD (
    where python >nul 2>&1
    if not errorlevel 1 (
        python -c "import sys; sys.exit(0 if (3,9)<=(sys.version_info[0],sys.version_info[1])<(3,13) else 1)" >nul 2>&1
        if not errorlevel 1 set "PY_CMD=python"
    )
)

if not defined PY_CMD (
    echo.
    echo  请确认该环境存在，或在 conda 中手动创建:
    echo      conda create -n finance_env python=3.9 -y
    echo      conda activate finance_env
    echo      pip install -r requirements.txt
    echo.
    pause
    exit /b 1
)
for /f "tokens=*" %%v in ('"%PY_HOME%\python.exe" -c "import sys; print(sys.version.split()[0])" 2^>nul') do set "PY_VER=%%v"
echo        %PY_HOME%
echo        Python %PY_VER%  [OK]

echo.
echo  [2/2] 检查核心依赖 ...
"%PY_HOME%\python.exe" -c "import PySide6, pandas, akshare, openpyxl; print('  PySide6  ', PySide6.__version__); print('  pandas   ', pandas.__version__); print('  akshare  ', akshare.__version__); print('  openpyxl ', openpyxl.__version__); print('  [OK] 全部就绪')"
if not %errorlevel%==0 (
    echo  [ERROR] 依赖不完整，请执行:
    echo      conda activate finance_env
    echo      pip install -r requirements.txt
    pause
    exit /b 1
)

echo.
echo  ============================================================
echo  环境正常，可直接双击 启动.bat 运行程序
echo  ============================================================
echo.
pause
