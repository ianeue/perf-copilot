@echo off
chcp 65001 >nul
setlocal EnableExtensions

REM Switch to script directory (supports desktop shortcuts)
pushd "%~dp0"

set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

title perf-copilot - 本地绩效草稿生成工具

REM 优先使用项目内 .venv 虚拟环境，否则回退系统 python
set "PYTHON_EXE="
if exist ".venv\Scripts\python.exe" (
    set "PYTHON_EXE=.venv\Scripts\python.exe"
) else (
    where python >nul 2>nul
    if %ERRORLEVEL% EQU 0 (
        set "PYTHON_EXE=python"
    )
)

if "%PYTHON_EXE%"=="" (
    echo [错误] 未检测到可用的 Python 3.10+ 环境。
    echo 请先安装 Python 3.10+，或在项目根目录执行：
    echo   python -m venv .venv
    echo   .venv\Scripts\pip install -r requirements.txt
    echo.
    pause
    popd
    exit /b 1
)

REM 将用户传入的额外参数透传给 src.main（直接双击则进入交互菜单）
"%PYTHON_EXE%" -m src.main %*
set "EXIT_CODE=%ERRORLEVEL%"

echo.
if not "%EXIT_CODE%"=="0" (
    echo [提示] 程序已结束，退出码：%EXIT_CODE%
)
pause
popd
exit /b %EXIT_CODE%
