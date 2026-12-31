@echo off
chcp 65001 >nul
setlocal EnableExtensions

REM 切换到脚本所在目录（支持桌面快捷方式及中文/空格路径）
pushd "%~dp0"

set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

title perf-copilot - 绩效与工作日志助手

set "PYTHON_EXE=.venv\Scripts\python.exe"

REM 1. 检查项目内 .venv 虚拟环境是否可用（Python 3.10+）
if exist "%PYTHON_EXE%" (
    "%PYTHON_EXE%" -c "import sys; sys.exit(0 if min(sys.version_info[:2], (3, 10)) == (3, 10) else 1)" >nul 2>nul
    if not errorlevel 1 goto :check_deps
    echo [提示] 检测到现有 .venv 虚拟环境不可用，准备重新创建...
)

REM 2. 查找本机可用的 Python 3.10+ 作为基础解释器
set "BASE_PYTHON="
python -c "import sys; sys.exit(0 if min(sys.version_info[:2], (3, 10)) == (3, 10) else 1)" >nul 2>nul
if not errorlevel 1 (
    set "BASE_PYTHON=python"
    goto :create_venv
)

py -3 -c "import sys; sys.exit(0 if min(sys.version_info[:2], (3, 10)) == (3, 10) else 1)" >nul 2>nul
if not errorlevel 1 (
    set "BASE_PYTHON=py -3"
    goto :create_venv
)

python3 -c "import sys; sys.exit(0 if min(sys.version_info[:2], (3, 10)) == (3, 10) else 1)" >nul 2>nul
if not errorlevel 1 (
    set "BASE_PYTHON=python3"
    goto :create_venv
)

echo [错误] 未检测到可用的 Python 3.10+ 环境。
echo 请先安装 Python 3.10 及以上版本（安装时请勾选 "Add python.exe to PATH"）：
echo   https://www.python.org/downloads/
echo 安装完成后，重新双击本脚本即可自动配置环境。
goto :fail

:create_venv
if exist ".venv" (
    rmdir /s /q ".venv" >nul 2>nul
)
echo [初始化] 首次运行，正在创建虚拟环境 .venv ...
%BASE_PYTHON% -m venv .venv
if errorlevel 1 (
    echo [错误] 创建虚拟环境失败，请检查 Python 安装是否完整或当前目录是否有写入权限。
    goto :fail
)
if not exist "%PYTHON_EXE%" (
    echo [错误] 虚拟环境创建完成，但未找到 %PYTHON_EXE%。
    goto :fail
)

:check_deps
if not exist "requirements.txt" goto :run_app

"%PYTHON_EXE%" -c "import importlib.metadata, pathlib, re; lines = pathlib.Path('requirements.txt').read_text(encoding='utf-8-sig').splitlines(); pkgs = [m.group(0) for line in lines if line.strip() and not line.strip().startswith(('#', '-')) for m in [re.match(r'[A-Za-z0-9._-]+', line.strip())] if m]; [importlib.metadata.version(p) for p in pkgs]" >nul 2>nul
if not errorlevel 1 goto :run_app

echo [初始化] 检测到缺少项目依赖，正在安装 requirements.txt（首次可能需要 1~2 分钟）...
"%PYTHON_EXE%" -m pip --version >nul 2>nul
if errorlevel 1 (
    "%PYTHON_EXE%" -m ensurepip --upgrade >nul 2>nul
)

"%PYTHON_EXE%" -m pip install -r requirements.txt
if errorlevel 1 (
    echo.
    echo [提示] 默认源安装失败，正在尝试使用清华镜像源重试...
    "%PYTHON_EXE%" -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple --trusted-host pypi.tuna.tsinghua.edu.cn
)
if errorlevel 1 (
    echo.
    echo [错误] 依赖安装失败，请检查网络连接或手动执行：
    echo   .venv\Scripts\python.exe -m pip install -r requirements.txt
    goto :fail
)
echo [初始化] 依赖安装完成，正在启动助手...
echo.

:run_app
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

:fail
echo.
pause
popd
exit /b 1
