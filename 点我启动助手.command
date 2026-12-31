#!/usr/bin/env bash
set -o pipefail

# 切换到脚本所在目录（支持访达 Finder 双击与中文/空格路径）
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

# 补充 macOS 常见 PATH（Apple Silicon Homebrew / Intel Homebrew / 官方 Python / 用户 CLI）
export PATH="/opt/homebrew/bin:/usr/local/bin:/Library/Frameworks/Python.framework/Versions/Current/bin:$HOME/.local/bin:$HOME/.npm-global/bin:$HOME/.volta/bin:$PATH"
export PYTHONUTF8=1
export PYTHONIOENCODING=utf-8
export LANG="${LANG:-en_US.UTF-8}"
export LC_ALL="${LC_ALL:-en_US.UTF-8}"

# 设置终端窗口标题
printf '\033]0;perf-copilot - 绩效与工作日志助手\007'

VENV_PY=".venv/bin/python"

pause_if_tty() {
    if [ -t 0 ]; then
        echo ""
        read -r -p "按回车键退出..." _ || true
    fi
}

is_python_310_plus() {
    local py_bin="$1"
    [ -n "$py_bin" ] || return 1
    "$py_bin" -c "import sys; sys.exit(0 if min(sys.version_info[:2], (3, 10)) == (3, 10) else 1)" >/dev/null 2>&1
}

find_base_python() {
    local candidates=(
        "/opt/homebrew/bin/python3"
        "/usr/local/bin/python3"
        "/Library/Frameworks/Python.framework/Versions/Current/bin/python3"
        "python3.14"
        "python3.13"
        "python3.12"
        "python3.11"
        "python3.10"
        "python3"
        "python"
    )
    local cand resolved
    for cand in "${candidates[@]}"; do
        if [[ "$cand" == /* ]]; then
            [ -x "$cand" ] || continue
            resolved="$cand"
        else
            resolved="$(command -v "$cand" 2>/dev/null || true)"
            [ -n "$resolved" ] || continue
            # 跳过 macOS 系统自带可能触发 Xcode 弹窗的 /usr/bin/python3，若后面没有其他版本再兜底
            if [ "$resolved" = "/usr/bin/python3" ]; then
                continue
            fi
        fi
        if is_python_310_plus "$resolved"; then
            printf '%s\n' "$resolved"
            return 0
        fi
    done

    # 最后兜底检查 /usr/bin/python3（仅当其真实存在且 >= 3.10，不主动触发未安装 CLT 的弹窗）
    if [ -x "/usr/bin/python3" ] && xcode-select -p >/dev/null 2>&1; then
        if is_python_310_plus "/usr/bin/python3"; then
            printf '%s\n' "/usr/bin/python3"
            return 0
        fi
    fi

    return 1
}

# 1. 检查项目内 .venv 虚拟环境是否可用（Python 3.10+）
NEED_CREATE_VENV=0
if [ -x "$VENV_PY" ]; then
    if ! is_python_310_plus "$VENV_PY"; then
        echo "[提示] 检测到现有 .venv 虚拟环境不可用，准备重新创建..."
        NEED_CREATE_VENV=1
    fi
else
    NEED_CREATE_VENV=1
fi

# 2. 若需创建 .venv，则查找本机 Python 3.10+ 并初始化
if [ "$NEED_CREATE_VENV" -eq 1 ]; then
    BASE_PYTHON="$(find_base_python || true)"
    if [ -z "$BASE_PYTHON" ]; then
        echo "[错误] 未检测到可用的 Python 3.10+ 环境。"
        echo "请先安装 Python 3.10 及以上版本（任选一种方式）："
        echo "  方式 1（推荐，Homebrew）：brew install python@3.12"
        echo "  方式 2（官网安装包）：https://www.python.org/downloads/macos/"
        echo "安装完成后，重新双击本脚本即可自动配置环境。"
        pause_if_tty
        exit 1
    fi

    if [ -d ".venv" ]; then
        rm -rf ".venv"
    fi
    echo "[初始化] 首次运行，正在创建虚拟环境 .venv（使用 $BASE_PYTHON）..."
    if ! "$BASE_PYTHON" -m venv .venv; then
        echo "[错误] 创建虚拟环境失败，请检查 Python 安装是否完整或当前目录是否有写入权限。"
        pause_if_tty
        exit 1
    fi
    if [ ! -x "$VENV_PY" ]; then
        echo "[错误] 虚拟环境创建完成，但未找到 $VENV_PY。"
        pause_if_tty
        exit 1
    fi
fi

# 3. 检查并自动安装 requirements.txt 依赖
if [ -f "requirements.txt" ]; then
    if ! "$VENV_PY" -c "import importlib.metadata, pathlib, re; lines = pathlib.Path('requirements.txt').read_text(encoding='utf-8-sig').splitlines(); pkgs = [m.group(0) for line in lines if line.strip() and not line.strip().startswith(('#', '-')) for m in [re.match(r'[A-Za-z0-9._-]+', line.strip())] if m]; [importlib.metadata.version(p) for p in pkgs]" >/dev/null 2>&1; then
        echo "[初始化] 检测到缺少项目依赖，正在安装 requirements.txt（首次可能需要 1~2 分钟）..."
        if ! "$VENV_PY" -m pip --version >/dev/null 2>&1; then
            "$VENV_PY" -m ensurepip --upgrade >/dev/null 2>&1 || true
        fi

        if ! "$VENV_PY" -m pip install -r requirements.txt; then
            echo ""
            echo "[提示] 默认源安装失败，正在尝试使用清华镜像源重试..."
            if ! "$VENV_PY" -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple --trusted-host pypi.tuna.tsinghua.edu.cn; then
                echo ""
                echo "[错误] 依赖安装失败，请检查网络连接或手动执行："
                echo "  .venv/bin/python -m pip install -r requirements.txt"
                pause_if_tty
                exit 1
            fi
        fi
        echo "[初始化] 依赖安装完成，正在启动助手..."
        echo ""
    fi
fi

# 4. 启动主程序（透传命令行参数，直接双击则进入交互菜单；兼容 macOS bash 3.2）
if [ $# -gt 0 ]; then
    "$VENV_PY" -m src.main "$@"
else
    "$VENV_PY" -m src.main
fi
EXIT_CODE=$?

if [ "$EXIT_CODE" -ne 0 ]; then
    echo ""
    echo "[提示] 程序已结束，退出码：$EXIT_CODE"
fi
pause_if_tty
exit "$EXIT_CODE"
