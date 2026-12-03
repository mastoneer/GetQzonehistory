#!/usr/bin/env bash
# Linux / macOS / Termux 安装脚本
set -euo pipefail
cd "$(dirname "$0")"

is_termux() {
    [ -n "${TERMUX_VERSION:-}" ] && return 0
    case "${PREFIX:-}" in
        *com.termux*) return 0 ;;
    esac
    return 1
}

if is_termux; then
    echo "检测到 Termux，安装系统依赖..."
    pkg update -y || true
    # python-pillow 由 Termux 提供；若源里没有则回退到 pip 安装
    pkg install -y python python-pillow || pkg install -y python
    python -m pip install --upgrade pip
    pip install -r requirements.txt
    echo
    echo "安装完成。运行: ./run.sh"
    exit 0
fi

PYTHON="${PYTHON:-python3}"
if ! command -v "$PYTHON" >/dev/null 2>&1; then
    echo "未找到 python3，请先安装 Python 3.9 或更高版本。"
    exit 1
fi

echo "使用 $PYTHON 创建虚拟环境..."
"$PYTHON" -m venv .venv
./.venv/bin/python -m pip install --upgrade pip
./.venv/bin/pip install -r requirements.txt
echo
echo "安装完成。运行: ./run.sh"
