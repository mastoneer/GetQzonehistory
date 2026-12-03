#!/usr/bin/env bash
# Linux / macOS / Termux 启动脚本
set -e
cd "$(dirname "$0")"

if [ -x ".venv/bin/python" ]; then
    PY=".venv/bin/python"
    # 某些沙箱/特殊环境下 venv 检测会失效，这里做一次自愈
    if ! "$PY" -c 'import requests, bs4, openpyxl, PIL' >/dev/null 2>&1; then
        VENV_SITE=$(ls -d "$PWD"/.venv/lib/python*/site-packages 2>/dev/null | head -1)
        if [ -n "$VENV_SITE" ]; then
            export PYTHONPATH="$VENV_SITE${PYTHONPATH:+:$PYTHONPATH}"
        fi
    fi
elif command -v python3 >/dev/null 2>&1; then
    PY=python3
else
    PY=python
fi

exec "$PY" main.py "$@"
