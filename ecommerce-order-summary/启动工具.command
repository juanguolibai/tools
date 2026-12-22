#!/bin/bash

pause_on_error() {
    printf '\n启动失败。请查看上方错误，按回车关闭窗口。\n'
    read -r
    exit 1
}

cd -- "$(dirname -- "$0")" || pause_on_error
export PYTHONUTF8=1
export PYTHONUNBUFFERED=1

python_path=".venv-mac/bin/python"

if [ ! -x "$python_path" ]; then
    if ! command -v python3 >/dev/null 2>&1; then
        printf '找不到 Python 3，请先安装 Python 3.10 或更高版本。\n'
        pause_on_error
    fi
    if ! python3 -c 'import sys; sys.exit(sys.version_info < (3, 10))'; then
        printf '请使用 Python 3.10 或更高版本。\n'
        pause_on_error
    fi
    printf '正在创建 Mac 专用的 Python 虚拟环境…\n'
    python3 -m venv .venv-mac || pause_on_error
fi

if ! "$python_path" -c 'import flask, openpyxl' >/dev/null 2>&1; then
    printf '正在安装 Flask 和 openpyxl…\n'
    "$python_path" -m pip install -r requirements.txt || pause_on_error
fi

"$python_path" app.py --open-browser || pause_on_error
