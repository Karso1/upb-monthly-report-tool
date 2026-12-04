#!/bin/bash
set -e
cd -- "$(dirname -- "$0")"
export PYTHONDONTWRITEBYTECODE=1
TASK_PYTHON=""
TASK_BOOTSTRAP=""
for candidate in "$PWD/.venv/bin/python3" "$HOME/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3" /opt/homebrew/bin/python3 /usr/local/bin/python3 "$(command -v python3 || true)" /usr/bin/python3; do
  if [ -x "$candidate" ] && "$candidate" -c 'import sys; assert sys.version_info >= (3,10)' >/dev/null 2>&1; then
    if [ -z "$TASK_BOOTSTRAP" ]; then TASK_BOOTSTRAP="$candidate"; fi
    if ! "$candidate" -c 'import openpyxl,PIL' >/dev/null 2>&1; then continue; fi
    TASK_PYTHON="$candidate"
    break
  fi
done
if [ -z "$TASK_PYTHON" ]; then
  echo '首次使用需要 Python 3.10+、openpyxl 和 Pillow。现在创建此文件夹专用环境并安装依赖。'
  if [ -z "$TASK_BOOTSTRAP" ] || ! "$TASK_BOOTSTRAP" -c 'import sys; assert sys.version_info >= (3,10)' >/dev/null 2>&1; then
    echo '请先安装 Python 3.10 或更高版本，再双击此文件。'
    read -r -p '按回车退出…'
    exit 1
  fi
  "$TASK_BOOTSTRAP" -m venv .venv
  .venv/bin/python3 -m pip install -r requirements.txt
  TASK_PYTHON="$PWD/.venv/bin/python3"
fi
"$TASK_PYTHON" app/main.py
read -r -p '程序已停止，按回车关闭…'
