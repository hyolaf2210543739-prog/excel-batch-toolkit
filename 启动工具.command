#!/bin/bash
# 双击运行图形界面（macOS）
cd "$(dirname "$0")" || exit 1

PY="${PYTHON:-/Users/olaf/.dsh/dsh-runtimes/dsh-primary-runtime/dependencies/python/bin/python3}"
if [ ! -x "$PY" ]; then
  PY="$(command -v python3)"
fi
if [ -z "$PY" ]; then
  echo "没找到 python3，请先安装 Python 3（https://www.python.org/downloads/）"
  read -r -p "按回车退出…" _
  exit 1
fi

"$PY" -c "import pandas, openpyxl" 2>/dev/null || {
  echo "正在安装依赖 pandas / openpyxl …"
  "$PY" -m pip install --quiet pandas openpyxl || {
    echo "依赖安装失败，请手动执行：$PY -m pip install pandas openpyxl"
    read -r -p "按回车退出…" _
    exit 1
  }
}

exec "$PY" gui.py
