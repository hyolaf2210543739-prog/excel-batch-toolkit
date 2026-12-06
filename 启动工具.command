#!/bin/bash
# 双击运行图形界面（macOS）。Windows/Linux 直接：python3 gui.py
cd "$(dirname "$0")" || exit 1

PY="${PYTHON:-python3}"
if ! command -v "$PY" >/dev/null 2>&1; then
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
