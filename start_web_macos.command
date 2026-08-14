#!/bin/zsh
set -e
cd "${0:A:h}"

if ! command -v python3 >/dev/null 2>&1; then
  echo "未检测到 Python 3，请先安装 Python 3.12。"
  read "?按回车键退出..."
  exit 1
fi

if [[ ! -x ".venv/bin/python" ]]; then
  echo "首次运行，正在创建独立运行环境..."
  python3 -m venv .venv
fi

if ! .venv/bin/python -c "import numpy,pandas,openpyxl,xlsxwriter" >/dev/null 2>&1; then
  echo "首次运行，正在安装所需组件，请保持网络连接..."
  .venv/bin/python -m pip install --upgrade pip
  .venv/bin/python -m pip install -r requirements-portable.txt
fi

if [[ -f "FILE_SHA256SUMS.txt" && -f "validate_project.py" ]]; then
  .venv/bin/python validate_project.py
fi
.venv/bin/python -m retail_calc_web.app &
SERVER_PID=$!
trap 'kill "$SERVER_PID" 2>/dev/null || true' EXIT INT TERM

for _ in {1..30}; do
  if .venv/bin/python -c 'import urllib.request; urllib.request.urlopen("http://127.0.0.1:8765/", timeout=1)' >/dev/null 2>&1; then
    open "http://127.0.0.1:8765/"
    wait "$SERVER_PID"
    exit $?
  fi
  sleep 1
done

echo "网页版启动超时，请把本窗口的完整提示发回排查。"
wait "$SERVER_PID"
