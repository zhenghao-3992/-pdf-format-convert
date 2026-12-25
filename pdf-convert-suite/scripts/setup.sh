#!/usr/bin/env bash
set -e
cd "$(dirname "$0")/.."
PY=${PYTHON:-python3}
if [ ! -d .venv ]; then
  echo "创建虚拟环境 .venv"
  "$PY" -m venv .venv
fi
echo "安装依赖"
.venv/bin/python -m pip install --upgrade pip
.venv/bin/pip install -r requirements.txt
echo
echo "完成。启动服务端：bash scripts/run_server.sh"
echo "起桌面客户端：bash scripts/run_client.sh"
