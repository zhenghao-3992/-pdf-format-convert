#!/usr/bin/env bash
set -e
cd "$(dirname "$0")/.."
PORT="${PDFCONV_PORT:-8000}"
URL="http://127.0.0.1:${PORT}/"

is_up() { curl -s -m 2 "http://127.0.0.1:${PORT}/api/health" >/dev/null 2>&1; }

if is_up; then
  echo "服务已在运行：${URL}"
else
  if [ -x .venv/bin/python ]; then PY=.venv/bin/python; else PY=python3; fi
  mkdir -p runtime
  echo "启动服务端…"
  PDFCONV_PORT="$PORT" setsid nohup "$PY" -m server.main > runtime/server.log 2>&1 &
  for _ in $(seq 1 60); do
    sleep 0.5
    if is_up; then break; fi
  done
  if ! is_up; then
    echo "启动失败，日志末尾："
    tail -20 runtime/server.log 2>/dev/null
    exit 1
  fi
  echo "已启动，日志：runtime/server.log"
fi

echo "界面地址：${URL}"
if command -v xdg-open >/dev/null 2>&1; then
  xdg-open "$URL" >/dev/null 2>&1 || true
elif command -v open >/dev/null 2>&1; then
  open "$URL" >/dev/null 2>&1 || true
fi
