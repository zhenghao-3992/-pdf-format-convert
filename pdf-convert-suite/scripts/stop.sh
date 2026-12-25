#!/usr/bin/env bash
set -e
cd "$(dirname "$0")/.."
PORT="${PDFCONV_PORT:-8000}"
pids=$(ss -ltnp 2>/dev/null | grep ":${PORT} " | grep -o 'pid=[0-9]*' | cut -d= -f2 | sort -u || true)
if [ -z "$pids" ]; then
  pids=$(pgrep -f "server.main" || true)
fi
if [ -z "$pids" ]; then
  echo "没有在运行的服务端"
  exit 0
fi
for p in $pids; do kill "$p" 2>/dev/null || true; done
sleep 1
for p in $pids; do kill -9 "$p" 2>/dev/null || true; done
echo "已停止：$(echo $pids | tr '\n' ' ')"
