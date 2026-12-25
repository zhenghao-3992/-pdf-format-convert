#!/usr/bin/env bash
set -e
cd "$(dirname "$0")/.."
URL="http://127.0.0.1:8000/"
echo "在浏览器打开 $URL"
if command -v xdg-open >/dev/null 2>&1; then
  xdg-open "$URL"
elif command -v open >/dev/null 2>&1; then
  open "$URL"
else
  echo "当前环境没有浏览器命令，请手动访问 $URL"
fi
