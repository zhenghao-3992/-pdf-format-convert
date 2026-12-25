#!/usr/bin/env bash
set -e
cd "$(dirname "$0")/.."
if [ -x .venv/bin/python ]; then
  exec .venv/bin/python -m server.main
fi
exec python3 -m server.main
