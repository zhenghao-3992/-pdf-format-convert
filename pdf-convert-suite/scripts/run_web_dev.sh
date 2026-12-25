#!/usr/bin/env bash
set -e
cd "$(dirname "$0")/../web"
if [ ! -d node_modules ]; then
  echo "首次运行，安装前端依赖"
  npm install
fi
echo "开发服务启动后访问 http://127.0.0.1:5173 ，接口请求会转发到 8000"
exec npm run dev
