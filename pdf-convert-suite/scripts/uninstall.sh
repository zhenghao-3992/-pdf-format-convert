#!/usr/bin/env bash
set -e
cd "$(dirname "$0")/.."
rm -f "$HOME/.local/bin/pdf-convert"
rm -f "$HOME/.local/share/applications/pdf-convert.desktop"
rm -rf .venv runtime web/node_modules
echo "已移除命令入口、应用菜单项、虚拟环境、运行产物与前端依赖目录。"
echo "源码目录保留，如需彻底删除请手动移除本文件夹。"
