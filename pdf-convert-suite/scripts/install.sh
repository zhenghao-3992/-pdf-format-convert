#!/usr/bin/env bash
set -e
cd "$(dirname "$0")/.."
APP_DIR="$(pwd)"
bash scripts/setup.sh

BIN="$HOME/.local/bin"
mkdir -p "$BIN"
cat > "$BIN/pdf-convert" <<RUN
#!/usr/bin/env bash
cd "$APP_DIR"
if [ -x .venv/bin/python ]; then exec .venv/bin/python -m server.main; fi
exec python3 -m server.main
RUN
chmod +x "$BIN/pdf-convert"
echo "已安装命令：pdf-convert"

APPS="$HOME/.local/share/applications"
if [ -d "$APPS" ]; then
  cat > "$APPS/pdf-convert.desktop" <<DESK
[Desktop Entry]
Type=Application
Name=PDF 转换工具
Comment=PDF 与 Office 双向转换
Exec=$BIN/pdf-convert
Terminal=true
Categories=Office;Utility;
DESK
  echo "已添加到应用菜单"
fi

echo
echo "启动：终端运行 pdf-convert，浏览器打开 http://127.0.0.1:8000/"
