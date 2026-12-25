#!/usr/bin/env bash
# 把本目录装成一个开机自启的用户级服务（systemd）。
# 用法：bash scripts/install-service.sh         安装并立即启动
#       bash scripts/install-service.sh --remove 取消开机自启并停止
set -e

ROOT="$(cd "$(dirname "$0")/.." && pwd)"
PY="$ROOT/.venv/bin/python"
NAME="pdf-convert.service"
UNIT_DIR="${XDG_CONFIG_HOME:-$HOME/.config}/systemd/user"
UNIT="$UNIT_DIR/$NAME"
PORT="${PDFCONV_PORT:-8000}"

if [ "${1:-}" = "--remove" ]; then
  systemctl --user disable --now "$NAME" 2>/dev/null || true
  rm -f "$UNIT"
  systemctl --user daemon-reload
  echo "已取消开机自启并停止：$NAME"
  exit 0
fi

if [ ! -x "$PY" ]; then
  echo "找不到虚拟环境：$PY"
  echo "请先在项目目录执行 bash scripts/setup.sh 装好依赖"
  exit 1
fi

mkdir -p "$UNIT_DIR" "$ROOT/runtime"

cat > "$UNIT" <<EOF
[Unit]
Description=PDF Convert Suite（本地 PDF / Office 转换服务）
Documentation=file://$ROOT/README.md
After=network.target

[Service]
Type=simple
WorkingDirectory=$ROOT
Environment=PDFCONV_PORT=$PORT
Environment=PYTHONUNBUFFERED=1
ExecStart=$PY -m server.main
Restart=on-failure
RestartSec=3
StandardOutput=append:$ROOT/runtime/server.log
StandardError=append:$ROOT/runtime/server.log

[Install]
WantedBy=default.target
EOF

systemctl --user daemon-reload
systemctl --user enable --now "$NAME"

# 未登录桌面时也要能在开机阶段拉起
if ! loginctl show-user "$USER" -p Linger 2>/dev/null | grep -q "Linger=yes"; then
  sudo loginctl enable-linger "$USER" \
    || echo "提示：未开启 linger，可手动执行 sudo loginctl enable-linger $USER"
fi

sleep 2
echo "== 运行状态 =="
systemctl --user is-active "$NAME" || true
echo "== 开机自启 =="
systemctl --user is-enabled "$NAME" || true
echo "== 地址 =="
echo "http://127.0.0.1:${PORT}/"
echo "取消自启：bash scripts/install-service.sh --remove"