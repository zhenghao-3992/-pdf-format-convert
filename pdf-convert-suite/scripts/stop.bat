@echo off
chcp 65001 >nul
taskkill /FI "WINDOWTITLE eq PDF 转换服务*" /T /F >nul 2>&1
echo 已尝试停止服务端窗口
