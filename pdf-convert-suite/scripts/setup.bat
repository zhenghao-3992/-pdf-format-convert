@echo off
chcp 65001 >nul
cd /d "%~dp0.."
if not exist ".venv\Scripts\python.exe" (
  echo 创建虚拟环境 .venv
  python -m venv .venv
)
echo 安装依赖
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\pip.exe" install -r requirements.txt
echo.
echo 完成。双击 scripts\run_server.bat 启动服务端。
pause
