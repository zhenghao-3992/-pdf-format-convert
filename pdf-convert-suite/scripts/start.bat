@echo off
chcp 65001 >nul
cd /d "%~dp0.."
set "URL=http://127.0.0.1:8000/"
if exist ".venv\Scripts\python.exe" (set "PY=.venv\Scripts\python.exe") else (set "PY=python")
curl -s -m 2 "%URL%api/health" >nul 2>&1
if %errorlevel%==0 (
  echo 服务已在运行：%URL%
) else (
  echo 启动服务端…
  start "PDF 转换服务" /min "%PY%" -m server.main
  timeout /t 6 >nul
)
start "" "%URL%"
