@echo off
chcp 65001 >nul
cd /d "%~dp0.."
call scripts\setup.bat
set "APP=%CD%"
powershell -NoProfile -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\PDF转换工具.lnk'); $s.TargetPath='%APP%\.venv\Scripts\python.exe'; $s.Arguments='-m server.main'; $s.WorkingDirectory='%APP%'; $s.IconLocation='%SystemRoot%\System32\shell32.dll,70'; $s.Save()"
echo.
echo 已创建桌面快捷方式：PDF转换工具
echo 双击后等控制台出现 Uvicorn running，浏览器访问 http://127.0.0.1:8000/
pause
