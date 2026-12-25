@echo off
chcp 65001 >nul
cd /d "%~dp0.."
del "%USERPROFILE%\Desktop\PDF转换工具.lnk" 2>nul
rmdir /s /q .venv 2>nul
rmdir /s /q runtime 2>nul
rmdir /s /q web\node_modules 2>nul
echo 已移除桌面快捷方式、虚拟环境、运行产物与前端依赖目录。
echo 源码目录保留，如需彻底删除请手动移除本文件夹。
pause
