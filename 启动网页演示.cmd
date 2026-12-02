@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 正在启动【智慧林草系统】Web 控制台 (http://127.0.0.1:8765)...
echo 关闭本窗口即可停止服务。
start "" http://127.0.0.1:8765
python -m app.http_api --port 8765
pause
