@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ==============================================
echo   暗流系统 - 一键启动
echo ==============================================

:: 1. Flask
netstat -ano | find ":5000" | find "LISTENING" >nul 2>&1
if errorlevel 1 (
    echo [1/2] 正在启动暗流服务...
    start "" /min "F:\python\ana\python.exe" app.py
    timeout /t 4 /nobreak >nul
    netstat -ano | find ":5000" | find "LISTENING" >nul 2>&1
    if errorlevel 1 (
        echo       服务启动失败，请检查 Python 环境
        pause
        exit /b 1
    )
    echo       服务启动成功
) else (
    echo [1/2] 服务已在运行
)

:: 2. 公网隧道
python_cmd=F:\python\ana\python.exe
echo [2/2] 启动公网隧道...
%python_cmd% start_tunnel.py
pause