' 暗流系统开机静默自启脚本：启动 Flask + cloudflared 隧道（隐藏窗口）
Set ws = CreateObject("Wscript.Shell")
baseDir = "C:\Users\20366\AppData\Roaming\Tencent\Marvis\User\oAN1i2UcuZYviq0XcfTl3jN2i0S0\workspace\conv_19fd6df1b94_064242b2b487\output\暗流信息核对系统"
ws.CurrentDirectory = baseDir

' 1. 启动 Flask（若已运行则忽略）
ws.Run "cmd /c netstat -ano | findstr :5000 | findstr LISTENING >nul 2>&1 || ""F:\python\ana\python.exe"" app.py", 0, False
WScript.Sleep 6000

' 2. 启动公网隧道（若已有进程，start_tunnel.py 会自动读取并显示当前地址到日志）
ws.Run """F:\python\ana\python.exe"" start_tunnel.py", 0, False
