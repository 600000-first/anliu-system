# -*- coding: utf-8 -*-
"""
start_tunnel.py - cloudflared 公网隧道启动脚本

【文件用途】
    把本机运行的暗流系统（http://127.0.0.1:5000）通过 cloudflared 暴露到公网，
    生成形如 https://xxx.trycloudflare.com 的临时公网地址，供不在同一局域网的人访问。

【启动方式】
    先确保暗流服务已启动（python app.py），再运行：
    python start_tunnel.py
    脚本会打印公网地址并自动复制到剪贴板。

【注意事项】
    - 免费隧道地址每次重启会变化，需重新获取；
    - 需联网可达 Cloudflare 边缘节点；
    - 本机若已存在 cloudflared 进程，脚本会复用其日志中的地址，避免重复启动。
"""
import subprocess, re, os, time, sys

BASE = os.path.dirname(os.path.abspath(__file__))
CF = r"C:\Program Files (x86)\cloudflared\cloudflared.exe"
LOG = os.path.join(BASE, "temp", "cf_tunnel.log")
os.makedirs(os.path.dirname(LOG), exist_ok=True)

# 检查是否已有 cloudflared 在运行
# 若本机已有 cloudflared 进程（例如之前启动过隧道未关闭），则不重复启动新进程，
# 而是读取上次隧道日志 temp/cf_tunnel.log 中记录的临时公网地址直接复用。
existing = subprocess.run(['tasklist', '/FI', 'IMAGENAME eq cloudflared.exe'], capture_output=True, text=True)
if 'cloudflared' in existing.stdout:
    # 已有进程，尝试读取已有日志获取 URL
    for _ in range(3):
        try:
            with open(LOG, "r", encoding="utf-8", errors="ignore") as f:
                txt = f.read()
            m = re.search(r'https://[a-z0-9-]+\.trycloudflare\.com', txt)
            if m:
                print()
                print(f"  公网地址: {m.group(0)}")
                print("  (发给任何手机/电脑，浏览器打开即可使用)")
                print()
                print("  局域网地址: http://192.168.3.75:5000 (同一WiFi下使用)")
                sys.exit(0)
        except:
            pass
        time.sleep(1)

# 启动 cloudflared
# 以 127.0.0.1:5000 为上游地址启动临时隧道（trycloudflare.com 免费域），
# 进程不阻塞本脚本（Popen），隧道日志持续写入 temp/cf_tunnel.log。
with open(LOG, "wb") as f:
    subprocess.Popen(
        [CF, "tunnel", "--url", "http://127.0.0.1:5000", "--no-autoupdate"],
        stdout=f, stderr=subprocess.STDOUT,
        cwd=BASE,
    )
print("等待公网隧道建立...")

# 读取 URL
# 轮询隧道日志，等待 cloudflared 输出 trycloudflare.com 公网地址（最多约 20 秒）。
# 成功则打印地址并复制到剪贴板；失败提示查看日志排查网络问题。
url = None
for _ in range(40):
    time.sleep(0.5)
    try:
        with open(LOG, "r", encoding="utf-8", errors="ignore") as f:
            txt = f.read()
        m = re.search(r'https://[a-z0-9-]+\.trycloudflare\.com', txt)
        if m:
            url = m.group(0)
            break
    except:
        pass

if url:
    print()
    print(f"  公网地址: {url}")
    print("  (发给任何手机/电脑，浏览器打开即可使用)")
    print()
    print("  局域网地址: http://192.168.3.75:5000 (同一WiFi下使用)")
    try:
        subprocess.run(['powershell', '-Command', f"Set-Clipboard '{url}'"], capture_output=True)
        print("  地址已复制到剪贴板")
    except:
        pass
else:
    print("隧道启动失败，请检查网络并查看 temp\\cf_tunnel.log")
print()
print("提示: 关闭本窗口不影响使用，隧道在后台持续运行。")
