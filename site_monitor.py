import os
import ssl
import socket
import time
import urllib.request
from datetime import datetime, timezone
from urllib.parse import urlparse

# 解决 Mac 版 Python 默认找不到本地根证书的问题（GitHub 云端会自动回退用系统默认证书）
try:
    import certifi
    SSL_CTX = ssl.create_default_context(cafile=certifi.where())
except ImportError:
    SSL_CTX = ssl.create_default_context()

# 1. 要巡检的公司官网清单（以后有新网站直接往这里加一行就行）
SITES = [
    ("西安施德普遥感官网", "https://steprs.me"),
    ("陕西金罗盘生态官网", "https://goldencompass.tech"),
]

# 2. 定义检查函数：同时测“网页通不通、耗时几毫秒、HTTPS证书还剩几天到期”
def check_site(name: str, url: str) -> dict:
    hostname = urlparse(url).hostname
    start = time.perf_counter()

    # A. 测试网页访问状态和响应速度（传入我们准备好的 SSL_CTX 证书上下文）
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (SiteMonitor/1.0)"})
        with urllib.request.urlopen(req, timeout=15, context=SSL_CTX) as resp:
            status_code = resp.status
        latency_ms = round((time.perf_counter() - start) * 1000)
        status_text = "✅ 正常" if status_code == 200 else f"⚠️ 状态码 {status_code}"
    except Exception as e:
        return {"name": name, "url": url, "status": f"❌ 访问失败: {e}", "latency": "-", "ssl_days": "-"}

    # B. 检查 HTTPS 小绿锁证书还有多少天到期（提前防过期）
    ssl_days_text = "未知"
    try:
        with socket.create_connection((hostname, 443), timeout=10) as sock:
            with SSL_CTX.wrap_socket(sock, server_hostname=hostname) as ssock:
                cert = ssock.getpeercert()
        expire_dt = datetime.strptime(cert["notAfter"], "%b %d %H:%M:%S %Y %Z").replace(tzinfo=timezone.utc)
        days_left = (expire_dt - datetime.now(timezone.utc)).days
        ssl_days_text = f"{days_left} 天"
    except Exception:
        ssl_days_text = "暂未获取"

    return {
        "name": name,
        "url": url,
        "status": status_text,
        "latency": f"{latency_ms} ms",
        "ssl_days": ssl_days_text,
    }

# 3. 逐个巡检并整理成漂亮报告
now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
results = [check_site(name, url) for name, url in SITES]

lines = [
    f"### 🌐 公司官网巡检报告（{now_str}）",
    "",
    "| 网站名称 | 网址 | 运行状态 | 响应速度 | SSL 证书剩余 |",
    "| --- | --- | --- | --- | --- |",
]
for r in results:
    lines.append(f"| {r['name']} | {r['url']} | {r['status']} | {r['latency']} | {r['ssl_days']} |")

report_md = "\n".join(lines)
print(report_md)

# 4. 如果此刻正运行在 GitHub 云端机器人上，把报告直接展示在 GitHub Actions 网页汇总页里
summary_file = os.environ.get("GITHUB_STEP_SUMMARY")
if summary_file:
    with open(summary_file, "a", encoding="utf-8") as f:
        f.write(report_md + "\n")