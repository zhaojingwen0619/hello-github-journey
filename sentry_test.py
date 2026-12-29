# 导入 os 模块，从本地 .env 保险箱读取 SENTRY_DSN 专属报警地址
import os
# 导入 load_dotenv，自动加载 .env 文件里的环境变量
from dotenv import load_dotenv
# 导入刚刚安装的 Sentry 官方黑匣子监控库
import sentry_sdk

# 1. 加载本地 .env 文件
load_dotenv()
SENTRY_DSN = os.getenv("SENTRY_DSN", "").strip().strip('"').strip("'")


def simulate_company_calculation():
    """故意模拟一次外业经费分摊除以 0 的代码故障，看看 Sentry 黑匣子能不能抓到现场！"""
    company_name = "西安施德普遥感科技有限公司"
    total_budget_yuan = 12800
    # 故意把参与人数写成 0（数学里除以 0 会立刻引发 ZeroDivisionError 崩溃！）
    team_members = 0

    print(f"⏳ 正在计算【{company_name}】人均外业预算...")
    per_person = total_budget_yuan / team_members
    return per_person


def main():
    if not SENTRY_DSN:
        print("❌ 还没在 .env 文件里找到 SENTRY_DSN！")
        print("👉 请先在 .env 最下面加上一行：SENTRY_DSN=https://你的专属地址")
        return

    # 2. 启动 Sentry 黑匣子探针（traces_sample_rate=1.0 代表 100% 记录性能与报错轨迹）
    sentry_sdk.init(
        dsn=SENTRY_DSN,
        traces_sample_rate=1.0,
    )
    print("🛡️ Sentry 7×24h 黑匣子已启动！准备故意触发一次模拟小故障...")

    try:
        simulate_company_calculation()
    except Exception as err:
        # 3. 捕获异常并主动把完整的“事故现场（第几行代码、当时的变量值）”立刻上报给 Sentry 云端
        event_id = sentry_sdk.capture_exception(err)
        # 确保程序退出前把报警数据包 100% 发送完毕
        sentry_sdk.flush(timeout=10)
        print("✅ 模拟故障已被黑匣子精准捕获并加密发往 Sentry 云端！")
        print(f"📌 事故追踪编号 (Event ID): {event_id}")
        print("🎉 快去浏览器打开 Sentry 左侧的【Issues】页面，3 秒内就能看到完整的案发现场报告啦！")


if __name__ == "__main__":
    main()
