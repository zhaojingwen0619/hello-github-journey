import os
from datetime import datetime
import certifi                          # 借用权威根证书，防止 Mac 版 Python 报 SSL 证书错
from dotenv import load_dotenv          # 从本地 .env 保险箱读取密码，不把密码写死在代码里
from pymongo import MongoClient         # MongoDB 官方 Python 驱动

# 1. 从 .env 保险箱读取连接地址（密码只留在本机，绝不传上 GitHub）
load_dotenv()
mongo_uri = os.getenv("MONGO_URI")

if not mongo_uri:
    raise ValueError("没找到 MONGO_URI，请检查 .env 文件是否建好并保存！")

# 2. 连接你在东京 AWS 上的 MongoDB Atlas 云数据库
client = MongoClient(mongo_uri, tlsCAFile=certifi.where(), serverSelectionTimeoutMS=10000)

# 3. 敲门测试（ping）：确认网络和密码 100% 通了
client.admin.command("ping")
print("✅ 成功连上 MongoDB Atlas 东京云数据库！")

# 4. 选中一个库（step_company_db）和一张表（field_logs），不存在会自动建好
db = client["step_company_db"]
collection = db["field_logs"]

# 5. 往云端写入一条模拟外业踏勘记录（就像往 Excel 里新加一行）
new_record = {
    "项目": "秦岭生态遥感踏勘",
    "公司": "西安施德普遥感",
    "负责人": "张工",
    "费用_元": 1850,
    "记录时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
}
insert_result = collection.insert_one(new_record)
print("📝 已写入云端！系统分配的唯一编号 ID:", insert_result.inserted_id)

# 6. 再从云端把所有记录查出来打印看看（证明真存进去了！）
print("\n☁️ 当前云数据库里的所有记录：")
for row in collection.find():
    print(f"- {row['记录时间']} | {row['公司']} | {row['项目']} | {row['负责人']} | {row['费用_元']}元")