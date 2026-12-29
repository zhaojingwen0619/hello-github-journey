import io
import os
from datetime import datetime
import certifi
import pandas as pd
import plotly.express as px
import streamlit as st
from bson import ObjectId                 # 用来识别 MongoDB 每条数据的唯一 ID（方便删除测试数据）
from dotenv import load_dotenv
from openpyxl.styles import Alignment, Font, PatternFill
from pymongo import MongoClient

# 如果本地或服务器配置了 SENTRY_DSN 且安装了 sentry-sdk，自动开启 7×24h 线上报错黑匣子守护
load_dotenv()
try:
    import sentry_sdk

    _sentry_dsn = os.getenv("SENTRY_DSN", "").strip().strip('"').strip("'")
    if _sentry_dsn:
        sentry_sdk.init(dsn=_sentry_dsn, traces_sample_rate=1.0)
except ImportError:
    pass

# 1. 页面基础配置
st.set_page_config(page_title="施德普 & 金罗盘 · 云端费用工作台", page_icon="☁️", layout="wide")
# 安全门禁密码锁：上线公网后，只有输对 .env 里 APP_PASSWORD 的自己人才能解锁看数据
load_dotenv()
app_password = os.getenv("APP_PASSWORD")
if app_password and not st.session_state.get("unlocked"):
    st.title("🔒 施德普 & 金罗盘 · 云端记账安全登录")
    pwd_input = st.text_input("请输入访问密码", type="password")
    if st.button("解锁进入"):
        if pwd_input == app_password:
            st.session_state["unlocked"] = True
            st.rerun()
        else:
            st.error("密码不对，请重试！")
    st.stop()   # 没解锁前，后面的云端账本和图表代码绝对不会执行
st.title("☁️ 双公司云端协同记账与实时看板")
st.caption("数据实时存储在你的东京 MongoDB Atlas 云数据库 · 网页录入即保存，关机也不丢")

# 2. 缓存数据库连接（避免每次点击按钮都重新握手，速度更快）
@st.cache_resource
def get_collection():
    load_dotenv()
    mongo_uri = os.getenv("MONGO_URI")
    if not mongo_uri:
        return None
    client = MongoClient(mongo_uri, tlsCAFile=certifi.where(), serverSelectionTimeoutMS=10000)
    return client["step_company_db"]["field_logs"]

# 3. 小助手：把当前表格打包成带蓝底表头的 Excel 供下载
def build_excel_bytes(df: pd.DataFrame) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="云端费用明细", index=False)
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
        ws = writer.book.active
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for col in ws.columns:
            max_w = max(sum(2 if ord(ch) > 127 else 1 for ch in str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = max(max_w + 4, 10)
    return buffer.getvalue()

# 4. 建立云端连接
collection = get_collection()
if collection is None:
    st.error("没有在 .env 里找到 MONGO_URI，请检查本地 .env 文件！")
    st.stop()

# 5. 左侧边栏：新建“📝 录入一笔新费用”表单，直接写入东京云端
with st.sidebar:
    st.header("📝 录入一笔新费用")
    with st.form("add_record_form", clear_on_submit=True):
        company = st.selectbox("归属公司", ["西安施德普遥感", "陕西金罗盘生态"])
        project = st.text_input("项目名称", placeholder="例如：秦岭矿山生态修复监测")
        region = st.text_input("区域/地点", value="西安/秦岭", placeholder="例如：商洛C区")
        category = st.selectbox("费用类别", ["设备租赁", "无人机耗材", "差旅交通", "外业餐饮", "专家评审", "其他"])
        note = st.text_input("明细说明", placeholder="例如：多光谱电池采购")
        amount = st.number_input("金额（元）", min_value=0, step=50, value=500)
        person = st.text_input("经办人", placeholder="例如：张工")
        submitted = st.form_submit_button("☁️ 立即保存到云端", use_container_width=True)

        if submitted:
            if not project.strip() or not person.strip():
                st.warning("请至少填好【项目名称】和【经办人】再提交！")
            else:
                new_doc = {
                    "公司": company,
                    "项目": project.strip(),
                    "区域": region.strip() or "未填写",
                    "费用类别": category,
                    "明细说明": note.strip() or "无",
                    "费用_元": int(amount),
                    "经办人": person.strip(),
                    "记录时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                }
                collection.insert_one(new_doc)
                st.success("✅ 已成功写入 MongoDB 云数据库！")
                st.rerun()   # 立刻刷新页面，让右边图表马上出现刚写的新记录

# 6. 从云端拉取所有记录（按记录时间倒序，最新的排最上面）
raw_docs = list(collection.find().sort("记录时间", -1))

if not raw_docs:
    st.info("👈 云端账本目前是空的，请在左侧录入第一笔记录！")
    st.stop()

df = pd.DataFrame(raw_docs)
df["记录ID"] = df["_id"].astype(str)

# 兼容昨天 Day 15 写入的第一条老记录（补全它当时没填的几个新字段）
default_cols = {
    "记录时间": "未知",
    "公司": "西安施德普遥感",
    "项目": "未命名项目",
    "区域": "未填写",
    "费用类别": "其他",
    "明细说明": "-",
    "费用_元": 0,
    "经办人": "未知",
}
for col_name, default_val in default_cols.items():
    if col_name not in df.columns:
        df[col_name] = default_val
    else:
        df[col_name] = df[col_name].fillna(default_val)

# 7. 顶部按公司筛选
all_companies = ["全部公司"] + sorted(df["公司"].unique().tolist())
chosen_company = st.selectbox("🏢 切换查看公司账本", all_companies)
view_df = df if chosen_company == "全部公司" else df[df["公司"] == chosen_company]

# 8. 核心指标卡片
k1, k2, k3, k4 = st.columns(4)
k1.metric("云端累计支出", f"{view_df['费用_元'].sum():,.0f} 元")
k2.metric("已入账笔数", f"{len(view_df)} 笔")
k3.metric("涉及项目数", f"{view_df['项目'].nunique()} 个")
k4.metric("经办人数", f"{view_df['经办人'].nunique()} 人")

# 9. 实时交互图表
c1, c2 = st.columns(2)
with c1:
    by_proj = view_df.groupby("项目", as_index=False)["费用_元"].sum()
    fig_bar = px.bar(by_proj, x="项目", y="费用_元", color="项目", text="费用_元", title="各项目累计支出（元）")
    fig_bar.update_traces(texttemplate="%{text:,.0f}", textposition="outside")
    fig_bar.update_layout(showlegend=False)
    st.plotly_chart(fig_bar, width="stretch")

with c2:
    by_cat = view_df.groupby("费用类别", as_index=False)["费用_元"].sum()
    fig_pie = px.pie(by_cat, names="费用类别", values="费用_元", hole=0.45, title="费用类别占比")
    st.plotly_chart(fig_pie, width="stretch")

# 10. 云端明细表 & 下载 Excel
display_cols = ["记录时间", "公司", "项目", "区域", "费用类别", "明细说明", "费用_元", "经办人"]
clean_df = view_df[display_cols]

st.subheader("📋 云端实时明细表")
st.dataframe(clean_df, width="stretch", hide_index=True)

st.download_button(
    label="📥 一键导出云端账本为精装修 Excel",
    data=build_excel_bytes(clean_df),
    file_name="双公司云端费用实时总表.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

# 11. 实用小功能：清理误填的测试数据
with st.expander("🗑️ 需要删除某条测试记录？点这里"):
    options = {
        f"{row['记录时间']} | {row['公司']} | {row['项目']} | {row['费用_元']}元": row["记录ID"]
        for _, row in view_df.iterrows()
    }
    target_label = st.selectbox("选择要从云端删除的一条记录", list(options.keys()))
    if st.button("确认从云端删除该条"):
        collection.delete_one({"_id": ObjectId(options[target_label])})
        st.success("已从云端删除！")
        st.rerun()