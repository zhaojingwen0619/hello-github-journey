import io                                 # 内存虚拟文件流：导出 Excel 给网页下载时不用落盘存临时文件
from pathlib import Path
import pandas as pd
import plotly.express as px
import streamlit as st                    # 今天的主角：用纯 Python 写交互网站的神器
from openpyxl.styles import Font, PatternFill, Alignment

# 1. 设置网页标签页标题、小图标和宽屏布局（必须放在代码第一行 streamlit 命令）
st.set_page_config(page_title="施德普遥感 · 表格汇总工作台", page_icon="📊", layout="wide")

st.title("📊 西安施德普遥感 · 多表一键合并与可视化工作台")
st.caption("把零散的 Excel / CSV 拖进左侧，即可实时筛选图表并一键导出精装修汇总报表")

# 2. 定义小助手函数：把筛选后的数据打包成带蓝底表头的 Excel 字节流，供网页点击下载
def build_excel_bytes(df: pd.DataFrame) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="筛选明细表", index=False)

        # 如果包含区域、类别和金额列，自动多生成两张汇总页签
        if {"区域", "费用类别", "金额_元"}.issubset(df.columns):
            by_region = df.groupby("区域", as_index=False).agg(笔数=("金额_元", "count"), 总金额_元=("金额_元", "sum"))
            by_cat = df.groupby("费用类别", as_index=False).agg(笔数=("金额_元", "count"), 总金额_元=("金额_元", "sum"))
            by_region.to_excel(writer, sheet_name="按区域汇总", index=False)
            by_cat.to_excel(writer, sheet_name="按类别汇总", index=False)

        # 顺手给表头刷上深蓝白字 + 自动撑开列宽
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
        for ws in writer.book.worksheets:
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for col in ws.columns:
                max_w = max(sum(2 if ord(ch) > 127 else 1 for ch in str(c.value or "")) for c in col)
                ws.column_dimensions[col[0].column_letter].width = max(max_w + 4, 10)
    return buffer.getvalue()

# 3. 左侧边栏：放“文件拖入上传框”和“默认示例开关”
with st.sidebar:
    st.header("📁 第一步：导入表格")
    uploaded_files = st.file_uploader(
        "拖入一个或多个 Excel / CSV 文件",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
    )
    use_demo = st.checkbox("未上传时，先加载练习示例数据预览", value=True)

# 4. 读取表格：优先读你刚拖拽上传的文件；没传就读本地 raw_data 示例
tables = []
if uploaded_files:
    for f in uploaded_files:
        df = pd.read_csv(f) if f.name.lower().endswith(".csv") else pd.read_excel(f)
        df["来源文件"] = f.name
        tables.append(df)
elif use_demo:
    demo_dir = Path("excel_practice/raw_data")
    if demo_dir.exists():
        for p in sorted(demo_dir.iterdir()):
            if p.name.startswith("~$"):
                continue
            if p.suffix.lower() in [".xlsx", ".xls"]:
                df = pd.read_excel(p)
            elif p.suffix.lower() == ".csv":
                df = pd.read_csv(p)
            else:
                continue
            df["来源文件"] = p.name
            tables.append(df)

if not tables:
    st.info("👈 请在左侧拖入至少一份 `.xlsx` 或 `.csv` 表格开始分析！")
    st.stop()

merged_df = pd.concat(tables, ignore_index=True)

# 5. 检查是否包含我们的标准业务列，有的话开启左侧“实时筛选器”与看板
required_cols = {"区域", "费用类别", "金额_元", "经办人"}
if not required_cols.issubset(merged_df.columns):
    st.warning("已合并你上传的表格（非标准外业费用模板，下面直接展示合并明细与下载）：")
    st.dataframe(merged_df, width="stretch", hide_index=True)
    st.download_button(
        "📥 一键下载合并后的 Excel",
        data=build_excel_bytes(merged_df),
        file_name="合并结果总表.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.stop()

with st.sidebar:
    st.divider()
    st.header("🔍 第二步：实时筛选")
    all_regions = sorted(merged_df["区域"].dropna().unique().tolist())
    all_cats = sorted(merged_df["费用类别"].dropna().unique().tolist())
    selected_regions = st.multiselect("选择区域", options=all_regions, default=all_regions)
    selected_cats = st.multiselect("选择费用类别", options=all_cats, default=all_cats)

# 按左侧勾选实时过滤数据
filtered_df = merged_df[
    merged_df["区域"].isin(selected_regions) & merged_df["费用类别"].isin(selected_cats)
]

# 6. 顶部 4 格关键指标卡片（会跟着筛选实时变化！）
k1, k2, k3, k4 = st.columns(4)
k1.metric("当前总支出", f"{filtered_df['金额_元'].sum():,.0f} 元")
k2.metric("明细笔数", f"{len(filtered_df)} 笔")
k3.metric("涵盖区域", f"{filtered_df['区域'].nunique()} 个")
k4.metric("经办人数", f"{filtered_df['经办人'].nunique()} 人")

# 7. 中间并排两张实时交互图表（width="stretch" 让图表自适应铺满列宽）
if filtered_df.empty:
    st.warning("当前筛选条件下没有数据，请在左侧多选几个选项试试。")
else:
    c1, c2 = st.columns(2)
    with c1:
        by_region = filtered_df.groupby("区域", as_index=False)["金额_元"].sum()
        fig_bar = px.bar(by_region, x="区域", y="金额_元", color="区域", text="金额_元", title="各区域支出对比（元）")
        fig_bar.update_traces(texttemplate="%{text:,.0f}", textposition="outside")
        fig_bar.update_layout(showlegend=False)
        st.plotly_chart(fig_bar, width="stretch")

    with c2:
        by_cat = filtered_df.groupby("费用类别", as_index=False)["金额_元"].sum()
        fig_pie = px.pie(by_cat, names="费用类别", values="金额_元", hole=0.45, title="费用类别占比")
        st.plotly_chart(fig_pie, width="stretch")

# 8. 底部明细表 + 一键下载当前筛选结果的精装修 Excel 按钮
st.subheader("📋 当前明细数据")
st.dataframe(filtered_df, width="stretch", hide_index=True)

st.download_button(
    label="📥 一键下载当前筛选结果（精装修 Excel）",
    data=build_excel_bytes(filtered_df),
    file_name="施德普_外业费用动态汇总表.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)