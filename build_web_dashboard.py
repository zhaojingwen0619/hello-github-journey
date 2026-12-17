import webbrowser                 # Python 自带小工具：跑完自动帮我们打开浏览器看网页
from pathlib import Path
import pandas as pd
import plotly.express as px       # 专门画“会动的网页图表”的库

# 1. 设置输入与输出位置（直接复用 Day 9 准备好的 raw_data 表格）
raw_dir = Path("excel_practice/raw_data")
output_dir = Path("excel_practice/output")
output_dir.mkdir(parents=True, exist_ok=True)
output_html = output_dir / "202612_外业费用交互看板.html"

# 2. 读取所有 .xlsx 和 .csv 文件（跳过 ~$ 临时文件）
all_tables = []
for file_path in sorted(raw_dir.iterdir()):
    if file_path.name.startswith("~$"):
        continue
    suffix = file_path.suffix.lower()
    if suffix in [".xlsx", ".xls"]:
        df = pd.read_excel(file_path)
    elif suffix == ".csv":
        df = pd.read_csv(file_path)
    else:
        continue
    df["来源文件"] = file_path.name
    all_tables.append(df)

if not all_tables:
    print("没找到原始表格，请先运行一次 make_sample_tables.py！")
else:
    # 3. 合并并算出 3 组统计数据
    merged_df = pd.concat(all_tables, ignore_index=True)

    by_region = (
        merged_df.groupby("区域", as_index=False)
        .agg(笔数=("金额_元", "count"), 总金额_元=("金额_元", "sum"))
        .sort_values("总金额_元", ascending=False)
    )
    by_category = (
        merged_df.groupby("费用类别", as_index=False)
        .agg(笔数=("金额_元", "count"), 总金额_元=("金额_元", "sum"))
        .sort_values("总金额_元", ascending=False)
    )
    by_person = (
        merged_df.groupby("经办人", as_index=False)
        .agg(笔数=("金额_元", "count"), 总金额_元=("金额_元", "sum"))
        .sort_values("总金额_元", ascending=False)
    )

    total_amount = merged_df["金额_元"].sum()
    top_region = by_region.iloc[0]["区域"]
    top_region_amt = by_region.iloc[0]["总金额_元"]
    top_cat = by_category.iloc[0]["费用类别"]

    # 4. 画出 3 张会动的交互图表
    # 图 A：各区域费用柱状图
    fig_region = px.bar(
        by_region, x="区域", y="总金额_元", color="区域",
        text="总金额_元", title="各区域外业费用对比（元）"
    )
    fig_region.update_traces(texttemplate="%{text:,.0f} 元", textposition="outside")
    fig_region.update_layout(showlegend=False, paper_bgcolor="white", plot_bgcolor="#f8fafc", margin=dict(t=55, l=40, r=20, b=40))

    # 图 B：各类费用环形占比图（hole=0.45 让饼图中间镂空变环形，更高级）
    fig_category = px.pie(
        by_category, names="费用类别", values="总金额_元",
        hole=0.45, title="各类费用支出占比"
    )
    fig_category.update_traces(
        textinfo="label+percent",
        hovertemplate="%{label}<br>金额：%{value:,.0f} 元<br>占比：%{percent}<extra></extra>"
    )
    fig_category.update_layout(paper_bgcolor="white", margin=dict(t=55, l=20, r=20, b=20))

    # 图 C：各经办人横向条形图
    fig_person = px.bar(
        by_person, x="总金额_元", y="经办人", orientation="h", color="经办人",
        text="总金额_元", title="各经办人累计支出（元）"
    )
    fig_person.update_traces(texttemplate="%{text:,.0f} 元", textposition="outside")
    fig_person.update_layout(
        showlegend=False, yaxis=dict(autorange="reversed"),
        paper_bgcolor="white", plot_bgcolor="#f8fafc", margin=dict(t=55, l=40, r=50, b=40)
    )

    # 5. 把图表和明细表转成网页 HTML 片段
    # 注意！只有第 1 张图设为 include_plotlyjs=True（把图表引擎打包进网页里，离线也能打开）；后两张设 False 免得文件重复变大
    chart_region_html = fig_region.to_html(full_html=False, include_plotlyjs=True)
    chart_cat_html = fig_category.to_html(full_html=False, include_plotlyjs=False)
    chart_person_html = fig_person.to_html(full_html=False, include_plotlyjs=False)
    table_html = merged_df.to_html(index=False, classes="data-table")

    # 6. 用第一周学过的 HTML + CSS 模板，把数字卡片、3张图表、明细表组装成一个漂亮大屏网页
    html_template = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>2026年12月 外业费用交互看板 · 西安施德普遥感</title>
  <style>
    body { margin: 0; font-family: -apple-system, "PingFang SC", "Microsoft YaHei", sans-serif; background: #f1f5f9; color: #0f172a; }
    .header { background: linear-gradient(135deg, #1e3a8a, #0284c7); color: white; padding: 28px 36px; }
    .header h1 { margin: 0 0 6px 0; font-size: 24px; }
    .header p { margin: 0; opacity: 0.88; font-size: 14px; }
    .container { max-width: 1200px; margin: 24px auto; padding: 0 20px 40px; }
    .kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 16px; margin-bottom: 20px; }
    .kpi-card { background: white; border-radius: 12px; padding: 18px 20px; box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06); }
    .kpi-label { font-size: 13px; color: #64748b; margin-bottom: 8px; }
    .kpi-value { font-size: 24px; font-weight: 700; color: #1e3a8a; }
    .chart-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(360px, 1fr)); gap: 16px; margin-bottom: 20px; }
    .card { background: white; border-radius: 12px; padding: 16px; box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06); overflow-x: auto; }
    .card h2 { margin: 4px 0 12px; font-size: 17px; color: #1e293b; }
    .data-table { width: 100%; border-collapse: collapse; font-size: 14px; }
    .data-table th { background: #1e3a8a; color: white; text-align: left; padding: 10px 12px; }
    .data-table td { padding: 9px 12px; border-bottom: 1px solid #e2e8f0; }
    .data-table tr:hover td { background: #f8fafc; }
  </style>
</head>
<body>
  <div class="header">
    <h1>西安施德普遥感 · 外业费用交互数据看板</h1>
    <p>数据自动合并自 Excel / CSV 原始表 · 鼠标悬停图表可看详细金额，点击右侧图例可筛选对比</p>
  </div>
  <div class="container">
    <div class="kpi-grid">
      <div class="kpi-card"><div class="kpi-label">总支出金额</div><div class="kpi-value">__TOTAL_AMOUNT__</div></div>
      <div class="kpi-card"><div class="kpi-label">原始报销笔数</div><div class="kpi-value">__TOTAL_COUNT__</div></div>
      <div class="kpi-card"><div class="kpi-label">最高支出区域</div><div class="kpi-value">__TOP_REGION__</div></div>
      <div class="kpi-card"><div class="kpi-label">头号费用类别</div><div class="kpi-value">__TOP_CAT__</div></div>
    </div>
    <div class="chart-grid">
      <div class="card">__CHART_REGION__</div>
      <div class="card">__CHART_CAT__</div>
    </div>
    <div class="card" style="margin-bottom: 20px;">__CHART_PERSON__</div>
    <div class="card">
      <h2>合并明细总表（共 __TOTAL_COUNT__）</h2>
      __TABLE_HTML__
    </div>
  </div>
</body>
</html>"""

    # 把网页模板里的 __占位符__ 依次替换成刚才算出来的真实数据与图表
    final_html = (
        html_template
        .replace("__TOTAL_AMOUNT__", f"{total_amount:,.0f} 元")
        .replace("__TOTAL_COUNT__", f"{len(merged_df)} 笔")
        .replace("__TOP_REGION__", f"{top_region}（{top_region_amt:,.0f}元）")
        .replace("__TOP_CAT__", top_cat)
        .replace("__CHART_REGION__", chart_region_html)
        .replace("__CHART_CAT__", chart_cat_html)
        .replace("__CHART_PERSON__", chart_person_html)
        .replace("__TABLE_HTML__", table_html)
    )

    output_html.write_text(final_html, encoding="utf-8")
    print("交互式网页看板已生成:", output_html.resolve())

    # 自动弹出默认浏览器，直接带你验收成品！
    webbrowser.open(output_html.resolve().as_uri())