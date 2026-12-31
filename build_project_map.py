# 导入 html.escape，防止项目备注里出现特殊符号破坏地图弹窗卡片排版
from html import escape
# 导入 Path，用来管理输出目录与独立网页地图保存路径
from pathlib import Path

# 导入 folium（Python 最经典的交互式地理信息地图库，底层驱动为 Leaflet.js）
import folium
# 导入 pandas，用来用表格形式管理各地项目坐标与属性
import pandas as pd

# 1. 双公司陕西省代表性项目坐标示例表（随时可以在网页工作台里增删改，或直接上传自己的 Excel）
DEFAULT_PROJECTS = [
    {
        "项目名称": "西安施德普遥感 · 总部研发中心",
        "归属公司": "西安施德普遥感",
        "项目类别": "企业总部",
        "状态": "运营中",
        "纬度": 34.2056,
        "经度": 108.9585,
        "预算_万元": 0.0,
        "说明": "西安市旺座曲江 B 座 17 层（国家高新技术企业）",
    },
    {
        "项目名称": "陕西金罗盘生态 · 西咸沣东总部",
        "归属公司": "陕西金罗盘生态",
        "项目类别": "企业总部",
        "状态": "运营中",
        "纬度": 34.2652,
        "经度": 108.7845,
        "预算_万元": 0.0,
        "说明": "西咸新区沣东新城金融港 4C-11-A1015 号",
    },
    {
        "项目名称": "秦岭北麓矿山生态修复遥感动态监测",
        "归属公司": "西安施德普遥感",
        "项目类别": "生态遥感",
        "状态": "进行中",
        "纬度": 34.0185,
        "经度": 108.8420,
        "预算_万元": 68.5,
        "说明": "多期高分卫星影像植被覆盖度反演 + 无人机倾斜摄影复核",
    },
    {
        "项目名称": "商洛 C 区地质矿产遥感调查与填图",
        "归属公司": "西安施德普遥感",
        "项目类别": "地质矿产",
        "状态": "已完成",
        "纬度": 33.8704,
        "经度": 109.9398,
        "预算_万元": 45.0,
        "说明": "大比例尺构造解译与建设项目压覆矿产资源评估",
    },
    {
        "项目名称": "铜川市生态状况变化调查自评估",
        "归属公司": "陕西金罗盘生态",
        "项目类别": "生态修复",
        "状态": "进行中",
        "纬度": 34.8967,
        "经度": 108.9451,
        "预算_万元": 82.0,
        "说明": "结合遥感生态指数（RSEI）与地面踏勘开展全域生态质量评估",
    },
    {
        "项目名称": "榆林神木矿山采空区形变监测预警",
        "归属公司": "西安施德普遥感",
        "项目类别": "工程地质",
        "状态": "进行中",
        "纬度": 38.8358,
        "经度": 110.4989,
        "预算_万元": 120.0,
        "说明": "时序 InSAR 地表沉降监测 + 采空区三维信息管理系统",
    },
    {
        "项目名称": "汉中秦巴山区边坡地灾空天地预警示范点",
        "归属公司": "陕西金罗盘生态",
        "项目类别": "地灾防治",
        "状态": "规划中",
        "纬度": 33.0676,
        "经度": 107.0238,
        "预算_万元": 56.0,
        "说明": "卫星遥感普查 + 无人机建模 + GNSS 物联网传感器 7×24h 联动",
    },
]


def build_interactive_map(df: pd.DataFrame, default_satellite: bool = True) -> folium.Map:
    """根据包含经纬度的项目表格，生成支持切换卫星底图、分色图层与点击查坐标的 GIS 交互地图"""
    # 过滤掉经纬度为空的无效行
    valid_df = df.dropna(subset=["纬度", "经度"]).copy()
    if valid_df.empty:
        center_lat, center_lon = 34.2650, 108.9540  # 默认定位到西安市中心
    else:
        center_lat = float(valid_df["纬度"].astype(float).mean())
        center_lon = float(valid_df["经度"].astype(float).mean())

    # 1. 创建地图画布（tiles=None 表示下面由我们手动挂载多套专业底图供右上角自由切换）
    m = folium.Map(location=[center_lat, center_lon], zoom_start=7, tiles=None, control_scale=True)

    # 2. 挂载三套专业底图：高清卫星影像、标准街道图、地形晕渲图
    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri World Imagery",
        name="🛰️ 高清卫星影像底图",
        overlay=False,
        control=True,
        show=default_satellite,
    ).add_to(m)

    folium.TileLayer(
        tiles="OpenStreetMap",
        name="🗺️ 标准街道底图",
        overlay=False,
        control=True,
        show=not default_satellite,
    ).add_to(m)

    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Topo_Map/MapServer/tile/{z}/{y}/{x}",
        attr="Esri World Topo Map",
        name="⛰️ 地形等高线底图",
        overlay=False,
        control=True,
        show=False,
    ).add_to(m)

    # 3. 为两家公司分别建立独立图层组（右上角可一键勾选只看施德普或只看金罗盘！）
    step_group = folium.FeatureGroup(name="🔵 西安施德普遥感项目", show=True)
    jlp_group = folium.FeatureGroup(name="🟢 陕西金罗盘生态项目", show=True)

    for _, row in valid_df.iterrows():
        lat = float(row["纬度"])
        lon = float(row["经度"])
        name = escape(str(row.get("项目名称", "未命名项目")))
        company = escape(str(row.get("归属公司", "西安施德普遥感")))
        category = escape(str(row.get("项目类别", "技术服务")))
        status = escape(str(row.get("状态", "进行中")))
        desc = escape(str(row.get("说明", "")))
        budget = float(row.get("预算_万元", 0) or 0)

        is_jlp = "金罗盘" in company
        pin_color = "green" if is_jlp else "blue"
        badge_bg = "#047857" if is_jlp else "#1d4ed8"
        icon_name = "leaf" if is_jlp else "globe"

        # 组装点击坐标点后弹出的精美卡片 HTML
        budget_line = f"<div style='margin-top:4px;'>💰 <b>项目预算：</b>{budget:.1f} 万元</div>" if budget > 0 else ""
        popup_html = f"""
        <div style="font-family:-apple-system,'PingFang SC',sans-serif; width:250px; line-height:1.55;">
          <span style="display:inline-block; background:{badge_bg}; color:#fff; font-size:11px;
                       padding:2px 8px; border-radius:99px; margin-bottom:6px;">
            {company}
          </span>
          <h4 style="margin:0 0 6px; font-size:15px; color:#0f172a;">{name}</h4>
          <div style="font-size:12.5px; color:#334155;">
            <div>🏷️ <b>业务类别：</b>{category} ｜ <b>状态：</b>{status}</div>
            {budget_line}
            <div style="margin-top:4px;">📍 <b>经纬度：</b>{lat:.4f}°N, {lon:.4f}°E</div>
            <div style="margin-top:6px; padding-top:6px; border-top:1px dashed #cbd5e1; color:#475569;">
              {desc}
            </div>
          </div>
        </div>
        """

        marker = folium.Marker(
            location=[lat, lon],
            popup=folium.Popup(popup_html, max_width=280),
            tooltip=f"{name}（点击查看详情）",
            icon=folium.Icon(color=pin_color, icon=icon_name, prefix="fa"),
        )
        if is_jlp:
            marker.add_to(jlp_group)
        else:
            marker.add_to(step_group)

    step_group.add_to(m)
    jlp_group.add_to(m)

    # 4. 开启“点击地图任意位置查经纬度”外业小神器 + 右上角图层切换器
    m.add_child(folium.LatLngPopup())
    folium.LayerControl(collapsed=False).add_to(m)

    # 5. 左下角悬浮极简图例卡片
    legend_html = """
    <div style="position:fixed; bottom:24px; left:20px; z-index:9999; background:rgba(255,255,255,0.93);
                padding:10px 14px; border-radius:10px; box-shadow:0 4px 16px rgba(0,0,0,0.18);
                font-family:-apple-system,'PingFang SC',sans-serif; font-size:12.5px; color:#0f172a;">
      <div style="font-weight:700; margin-bottom:6px;">🗺️ 双公司项目一张图图例</div>
      <div><span style="color:#2563eb; font-weight:700;">●</span> 西安施德普遥感科技有限公司</div>
      <div><span style="color:#16a34a; font-weight:700;">●</span> 陕西金罗盘生态科技有限公司</div>
      <div style="margin-top:5px; color:#64748b; font-size:11px;">💡 点击地图任意处可查经纬度</div>
    </div>
    """
    m.get_root().html.add_child(folium.Element(legend_html))
    return m


if __name__ == "__main__":
    out_dir = Path("map_practice/output")
    out_dir.mkdir(parents=True, exist_ok=True)
    out_file = out_dir / "双公司项目分布卫星一张图.html"

    sample_df = pd.DataFrame(DEFAULT_PROJECTS)
    project_map = build_interactive_map(sample_df, default_satellite=True)
    project_map.save(str(out_file))

    print(f"✅ 交互式卫星项目分布图已生成：{out_file.resolve()}")
    print("💡 用 Chrome 双击打开即可自由缩放、切换卫星/地形底图，点击任意点查看项目详情或查经纬度！")
