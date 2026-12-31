# 导入 io，用来在内存里生成 .pptx 文件字节流（网页点一下就能直接下载）
import io
# 导入 datetime，用来自动填写汇报日期与文件名时间戳
from datetime import datetime
# 导入 Path，用来单独运行脚本时保存示例 PPT 文件
from pathlib import Path

# 导入 pandas，用来整理和汇总汇报所需的项目表格数据
import pandas as pd
# 导入 python-pptx 核心模块，用来创建 16:9 宽屏幻灯片、文本框、色块、表格与原生图表
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

# 1. 双公司专属 PPT 视觉主题库（一键切换施德普深空蓝 / 金罗盘深海青绿风格）
PPT_THEMES = {
    "西安施德普遥感科技有限公司": {
        "en_name": "Xi'an STEP Remote Sensing Technology Co., LTD.",
        "badge": "国家高新技术企业（证书编号：GR202461003391）",
        "address": "西安市旺座曲江 B 座 17 层",
        "website": "https://steprs.me",
        "email": "zhaojingwen0619@gmail.com",
        "dark_bg": RGBColor(0x0B, 0x1B, 0x32),     # 深空蓝封面底色
        "primary": RGBColor(0x1D, 0x4E, 0xD8),     # 主强调蓝
        "accent": RGBColor(0x38, 0xBD, 0xF8),      # 亮科技蓝
        "gold": RGBColor(0xF5, 0x9E, 0x0B),        # 荣誉鎏金
    },
    "陕西金罗盘生态科技有限公司": {
        "en_name": "Shaanxi Golden Compass Ecological Technology Co., LTD.",
        "badge": "空天地遥感 · 地灾防治 · 数智生态综合服务商",
        "address": "陕西省西安市沣东新城沣泾大道与沣新路西北角金融港 4C-11-A1015 号",
        "website": "https://goldencompass.tech",
        "email": "zhaojingwen0619@gmail.com",
        "dark_bg": RGBColor(0x0B, 0x1D, 0x33),     # 深海蓝封面底色
        "primary": RGBColor(0x0F, 0x76, 0x6E),     # 主强调青绿
        "accent": RGBColor(0x10, 0xB9, 0x81),      # 翡翠生态绿
        "gold": RGBColor(0xF5, 0x9E, 0x0B),        # 罗盘鎏金
    },
}

# 默认演示汇报数据（可在工作台里自由增删改，或直接上传自己的 Excel）
DEFAULT_REPORT_ROWS = [
    {"项目名称": "秦岭北麓矿山生态修复监测", "业务类别": "生态遥感", "状态": "进行中", "预算_万元": 68.5, "重点进展": "完成二期高分影像解译与无人机复核"},
    {"项目名称": "商洛C区地质矿产遥感调查", "业务类别": "地质矿产", "状态": "已完成", "预算_万元": 45.0, "重点进展": "专题图件与压覆评估报告已验收交付"},
    {"项目名称": "铜川市生态状况变化自评估", "业务类别": "生态修复", "状态": "进行中", "预算_万元": 82.0, "重点进展": "完成全域遥感生态指数（RSEI）计算"},
    {"项目名称": "榆林神木采空区形变监测", "业务类别": "工程地质", "状态": "进行中", "预算_万元": 120.0, "重点进展": "InSAR 时序形变监测平台上线试运行"},
    {"项目名称": "汉中边坡地灾空天地预警点", "业务类别": "地灾防治", "状态": "规划中", "预算_万元": 56.0, "重点进展": "完成选址踏勘与物联网传感器布设方案"},
]

FONT_CN = "微软雅黑"
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_BG = RGBColor(0xF8, 0xFA, 0xFC)
TEXT_DARK = RGBColor(0x0F, 0x17, 0x2A)
TEXT_MUTED = RGBColor(0x64, 0x74, 0x8B)
BORDER_LIGHT = RGBColor(0xE2, 0xE8, 0xF0)
ZEBRA_ROW = RGBColor(0xF1, 0xF5, 0xF9)


def set_slide_bg(slide, color: RGBColor):
    """给整张幻灯片铺上纯色背景"""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_textbox(
    slide,
    left,
    top,
    width,
    height,
    text: str,
    font_size: float = 16,
    bold: bool = False,
    color: RGBColor = TEXT_DARK,
    align=PP_ALIGN.LEFT,
):
    """快捷在指定坐标添加一个排版整齐、自动换行的中文文本框"""
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = FONT_CN
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    return box


def add_page_header(slide, theme: dict, page_title: str, subtitle: str, page_num: int):
    """给内容页统一加上顶部深色导航条、标题和右下角页码"""
    set_slide_bg(slide, LIGHT_BG)

    # 顶部深色细装饰条
    top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.14))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = theme["dark_bg"]
    top_bar.line.fill.background()

    # 标题左侧小竖条装饰
    accent_pill = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(0.45), Inches(0.10), Inches(0.56))
    accent_pill.fill.solid()
    accent_pill.fill.fore_color.rgb = theme["gold"]
    accent_pill.line.fill.background()

    add_textbox(slide, Inches(0.88), Inches(0.38), Inches(9.5), Inches(0.5), page_title, font_size=24, bold=True, color=TEXT_DARK)
    add_textbox(slide, Inches(0.88), Inches(0.86), Inches(10.5), Inches(0.35), subtitle, font_size=12, color=TEXT_MUTED)

    # 底部极简页脚与页码
    add_textbox(slide, Inches(0.65), Inches(7.02), Inches(8.5), Inches(0.32), f"{theme['en_name']}  ｜  {theme['website']}", font_size=9.5, color=TEXT_MUTED)
    add_textbox(slide, Inches(11.6), Inches(7.02), Inches(1.1), Inches(0.32), f"0{page_num} / 05", font_size=10, bold=True, color=theme["primary"], align=PP_ALIGN.RIGHT)


def build_report_pptx(
    company_name: str,
    report_title: str,
    subtitle: str,
    presenter: str,
    summary_text: str,
    df: pd.DataFrame,
) -> bytes:
    """根据公司主题与项目数据表，一键生成 5 页宽屏 16:9 正式商务汇报 PPT (.pptx)"""
    theme = PPT_THEMES[company_name]
    today_str = datetime.now().strftime("%Y 年 %m 月 %d 日")

    prs = Presentation()
    # 设置标准 16:9 宽屏画布（13.333 × 7.5 英寸）
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # 清洗项目数据表
    clean_df = df.copy()
    if "预算_万元" in clean_df.columns:
        clean_df["预算_万元"] = pd.to_numeric(clean_df["预算_万元"], errors="coerce").fillna(0.0)
    else:
        clean_df["预算_万元"] = 0.0

    # ================= 第 1 页：高级深色封面页 =================
    s1 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s1, theme["dark_bg"])

    # 左侧纵向主题色装饰带
    left_stripe = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.32), Inches(7.5))
    left_stripe.fill.solid()
    left_stripe.fill.fore_color.rgb = theme["accent"]
    left_stripe.line.fill.background()

    # 右侧装饰性大几何色块（增加商务层次感）
    deco_box = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(10.8), Inches(0), Inches(2.533), Inches(7.5))
    deco_box.fill.solid()
    deco_box.fill.fore_color.rgb = theme["primary"]
    deco_box.line.fill.background()

    # 顶部企业资质徽标条
    badge_shape = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(1.35), Inches(6.8), Inches(0.48))
    badge_shape.fill.solid()
    badge_shape.fill.fore_color.rgb = theme["primary"]
    badge_shape.line.color.rgb = theme["gold"]
    tf_b = badge_shape.text_frame
    tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
    p_b = tf_b.paragraphs[0]
    r_b = p_b.add_run()
    r_b.text = f"  ★  {theme['badge']}"
    r_b.font.name = FONT_CN
    r_b.font.size = Pt(12.5)
    r_b.font.bold = True
    r_b.font.color.rgb = theme["gold"]

    # 封面主标题与副标题
    add_textbox(s1, Inches(1.0), Inches(2.25), Inches(9.4), Inches(1.6), report_title, font_size=38, bold=True, color=WHITE)
    add_textbox(s1, Inches(1.0), Inches(3.95), Inches(9.2), Inches(0.7), subtitle, font_size=18, color=theme["accent"])

    # 金色细横线
    gold_line = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.0), Inches(4.85), Inches(3.2), Inches(0.06))
    gold_line.fill.solid()
    gold_line.fill.fore_color.rgb = theme["gold"]
    gold_line.line.fill.background()

    # 汇报单位、汇报人与日期
    add_textbox(
        s1,
        Inches(1.0),
        Inches(5.25),
        Inches(9.0),
        Inches(1.2),
        f"汇报单位：{company_name}\n汇 报 人：{presenter}    ｜    汇报日期：{today_str}",
        font_size=14,
        color=RGBColor(0xCB, 0xD5, 0xE1),
    )

    # ================= 第 2 页：核心指标 KPI 卡片页 =================
    s2 = prs.slides.add_slide(blank_layout)
    add_page_header(s2, theme, "一、阶段项目核心指标总览", "自动统计当前台账项目数量、资金规模与业务覆盖情况", page_num=2)

    total_projects = len(clean_df)
    total_budget = float(clean_df["预算_万元"].sum())
    active_count = int((clean_df.get("状态", pd.Series(dtype=str)) == "进行中").sum()) if total_projects else 0
    cat_count = int(clean_df["业务类别"].nunique()) if "业务类别" in clean_df.columns and total_projects else 0

    kpi_cards = [
        ("在管重点项目", f"{total_projects} 个", "覆盖重点遥感与生态任务", theme["primary"]),
        ("累计预算规模", f"{total_budget:,.1f} 万", "人民币（万元）", theme["gold"]),
        ("当前进行中项目", f"{active_count} 个", "正在稳步推进外业与解译", theme["accent"]),
        ("涵盖业务方向", f"{cat_count} 大类", "多专业协同交付体系", theme["dark_bg"]),
    ]

    for idx, (label, big_num, sub_note, card_color) in enumerate(kpi_cards):
        left_x = Inches(0.65 + idx * 3.05)
        card = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_x, Inches(1.65), Inches(2.82), Inches(2.35))
        card.fill.solid()
        card.fill.fore_color.rgb = WHITE
        card.line.color.rgb = BORDER_LIGHT

        # 卡片顶部彩色条
        cbar = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, left_x, Inches(1.65), Inches(2.82), Inches(0.12))
        cbar.fill.solid()
        cbar.fill.fore_color.rgb = card_color
        cbar.line.fill.background()

        add_textbox(s2, left_x + Inches(0.2), Inches(1.95), Inches(2.4), Inches(0.4), label, font_size=13.5, bold=True, color=TEXT_MUTED)
        add_textbox(s2, left_x + Inches(0.2), Inches(2.45), Inches(2.45), Inches(0.75), big_num, font_size=30, bold=True, color=card_color)
        add_textbox(s2, left_x + Inches(0.2), Inches(3.32), Inches(2.4), Inches(0.45), sub_note, font_size=11, color=TEXT_MUTED)

    # 下半部分：管理层阶段工作总结卡片
    sum_card = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.65), Inches(4.4), Inches(12.0), Inches(2.25))
    sum_card.fill.solid()
    sum_card.fill.fore_color.rgb = WHITE
    sum_card.line.color.rgb = theme["accent"]

    add_textbox(s2, Inches(0.95), Inches(4.6), Inches(11.3), Inches(0.42), "📌 本阶段核心工作亮点与下步计划", font_size=16, bold=True, color=theme["primary"])
    add_textbox(s2, Inches(0.95), Inches(5.1), Inches(11.3), Inches(1.35), summary_text, font_size=13.5, color=TEXT_DARK)

    # ================= 第 3 页：重点项目进度汇总表 =================
    s3 = prs.slides.add_slide(blank_layout)
    add_page_header(s3, theme, "二、重点项目台账与推进情况", "按当前录入台账自动排版（最多展示前 8 个重点项目）", page_num=3)

    display_df = clean_df.head(8)
    cols = ["项目名称", "业务类别", "状态", "预算_万元", "重点进展"]
    col_labels = ["项目名称", "业务类别", "状态", "预算（万元）", "重点进展说明"]
    col_widths = [Inches(3.2), Inches(1.5), Inches(1.2), Inches(1.6), Inches(4.5)]

    rows_cnt = len(display_df) + 1
    tbl_shape = s3.shapes.add_table(rows_cnt, len(cols), Inches(0.65), Inches(1.55), Inches(12.0), Inches(0.58 * rows_cnt))
    tbl = tbl_shape.table

    for c_idx, w in enumerate(col_widths):
        tbl.columns[c_idx].width = w

    # 渲染表头
    for c_idx, h_text in enumerate(col_labels):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = theme["dark_bg"]
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = h_text
        r.font.name = FONT_CN
        r.font.size = Pt(12)
        r.font.bold = True
        r.font.color.rgb = WHITE

    # 渲染数据行
    for r_idx, (_, row) in enumerate(display_df.iterrows(), start=1):
        bg_c = ZEBRA_ROW if r_idx % 2 == 0 else WHITE
        for c_idx, col_key in enumerate(cols):
            cell = tbl.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_c
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            val = row.get(col_key, "")
            val_str = f"{float(val):,.1f}" if col_key == "预算_万元" else str(val)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c_idx in (1, 2, 3) else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = val_str
            r.font.name = FONT_CN
            r.font.size = Pt(11)
            r.font.bold = (c_idx == 3)
            r.font.color.rgb = theme["primary"] if c_idx == 3 else TEXT_DARK

    # ================= 第 4 页：PPT 原生可编辑柱状图页 =================
    s4 = prs.slides.add_slide(blank_layout)
    add_page_header(s4, theme, "三、各项目预算规模可视化对比", "本页为 PowerPoint 原生柱状图，打开 PPT 后双击图表仍可直接修改数据与配色", page_num=4)

    chart_df = clean_df[clean_df["预算_万元"] > 0].head(8)
    if chart_df.empty:
        add_textbox(s4, Inches(2.0), Inches(3.2), Inches(9.0), Inches(1.0), "当前项目中暂无大于 0 的预算金额数据。", font_size=18, color=TEXT_MUTED, align=PP_ALIGN.CENTER)
    else:
        chart_data = CategoryChartData()
        chart_data.categories = [str(n)[:12] for n in chart_df["项目名称"].tolist()]
        chart_data.add_series("项目预算（万元）", chart_df["预算_万元"].tolist())

        chart_shape = s4.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            Inches(0.85),
            Inches(1.55),
            Inches(11.6),
            Inches(5.15),
            chart_data,
        )
        chart = chart_shape.chart
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False

        # 给柱子涂上公司专属主题色并开启顶部数值标签
        plot = chart.plots[0]
        plot.has_data_labels = True
        plot.data_labels.font.name = FONT_CN
        plot.data_labels.font.size = Pt(11)
        plot.data_labels.font.bold = True
        plot.data_labels.font.color.rgb = TEXT_DARK
        series = plot.series[0]
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = theme["primary"]

    # ================= 第 5 页：深色致谢与联系方式尾页 =================
    s5 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s5, theme["dark_bg"])

    top_accent = s5.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.18))
    top_accent.fill.solid()
    top_accent.fill.fore_color.rgb = theme["gold"]
    top_accent.line.fill.background()

    add_textbox(s5, Inches(1.0), Inches(2.05), Inches(11.333), Inches(1.1), "感 谢 聆 听  ·  敬 请 指 正", font_size=40, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_textbox(s5, Inches(1.0), Inches(3.2), Inches(11.333), Inches(0.55), f"THANK YOU FOR YOUR ATTENTION  |  {company_name}", font_size=14, color=theme["accent"], align=PP_ALIGN.CENTER)

    contact_card = s5.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(2.3), Inches(4.25), Inches(8.733), Inches(1.9))
    contact_card.fill.solid()
    contact_card.fill.fore_color.rgb = theme["primary"]
    contact_card.line.color.rgb = theme["accent"]

    add_textbox(
        s5,
        Inches(2.6),
        Inches(4.45),
        Inches(8.1),
        Inches(1.5),
        f"🌐 官方网站：{theme['website']}\n"
        f"📧 联系邮箱：{theme['email']}\n"
        f"📍 公司地址：{theme['address']}",
        font_size=14,
        color=WHITE,
        align=PP_ALIGN.CENTER,
    )

    # 输出到内存字节流
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.getvalue()


if __name__ == "__main__":
    out_dir = Path("pptx_practice/output")
    out_dir.mkdir(parents=True, exist_ok=True)
    out_file = out_dir / f"{datetime.now().strftime('%Y%m%d')}_施德普项目阶段汇报_示例.pptx"

    sample_bytes = build_report_pptx(
        company_name="西安施德普遥感科技有限公司",
        report_title="2026 年度遥感与生态修复项目阶段汇报",
        subtitle="多源卫星影像解译 × 无人机航测 × 数智化平台成果展示",
        presenter="项目负责人",
        summary_text=(
            "1. 本阶段稳步推进秦岭北麓矿山生态修复监测、铜川生态状况评估与榆林神木采空区形变监测等重点项目；\n"
            "2. 已全面打通“卫星 InSAR 普查 + 无人机倾斜摄影建模 + 自动化报告/地图交付”标准化工作流；\n"
            "3. 下阶段将重点加快在建项目成果评审与验收交付，持续拓展陕北与陕南生态修复市场。"
        ),
        df=pd.DataFrame(DEFAULT_REPORT_ROWS),
    )
    out_file.write_bytes(sample_bytes)
    print(f"✅ 5 页宽屏商务汇报 PPT 已生成：{out_file.resolve()}")
    print("💡 双击即可用 Keynote / PowerPoint / WPS 打开演示，第 4 页柱状图支持直接编辑数据！")
