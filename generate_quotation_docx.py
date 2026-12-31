# 导入 io，用来在内存里直接生成 Word 文档字节流（网页点击即可下载，不残留垃圾文件）
import io
# 导入 Decimal 与 ROUND_HALF_UP，财务金额计算必须用高精度十进制，避免小数四舍五入误差
from decimal import Decimal, ROUND_HALF_UP
# 导入 datetime，用来自动生成报价日期与唯一报价单号
from datetime import datetime
# 导入 Path，用来单独运行本脚本时导出示例 Word 文档
from pathlib import Path

# 导入 python-docx 核心组件，用来创建 Word 文档、排版字体、颜色、表格与页边距
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# 1. 双公司标准抬头信息库（一键切换，自动套用对应公司名称、资质、官网与地址）
COMPANY_PROFILES = {
    "西安施德普遥感科技有限公司": {
        "en_name": "Xi'an STEP Remote Sensing Technology Co., LTD.",
        "badge": "国家高新技术企业（证书编号：GR202461003391）",
        "address": "西安市旺座曲江 B 座 17 层",
        "website": "https://steprs.me",
        "email": "zhaojingwen0619@gmail.com",
        "prefix": "STEP",
        "accent_hex": "1F4E78",  # 施德普标志深空蓝
        "accent_rgb": RGBColor(0x1F, 0x4E, 0x78),
    },
    "陕西金罗盘生态科技有限公司": {
        "en_name": "Shaanxi Golden Compass Ecological Technology Co., LTD.",
        "badge": "空天地遥感 · 地灾防治 · 数智生态综合服务商",
        "address": "陕西省西安市沣东新城沣泾大道与沣新路西北角金融港 4C-11-A1015 号",
        "website": "https://goldencompass.tech",
        "email": "zhaojingwen0619@gmail.com",
        "prefix": "JLP",
        "accent_hex": "0F4C5C",  # 金罗盘标志深海青蓝
        "accent_rgb": RGBColor(0x0F, 0x4C, 0x5C),
    },
}


def rmb_to_chinese_upper(amount: float) -> str:
    """把数字金额（如 128500.5）自动转换成财务规范的人民币中文大写（壹拾贰万捌仟伍佰元伍角）"""
    digits = "零壹贰叁肆伍陆柒捌玖"
    small_units = ["", "拾", "佰", "仟"]
    big_units = ["", "万", "亿", "兆"]

    # 统一四舍五入精确到“分”
    dec = Decimal(str(amount)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if dec < 0:
        return "负" + rmb_to_chinese_upper(float(-dec))
    if dec == 0:
        return "零元整"

    total_cents = int(dec * 100)
    yuan_part = total_cents // 100
    jiao = (total_cents % 100) // 10
    fen = total_cents % 10

    # 按每 4 位一组转换整数部分
    yuan_str = ""
    if yuan_part > 0:
        group_idx = 0
        need_zero = False
        while yuan_part > 0:
            section = yuan_part % 10000
            if section == 0:
                if yuan_str and not yuan_str.startswith("零"):
                    need_zero = True
            else:
                sec_str = ""
                zero_flag = False
                for pos in range(4):
                    d = section % 10
                    if d == 0:
                        if sec_str and not zero_flag:
                            zero_flag = True
                    else:
                        if zero_flag:
                            sec_str = "零" + sec_str
                            zero_flag = False
                        sec_str = digits[d] + small_units[pos] + sec_str
                    section //= 10
                if need_zero:
                    yuan_str = "零" + yuan_str
                    need_zero = False
                yuan_str = sec_str + big_units[group_idx] + yuan_str
                if (yuan_part % 10000) < 1000 and yuan_part >= 10000:
                    need_zero = True
            yuan_part //= 10000
            group_idx += 1
        yuan_str += "元"

    # 拼接角、分或“整”
    if jiao == 0 and fen == 0:
        return yuan_str + "整"
    tail = ""
    if jiao > 0:
        tail += digits[jiao] + "角"
    elif yuan_str:
        tail += "零"
    if fen > 0:
        tail += digits[fen] + "分"
    return yuan_str + tail


def set_cell_shading(cell, fill_hex: str):
    """给 Word 表格单元格涂上底色（例如表头深蓝色、斑马纹浅灰蓝）"""
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tc_pr.append(shd)


def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    """微调表格内边距，让文字上下左右留白呼吸感十足，不贴边"""
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def set_table_borders(table, border_hex: str = "CBD5E1"):
    """给报价明细表统一设置清爽细边框"""
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), border_hex)
        borders.append(el)
    tbl_pr.append(borders)


def add_bottom_divider(paragraph, color_hex: str = "1F4E78"):
    """在公司抬头下方画一条正式公文双线分隔线"""
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "double")
    bottom.set(qn("w:sz"), "12")
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), color_hex)
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def style_run(run, size_pt: float = 10.5, bold: bool = False, color: RGBColor = None, font_name: str = "微软雅黑"):
    """统一设置中英文字体、字号、加粗和颜色，防止 Mac/Windows 打开乱码或字体错位"""
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color


def build_quotation_docx(
    company_name: str,
    client_name: str,
    project_name: str,
    items: list[dict],
    valid_days: int = 30,
    tax_note: str = "以上报价为含税总价（可开具增值税专用发票）。",
    extra_notes: str = "付款方式：合同签订后支付 40% 预付款，成果提交验收合格后支付 60% 尾款。",
    quote_no: str = "",
) -> tuple[bytes, float, str]:
    """根据公司、客户、项目和费用明细列表，生成精排版正式 Word (.docx) 报价单字节流"""
    cfg = COMPANY_PROFILES[company_name]
    today = datetime.now()
    quote_date = today.strftime("%Y 年 %m 月 %d 日")
    if not quote_no:
        quote_no = f"{cfg['prefix']}-{today.strftime('%Y%m%d')}-01"

    doc = Document()

    # 设置标准 A4 页边距（上下 2.2cm，左右 2.2cm）
    for section in doc.sections:
        section.top_margin = Cm(2.2)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(2.2)
        section.right_margin = Cm(2.2)

    # ===== 1. 顶部企业正式抬头 =====
    p_header = doc.add_paragraph()
    p_header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_header.paragraph_format.space_after = Pt(2)
    r_co = p_header.add_run(company_name)
    style_run(r_co, size_pt=18, bold=True, color=cfg["accent_rgb"])

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(8)
    r_sub = p_sub.add_run(f"{cfg['en_name']}\n{cfg['badge']}  ｜  官网：{cfg['website']}")
    style_run(r_sub, size_pt=9, color=RGBColor(0x64, 0x74, 0x8B))
    add_bottom_divider(p_sub, cfg["accent_hex"])

    # ===== 2. 文件大标题 =====
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(10)
    p_title.paragraph_format.space_after = Pt(12)
    r_title = p_title.add_run("项 目 技 术 服 务 报 价 单")
    style_run(r_title, size_pt=16, bold=True, color=RGBColor(0x0F, 0x17, 0x2A))

    # ===== 3. 客户与项目基本信息区（无边框两列整齐对齐） =====
    info_table = doc.add_table(rows=3, cols=2)
    info_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    info_rows = [
        (f"客户单位：{client_name}", f"报价单号：{quote_no}"),
        (f"项目名称：{project_name}", f"报价日期：{quote_date}"),
        (f"报价单位：{company_name}", f"报价有效期：{valid_days} 天"),
    ]
    for row_idx, (left_txt, right_txt) in enumerate(info_rows):
        row_cells = info_table.rows[row_idx].cells
        row_cells[0].width = Cm(10.6)
        row_cells[1].width = Cm(6.0)
        for c_idx, txt in enumerate((left_txt, right_txt)):
            p = row_cells[c_idx].paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(3)
            label, val = txt.split("：", 1)
            r1 = p.add_run(label + "：")
            style_run(r1, size_pt=10, bold=True, color=RGBColor(0x33, 0x41, 0x55))
            r2 = p.add_run(val)
            style_run(r2, size_pt=10, color=RGBColor(0x0F, 0x17, 0x2A))

    p_spacer = doc.add_paragraph()
    p_spacer.paragraph_format.space_before = Pt(4)
    p_spacer.paragraph_format.space_after = Pt(4)
    r_sec = p_spacer.add_run("一、服务内容与费用明细")
    style_run(r_sec, size_pt=11.5, bold=True, color=cfg["accent_rgb"])

    # ===== 4. 费用明细表（深色表头 + 斑马纹 + 自动小计与总计） =====
    headers = ["序号", "服务项目名称", "规格 / 技术说明", "单位", "数量", "单价（元）", "小计（元）"]
    col_widths = [Cm(1.2), Cm(3.6), Cm(4.2), Cm(1.4), Cm(1.4), Cm(2.3), Cm(2.5)]

    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)

    # 渲染表头行
    hdr_cells = table.rows[0].cells
    for idx, title in enumerate(headers):
        cell = hdr_cells[idx]
        cell.width = col_widths[idx]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, cfg["accent_hex"])
        set_cell_margins(cell, top=110, bottom=110, left=100, right=100)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(title)
        style_run(r, size_pt=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))

    # 逐行填入明细并自动累加总金额
    grand_total = Decimal("0.00")
    for idx, item in enumerate(items, start=1):
        qty = Decimal(str(item.get("数量", 0) or 0))
        unit_price = Decimal(str(item.get("单价", 0) or 0))
        subtotal = (qty * unit_price).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        grand_total += subtotal

        row_cells = table.add_row().cells
        row_values = [
            str(idx),
            str(item.get("服务项目名称", "")),
            str(item.get("规格说明", "")),
            str(item.get("单位", "项")),
            f"{qty.normalize():f}" if qty % 1 else str(int(qty)),
            f"{unit_price:,.2f}",
            f"{subtotal:,.2f}",
        ]
        aligns = [
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
        ]
        for c_idx, val in enumerate(row_values):
            cell = row_cells[c_idx]
            cell.width = col_widths[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if idx % 2 == 0:
                set_cell_shading(cell, "F8FAFC")  # 偶数行淡淡的灰蓝色斑马纹，看长表格不串行
            set_cell_margins(cell, top=90, bottom=90, left=90, right=90)
            p = cell.paragraphs[0]
            p.alignment = aligns[c_idx]
            r = p.add_run(val)
            style_run(r, size_pt=9.5, bold=(c_idx == 6), color=RGBColor(0x1E, 0x29, 0x3B))

    # 底部合计行（合并前 5 列显示人民币大写，后 2 列合并显示数字总金额）
    total_float = float(grand_total)
    upper_cn = rmb_to_chinese_upper(total_float)
    sum_row = table.add_row().cells
    merged_left = sum_row[0].merge(sum_row[4])
    merged_right = sum_row[5].merge(sum_row[6])

    set_cell_shading(merged_left, "EFF6FF")
    set_cell_shading(merged_right, "EFF6FF")
    set_cell_margins(merged_left, top=110, bottom=110, left=120, right=120)
    set_cell_margins(merged_right, top=110, bottom=110, left=100, right=100)

    p_left = merged_left.paragraphs[0]
    r_l1 = p_left.add_run("合计金额（人民币大写）：")
    style_run(r_l1, size_pt=10, bold=True, color=cfg["accent_rgb"])
    r_l2 = p_left.add_run(upper_cn)
    style_run(r_l2, size_pt=10.5, bold=True, color=RGBColor(0x0F, 0x17, 0x2A))

    p_right = merged_right.paragraphs[0]
    p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_r = p_right.add_run(f"¥ {grand_total:,.2f}")
    style_run(r_r, size_pt=11, bold=True, color=RGBColor(0xB9, 0x1C, 0x1C))

    # ===== 5. 商务条款与备注说明 =====
    p_note_h = doc.add_paragraph()
    p_note_h.paragraph_format.space_before = Pt(14)
    p_note_h.paragraph_format.space_after = Pt(4)
    r_nh = p_note_h.add_run("二、报价说明与商务条款")
    style_run(r_nh, size_pt=11.5, bold=True, color=cfg["accent_rgb"])

    notes_lines = [
        f"1. 税费说明：{tax_note}",
        f"2. 付款与交付：{extra_notes}",
        f"3. 公司地址：{cfg['address']}  ｜  联系邮箱：{cfg['email']}",
    ]
    for line in notes_lines:
        p_n = doc.add_paragraph()
        p_n.paragraph_format.space_before = Pt(2)
        p_n.paragraph_format.space_after = Pt(3)
        r_n = p_n.add_run(line)
        style_run(r_n, size_pt=9.8, color=RGBColor(0x33, 0x41, 0x55))

    # ===== 6. 底部双方签字盖章区 =====
    p_gap = doc.add_paragraph()
    p_gap.paragraph_format.space_before = Pt(16)

    sign_table = doc.add_table(rows=1, cols=2)
    sign_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    s_cells = sign_table.rows[0].cells
    s_cells[0].width = Cm(8.5)
    s_cells[1].width = Cm(8.1)

    p_s1 = s_cells[0].paragraphs[0]
    r_s1 = p_s1.add_run(
        f"报价单位（盖章）：{company_name}\n\n"
        f"项目负责人：__________________\n\n"
        f"日期：{quote_date}"
    )
    style_run(r_s1, size_pt=10, color=RGBColor(0x1E, 0x29, 0x3B))

    p_s2 = s_cells[1].paragraphs[0]
    r_s2 = p_s2.add_run(
        f"客户确认（签字/盖章）：{client_name}\n\n"
        f"授权代表：__________________\n\n"
        f"日期：      年    月    日"
    )
    style_run(r_s2, size_pt=10, color=RGBColor(0x1E, 0x29, 0x3B))

    # 输出到内存字节流并返回
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue(), total_float, upper_cn


if __name__ == "__main__":
    # 直接运行本脚本时，自动在 word_practice/output 生成一份示例正式报价单方便预览！
    sample_items = [
        {"服务项目名称": "高分辨率卫星遥感影像采购与预处理", "规格说明": "0.5m 亚米级多光谱影像正射校正与融合", "单位": "景", "数量": 2, "单价": 18500},
        {"服务项目名称": "无人机倾斜摄影三维实景建模", "规格说明": "重点矿山修复区 5cm 分辨率航测", "单位": "km²", "数量": 6, "单价": 8000},
        {"服务项目名称": "生态环境遥感解译与专题评估报告编制", "规格说明": "含矢量图斑入库、专题图件及专家评审配合", "单位": "项", "数量": 1, "单价": 43500},
    ]
    out_dir = Path("word_practice/output")
    out_dir.mkdir(parents=True, exist_ok=True)
    docx_bytes, total_val, upper_val = build_quotation_docx(
        company_name="西安施德普遥感科技有限公司",
        client_name="陕西省某自然资源与生态规划研究院",
        project_name="秦岭北麓矿山生态修复遥感动态监测技术服务",
        items=sample_items,
    )
    out_file = out_dir / f"{datetime.now().strftime('%Y%m%d')}_施德普项目报价单_示例.docx"
    out_file.write_bytes(docx_bytes)
    print(f"✅ 示例 Word 报价单已生成：{out_file.resolve()}")
    print(f"💰 自动汇总总金额：¥ {total_val:,.2f}（人民币大写：{upper_val}）")
