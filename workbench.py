# 导入 io 与 re，用来在内存里生成带水印 PDF、Excel 台账以及提取日期金额
import io
import os
import re
import tempfile
from datetime import datetime
from pathlib import Path

# 导入数据处理、网页界面、离线识字与 PDF 水印核心库
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from dotenv import load_dotenv
from ocrmac import ocrmac
from openpyxl.styles import Alignment, Font, PatternFill
from pypdf import PdfReader, PdfWriter
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfgen import canvas

# 直接复用咱们已经打磨好的十大办公与学习引擎！
import batch_photo_studio
import build_project_map
import doc_keyword_radar
import ebook_to_obsidian
import generate_qr_cards
import generate_quotation_docx
import generate_report_pptx
import upload_to_notion

# 1. 加载 .env 环境变量，并自动启动 Day 20 配置好的 Sentry 黑匣子守护
load_dotenv()
try:
    import sentry_sdk

    _dsn = os.getenv("SENTRY_DSN", "").strip().strip('"').strip("'")
    if _dsn:
        sentry_sdk.init(dsn=_dsn, traces_sample_rate=1.0)
except ImportError:
    pass

# 2. 网页标题与宽屏布局配置
st.set_page_config(
    page_title="个人学习 & 双公司全能 AI 办公总控台",
    page_icon="🚀",
    layout="wide",
)


@st.cache_resource
def init_chinese_pdf_font():
    """在服务器生命周期内只注册一次 PDF 中文字体，避免重复注册报错"""
    pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
    return "STSong-Light"


def make_watermark_overlay(page_w: float, page_h: float, text: str, page_num: int, total_pages: int):
    """生成单页 35 度斜向半透明防伪水印 + 底部统一页码图层"""
    font_name = init_chinese_pdf_font()
    packet = io.BytesIO()
    c = canvas.Canvas(packet, pagesize=(page_w, page_h))

    c.setFont(font_name, 22)
    c.setFillColorRGB(0.45, 0.45, 0.45, alpha=0.16)
    for ratio_y in (0.75, 0.50, 0.25):
        c.saveState()
        c.translate(page_w * 0.5, page_h * ratio_y)
        c.rotate(35)
        c.drawCentredString(0, 0, text)
        c.restoreState()

    c.setFont(font_name, 10)
    c.setFillColorRGB(0.35, 0.35, 0.35, alpha=0.9)
    c.drawCentredString(page_w * 0.5, 24, f"第 {page_num} 页 / 共 {total_pages} 页")
    c.save()
    packet.seek(0)
    return PdfReader(packet).pages[0]


# ================= 左侧导航栏 =================
st.sidebar.title("🚀 全能 AI 办公总控台")
st.sidebar.caption("Day 28 · 老板资产雷达与十项全能 🏆")

tool_choice = st.sidebar.radio(
    "请选择要使用的功能模块：",
    [
        "🏠 0. 老板主页与 AI 指挥指令库",
        "📲 1. 微信图文音归档 Notion",
        "📚 2. PDF 电子书入库 Obsidian",
        "📄 3. 双公司 PDF 合并加水印",
        "🔍 4. 图片批量离线识字转 Excel",
        "📝 5. 双公司 Word 报价单生成器",
        "🗺️ 6. 双公司项目 GIS 卫星一张图",
        "📽️ 7. 双公司项目汇报 PPT 生成器",
        "📱 8. 企业二维码名片与资产贴纸",
        "🖼️ 9. 外业照片瘦身与留痕水印",
        "🔎 10. 标书合同全能关键词雷达",
    ],
)

st.sidebar.divider()
st.sidebar.success("🛡️ Sentry 黑匣子状态：" + ("已开启守护" if os.getenv("SENTRY_DSN") else "未配置 DSN"))

# ================= 模块 0：老板主页与 AI 指挥指令库 =================
if tool_choice.startswith("🏠"):
    st.title("👑 老板总控台 · AI 时代指挥官速查手册")
    st.caption("无需手敲一行代码：左边 10 大工具随时点开即用，下面 5 套「BOSS 指挥指令模板」复制就能精准指挥任何 AI 干活！")

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("个人与双公司官网", "2 座", "steprs.me / goldencompass.tech")
    c2.metric("已集成自动化神器", "10 个", "Excel/Word/PPT/PDF/GIS 全通")
    c3.metric("知识库双引擎", "Notion + Obsidian", "日历打卡 + 本地视觉书架")
    c4.metric("云端护航体系", "Azure + Mongo + Sentry", "免绑卡学生包高配矩阵")

    st.divider()
    st.subheader("🧭 BOSS 四步指挥法（跟任何 AI 对话一次拿 95 分的万能公式）")
    b1, b2, b3, b4 = st.columns(4)
    b1.info("**B · 角色背景**\n\n先给 AI 戴帽子：\n*“你是10年经验的遥感行业招投标专家…”*")
    b2.info("**O · 目标产出**\n\n明确要什么成品：\n*“输出带公式的 Excel / 5页 PPT / 正式报价单”*")
    b3.warning("**S · 底线约束**\n\n划清不能踩的红线：\n*“绝不编造资质号、不传 .env 密钥、金额精确到分”*")
    b4.success("**S · 验收标准**\n\n让 AI 自己汇报核对：\n*“先给大纲我确认，改完告诉我怎么检查效果”*")

    st.subheader("📋 5 套老板高频 AI 指挥指令模板（点击代码框右上角一键复制，改掉【】里的字就能用）")
    prompts = [
        (
            "1️⃣ 指挥 AI 写标书 / 技术服务方案",
            "你是一位拥有10年遥感与生态环境修复经验的资深招投标技术总监。请基于【西安施德普遥感科技有限公司 / 陕西金罗盘生态科技有限公司】的真实业务，为【项目名称】起草一份技术服务方案大纲。\n约束：1. 严禁编造任何未提供的资质证书编号或虚假业绩；2. 结合“卫星遥感+无人机航测+地面调查”空天地一体化思路；3. 输出结构清晰的 Markdown，先给我看目录确认后再展开正文。",
        ),
        (
            "2️⃣ 指挥 AI 审合同 / 排查磋商文件风险点",
            "你是一位擅长工程技术服务合同审核的企业法务顾问。请帮我通读这份【合同/招标文件】，重点标出以下 5 类风险：1. 付款节点与尾款周期；2. 验收标准是否模糊；3. 违约金上限；4. 资质与人员硬性废标项；5. 知识产权归属。\n要求：用表格按【风险等级（高/中/低）｜原条款位置｜风险说明｜建议修改话术】列出。",
        ),
        (
            "3️⃣ 指挥 AI 改装你的公司官网（steprs.me / goldencompass.tech）",
            "请帮我修改本地项目【zhaojingwen0619.github.io 或 jinluopan-website】里的官网页面。需求：【例如：在联系我们板块新增联系电话和微信二维码 / 新增一个铜川生态评估项目案例】。\n约束：1. 保持原有蓝金/青绿配色和手机端自适应排版；2. 改完后先让我本地确认，再给我一键推送上线的终端命令。",
        ),
        (
            "4️⃣ 指挥 AI 遇到电脑报错时 10 秒排错",
            "我在运行【工具名称，如 upload_to_notion.py】时遇到了下面这段报错（附截图/报错文字）。请先用一句大白话告诉我到底出了什么问题（是不是网络抖动、文件放错位置、还是缺少后缀），再给我最简单的 1~2 步解决办法，不要讲复杂术语。",
        ),
        (
            "5️⃣ 指挥 AI 汇总外业费用 / 整理微信群长文",
            "请帮我把下面这份【外业费用记录 / 微信共读讨论记录】整理成结构化重点：1. 过滤掉“收到/好的/谢谢”等水贴；2. 按主题分条提炼核心观点与金句；3. 最后附带一份 3 行以内的管理层速览摘要，方便我直接粘贴进 Notion。",
        ),
    ]
    for title_p, body_p in prompts:
        with st.expander(title_p, expanded=False):
            st.code(body_p, language="text")

    st.divider()
    st.subheader("🛡️ 全网学生包 & 付费订阅 · 防过期/防扣费年度雷达（实时倒计时）")
    st.caption("每次打开工作台自动按当天日期重算剩余天数，重点标出「高价续费域名」与「需核对的付费项」，绝不被自动续费反撸！")

    today_dt = datetime.now().date()
    asset_radar_raw = [
        {"工具/资产名称": "DataCamp 互动课（3个月）", "登录账号": "zhaojingwen0619@gmail.com", "到期日期": "2027-03-15", "扣费风险": "🟢 免绑卡（$0）", "到期前动作": "到期自动停；想听 Python 课趁 3 月前多看"},
        {"工具/资产名称": "Icons8 素材库（3个月）", "登录账号": "GitHub 学生包登录", "到期日期": "2027-03-19", "扣费风险": "🟢 免绑卡（$0）", "到期前动作": "到期自动停；3 月前可提前多囤几套 SVG 图标"},
        {"工具/资产名称": "JetBrains 全家桶 (PyCharm)", "登录账号": "License Q516KK9100", "到期日期": "2027-12-06", "扣费风险": "🟢 免绑卡（$0）", "到期前动作": "2027 年 11 月用西财邮箱免费续期 1 年"},
        {"工具/资产名称": "施德普官网域名 steprs.me", "登录账号": "Namecheap", "到期日期": "2027-12-11", "扣费风险": "🟡 已关自动续费", "到期前动作": "2027 年 11 月底前手动续费，防止官网断网"},
        {"工具/资产名称": "金罗盘官网域名 goldencompass.tech", "登录账号": "Name.com (#29631120)", "到期日期": "2027-12-11", "扣费风险": "🟠 已删卡（续费$89.99/年）", "到期前动作": "次年续费较贵！2027 年 11 月评估续费或换便宜后缀"},
        {"工具/资产名称": "微软 Azure 学生云（余额 ¥665）", "登录账号": "1207732726@qq.com", "到期日期": "2027-12-18", "扣费风险": "🟢 免绑卡（$0）", "到期前动作": "平时保持 my-first-vm 关机；到期前按需使用"},
        {"工具/资产名称": "Sentry 线上黑匣子团队版", "登录账号": "zhaojingwen0619@gmail.com", "到期日期": "2027-12-28", "扣费风险": "🟢 免绑卡+已锁按量", "到期前动作": "2027 年底在校可免费续 1 年"},
        {"工具/资产名称": "Google Earth Engine 社区版", "登录账号": "my-gee-study-519508", "到期日期": "2028-06-30", "扣费风险": "🟢 免绑卡（150h/月）", "到期前动作": "长期免费非商业配额，到期前重验身份即可"},
        {"工具/资产名称": "Notion 商业版主力", "登录账号": "zhaojingwen0619@gmail.com", "到期日期": "按月/年计费", "扣费风险": "🔴 付费订阅（$20~24/月）", "到期前动作": "在 Notion 设置→账单随时评估是否继续续费"},
        {"工具/资产名称": "Google AI Pro 会员", "登录账号": "woaianuo@gmail.com", "到期日期": "需核对账单", "扣费风险": "🔴 需核对 one.google.com", "到期前动作": "登录 one.google.com/settings 确认到期与续费日"},
        {"工具/资产名称": "Notion 教育 Plus 版（访客挂靠）", "登录账号": "2431321207@xaufe.edu.cn", "到期日期": "每年续验", "扣费风险": "🟢 免绑卡（$0）", "到期前动作": "已共享 Full access 给主力号，每年收校邮续验"},
        {"工具/资产名称": "MongoDB Atlas / Deepnote / Copilot", "登录账号": "zhaojingwen0619@gmail.com", "到期日期": "长期/随学生包", "扣费风险": "🟢 免绑卡+$0预算锁", "到期前动作": "M0 永久免费 / Deepnote 已关按量 / Copilot 已设 $0"},
    ]

    radar_rows = []
    for item in asset_radar_raw:
        exp_str = item["到期日期"]
        days_display = exp_str
        status_flag = "📌 长期/按期"
        if re.match(r"^\d{4}-\d{2}-\d{2}$", exp_str):
            exp_dt = datetime.strptime(exp_str, "%Y-%m-%d").date()
            left_days = (exp_dt - today_dt).days
            days_display = f"还剩 {left_days} 天" if left_days >= 0 else f"已过期 {-left_days} 天"
            if left_days < 0:
                status_flag = "🚨 已过期"
            elif left_days <= 90:
                status_flag = "🟡 90天内到期"
            else:
                status_flag = "🟢 安全充足"
        elif "🔴" in item["扣费风险"]:
            status_flag = "⚠️ 重点关注账单"

        radar_rows.append(
            {
                "状态": status_flag,
                "工具/资产名称": item["工具/资产名称"],
                "登录账号": item["登录账号"],
                "到期日期": exp_str,
                "剩余倒计时": days_display,
                "扣费风险": item["扣费风险"],
                "到期前动作": item["到期前动作"],
            }
        )

    st.dataframe(pd.DataFrame(radar_rows), width="stretch")

# ================= 模块 1：微信图文音归档 Notion =================
elif tool_choice.startswith("📲"):
    st.title("📲 微信图文音一键永久归档 Notion")
    st.caption("无需手动新建 .txt 或翻找文件夹：直接在网页里粘贴聊天文字、拖入图片与 .m4a 录音，一键离线识字直传 Notion！")

    group_map = {
        "📖 印度共读笔记": "india_book",
        "🏔️ 藏语学习笔记": "tibetan",
        "💎 每日灵感与资源百宝箱": "daily_gems",
    }
    selected_label = st.selectbox("1️⃣ 选择要存入的 Notion 目标库：", list(group_map.keys()))
    folder_key = group_map[selected_label]
    cfg = upload_to_notion.STUDY_GROUPS[folder_key]

    col_a, col_b = st.columns(2)
    with col_a:
        note_title_input = st.text_input(
            "2️⃣ 本次笔记主题（选填，填了会自动用作卡片标题）：",
            placeholder="例如：Bytes共读第2节 / 藏文元音拼读 / 朋友分享的好书单",
        )
        pasted_text = st.text_area(
            "3️⃣ 直接粘贴微信聊天/讲义文字（选填，省去自己建 .txt 文件！）：",
            height=180,
            placeholder="把微信里复制的老师与群友文字直接 Command+V 粘到这里...",
        )
    with col_b:
        uploaded_media = st.file_uploader(
            "4️⃣ 拖入图片（.png/.jpg/.webp）或原声录音（.m4a/.mp3）：",
            type=["png", "jpg", "jpeg", "webp", "gif", "m4a", "mp3", "wav", "aac", "txt", "md"],
            accept_multiple_files=True,
        )

    if st.button("🚀 一键离线识字并永久存入 Notion", type="primary"):
        if not pasted_text.strip() and not uploaded_media:
            st.warning("请至少粘贴一段文字，或拖入至少 1 个图片/录音文件哦！")
        else:
            inbox_dir = Path("notion_uploads") / folder_key
            archive_dir = Path("notion_uploads") / "archived" / folder_key
            inbox_dir.mkdir(parents=True, exist_ok=True)
            archive_dir.mkdir(parents=True, exist_ok=True)

            # 如果网页文本框填了文字，自动帮用户在收件箱生成 .txt 文件
            if pasted_text.strip():
                safe_title = re.sub(r'[\\/:*?"<>|]+', "_", note_title_input.strip()) or "网页快捷归档文字"
                (inbox_dir / f"{safe_title}.txt").write_text(pasted_text.strip(), encoding="utf-8")

            # 把拖进网页的所有图片和录音写入收件箱（如果只有图片且填了主题且只有1张，也保留原文件名方便编号排序）
            for uf in uploaded_media:
                (inbox_dir / uf.name).write_bytes(uf.getvalue())

            with st.spinner(f"正在调用 Apple Vision 离线识字并上传至 Notion【{selected_label}】，请稍候..."):
                count = upload_to_notion.process_folder(cfg, inbox_dir, archive_dir)

            st.balloons()
            st.success(f"🎉 大功告成！共归档 {count} 份学习素材到 Notion【{selected_label}】，原文件已自动移入本地归档箱！")

# ================= 模块 2：PDF 电子书入库 Obsidian =================
elif tool_choice.startswith("📚"):
    st.title("📚 PDF 电子书全自动扫描入库 Obsidian 视觉书架")
    st.caption("自动截取 PDF 第 1 页作为书架缩略封面 · 文字版秒提 / 影印扫描版调用苹果原厂 Vision 离线识字 · 每 20 页分卷并支持阅读百分比！")

    pdf_book = st.file_uploader("拖入整本 PDF 电子书（单本最大支持 200MB）：", type=["pdf"])
    inbox_pdfs = sorted(p.name for p in Path("ebook_inbox").glob("*.pdf")) if Path("ebook_inbox").exists() else []
    if inbox_pdfs:
        st.info(f"📂 检测到本地 `ebook_inbox` 收件箱里已有待处理电子书：{', '.join(inbox_pdfs)}")

    if st.button("📖 开始全书智能扫描并上架 Obsidian", type="primary"):
        inbox_dir = Path("ebook_inbox")
        inbox_dir.mkdir(parents=True, exist_ok=True)

        if pdf_book is not None:
            target_pdf = inbox_dir / pdf_book.name
            target_pdf.write_bytes(pdf_book.getvalue())

        waiting_pdfs = sorted(p for p in inbox_dir.iterdir() if p.is_file() and p.suffix.lower() == ".pdf")
        if not waiting_pdfs:
            st.warning("请先在上方拖入一本 PDF 电子书（或把 PDF 放进 ebook_inbox 文件夹）！")
        else:
            for p_file in waiting_pdfs:
                with st.spinner(f"正在扫描入库《{p_file.stem}》（可在 PyCharm 终端查看逐页实时倒计时，每 20 页实时写入 Obsidian）..."):
                    ebook_to_obsidian.convert_single_pdf(p_file)
            st.balloons()
            st.success("🏆 全书已成功入库并挂上你的 Obsidian【📚 封面书架】！快切到 Obsidian 点开欣赏吧！")

# ================= 模块 3：双公司 PDF 合并加水印 =================
elif tool_choice.startswith("📄"):
    st.title("📄 双公司 PDF 标书/报告批量合并 & 斜向防伪水印")
    st.caption("自动适应每页纸张尺寸，盖上 3 排 35° 半透明防盗印水印与底部统一连续页码")

    preset = st.radio(
        "选择公司防伪水印模板：",
        [
            "西安施德普遥感科技有限公司 · 仅供项目内部使用",
            "陕西金罗盘生态科技有限公司 · 保密技术方案",
            "自定义水印文字",
        ],
        horizontal=True,
    )
    if preset == "自定义水印文字":
        wm_text = st.text_input("请输入自定义水印内容：", value="内部保密资料 · 请勿外传")
    else:
        wm_text = preset

    pdf_uploads = st.file_uploader("按合并顺序拖入 1 份或多份 PDF 文件：", type=["pdf"], accept_multiple_files=True)

    if pdf_uploads and st.button("🔏 立即合并并加盖防伪水印", type="primary"):
        readers = []
        total_pages = 0
        for uf in pdf_uploads:
            r = PdfReader(io.BytesIO(uf.getvalue()))
            if r.is_encrypted:
                r.decrypt("")
            readers.append((uf.name, r))
            total_pages += len(r.pages)

        writer = PdfWriter()
        cur = 0
        for _fname, r in readers:
            for page in r.pages:
                cur += 1
                pw, ph = float(page.mediabox.width), float(page.mediabox.height)
                overlay = make_watermark_overlay(pw, ph, wm_text, cur, total_pages)
                wp = writer.add_page(page)
                wp.merge_page(overlay, over=True)

        out_buf = io.BytesIO()
        writer.write(out_buf)
        out_buf.seek(0)

        today_tag = datetime.now().strftime("%Y%m%d")
        st.success(f"✅ 处理完成！共合并 {len(pdf_uploads)} 份 PDF，合计 {total_pages} 页。")
        st.download_button(
            label="📥 点击下载加好水印的正式 PDF",
            data=out_buf.getvalue(),
            file_name=f"{today_tag}_合并加水印正式版.pdf",
            mime="application/pdf",
        )

# ================= 模块 4：图片离线批量识字转 Excel =================
elif tool_choice.startswith("🔍"):
    st.title("🔍 票据/验收单图片离线批量识字 → 精装修 Excel 台账")
    st.caption("100% 本地调用 Mac 原厂 Apple Vision 引擎，断网可用、零费用、外业敏感单据不出本机")

    ocr_imgs = st.file_uploader(
        "拖入 1 张或多张需要提取文字的单据/截图：",
        type=["png", "jpg", "jpeg", "webp", "bmp", "tiff"],
        accept_multiple_files=True,
    )

    if ocr_imgs and st.button("⚡ 开始批量离线识字", type="primary"):
        records = []
        txt_parts = []

        with tempfile.TemporaryDirectory() as tmp_d:
            for uf in ocr_imgs:
                tmp_img = Path(tmp_d) / uf.name
                tmp_img.write_bytes(uf.getvalue())

                res = ocrmac.OCR(
                    str(tmp_img),
                    recognition_level="accurate",
                    language_preference=["zh-Hans", "en-US"],
                ).recognize()
                res_sorted = sorted(res, key=lambda item: (-round(item[2][1], 2), item[2][0]))
                lines = [t.strip() for t, _c, _b in res_sorted if t.strip()]
                full_txt = "\n".join(lines)

                date_m = re.search(r"202\d[-/年.]\d{1,2}[-/月.]\d{1,2}", full_txt)
                money_m = re.search(r"(?:金额|总计|合计|￥|¥)[：:\s]*([0-9]+(?:\.[0-9]+)?)", full_txt)

                records.append(
                    {
                        "文件名": uf.name,
                        "识别行数": len(lines),
                        "自动提取日期": date_m.group(0) if date_m else "",
                        "自动提取金额_元": float(money_m.group(1)) if money_m else None,
                        "识别完整文字": full_txt,
                    }
                )
                txt_parts.append(f"===== {uf.name} =====\n{full_txt}\n")

        df = pd.DataFrame(records)
        st.success(f"✅ 成功识别 {len(records)} 张图片！")
        st.dataframe(df, width="stretch")

        excel_buf = io.BytesIO()
        with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="图片识字台账", index=False)
            ws = writer.book.active
            h_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            h_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
            for cell in ws[1]:
                cell.fill = h_fill
                cell.font = h_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
            ws.column_dimensions["A"].width = 28
            ws.column_dimensions["B"].width = 12
            ws.column_dimensions["C"].width = 16
            ws.column_dimensions["D"].width = 16
            ws.column_dimensions["E"].width = 58
        excel_buf.seek(0)

        c1, c2 = st.columns(2)
        with c1:
            st.download_button(
                "📥 下载精装修 Excel 台账 (.xlsx)",
                data=excel_buf.getvalue(),
                file_name="批量图片识字台账.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        with c2:
            st.download_button(
                "📥 下载纯文本汇总 (.txt)",
                data="\n".join(txt_parts).encode("utf-8"),
                file_name="批量图片文字汇总.txt",
                mime="text/plain",
            )

# ================= 模块 5：双公司 Word 报价单生成器 =================
elif tool_choice.startswith("📝"):
    st.title("📝 双公司正式 Word 项目报价单生成器")
    st.caption("一键切换施德普 / 金罗盘企业抬头 · 在线增删报价明细 · 自动计算总价与财务规范人民币大写 · 导出精排版 .docx！")

    company_choice = st.radio(
        "1️⃣ 选择报价公司抬头：",
        list(generate_quotation_docx.COMPANY_PROFILES.keys()),
        horizontal=True,
    )

    col1, col2, col3 = st.columns([2, 2, 1])
    with col1:
        client_input = st.text_input("2️⃣ 客户单位名称：", value="陕西省某生态规划研究院")
    with col2:
        project_input = st.text_input("3️⃣ 项目名称：", value="矿山生态修复遥感动态监测技术服务")
    with col3:
        valid_days_input = st.number_input("报价有效期（天）：", min_value=7, max_value=365, value=30, step=5)

    st.markdown("#### 4️⃣ 编辑服务明细表（支持直接在单元格修改，或点击表格最底部 `+` 新增行）")
    default_rows = pd.DataFrame(
        [
            {"服务项目名称": "高分辨率卫星遥感影像采购与预处理", "规格说明": "0.5m 亚米级多光谱影像正射校正与融合", "单位": "景", "数量": 2.0, "单价": 18500.0},
            {"服务项目名称": "无人机倾斜摄影三维实景建模", "规格说明": "重点区域 5cm 分辨率航测", "单位": "km²", "数量": 6.0, "单价": 8000.0},
            {"服务项目名称": "遥感专题解译与成果评估报告编制", "规格说明": "含矢量图斑入库、专题图件及评审配合", "单位": "项", "数量": 1.0, "单价": 43500.0},
        ]
    )
    edited_df = st.data_editor(
        default_rows,
        num_rows="dynamic",
        width="stretch",
        column_config={
            "数量": st.column_config.NumberColumn("数量", min_value=0.0, step=1.0),
            "单价": st.column_config.NumberColumn("单价（元）", min_value=0.0, step=500.0, format="%.2f"),
        },
    )

    # 实时计算当前报价总额与人民币大写，所见即所得
    valid_records = [
        row for row in edited_df.fillna({"服务项目名称": "", "规格说明": "", "单位": "项", "数量": 0, "单价": 0}).to_dict("records")
        if str(row.get("服务项目名称", "")).strip()
    ]
    live_total = sum(float(r.get("数量", 0) or 0) * float(r.get("单价", 0) or 0) for r in valid_records)
    live_upper = generate_quotation_docx.rmb_to_chinese_upper(live_total)

    m1, m2 = st.columns([1, 2])
    m1.metric("当前报价总计", f"¥ {live_total:,.2f}")
    m2.info(f"💴 **人民币大写**：{live_upper}")

    col_t1, col_t2 = st.columns(2)
    with col_t1:
        tax_note_input = st.text_input("税费说明：", value="以上报价为含税总价（可开具增值税专用发票）。")
    with col_t2:
        pay_note_input = st.text_input("付款与交付条款：", value="合同签订后支付 40% 预付款，成果提交验收合格后支付 60% 尾款。")

    if valid_records:
        docx_bytes, _tot, _up = generate_quotation_docx.build_quotation_docx(
            company_name=company_choice,
            client_name=client_input.strip() or "待补充客户单位",
            project_name=project_input.strip() or "技术服务项目",
            items=valid_records,
            valid_days=int(valid_days_input),
            tax_note=tax_note_input,
            extra_notes=pay_note_input,
        )
        short_co = "施德普" if "施德普" in company_choice else "金罗盘"
        file_name = f"{datetime.now().strftime('%Y%m%d')}_{short_co}_{project_input.strip()[:16]}_报价单.docx"
        st.download_button(
            label="📥 一键下载精排版正式 Word 报价单 (.docx)",
            data=docx_bytes,
            file_name=file_name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
        )
    else:
        st.warning("请至少保留 1 行服务项目明细哦！")

# ================= 模块 6：双公司项目 GIS 卫星一张图 =================
elif tool_choice.startswith("🗺️"):
    st.title("🗺️ 双公司遥感 & 生态项目 GIS 卫星分布一张图")
    st.caption("支持切换高清卫星影像 / 街道 / 地形等高线底图 · 点击坐标点看项目卡片 · 点击地图任意处查经纬度 · 导出独立 HTML 发客户！")

    col_m1, col_m2 = st.columns([2, 1])
    with col_m1:
        uploaded_coords = st.file_uploader(
            "可选：上传包含【项目名称、归属公司、纬度、经度】列的 Excel / CSV（不上传则默认展示陕西省示例点位）：",
            type=["xlsx", "csv"],
        )
    with col_m2:
        default_sat = st.toggle("默认开启 🛰️ 高清卫星影像底图", value=True)

    if uploaded_coords is not None:
        if uploaded_coords.name.lower().endswith(".csv"):
            base_map_df = pd.read_csv(uploaded_coords)
        else:
            base_map_df = pd.read_excel(uploaded_coords)
    else:
        base_map_df = pd.DataFrame(build_project_map.DEFAULT_PROJECTS)

    st.markdown("#### 1️⃣ 在线编辑项目坐标点（改完经纬度或点底部 `+` 加新项目，下方卫星地图实时刷新！）")
    edited_map_df = st.data_editor(
        base_map_df,
        num_rows="dynamic",
        width="stretch",
        column_config={
            "归属公司": st.column_config.SelectboxColumn(
                "归属公司",
                options=["西安施德普遥感", "陕西金罗盘生态"],
                default="西安施德普遥感",
            ),
            "纬度": st.column_config.NumberColumn("纬度 (°N)", format="%.4f"),
            "经度": st.column_config.NumberColumn("经度 (°E)", format="%.4f"),
            "预算_万元": st.column_config.NumberColumn("预算（万元）", min_value=0.0, step=5.0, format="%.1f"),
        },
    )

    valid_points = edited_map_df.dropna(subset=["纬度", "经度"])
    st.markdown(f"#### 2️⃣ 实时交互卫星地图（当前共标绘 **{len(valid_points)}** 个项目点位）")

    fmap = build_project_map.build_interactive_map(valid_points, default_satellite=default_sat)
    map_html = fmap.get_root().render()
    components.html(map_html, height=560)

    st.download_button(
        label="📥 下载独立可交互地图网页 (.html) 发给客户/领导",
        data=map_html.encode("utf-8"),
        file_name=f"{datetime.now().strftime('%Y%m%d')}_双公司项目分布卫星一张图.html",
        mime="text/html",
        type="primary",
    )

# ================= 模块 7：双公司项目汇报 PPT 生成器 =================
elif tool_choice.startswith("📽️"):
    st.title("📽️ 双公司正式项目汇报 PPT (.pptx) 一键生成器")
    st.caption("一键切换施德普深空蓝 / 金罗盘深海青绿主题 · 自动生成 5 页宽屏 16:9 汇报文稿（含 KPI 卡片、进度表与可编辑原生柱状图！）")

    ppt_company = st.radio(
        "1️⃣ 选择汇报公司视觉主题：",
        list(generate_report_pptx.PPT_THEMES.keys()),
        horizontal=True,
    )

    p_col1, p_col2 = st.columns([2, 1])
    with p_col1:
        ppt_title = st.text_input("2️⃣ 汇报 PPT 主标题：", value="2026 年度遥感与生态修复项目阶段汇报")
        ppt_subtitle = st.text_input("副标题：", value="多源卫星影像解译 × 无人机航测 × 数智化平台成果展示")
    with p_col2:
        ppt_presenter = st.text_input("汇报人：", value="项目负责人")
        ppt_upload = st.file_uploader("可选：上传项目台账 Excel / CSV：", type=["xlsx", "csv"])

    ppt_summary = st.text_area(
        "3️⃣ 阶段工作亮点与下步计划（自动排入第 2 页 KPI 总结卡片）：",
        height=100,
        value=(
            "1. 本阶段稳步推进秦岭北麓矿山生态修复监测、铜川生态状况评估与榆林神木采空区形变监测等重点项目；\n"
            "2. 已全面打通“卫星 InSAR 普查 + 无人机倾斜摄影建模 + 自动化报告/地图交付”标准化工作流；\n"
            "3. 下阶段将重点加快在建项目成果评审与验收交付，持续拓展陕北与陕南生态修复市场。"
        ),
    )

    if ppt_upload is not None:
        base_ppt_df = pd.read_csv(ppt_upload) if ppt_upload.name.lower().endswith(".csv") else pd.read_excel(ppt_upload)
    else:
        base_ppt_df = pd.DataFrame(generate_report_pptx.DEFAULT_REPORT_ROWS)

    st.markdown("#### 4️⃣ 编辑汇报项目明细（自动生成第 3 页汇总表 & 第 4 页原生柱状图）")
    edited_ppt_df = st.data_editor(
        base_ppt_df,
        num_rows="dynamic",
        width="stretch",
        column_config={
            "预算_万元": st.column_config.NumberColumn("预算（万元）", min_value=0.0, step=5.0, format="%.1f"),
        },
    )

    if not edited_ppt_df.empty:
        pptx_bytes = generate_report_pptx.build_report_pptx(
            company_name=ppt_company,
            report_title=ppt_title.strip() or "项目阶段工作汇报",
            subtitle=ppt_subtitle.strip() or "阶段成果与下步工作计划",
            presenter=ppt_presenter.strip() or "项目负责人",
            summary_text=ppt_summary.strip(),
            df=edited_ppt_df,
        )
        short_co = "施德普" if "施德普" in ppt_company else "金罗盘"
        st.download_button(
            label="📥 一键生成并下载 5 页正式汇报 PPT (.pptx)",
            data=pptx_bytes,
            file_name=f"{datetime.now().strftime('%Y%m%d')}_{short_co}_项目阶段汇报.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            type="primary",
        )
    else:
        st.warning("请至少保留 1 行项目数据再生成 PPT 哦！")

# ================= 模块 8：企业二维码名片与资产贴纸 =================
elif tool_choice.startswith("📱"):
    st.title("📱 企业品牌二维码名片 & 批量外业资产贴纸生成器")
    st.caption("100% 本地离线生成永久有效高清静态码（无广告、永不过期）· 支持官网直达、手机一键存通讯录 vCard 与批量贴纸打包")

    qr_tab1, qr_tab2, qr_tab3 = st.tabs(
        ["🌐 官网直达品牌码", "👤 电子通讯录名片码 (vCard)", "🏷️ 批量外业资产贴纸 (.zip)"]
    )

    # --- 子标签 1：官网直达品牌二维码 ---
    with qr_tab1:
        q_c1, q_c2 = st.columns([1.2, 1])
        with q_c1:
            qr_co = st.radio("选择企业品牌主题：", list(generate_qr_cards.QR_THEMES.keys()))
            co_cfg = generate_qr_cards.QR_THEMES[qr_co]
            qr_url = st.text_input("扫码跳转网址（或任意文字）：", value=co_cfg["website"])
            qr_title = st.text_input("卡片顶部大标题：", value=qr_co)
            qr_sub = st.text_input("卡片金色副标题：", value=co_cfg["subtitle"])
            qr_hint = st.text_input("底部扫码提示语：", value=f"📱 微信扫码访问官网：{qr_url}")
        with q_c2:
            if qr_url.strip():
                site_png = generate_qr_cards.build_qr_card_png(
                    payload=qr_url.strip(),
                    company_name=qr_co,
                    card_title=qr_title.strip() or qr_co,
                    card_subtitle=qr_sub.strip(),
                    footer_hint=qr_hint.strip(),
                )
                st.image(site_png, width=320)
                st.download_button(
                    "📥 下载高清品牌二维码卡片 (.png)",
                    data=site_png,
                    file_name=f"{co_cfg['short_name']}_官网二维码名片.png",
                    mime="image/png",
                    type="primary",
                )

    # --- 子标签 2：电子通讯录名片码 (vCard) ---
    with qr_tab2:
        v_c1, v_c2 = st.columns([1.2, 1])
        with v_c1:
            vc_co = st.selectbox("归属公司：", list(generate_qr_cards.QR_THEMES.keys()), key="vc_co")
            vc_cfg = generate_qr_cards.QR_THEMES[vc_co]
            vc_name = st.text_input("姓名：", value="赵雯")
            vc_title = st.text_input("职位：", value="总经理 / 项目负责人")
            vc_phone = st.text_input("联系电话（选填，不填则不写入码中）：", value="")
            vc_email = st.text_input("联系邮箱：", value=vc_cfg["email"])
            vc_addr = st.text_input("办公地址：", value=vc_cfg["address"])
        with v_c2:
            vcard_str = generate_qr_cards.make_vcard_text(
                full_name=vc_name,
                company=vc_co,
                title=vc_title,
                phone=vc_phone,
                email=vc_email,
                website=vc_cfg["website"],
                address=vc_addr,
            )
            vc_png = generate_qr_cards.build_qr_card_png(
                payload=vcard_str,
                company_name=vc_co,
                card_title=f"{vc_name} · {vc_title}",
                card_subtitle=vc_co,
                footer_hint="📱 手机相机一扫 · 一键存入通讯录",
            )
            st.image(vc_png, width=320)
            st.download_button(
                "📥 下载电子通讯录名片码 (.png)",
                data=vc_png,
                file_name=f"{vc_name}_{vc_cfg['short_name']}_电子名片码.png",
                mime="image/png",
                type="primary",
            )

    # --- 子标签 3：批量外业资产/监测点贴纸 ---
    with qr_tab3:
        st.markdown("在下方表格修改或点底部 `+` 新增设备/监测点，一键生成整套可打印贴纸压缩包：")
        asset_df = st.data_editor(
            pd.DataFrame(generate_qr_cards.DEFAULT_ASSET_ROWS),
            num_rows="dynamic",
            width="stretch",
            column_config={
                "归属公司": st.column_config.SelectboxColumn(
                    "归属公司",
                    options=list(generate_qr_cards.QR_THEMES.keys()),
                    default="西安施德普遥感科技有限公司",
                )
            },
        )
        if not asset_df.empty:
            zip_bytes = generate_qr_cards.build_batch_qr_zip(asset_df)
            st.download_button(
                f"📦 一键打包下载全部 {len(asset_df)} 张资产二维码贴纸 (.zip)",
                data=zip_bytes,
                file_name=f"{datetime.now().strftime('%Y%m%d')}_外业资产二维码贴纸包.zip",
                mime="application/zip",
                type="primary",
            )

# ================= 模块 9：外业照片瘦身与留痕水印工坊 =================
elif tool_choice.startswith("🖼️"):
    st.title("🖼️ 外业照片批量瘦身 & 自动留痕水印工坊")
    st.caption("告别几百 MB 发不出去的标书和 PPT：一键把手机/无人机原图无损瘦身 80%+，并在右下角印上专业外业时间地点留痕牌！")

    ph_c1, ph_c2 = st.columns(2)
    with ph_c1:
        ph_company = st.radio("1️⃣ 选择留痕归属公司：", batch_photo_studio.PHOTO_COMPANIES)
        ph_location = st.text_input("2️⃣ 外业拍摄地点 / 项目名：", value="陕西 · 秦岭生态修复现场")
        ph_date = st.text_input("3️⃣ 指定拍摄日期（留空则自动读取照片原拍摄时间，读不到则用今天）：", value="")
    with ph_c2:
        ph_add_wm = st.toggle("开启右下角专业「外业留痕水印条」", value=True)
        ph_max_w = st.slider("输出最大边长（像素，标书/PPT 推荐 1400~1600）：", 800, 2400, 1500, step=100)
        ph_quality = st.slider("JPEG 清晰度（推荐 80~85，肉眼无损且体积骤降）：", 60, 95, 82, step=1)

    ph_uploads = st.file_uploader(
        "4️⃣ 拖入 1 张或几十张手机/无人机现场照片：",
        type=["jpg", "jpeg", "png", "webp"],
        accept_multiple_files=True,
    )

    if ph_uploads and st.button("⚡ 一键批量瘦身并印上留痕水印", type="primary"):
        files_payload = [(uf.name, uf.getvalue()) for uf in ph_uploads]
        with st.spinner(f"正在批量处理 {len(files_payload)} 张照片..."):
            zip_data, stats_rows, preview_bytes = batch_photo_studio.batch_process_to_zip(
                files_list=files_payload,
                max_width=ph_max_w,
                jpeg_quality=ph_quality,
                add_watermark=ph_add_wm,
                company_name=ph_company,
                location_text=ph_location.strip() or "外业现场",
                custom_date=ph_date,
            )

        st.success(f"🎉 全部 {len(stats_rows)} 张照片处理完成！")
        p1, p2 = st.columns([1.2, 1])
        with p1:
            st.markdown("##### 📊 瘦身前后体积对比表")
            st.dataframe(pd.DataFrame(stats_rows), width="stretch")
            st.download_button(
                f"📦 一键打包下载全部 {len(stats_rows)} 张照片 (.zip)",
                data=zip_data,
                file_name=f"{datetime.now().strftime('%Y%m%d')}_外业照片已瘦身加水印.zip",
                mime="application/zip",
                type="primary",
            )
        with p2:
            if preview_bytes:
                st.markdown("##### 👀 第 1 张处理效果实时预览")
                st.image(preview_bytes, width="stretch")

# ================= 模块 10：标书合同全能关键词雷达 =================
elif tool_choice.startswith("🔎"):
    st.title("🔎 标书 / 合同 / 资料库全能关键词雷达")
    st.caption("一次同时穿透几十份 PDF、Word（含表格）、Excel 与 TXT/MD 文档 · 1 秒精准定位到第几页/第几行并导出核对表！")

    kw_input = st.text_input(
        "1️⃣ 输入要排查的关键词（多个关键词用空格隔开，例如：保证金 资质 交付 遥感）：",
        value="施德普 遥感 报价",
    )
    scan_mode = st.radio(
        "2️⃣ 选择扫描来源：",
        ["📤 拖入一批混装文件（PDF / Word / Excel / TXT / MD）", "📂 直接穿透扫描 Mac 本地整个文件夹"],
        horizontal=True,
    )

    radar_uploads = []
    folder_str = ""
    if scan_mode.startswith("📤"):
        radar_uploads = st.file_uploader(
            "拖入需要联合排查的任意数量文件：",
            type=["pdf", "docx", "xlsx", "txt", "md"],
            accept_multiple_files=True,
        )
    else:
        folder_str = st.text_input(
            "粘贴或输入本地文件夹完整路径（支持自动扫里面全部子文件夹）：",
            value="/Users/step/Documents/Obsidian数字图书馆",
        )

    if st.button("🔎 立即启动多文档穿透扫描", type="primary"):
        keywords = [k.strip() for k in re.split(r"[\s,，;；]+", kw_input) if k.strip()]
        if not keywords:
            st.warning("请至少输入 1 个关键词哦！")
        else:
            all_hits = []
            scanned_files = 0
            with st.spinner("雷达正在高速穿透所有文档页码与表格，请稍候..."):
                if scan_mode.startswith("📤"):
                    for uf in radar_uploads:
                        scanned_files += 1
                        all_hits.extend(doc_keyword_radar.scan_single_file(uf.name, uf.getvalue(), keywords))
                else:
                    target_dir = Path(folder_str.strip()).expanduser()
                    if not target_dir.exists() or not target_dir.is_dir():
                        st.error(f"找不到这个文件夹，请检查路径：{target_dir}")
                    else:
                        scanned_files, all_hits = doc_keyword_radar.scan_folder(target_dir, keywords)

            if scanned_files == 0:
                st.warning("没有发现可扫描的 PDF / Word / Excel / TXT / MD 文件！")
            else:
                m1, m2, m3 = st.columns(3)
                m1.metric("共扫描文档", f"{scanned_files} 份")
                m2.metric("精准命中总次数", f"{len(all_hits)} 处")
                matched_files_cnt = len({h["文件名"] for h in all_hits}) if all_hits else 0
                m3.metric("涉及文档数", f"{matched_files_cnt} 份")

                if all_hits:
                    hits_df = pd.DataFrame(all_hits)
                    st.dataframe(hits_df, width="stretch")
                    xlsx_bytes = doc_keyword_radar.export_hits_to_excel(all_hits)
                    st.download_button(
                        "📥 一键导出《关键词排查核对表.xlsx》",
                        data=xlsx_bytes,
                        file_name=f"{datetime.now().strftime('%Y%m%d')}_多文档关键词排查核对表.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                    )
                else:
                    st.info("本次扫描的文档里未出现上述关键词，换个词试试看！")






