import io                  # 内存里的“隐形草稿纸”，画水印不用先存临时文件，更快更干净
from pathlib import Path   # 路径管家
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont

# 1. 基础配置（以后你想给真实文件盖别的水印，只改这一行文字就行！）
WATERMARK_TEXT = "西安施德普遥感 · 仅供项目内部使用"
RAW_DIR = Path("pdf_practice/raw_pdfs")
OUTPUT_DIR = Path("pdf_practice/output")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_FILE = OUTPUT_DIR / "202612_施德普合并归档文件_带水印.pdf"

# 注册中文字体（保证水印和页码中文正常显示）
pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))

# 2. 定义一个小工具函数：按当前这页纸的实际大小，在内存里画出“斜水印 + 页码”透明层
def make_overlay_page(page_w: float, page_h: float, page_num: int, total_pages: int):
    packet = io.BytesIO()
    c = canvas.Canvas(packet, pagesize=(page_w, page_h))

    # --- A. 画 3 排 35 度倾斜的半透明公司水印 ---
    c.setFont("STSong-Light", 24)
    # 灰黑色 + 透明度 0.16（既能防盗印，又不会遮挡正常阅读）
    c.setFillColorRGB(0.45, 0.45, 0.45, alpha=0.16)

    # 分别在页面的上、中、下三个高度（75%、50%、25%）各盖一排，防止别人裁掉单行水印
    for ratio_y in [0.75, 0.50, 0.25]:
        c.saveState()                                  # 记住此刻正着的画笔状态
        c.translate(page_w * 0.5, page_h * ratio_y)    # 把画笔挪到目标中心点
        c.rotate(35)                                   # 逆时针倾斜 35 度
        c.drawCentredString(0, 0, WATERMARK_TEXT)      # 居中印上水印文字
        c.restoreState()                               # 恢复画笔正着的状态，准备画下一排

    # --- B. 在页面最底部居中印上统一页码 ---
    c.setFont("STSong-Light", 10)
    c.setFillColorRGB(0.35, 0.35, 0.35, alpha=0.9)
    c.drawCentredString(page_w * 0.5, 26, f"第 {page_num} 页 / 共 {total_pages} 页")

    c.save()
    packet.seek(0)   # 把“隐形草稿纸”倒回开头，交给 pypdf 去读取
    return PdfReader(packet).pages[0]

# 3. 按文件名排序找出所有 .pdf 文件
pdf_files = sorted(RAW_DIR.glob("*.pdf"))

if not pdf_files:
    print("没有找到任何 PDF 文件，请先检查:", RAW_DIR.resolve())
else:
    # 先把所有 PDF 读进来并数出“一共有多少页”，这样第一页也能知道“共 X 页”
    readers = []
    total_pages = 0
    for pdf_path in pdf_files:
        reader = PdfReader(str(pdf_path))
        readers.append((pdf_path.name, reader))
        total_pages += len(reader.pages)
        print(f"已读取: {pdf_path.name}（{len(reader.pages)} 页）")

    # 4. 逐页盖上水印和页码，并合并写入最终总 PDF
    writer = PdfWriter()
    current_page = 0

    for file_name, reader in readers:
        for page in reader.pages:
            current_page += 1
            page_w = float(page.mediabox.width)    # 动态获取这一页的真实宽度
            page_h = float(page.mediabox.height)   # 动态获取这一页的真实高度

            overlay = make_overlay_page(page_w, page_h, current_page, total_pages)
            # over=True 表示盖在页面上方（因为水印只有 0.16 透明度，扫描件图片上也能看见）
            writer_page = writer.add_page(page)  # 先放进输出本子（pypdf 7.0 新规）
            writer_page.merge_page(overlay, over=True)  # 再对放进去的那一页盖水印

    with open(OUTPUT_FILE, "wb") as f:
        writer.write(f)

    print("-" * 40)
    print(f"合并与加水印完成！共 {len(pdf_files)} 份文件，合计 {total_pages} 页。")
    print("输出文件:", OUTPUT_FILE.resolve())