from pathlib import Path
# 导入 reportlab 画 PDF 的工具：A4 纸尺寸、画布、字体注册器、自带简体中文字体
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont

# 1. 注册自带简体中文字体 STSong-Light（不依赖系统字体路径，Mac/Windows 都能正常显示中文不乱码）
pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))

# 2. 创建存放练习 PDF 的文件夹：pdf_practice/raw_pdfs
raw_dir = Path("pdf_practice/raw_pdfs")
raw_dir.mkdir(parents=True, exist_ok=True)

# 3. 定义一个小工具函数：只要传入“保存路径”和“每一页的文字列表”，就能自动画出一份 PDF
def create_pdf(file_path: Path, pages_lines: list[list[str]]):
    c = canvas.Canvas(str(file_path), pagesize=A4)   # 铺开一张标准 A4 白纸
    width, height = A4                               # 取出 A4 纸的宽高（约 595 x 842）

    for lines in pages_lines:
        c.setFont("STSong-Light", 16)                # 每页第 1 行标题用 16 号字
        y = height - 80                              # 从距离纸张顶部 80 的位置开始往下写
        for idx, line in enumerate(lines):
            if idx == 1:
                c.setFont("STSong-Light", 12)        # 从第 2 行起换成 12 号正文小字
            c.drawString(60, y, line)                # 在左边距 60、高度 y 的位置写下这行字
            y -= 32                                  # 每写一行，往下换行 32 像素
        c.showPage()                                 # 这一页写完了，翻到下一页

    c.save()                                         # 保存成真正的 PDF 文件

# 4. 生成第 1 份 PDF（2 页，模拟项目简报）
create_pdf(
    raw_dir / "01_施德普遥感项目简报.pdf",
    [
        ["西安施德普遥感科技有限公司 - 项目简报（第1页）", "项目名称：秦岭生态监测无人机航测", "日期：2026-12-15", "负责部门：外业测绘组"],
        ["西安施德普遥感科技有限公司 - 项目简报（第2页）", "飞行架次：共 6 架次", "数据成果：正射影像 DOM 与高程模型 DEM 已归档"],
    ],
)

# 5. 生成第 2 份 PDF（1 页，模拟设备验收单）
create_pdf(
    raw_dir / "02_外业设备验收单.pdf",
    [
        ["西安施德普遥感科技有限公司 - 设备验收单", "设备名称：RTK 测量基站 & 多光谱相机", "验收状态：外观完好，精度校准通过", "签收人：张工"],
    ],
)

print("已生成 2 份模拟 PDF 到:", raw_dir.resolve())