from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

# 1. 创建存放待识别图片的文件夹
img_dir = Path("ocr_practice/raw_images")
img_dir.mkdir(parents=True, exist_ok=True)

# 2. 自动找 Mac 系统里自带的中文字体（防止画出来的中文变方框）
font_path = "/System/Library/Fonts/STHeiti Medium.ttc"
title_font = ImageFont.truetype(font_path, 30)
body_font = ImageFont.truetype(font_path, 22)

# 3. 定义小工具函数：把几行文字画成一张白底黑字的清晰单据图片
def draw_doc_image(filename: str, lines: list[str]):
    img = Image.new("RGB", (820, 420), color="white")
    draw = ImageDraw.Draw(img)
    # 画一个蓝色外框，模拟正式单据
    draw.rectangle([20, 20, 800, 400], outline="#1F4E78", width=3)

    y = 48
    for idx, text in enumerate(lines):
        font = title_font if idx == 0 else body_font
        color = "#1F4E78" if idx == 0 else "#222222"
        draw.text((48, y), text, fill=color, font=font)
        y += 56 if idx == 0 else 48

    img.save(img_dir / filename)

# 4. 生成 2 张模拟业务单据图片
draw_doc_image(
    "01_无人机电池采购单据.png",
    [
        "西安施德普遥感科技有限公司",
        "单据名称：无人机电池与桨叶采购单",
        "日期：2026-12-20",
        "项目：秦岭生态遥感监测",
        "合计金额：1850.00 元",
        "经办人：张工",
    ],
)

draw_doc_image(
    "02_生态修复验收单.png",
    [
        "陕西金罗盘生态科技有限公司",
        "单据名称：商洛矿山修复外业设备租赁验收单",
        "日期：2026-12-20",
        "总金额：2600.00 元",
        "验收人：李工",
    ],
)

print("已生成 2 张测试单据图片到:", img_dir.resolve())