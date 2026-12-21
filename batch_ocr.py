import re
from pathlib import Path
import pandas as pd
from ocrmac import ocrmac
from openpyxl.styles import Alignment, Font, PatternFill

# 1. 设置输入图片文件夹和输出目录
RAW_DIR = Path("ocr_practice/raw_images")
OUT_DIR = Path("ocr_practice/output")
OUT_DIR.mkdir(parents=True, exist_ok=True)

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tiff"}

# 2. 扫描所有图片文件
image_files = sorted(
    p for p in RAW_DIR.iterdir()
    if p.is_file() and p.suffix.lower() in IMAGE_EXTS
)

if not image_files:
    print("没找到图片，请先把要识字的图片放进:", RAW_DIR.resolve())
else:
    records = []
    txt_sections = []

    for img_path in image_files:
        # 调用苹果 Mac 原生 Vision 引擎识字（accurate 高精度模式，优先识别简体中文+英文）
        annotations = ocrmac.OCR(
            str(img_path),
            recognition_level="accurate",
            language_preference=["zh-Hans", "en-US"],
        ).recognize()

        # 苹果坐标 y 轴是从下往上算的，按 -y 再按 x 排序，就能得到严格“从上到下、从左到右”的段落顺序
        annotations_sorted = sorted(annotations, key=lambda item: (-round(item[2][1], 2), item[2][0]))
        lines = [text.strip() for text, _conf, _bbox in annotations_sorted if text.strip()]
        full_text = "\n".join(lines)

        # 用小正则自动从文字里抓取“日期”和“金额”线索
        date_match = re.search(r"202\d[-/年.]\d{1,2}[-/月.]\d{1,2}", full_text)
        money_match = re.search(r"(?:金额|总计|合计|￥|¥)[：:\s]*([0-9]+(?:\.[0-9]+)?)", full_text)

        records.append({
            "文件名": img_path.name,
            "识别行数": len(lines),
            "提取日期": date_match.group(0) if date_match else "",
            "提取金额_元": float(money_match.group(1)) if money_match else None,
            "识别完整文字": full_text,
        })

        txt_sections.append(f"===== {img_path.name} =====\n{full_text}\n")
        print(f"✅ 已识别: {img_path.name}（共 {len(lines)} 行）")

    # 3. 导出成纯文本 TXT 汇总（方便直接全选复制文字）
    txt_file = OUT_DIR / "图片文字汇总.txt"
    txt_file.write_text("\n".join(txt_sections), encoding="utf-8")

    # 4. 导出成精装修 Excel 台账（开启“自动换行”，大段文字也能整齐看清）
    xlsx_file = OUT_DIR / "图片识字台账.xlsx"
    df = pd.DataFrame(records)
    with pd.ExcelWriter(xlsx_file, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="图片识字台账", index=False)
        ws = writer.book.active
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.column_dimensions["A"].width = 28
        ws.column_dimensions["B"].width = 12
        ws.column_dimensions["C"].width = 16
        ws.column_dimensions["D"].width = 16
        ws.column_dimensions["E"].width = 58

    print("-" * 40)
    print("TXT 文字汇总:", txt_file.resolve())
    print("Excel 台账:", xlsx_file.resolve())