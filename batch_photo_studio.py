# 导入 io 与 zipfile，用来在内存里完成高清照片压缩、加水印并一键打包 ZIP
import io
import zipfile
# 导入 datetime，用来生成默认拍摄日期标签
from datetime import datetime
# 导入 Path，用来管理示例输出路径与 Mac 系统字体
from pathlib import Path

# 导入 Pillow（PIL）专业图像处理模块，支持自动矫正手机竖拍方向（EXIF）、等比瘦身与半透明水印条
from PIL import Image, ImageDraw, ImageFont, ImageOps

# 1. 双公司标准外业留痕抬头选项
PHOTO_COMPANIES = [
    "西安施德普遥感科技有限公司",
    "陕西金罗盘生态科技有限公司",
]


def load_cn_font(size: int) -> ImageFont.FreeTypeFont:
    """加载 Mac 系统自带的高清中文字体，保证照片水印文字锐利清晰"""
    candidates = [
        "/System/Library/Fonts/STHeiti Medium.ttc",
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
        "/System/Library/Fonts/STHeiti Light.ttc",
    ]
    for font_path in candidates:
        if Path(font_path).exists():
            return ImageFont.truetype(font_path, size=size)
    return ImageFont.load_default()


def extract_exif_date(img: Image.Image) -> str:
    """尝试自动读取手机/相机照片自带的 EXIF 真实拍摄时间（读不到则返回空字符串）"""
    try:
        exif = img.getexif()
        # 36867 = DateTimeOriginal，306 = DateTime
        raw_dt = exif.get(36867) or exif.get(306)
        if raw_dt:
            # 标准 EXIF 格式如 "2026:12:20 14:35:00" -> 转成清爽的 "2026-12-20 14:35"
            parts = str(raw_dt).strip().split(" ")
            date_part = parts[0].replace(":", "-")
            time_part = parts[1][:5] if len(parts) > 1 else ""
            return f"{date_part} {time_part}".strip()
    except Exception:
        pass
    return ""


def process_single_photo(
    raw_bytes: bytes,
    max_width: int = 1600,
    jpeg_quality: int = 82,
    add_watermark: bool = True,
    company_name: str = "西安施德普遥感科技有限公司",
    location_text: str = "陕西 · 秦岭外业现场",
    custom_date: str = "",
) -> tuple[bytes, tuple[int, int]]:
    """对单张照片执行：矫正旋转 -> 等比瘦身 -> 右下角专业外业留痕水印条 -> 压缩输出 JPEG"""
    img = Image.open(io.BytesIO(raw_bytes))

    # 先读原始拍摄时间（在旋转转 RGB 之前读取，避免 EXIF 丢失）
    exif_dt = extract_exif_date(img)
    display_date = custom_date.strip() or exif_dt or datetime.now().strftime("%Y-%m-%d")

    # 自动按手机 EXIF 方向矫正照片（防止 iPhone 竖拍照片处理后横躺！）
    img = ImageOps.exif_transpose(img).convert("RGBA")

    # 1. 等比缩放到指定最大边长（例如 1600px，放进 Word/PPT/官网依然超清晰，体积直降 90%！）
    orig_w, orig_h = img.size
    if max(orig_w, orig_h) > max_width:
        scale = max_width / float(max(orig_w, orig_h))
        new_size = (max(1, int(orig_w * scale)), max(1, int(orig_h * scale)))
        img = img.resize(new_size, Image.Resampling.LANCZOS)

    w, h = img.size

    # 2. 如果开启外业留痕水印，在照片右下角画一块精致的半透明黑底白字留痕牌
    if add_watermark:
        overlay = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        draw = ImageDraw.Draw(overlay)

        # 按照片宽度自适应字号，不管横拍竖拍、大图小图都比例协调
        font_sz = max(16, int(w * 0.021))
        font_main = load_cn_font(font_sz)
        font_sub = load_cn_font(max(14, int(font_sz * 0.86)))

        line1 = f"📍 {company_name}"
        line2 = f"项目地点：{location_text}  ｜  时间：{display_date}"

        # 精确测量两行文字宽高，动态贴合绘制圆角半透明底板
        b1 = draw.textbbox((0, 0), line1, font=font_main)
        b2 = draw.textbbox((0, 0), line2, font=font_sub)
        text_w = max(b1[2] - b1[0], b2[2] - b2[0])
        h1 = b1[3] - b1[1]
        h2 = b2[3] - b2[1]

        pad_x = max(16, int(font_sz * 0.9))
        pad_y = max(12, int(font_sz * 0.65))
        line_gap = max(8, int(font_sz * 0.4))
        margin = max(16, int(w * 0.02))

        box_w = text_w + pad_x * 2
        box_h = h1 + h2 + line_gap + pad_y * 2
        x2 = w - margin
        y2 = h - margin
        x1 = max(margin, x2 - box_w)
        y1 = max(margin, y2 - box_h)

        # 半透明深海蓝黑底板 + 左侧金色/青色品牌竖条
        draw.rounded_rectangle([x1, y1, x2, y2], radius=12, fill=(11, 27, 50, 175))
        bar_color = (16, 185, 129, 235) if "金罗盘" in company_name else (56, 189, 248, 235)
        draw.rectangle([x1 + 8, y1 + 10, x1 + 14, y2 - 10], fill=bar_color)

        draw.text((x1 + pad_x + 6, y1 + pad_y), line1, fill=(255, 255, 255, 245), font=font_main)
        draw.text((x1 + pad_x + 6, y1 + pad_y + h1 + line_gap), line2, fill=(251, 191, 36, 245), font=font_sub)

        img = Image.alpha_composite(img, overlay)

    # 3. 转回标准 RGB 并开启 optimize 优化算法保存为高压缩比清晰 JPEG
    out_buf = io.BytesIO()
    img.convert("RGB").save(out_buf, format="JPEG", quality=jpeg_quality, optimize=True)
    out_buf.seek(0)
    return out_buf.getvalue(), (w, h)


def batch_process_to_zip(
    files_list: list[tuple[str, bytes]],
    max_width: int = 1600,
    jpeg_quality: int = 82,
    add_watermark: bool = True,
    company_name: str = "西安施德普遥感科技有限公司",
    location_text: str = "陕西 · 秦岭外业现场",
    custom_date: str = "",
) -> tuple[bytes, list[dict], bytes | None]:
    """批量瘦身加水印并打包成 .zip，同时返回每张图的瘦身统计表与第一张预览图"""
    zip_buf = io.BytesIO()
    stats = []
    first_preview = None

    with zipfile.ZipFile(zip_buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for fname, raw_b in files_list:
            out_b, (nw, nh) = process_single_photo(
                raw_bytes=raw_b,
                max_width=max_width,
                jpeg_quality=jpeg_quality,
                add_watermark=add_watermark,
                company_name=company_name,
                location_text=location_text,
                custom_date=custom_date,
            )
            if first_preview is None:
                first_preview = out_b

            out_name = f"{Path(fname).stem}_已处理.jpg"
            zf.writestr(out_name, out_b)

            orig_kb = len(raw_b) / 1024
            new_kb = len(out_b) / 1024
            saved_pct = max(0.0, (1 - new_kb / orig_kb) * 100) if orig_kb > 0 else 0.0
            stats.append(
                {
                    "原文件名": fname,
                    "处理后尺寸": f"{nw}×{nh}",
                    "原体积_KB": round(orig_kb, 1),
                    "新体积_KB": round(new_kb, 1),
                    "瘦身比例": f"-{saved_pct:.1f}%",
                }
            )

    zip_buf.seek(0)
    return zip_buf.getvalue(), stats, first_preview


if __name__ == "__main__":
    # 单独运行时，自动造一张模拟 2400×1600 外业实景大图测试瘦身与留痕水印效果！
    out_dir = Path("photo_practice/output")
    out_dir.mkdir(parents=True, exist_ok=True)

    demo_img = Image.new("RGB", (2400, 1600), (34, 87, 122))
    d = ImageDraw.Draw(demo_img)
    d.polygon([(0, 1600), (700, 750), (1450, 1600)], fill=(45, 106, 79))
    d.polygon([(900, 1600), (1750, 620), (2400, 1600)], fill=(27, 67, 50))
    demo_buf = io.BytesIO()
    demo_img.save(demo_buf, format="PNG")
    raw_demo = demo_buf.getvalue()

    processed_bytes, (pw, ph) = process_single_photo(
        raw_bytes=raw_demo,
        max_width=1400,
        jpeg_quality=82,
        add_watermark=True,
        company_name="西安施德普遥感科技有限公司",
        location_text="秦岭北麓矿山修复踏勘现场",
    )
    out_file = out_dir / "示例外业照片_已瘦身加留痕水印.jpg"
    out_file.write_bytes(processed_bytes)
    print(f"✅ 外业照片瘦身与留痕水印测试成功：{out_file.resolve()}")
    print(f"📉 尺寸：{pw}×{ph} ｜ 体积：{len(raw_demo)/1024:.1f} KB → {len(processed_bytes)/1024:.1f} KB")
